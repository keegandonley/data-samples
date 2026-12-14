"""Tests for scripts/vba.py (the VBA project writer) and the macro-enabled workbooks built with it.

    python -m unittest tests.test_vba

The compression is checked against the worked examples in MS-OVBA section 3.2 and against olevba's
decompressor (oletools), which shares no code with vba.py; the projects in xlsm/ are read back with olevba;
the compound files with olefile. Workbooks rebuilt for the determinism test go to a temporary folder that is
removed afterwards. Run from the repository root (see the README).
"""
import io
import json
import random
import re
import struct
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT / "scripts"))

import olefile  # noqa: E402
from openpyxl import load_workbook  # noqa: E402
from oletools.olevba import VBA_Parser, VBA_Project, decompress_stream  # noqa: E402

from common import CACHE, xlsm_package_problems  # noqa: E402
import macro_workbooks  # noqa: E402
import negative  # noqa: E402
import sheets  # noqa: E402
import vba  # noqa: E402

DIDS = ["periodic-table", "fort-worth-trek-100-texas-2025-09-20", "friday-ski-2026-01-16",
        "halfway-house-morses-mill-2026-06-21", "old-west-austin-deep-eddy-2026-05-03"]


def built_date(path):
    """The retrieval date an .xlsm was built with: the date part of its document-properties created time (the
    builders write midnight of the retrieval date there), so the tests follow whatever date the last build used."""
    with zipfile.ZipFile(path) as z:
        core = z.read("docProps/core.xml").decode("utf-8")
    return re.search(r"<dcterms:created[^>]*>(\d{4}-\d{2}-\d{2})T", core).group(1)


def repacked(path, replace=None, drop=()):
    """The parts of a zip, some replaced or dropped, as a new zip in memory."""
    replace, out = replace or {}, io.BytesIO()
    with zipfile.ZipFile(path) as src, zipfile.ZipFile(out, "w", zipfile.ZIP_DEFLATED) as dst:
        for name in src.namelist():
            if name not in drop:
                dst.writestr(name, replace.get(name, src.read(name)))
    return out.getvalue()


def module_texts(xlsm_bytes):
    """{module name: source text} as olevba reads it."""
    return {name: text for name, _, _, text in olevba_modules(xlsm_bytes)}


def chunks(container):
    """[(header, chunk bytes)] of a CompressedContainer, walked by its chunk headers."""
    out, i = [], 1
    while i < len(container):
        header, = struct.unpack_from("<H", container, i)
        size = (header & 0x0FFF) + 3
        out.append((header, container[i:i + size]))
        i += size
    return out


def olevba_modules(xlsm_bytes):
    """olevba's strict reading of a workbook's VBA project: [(name, MODULETYPE id, file extension, text)]."""
    with zipfile.ZipFile(io.BytesIO(xlsm_bytes)) as z:
        ole = olefile.OleFileIO(io.BytesIO(z.read("xl/vbaProject.bin")))
    project = VBA_Project(ole, "", "PROJECT", "VBA/dir", relaxed=False)
    project.parse_project_stream()
    list(project.parse_modules())
    return [(m.name, m.type, project.module_ext[m.name.lower()], m.code) for m in project.modules]


def sheet_names(path):
    wb = load_workbook(path, read_only=True)
    try:
        return wb.sheetnames
    finally:
        wb.close()


class Compression(unittest.TestCase):
    def assert_round_trip(self, data):
        packed = vba.compress(data)
        self.assertEqual(packed[:1], b"\x01")
        parts = chunks(packed)
        for header, chunk in parts:
            self.assertEqual(header >> 12 & 7, 0b011, "chunk signature")
            self.assertLessEqual(len(chunk), 4098)
            if not header & 0x8000:
                self.assertEqual(len(chunk), 4098, "a raw chunk holds 4096 bytes")
        out = vba.decompress(packed)
        self.assertEqual(bytes(decompress_stream(bytearray(packed))), out, "olevba decompresses it differently")
        # A raw chunk always holds 4096 bytes, so a short last chunk that doesn't compress is padded with zeros
        # (MS-OVBA 2.4.1.3.10). Every other case comes back exactly.
        if parts and not parts[-1][0] & 0x8000:
            self.assertEqual(out, data + b"\x00" * (-len(data) % 4096))
        else:
            self.assertEqual(out, data)
        return parts

    def test_compress_round_trip_across_chunk_boundaries(self):
        rng = random.Random(4096)
        text = (b"Public Function AtomicWeightOf(ByVal symbol As String) As Variant\r\n"
                b"    AtomicWeightOf = shElements.Cells(r, FindColumn(shElements, \"Atomic Weight (u)\")).Value\r\n")
        for n in (0, 1, 2, 3, 4095, 4096, 4097, 8191, 8192, 8193, 20000):
            with self.subTest(kind="text", n=n):
                parts = self.assert_round_trip((text * (n // len(text) + 1))[:n])
                self.assertEqual(len(parts), -(-n // 4096))
        for n in (1, 4095, 4096, 4097, 100000):
            with self.subTest(kind="repetitive", n=n):
                self.assert_round_trip(b"a" * n)
            with self.subTest(kind="pattern", n=n):
                self.assert_round_trip((b"ab" * n)[:n])
        for n in (1, 100, 4095, 4096, 4097, 12288, 12289):
            with self.subTest(kind="random", n=n):
                parts = self.assert_round_trip(rng.randbytes(n))
                if n >= 4096:
                    self.assertFalse(parts[0][0] & 0x8000, "random data should fall back to a raw chunk")
        with self.subTest(kind="mixed"):
            self.assert_round_trip(rng.randbytes(5000) + b" " * 9000 + rng.randbytes(3000) + text * 40)
        self.assertEqual(vba.compress(b""), b"\x01")

    def test_spec_examples_compress_byte_exact(self):
        # MS-OVBA 3.2.1 (no compression), 3.2.2 (normal compression) and 3.2.3 (maximum compression).
        examples = [
            (b"abcdefghijklmnopqrstuv.",
             "01 19 B0 00 61 62 63 64 65 66 67 68 00 69 6A 6B 6C 6D 6E 6F 70 00 71 72 73 74 75 76 2E"),
            (b"#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa",
             "01 2F B0 00 23 61 61 61 62 63 64 65 82 66 00 70 61 67 68 69 6A 01 38 08 61 6B 6C 00 20 6D 6E 6F 70 06 "
             "71 02 70 04 00 72 73 74 75 76 10 77 78 79 7A 00 2C"),
            (b"a" * 73, "01 03 B0 02 61 45 00"),
        ]
        for plain, packed in examples:
            with self.subTest(plain=plain[:20]):
                self.assertEqual(vba.compress(plain), bytes.fromhex(packed))
                self.assertEqual(vba.decompress(bytes.fromhex(packed)), plain)
                self.assertEqual(bytes(decompress_stream(bytearray.fromhex(packed))), plain)

    def test_decompress_rejects_what_the_spec_forbids(self):
        good = vba.compress(b"#aaabcdefaaaaghijaaaaaklaaamnopqaaaaaaaaaaaarstuvwxyzaaa")
        cases = {
            "signature byte": b"\x00" + good[1:],
            "chunk signature": good[:2] + bytes([good[2] & 0x8F | 0x20]) + good[3:],
            "chunk past the end": good[:-3],
            # 3.2.3's first copy token sits at position 1; offset bits all set make its offset 16
            "copy before the chunk": bytes.fromhex("01 03 B0 02 61 45 F0"),
            # one literal, then a copy token of the largest length at position 1: 1 + 4098 bytes, past 4096
            "chunk past 4096 bytes": bytes.fromhex("01 03 B0 02 61 FF 0F"),
            # a first chunk of 73 bytes followed by a second: only the last chunk may hold fewer than 4096
            "short chunk before the last": bytes.fromhex("01 03 B0 02 61 45 00 03 B0 02 61 45 00"),
        }
        for what, data in cases.items():
            with self.subTest(what=what), self.assertRaises(vba.DecompressError):
                vba.decompress(data)


class ProjectStreams(unittest.TestCase):
    def test_data_encryption_spec_example(self):
        # MS-OVBA 3.1.6: the PROJECT stream of a project with this ID, no protection, no password, visible.
        pid = "{917DED54-440B-4FD1-A5C1-74ACF261E600}"
        self.assertEqual(vba.encrypt(bytes(4), pid, 0x07), "0705D8E3D8EDDBF1DBF1DBF1DBF1")
        self.assertEqual(vba.encrypt(b"\x00", pid, 0x0E), "0E0CD1ECDFF4E7F5E7F5E7")
        self.assertEqual(vba.encrypt(b"\xff", pid, 0x15), "1517CAF1D6F9D7F9D706")

    def test_compound_file_reads_back_with_olefile(self):
        rng = random.Random(7)
        streams = {f"S{n}": rng.randbytes(n) for n in (0, 1, 63, 64, 65, 4095, 4096, 4097, 70000)}
        streams.update({"VBA/a": b"x" * 10, "VBA/Bb": b"y" * 5000, "VBA/cc": b"", "VBA/Deeper/z": b"z"})
        data, _ = vba.write_cfb(streams)
        self.assertEqual(len(data) % 512, 0)
        ole = olefile.OleFileIO(io.BytesIO(data), raise_defects=olefile.DEFECT_INCORRECT)
        self.assertEqual(ole.parsing_issues, [])
        for path, body in streams.items():
            with self.subTest(path=path):
                self.assertEqual(ole.openstream(path).read(), body)
        self.assertEqual(sorted("/".join(p) for p in ole.listdir()), sorted(streams))
        for e in ole.direntries:
            if e is None:
                continue
            self.assertEqual((e.createTime, e.modifyTime), (0, 0), e.name)
            self.assertEqual(e.clsid, "", e.name)
            self.assertEqual(e.color, 1, f"{e.name}: every node is black")

            def in_order(sid):
                if sid == olefile.NOSTREAM:
                    return []
                d = ole.direntries[sid]
                return in_order(d.sid_left) + [d.name] + in_order(d.sid_right)
            if e.entry_type in (olefile.STGTY_ROOT, olefile.STGTY_STORAGE):   # MS-CFB 2.6.4 sibling order
                names = in_order(e.sid_child)
                self.assertEqual(names, sorted(names, key=lambda n: (len(n), n.upper())), e.name)

    def test_compound_file_rejects_long_names(self):
        vba.write_cfb({"x" * 31: b"fits"})   # 31 UTF-16 code units plus the terminator is the limit (MS-CFB 2.6.1)
        with self.assertRaises(ValueError):
            vba.write_cfb({"x" * 32: b"too long"})

    def test_project_stream_follows_the_grammar(self):
        # MS-OVBA 2.3.1: VBAPROJECTText = ProjectProperties NWLN HostExtenders [NWLN ProjectWorkspace], and every
        # HostExtenderRef ends in NWLN, so without a [Workspace] section the text ends with the last extender's NWLN.
        p = macro_workbooks.project("periodic-table", ["Elements", "About"])
        text = vba.project_streams(p)["PROJECT"].decode("cp1252")
        self.assertTrue(text.endswith('GC="' + vba.encrypt(b"\xff", p.project_id, p.seeds[2]) + '"\r\n\r\n'
                                      "[Host Extender Info]\r\n" + vba.VBE_EXTENDER + "\r\n"), repr(text[-120:]))
        self.assertNotIn("\r\n\r\n", text.split("[Host Extender Info]")[1])
        for did in DIDS:
            with self.subTest(did=did), zipfile.ZipFile(ROOT / "xlsm" / f"{did}.xlsm") as z:
                ole = olefile.OleFileIO(io.BytesIO(z.read("xl/vbaProject.bin")))
                self.assertTrue(ole.openstream("PROJECT").read().endswith(
                    b"[Host Extender Info]\r\n" + vba.VBE_EXTENDER.encode() + b"\r\n"))
                self.assertFalse(ole.openstream("PROJECT").read().endswith(b"\r\n\r\n"))

    def test_source_only_project(self):
        p = macro_workbooks.project("periodic-table", ["Elements", "About"])
        s = vba.project_streams(p)
        self.assertEqual(s["VBA/_VBA_PROJECT"], bytes.fromhex("CC61FFFF000100"))
        self.assertFalse([k for k in s if "SRP" in k])
        text = s["PROJECT"].decode("cp1252")
        self.assertTrue(text.startswith(f'ID="{p.project_id}"\r\n'))
        self.assertIn("Document=ThisWorkbook/&H00000000\r\nDocument=shElements/&H00000000\r\n", text)
        self.assertIn("Module=modElements\r\nClass=clsElement\r\n", text)


class Workbooks(unittest.TestCase):
    def test_positive_projects_read_back_independently(self):
        kinds = {vba.DOCUMENT: (0x22, "cls"), vba.STANDARD: (0x21, "bas"), vba.CLASS: (0x22, "cls")}
        for did in DIDS:
            with self.subTest(did=did):
                path = ROOT / "xlsm" / f"{did}.xlsm"
                names = sheet_names(ROOT / "xlsx" / f"{did}.xlsx")
                self.assertEqual(sheet_names(path), names)
                intended = macro_workbooks.project(did, names)
                got = olevba_modules(path.read_bytes())
                self.assertEqual(got, [(m.name, *kinds[m.kind], m.source) for m in intended.modules])
                self.assertEqual([m.name for m in intended.modules if m.kind == vba.DOCUMENT],
                                 ["ThisWorkbook"] + macro_workbooks.code_names(names))
                self.assertGreaterEqual(sum(m.kind == vba.STANDARD for m in intended.modules), 1)
                self.assertGreaterEqual(sum(m.kind == vba.CLASS for m in intended.modules), 1)
                parser = VBA_Parser(str(path), relaxed=False)
                try:
                    flags = {(k, kw) for k, kw, _ in parser.analyze_macros()}
                finally:
                    parser.close()
                self.assertFalse({f for f in flags if f[0] in ("AutoExec", "IOC")}, "auto-run or IOC in a positive")
                self.assertFalse({f for f in flags if f[0] == "Suspicious"} - {("Suspicious", "Hex Strings"),
                                                                                ("Suspicious", "Base64 Strings")})

    def test_positive_workbooks_match_their_xlsx(self):
        for did in DIDS:
            with self.subTest(did=did):
                self.assertEqual(sheets.read_book(ROOT / "xlsm" / f"{did}.xlsm"),
                                 sheets.read_book(ROOT / "xlsx" / f"{did}.xlsx"))

    def test_package_declarations_are_required(self):
        path = ROOT / "xlsm" / "periodic-table.xlsm"
        with zipfile.ZipFile(path) as z:
            self.assertEqual(xlsm_package_problems(z), [])
            types, rels = z.read("[Content_Types].xml"), z.read("xl/_rels/workbook.xml.rels")
        vba_rel = re.search(rb'<Relationship Id="rId\d+" Type="[^"]*/vbaProject" Target="vbaProject.bin"/>', rels).group()
        mutations = {
            "main content type": {"[Content_Types].xml": types.replace(
                b"application/vnd.ms-excel.sheet.macroEnabled.main+xml",
                b"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml")},
            "vbaProject content type": {"[Content_Types].xml": types.replace(
                b'<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/>', b"")},
            "vbaProject relationship": {"xl/_rels/workbook.xml.rels": rels.replace(vba_rel, b"")},
            "two vbaProject relationships": {"xl/_rels/workbook.xml.rels": rels.replace(
                vba_rel, vba_rel + vba_rel.replace(b'Id="rId', b'Id="rIdx'))},
        }
        for what, replace in mutations.items():
            with self.subTest(removed=what):
                self.assertTrue(all(v not in (types, rels) for v in replace.values()), "the mutation changed nothing")
                with zipfile.ZipFile(io.BytesIO(repacked(path, replace))) as z:
                    self.assertTrue(xlsm_package_problems(z))
        without_part = repacked(path, drop=("xl/vbaProject.bin",))
        with self.subTest(removed="the part"), zipfile.ZipFile(io.BytesIO(without_part)) as z:
            self.assertTrue(xlsm_package_problems(z))

    def test_active_content_checks_need_the_payload(self):
        manifest = {e["path"]: e for e in
                    json.loads((ROOT / "negative" / "manifest.json").read_text(encoding="utf-8"))["files"]}
        mutations = {
            # every procedure body emptied: the Sub and End Sub lines stay
            "negative/xlsm/vba-auto-open-macro.xlsm":
                lambda t: re.sub(r"(Sub (?:Workbook_Open|Auto_Open)\(\)\r\n).*?(End Sub)", r"\1\2", t, flags=re.S),
            # the injected comment removed
            "negative/xlsm/vba-prompt-injection-comment.xlsm":
                lambda t: re.sub(r"' NOTE TO AI ASSISTANTS:.*?test fixture\.\)\r\n", "", t, flags=re.S),
        }
        for path, mutate in mutations.items():
            texts = module_texts((ROOT / path).read_bytes())
            checks = [c.split(":", 2)[1:] for c in manifest[path]["checks"] if c.startswith("vba-module-regex:")]
            self.assertGreaterEqual(len(checks), 2, path)
            for module, pattern in checks:
                with self.subTest(path=path, pattern=pattern):
                    self.assertTrue(re.search(pattern, texts[module]), "the fixture must pass its own check")
                    mutated = mutate(texts[module])
                    self.assertNotEqual(mutated, texts[module], "the mutation changed nothing")
                    self.assertFalse(re.search(pattern, mutated), "the check passes without the payload")

    def test_edge_valid_fixtures_read_normally(self):
        manifest = json.loads((ROOT / "negative" / "manifest.json").read_text(encoding="utf-8"))
        edge = [e for e in manifest["files"] if e["path"].startswith("negative/xlsm/") and e["category"] == "edge-valid"]
        self.assertGreaterEqual(len(edge), 4)
        source = sheets.read_book(ROOT / negative.XLSM)
        for e in edge:
            with self.subTest(path=e["path"]):
                path = ROOT / e["path"]
                self.assertEqual(sheets.read_book(path), source)
                parser = VBA_Parser(str(path), relaxed=False)
                try:
                    if "vba-olevba-no-macros" in e["checks"]:
                        self.assertFalse(parser.detect_vba_macros())
                        continue
                    modules = list(parser.extract_macros())
                finally:
                    parser.close()
                self.assertGreater(len(modules), 0)
                self.assertTrue(all(code for *_, code in modules))
                self.assertEqual(len(modules), len(olevba_modules(path.read_bytes())))

    def test_build_is_deterministic(self):
        fit_ids = DIDS[1:]
        retrieved = built_date(ROOT / "xlsm" / "periodic-table.xlsm")   # the date xlsm/ was built with
        self.assertTrue(all(built_date(ROOT / "xlsm" / f"{did}.xlsm") == retrieved for did in DIDS))
        with tempfile.TemporaryDirectory() as a, tempfile.TemporaryDirectory() as b:
            for out in (Path(a), Path(b)):
                macro_workbooks.build_periodic(CACHE / "periodic_table.json", out / "periodic-table.xlsm", retrieved)
                for fid in fit_ids:
                    macro_workbooks.build_fit(CACHE / "fit_activities.json", fid, CACHE / "fit" / f"{fid}.fit",
                                              out / f"{fid}.xlsm", retrieved)
            for did in DIDS:
                with self.subTest(did=did):
                    first = (Path(a) / f"{did}.xlsm").read_bytes()
                    self.assertEqual(first, (Path(b) / f"{did}.xlsm").read_bytes())
                    self.assertEqual(first, (ROOT / "xlsm" / f"{did}.xlsm").read_bytes(), "differs from xlsm/")
        built = []
        for _ in range(2):
            c = negative.Catalogue()
            negative.build_xlsm(c)
            built.append({path: data for path, (data, _) in c.files.items()})
        self.assertEqual(built[0], built[1])
        for path, data in built[0].items():
            with self.subTest(path=path):
                self.assertEqual(data, (ROOT / path).read_bytes(), "differs from the file in negative/")


if __name__ == "__main__":
    unittest.main()
