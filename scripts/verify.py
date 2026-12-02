"""Check the outputs. Exits non-zero if any check fails.

    python scripts/verify.py
"""
import csv
import json
import os
import re
import sys
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent))

from PIL import Image  # noqa: E402
import pillow_heif  # noqa: E402
from pypdf import PdfReader  # noqa: E402

from common import IMAGE_FORMATS, ROOT, ordinal  # noqa: E402
import sheets  # noqa: E402

pillow_heif.register_heif_opener()
# Words that must not appear in any file, stored hex-encoded so this script doesn't contain them.
BLOCKED = [bytes.fromhex(h) for h in ("6b69636f6465", "6b697a656e", "73686565746a73", "6b656567616e")]
FORBID = re.compile(b"(?i)" + b"|".join(BLOCKED))
SKIP_DIRS = {".git", ".venv", ".cache", "node_modules", "__pycache__"}
failures = []


def check(ok, what):
    if not ok:
        failures.append(what)
    return ok


def attribution(kind):
    cache = ROOT / ".cache"
    name = "periodic_table.json" if kind == "periodic-table" else "fit_activities.json"
    p = cache / name
    if p.exists():
        return json.loads(p.read_text(encoding="utf-8"))["license"]["attribution"]
    return "licensed under CC BY 4.0"


datasets = sorted(p.stem for p in (ROOT / "xlsx").glob("*.xlsx"))

# 1. CSV row and column counts against the sheets; formula cells have cached values
csv_files = mism = formulas = no_cache = 0
for did in datasets:
    xp = ROOT / "xlsx" / f"{did}.xlsx"
    book = sheets.read_book(xp)
    for name, rows in book.items():
        p = ROOT / "csv" / did / f"{sheets.slug(name)}.csv"
        with open(p, encoding="utf-8", newline="") as fh:
            crow = list(csv.reader(fh))
        csv_files += 1
        ok = len(crow) == len(rows) and {len(r) for r in crow} == {len(rows[0])}
        if not check(ok, f"CSV {did}/{p.name}: {len(crow)} rows vs sheet {len(rows)}"):
            mism += 1
    with zipfile.ZipFile(xp) as z:
        for n in z.namelist():
            if n.startswith("xl/worksheets/sheet"):
                xml = z.read(n).decode("utf-8")
                for m in re.finditer(r"<c [^>]*>(<f>.*?</f>)(<v>.*?</v>)?</c>", xml):
                    formulas += 1
                    if not m.group(2):
                        no_cache += 1
check(no_cache == 0, f"{no_cache} formula cells without a cached value")
print(f"CSV: {csv_files} files checked against their sheets, {mism} row/column mismatches")
print(f"Formulas: {formulas} formula cells, {no_cache} without a cached value")

# 2. text with CR LF survives into the CSVs (FIT session notes)
crlf = 0
for p in sorted((ROOT / "csv").glob("*/session.csv")):
    with open(p, encoding="utf-8", newline="") as fh:
        crlf += sum("\r\n" in c for r in csv.reader(fh) for c in r)
print(f"CR LF: {crlf} session.csv field(s) keep CR LF line breaks")

# 3. century labels use the right ordinal suffix
bad_ord = []
CENT = re.compile(r"\b(\d+)(st|nd|rd|th) century")


def ordinal_check(text, where):
    for m in CENT.finditer(text):
        if ordinal(int(m.group(1))) != m.group(1) + m.group(2):
            bad_ord.append(f"{where}: {m.group(0)}")


for p in sorted((ROOT / "csv").glob("*/*.csv")) + sorted((ROOT / "md").glob("*.md")):
    ordinal_check(p.read_text(encoding="utf-8"), p.relative_to(ROOT))

# 4. PDFs and Markdown carry content and the attribution
for p in sorted((ROOT / "pdf").glob("*.pdf")):
    r = PdfReader(p)
    text = "\n".join(pg.extract_text() or "" for pg in r.pages)
    ordinal_check(text, p.relative_to(ROOT))
    attr = attribution(p.stem)
    has = re.sub(r"\s+", "", attr) in re.sub(r"\s+", "", text)
    check(has and len(text) > 1000, f"PDF {p.name}: text or attribution missing")
    meta = {k: str(v) for k, v in (r.metadata or {}).items()}
    print(f"PDF {p.name}: {len(r.pages)} pages, {len(text):,} chars, attribution {has}, "
          f"title {meta.get('/Title')!r}, author {meta.get('/Author')!r}, producer {meta.get('/Producer')!r}")
for p in sorted((ROOT / "md").glob("*.md")):
    t = p.read_text(encoding="utf-8")
    check(attribution(p.stem) in t, f"MD {p.name}: attribution missing")
print(f"Markdown: {len(list((ROOT / 'md').glob('*.md')))} files, attribution present in all: "
      f"{not any(f.startswith('MD') for f in failures)}")
check(not bad_ord, f"wrong century ordinals: {bad_ord}")
print(f"Century labels: {len(bad_ord)} wrong ordinal suffix(es)")

# 5. every image opens; attribution in metadata where the format has metadata; animations
img_count, anim = 0, []
for folder in IMAGE_FORMATS:
    d = ROOT / folder
    if not d.exists():
        check(False, f"missing folder {folder}/")
        continue
    files = sorted(f for f in d.iterdir() if not f.name.startswith("."))
    with_meta = 0
    for f in files:
        img_count += 1
        data = f.read_bytes()
        if folder == "svg":
            root = ET.fromstring(data)
            check(root.tag.endswith("svg"), f"{f.name}: not an SVG")
            meta = " ".join("".join(e.itertext()) for e in root.iter("{http://purl.org/dc/elements/1.1/}rights"))
            with_meta += "CC BY 4.0" in meta
            continue
        im = Image.open(f)
        im.load()
        frames = getattr(im, "n_frames", 1)
        blob = data.decode("latin-1")
        with_meta += "CC BY 4.0" in blob or "CC BY 4.0" in " ".join(str(v) for v in im.info.values())
        if frames > 1:
            anim.append(f"{folder}/{f.name}: {frames} frames, {len(data):,} bytes")
            check(len(data) < 5 * 1024 * 1024, f"{f.name}: animation over 5 MB")
    if folder != "bmp":
        check(with_meta == len(files), f"{folder}/: attribution metadata in {with_meta}/{len(files)}")
    print(f"Images {folder}/: {len(files)} files open, attribution in metadata {with_meta}/{len(files)}")
for a in anim:
    print(f"  animated {a}")

# 6. every link and image path in README.md resolves to a file
readme_text = (ROOT / "README.md").read_text(encoding="utf-8")
targets = re.findall(r"\]\(([^)\s]+)\)", readme_text) + re.findall(r'(?:src|href)="([^"]+)"', readme_text)
local = [t for t in targets if not t.startswith(("http://", "https://", "#", "mailto:"))]
broken = sorted({t for t in local if not (ROOT / t).is_file()})
anchors = [t for t in targets if t.startswith("#")]
heads = {re.sub(r"[^\w\- ]", "", h.lower()).replace(" ", "-") for h in re.findall(r"^#+ (.+)$", readme_text, re.M)}
bad_anchor = sorted({t for t in anchors if t[1:] not in heads})
check(not broken and not bad_anchor, f"README links that don't resolve: {broken + bad_anchor}")
print(f"README links: {len(local)} file links/images and {len(anchors)} anchors checked, broken: {broken + bad_anchor or 'none'}")

# 7. blocked words in every file (xlsx parts unzipped, PDF text and metadata, everything else as bytes)
scanned, hits = 0, []
for dirpath, dirnames, filenames in os.walk(ROOT):
    dirnames[:] = [x for x in dirnames if x not in SKIP_DIRS]
    for fn in filenames:
        p = Path(dirpath) / fn
        if fn == ".DS_Store":
            continue
        scanned += 1
        if FORBID.search(fn.encode()):
            hits.append(f"{p.relative_to(ROOT)} (name)")
        data = p.read_bytes()
        blobs = [data]
        if fn.endswith(".xlsx"):
            with zipfile.ZipFile(p) as z:
                blobs += [z.read(n) for n in z.namelist()]
        if fn.endswith(".pdf"):
            r = PdfReader(p)
            blobs.append(("\n".join(pg.extract_text() or "" for pg in r.pages) + json.dumps(
                {k: str(v) for k, v in (r.metadata or {}).items()})).encode())
        if any(FORBID.search(b) for b in blobs):
            hits.append(str(p.relative_to(ROOT)))
check(not hits, f"blocked words found in {hits}")
print(f"Blocked-word scan: {scanned} files, hits: {hits or 'none'}")

print("\nRESULT:", "PASS" if not failures else "FAIL")
for f in failures:
    print("  -", f)
sys.exit(1 if failures else 0)
