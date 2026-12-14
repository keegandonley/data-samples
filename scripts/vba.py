"""Write a VBA project (the vbaProject.bin inside an .xlsm) from module source text.

The project is source only: every module stream holds just its compressed source (MODULEOFFSET 0, no
performance cache), _VBA_PROJECT has Version 0xFFFF and no cache, and there are no SRP streams. MS-OVBA
section 1.6: "To be interoperable, this version number MUST be set to 0xFFFF so that performance caches are
ignored", and section 2.3.4.1: Version "MUST be ignored on read. MUST be 0xFFFF on write", PerformanceCache
"MUST NOT be present on write".

References are to the open specifications:
  [MS-OVBA] Office VBA File Format Structure, revision 15.0 (2026-05-19)
  [MS-CFB]  Compound File Binary File Format, revision 13.0 (2026-10-26)

Layout of the compound file (MS-OVBA 2.2):
    PROJECT          text: module list, project name, protection state (2.3.1)
    PROJECTwm        module names as MBCS and UTF-16 (2.3.3)
    VBA/_VBA_PROJECT 7 bytes (2.3.4.1)
    VBA/dir          compressed records: project information, references, modules (2.3.4.2)
    VBA/<module>     compressed source of each module (2.3.4.3)

The output is deterministic: the compound file has no timestamps or class IDs (MS-CFB 2.6.1 allows all
zeroes), the project ID is a fixed GUID given by the caller, and the PROJECT stream's obfuscated fields use
fixed seeds.
"""
import struct
from dataclasses import dataclass

# ================================================================== compression (MS-OVBA 2.4.1)
CHUNK = 4096


def _copy_token_help(difference):
    """(bit count of the offset, maximum length) for a copy token at `difference` bytes into the chunk
    (2.4.1.3.19.1): the offset takes ceil(log2(difference)) bits, at least 4; the length the rest."""
    bits = max((difference - 1).bit_length(), 4)
    return bits, (0xFFFF >> bits) + 3


def _match_len(buf, c, d, end):
    """Length of the run of bytes at d equal to the bytes at c, stopping at end (the spec's inner loop of
    Matching, 2.4.1.3.19.4). Compares growing slices, then byte by byte inside the first slice that differs."""
    n, lim, step = 0, end - d, 16
    while n < lim:
        k = min(step, lim - n)
        if buf[c + n:c + n + k] == buf[d + n:d + n + k]:
            n += k
            step <<= 1
            continue
        while buf[c + n] == buf[d + n]:
            n += 1
        return n
    return n


def _compress_chunk(buf, start):
    """Compress the DecompressedChunk at buf[start:start + 4096] (2.4.1.3.7). Returns (chunk bytes, end).

    Matching (2.4.1.3.19.4) scans every earlier position in the chunk, nearest first, and keeps a candidate
    only when its match is strictly longer, so the nearest of the longest matches wins. Here the scan is
    limited to earlier positions that share the next three bytes (a shorter match is never used), visited
    nearest first with the same strict comparison, so the tokens are the spec's."""
    end = min(start + CHUNK, len(buf))
    out = bytearray(b"\x00\x00")
    seen = {}                       # three-byte prefix -> earlier positions in this chunk, ascending
    cur, added = start, start
    while cur < end and len(out) < 4098:
        flag_at, flags = len(out), 0
        out.append(0)
        for index in range(8):
            if cur >= end or len(out) >= 4098:
                break
            for p in range(added, cur):         # every position before cur is a candidate
                seen.setdefault(buf[p:p + 3], []).append(p)
            added = cur
            best, best_at = 0, None
            if end - cur >= 3:
                for cand in reversed(seen.get(buf[cur:cur + 3], ())):
                    n = _match_len(buf, cand, cur, end)
                    if n > best:
                        best, best_at = n, cand
                        if n == end - cur:
                            break
            if best >= 3:
                if len(out) + 1 >= 4098:        # no room for a two-byte token: the chunk is full
                    out += b"\x00" * (4098 - len(out))
                    break
                bits, max_len = _copy_token_help(cur - start)
                length = min(best, max_len)
                out += struct.pack("<H", ((cur - best_at - 1) << (16 - bits)) | (length - 3))
                flags |= 1 << index
                cur += length
            else:
                out.append(buf[cur])
                cur += 1
        out[flag_at] = flags
    if cur < end:                                # didn't fit: a raw chunk, padded to 4096 (2.4.1.3.10)
        raw = buf[start:end] + b"\x00" * (CHUNK - (end - start))
        return struct.pack("<H", 0x3000 | (CHUNK + 2 - 3)) + raw, end
    out[0:2] = struct.pack("<H", 0xB000 | (len(out) - 3))
    return bytes(out), end


def compress(data):
    """A CompressedContainer (2.4.1.1.1) for data: the signature byte 0x01, then one chunk per 4096 bytes."""
    data = bytes(data)
    out, pos = bytearray(b"\x01"), 0
    while pos < len(data):
        chunk, pos = _compress_chunk(data, pos)
        out += chunk
    return bytes(out)


class DecompressError(ValueError):
    pass


def decompress(data):
    """Decompress a CompressedContainer (2.4.1.3.1). Raises DecompressError on: a signature byte other than 0x01,
    a chunk signature other than 0b011, a chunk that runs past the end of the data, a raw chunk without 4096
    bytes, a copy token whose source starts before its chunk (2.4.1.3.19), a chunk that decompresses to more
    than 4096 bytes, and a chunk other than the last that decompresses to fewer (2.4.1.1.2)."""
    data = bytes(data)
    if not data or data[0] != 0x01:
        raise DecompressError(f"signature byte {data[:1].hex() or 'missing'}, not 01")
    out, pos = bytearray(), 1
    while pos < len(data):
        if pos + 2 > len(data):
            raise DecompressError(f"chunk header cut short at byte {pos}")
        header, = struct.unpack_from("<H", data, pos)
        size, sig, flag = (header & 0x0FFF) + 3, (header >> 12) & 7, header >> 15
        if sig != 0b011:
            raise DecompressError(f"chunk at byte {pos}: signature bits {sig:03b}, not 011")
        if pos + size > len(data):
            raise DecompressError(f"chunk at byte {pos} declares {size} bytes, {len(data) - pos} remain")
        if len(out) % CHUNK:
            raise DecompressError(f"chunk before byte {pos} decompressed to {len(out) % CHUNK} bytes, not 4096")
        chunk_start, cur, end = len(out), pos + 2, pos + size
        if not flag:
            if size != CHUNK + 2:
                raise DecompressError(f"raw chunk at byte {pos} is {size - 2} bytes, not 4096")
            out += data[cur:end]
        while flag and cur < end:
            flags = data[cur]
            cur += 1
            for index in range(8):
                if cur >= end:
                    break
                if not flags >> index & 1:
                    if len(out) - chunk_start >= CHUNK:
                        raise DecompressError(f"chunk at byte {pos} decompresses to more than 4096 bytes")
                    out.append(data[cur])
                    cur += 1
                    continue
                if cur + 2 > end:
                    raise DecompressError(f"copy token cut short at byte {cur}")
                token, = struct.unpack_from("<H", data, cur)
                cur += 2
                bits, _ = _copy_token_help(len(out) - chunk_start)
                offset, length = (token >> (16 - bits)) + 1, (token & (0xFFFF >> bits)) + 3
                src = len(out) - offset
                if src < chunk_start:
                    raise DecompressError(f"copy token at byte {cur - 2} reaches {chunk_start - src} bytes "
                                          "before its chunk")
                if len(out) - chunk_start + length > CHUNK:
                    raise DecompressError(f"chunk at byte {pos} decompresses to more than 4096 bytes")
                if offset >= length:
                    out += out[src:src + length]
                else:                               # the copy overlaps its own output: a repeating pattern
                    out += (out[src:] * (length // offset + 1))[:length]
        pos = end
    return bytes(out)


# ================================================================== data encryption (MS-OVBA 2.4.3.2)
def encrypt(data, project_id, seed, ignored=0x07):
    """The Encrypted Data Structure (2.4.3.1) for data, as upper-case hex text for the PROJECT stream.
    `ignored` is the value of every IgnoredEnc byte before encryption (the spec allows any value)."""
    proj_key = sum(project_id.encode("ascii")) & 0xFF
    version_enc, proj_key_enc = seed ^ 2, seed ^ proj_key
    out = bytearray([seed, version_enc, proj_key_enc])
    unenc1, enc1, enc2 = proj_key, proj_key_enc, version_enc
    plain = [ignored] * ((seed & 6) // 2) + list(struct.pack("<I", len(data))) + list(data)
    for b in plain:
        e = b ^ ((enc2 + unenc1) & 0xFF)
        out.append(e)
        enc2, enc1, unenc1 = enc1, e, b
    return out.hex().upper()


# ================================================================== the project
DOCUMENT, STANDARD, CLASS = "document", "standard", "class"

# The VB_Base of an Excel workbook and worksheet document module, as in MS-OVBA 3.1.3 and 3.1.4.
WORKBOOK_BASE = "0{00020819-0000-0000-C000-000000000046}"
WORKSHEET_BASE = "0{00020820-0000-0000-C000-000000000046}"
# The OLE Automation reference of MS-OVBA 3.1.2.2.
STDOLE = ("stdole", "*\\G{00020430-0000-0000-C000-000000000046}#2.0#0#C:\\Windows\\system32\\stdole2.tlb#"
          "OLE Automation")
VBE_EXTENDER = "&H00000001={3832D640-CF90-11CF-8E43-00A0C911005A};VBE;&H00000000"


def attribute_lines(name, kind, base=None):
    """The Attribute lines a module's source starts with: VB_Name only for a standard module; for a document
    module the eight lines of MS-OVBA 3.1.3; for a class module the lines of a non-creatable private class."""
    lines = [f'Attribute VB_Name = "{name}"']
    if kind == DOCUMENT:
        lines += [f'Attribute VB_Base = "{base}"', "Attribute VB_GlobalNameSpace = False",
                  "Attribute VB_Creatable = False", "Attribute VB_PredeclaredId = True",
                  "Attribute VB_Exposed = True", "Attribute VB_TemplateDerived = False",
                  "Attribute VB_Customizable = True"]
    elif kind == CLASS:
        lines += ["Attribute VB_GlobalNameSpace = False", "Attribute VB_Creatable = False",
                  "Attribute VB_PredeclaredId = False", "Attribute VB_Exposed = False"]
    return "".join(line + "\r\n" for line in lines)


@dataclass(frozen=True)
class Module:
    name: str
    kind: str            # DOCUMENT, STANDARD or CLASS
    source: str          # the whole module text, Attribute lines included, with CR LF line ends
    stream: str = ""     # the module stream's name; the module name when empty

    @property
    def stream_name(self):
        return self.stream or self.name


@dataclass(frozen=True)
class Project:
    project_id: str      # "{GUID}" in upper case: the PROJECT stream's ID and the encryption key's source
    modules: tuple
    name: str = "VBAProject"
    codepage: int = 1252
    seeds: tuple = (0x07, 0x0E, 0x15)    # CMG, DPB and GC seeds (the values of the MS-OVBA 3.1.6 example)

    @property
    def codec(self):
        return f"cp{self.codepage}"


def rec(rid, payload):
    """A record with a 2-byte Id, a 4-byte size and the payload."""
    return struct.pack("<HI", rid, len(payload)) + payload


def rec_pair(rid, mbcs, rid2, unicode_text):
    """A record whose MBCS text is followed by a Reserved id and the same text in UTF-16 (for example
    PROJECTDOCSTRING, 2.3.4.2.1.7, or MODULESTREAMNAME, 2.3.4.2.3.2.3)."""
    return rec(rid, mbcs) + rec(rid2, unicode_text.encode("utf-16-le"))


def information_record(p, codepage=None):
    """PROJECTINFORMATION (2.3.4.2.1). codepage overrides the PROJECTCODEPAGE value only."""
    cp = p.codepage if codepage is None else codepage
    return b"".join([
        rec(0x0001, struct.pack("<I", 1)),                  # PROJECTSYSKIND: 32-bit Windows
        rec(0x0002, struct.pack("<I", 0x409)),              # PROJECTLCID: MUST be 0x409
        rec(0x0014, struct.pack("<I", 0x409)),              # PROJECTLCIDINVOKE: MUST be 0x409
        rec(0x0003, struct.pack("<H", cp)),                 # PROJECTCODEPAGE
        rec(0x0004, p.name.encode(p.codec)),                # PROJECTNAME
        rec_pair(0x0005, b"", 0x0040, ""),                  # PROJECTDOCSTRING: empty
        rec(0x0006, b"") + rec(0x003D, b""),               # PROJECTHELPFILEPATH: no help file
        rec(0x0007, struct.pack("<I", 0)),                  # PROJECTHELPCONTEXT
        rec(0x0008, struct.pack("<I", 0)),                  # PROJECTLIBFLAGS: MUST be 0
        struct.pack("<HIIH", 0x0009, 4, 0x49B5196B, 6),     # PROJECTVERSION (Reserved 4, then 4 + 2 bytes)
        rec_pair(0x000C, b"", 0x003C, ""),                  # PROJECTCONSTANTS: none
    ])


def references_record(p):
    """PROJECTREFERENCES (2.3.4.2.2): one reference, to OLE Automation, as a REFERENCENAME and a
    REFERENCEREGISTERED record (SizeOfLibid, Libid, Reserved1 and Reserved2 zero)."""
    name, libid = STDOLE
    lib = libid.encode(p.codec)
    return (rec_pair(0x0016, name.encode(p.codec), 0x003E, name) +
            rec(0x000D, struct.pack("<I", len(lib)) + lib + bytes(6)))


def module_record(m, codec, text_offset=0):
    """MODULE (2.3.4.2.3.2) with every optional record but MODULEREADONLY and MODULEPRIVATE."""
    return b"".join([
        rec(0x0019, m.name.encode(codec)),                                  # MODULENAME
        rec(0x0047, m.name.encode("utf-16-le")),                            # MODULENAMEUNICODE
        rec_pair(0x001A, m.stream_name.encode(codec), 0x0032, m.stream_name),   # MODULESTREAMNAME
        rec_pair(0x001C, b"", 0x0048, ""),                                  # MODULEDOCSTRING: empty
        rec(0x0031, struct.pack("<I", text_offset)),                        # MODULEOFFSET
        rec(0x001E, struct.pack("<I", 0)),                                  # MODULEHELPCONTEXT
        rec(0x002C, struct.pack("<H", 0xFFFF)),                             # MODULECOOKIE
        struct.pack("<HI", 0x0021 if m.kind == STANDARD else 0x0022, 0),    # MODULETYPE
        struct.pack("<HI", 0x002B, 0),                                      # Terminator, Reserved
    ])


def modules_record(records):
    """PROJECTMODULES (2.3.4.2.3): Count, PROJECTCOOKIE and the MODULE records."""
    return (rec(0x000F, struct.pack("<H", len(records))) + rec(0x0013, struct.pack("<H", 0xFFFF)) +
            b"".join(records))


def dir_bytes(p, codepage=None, records=None):
    """The decompressed dir stream (2.3.4.2): information, references, modules, Terminator 0x0010, Reserved.
    codepage overrides the PROJECTCODEPAGE value and records the MODULE records, for damaged copies."""
    if records is None:
        records = [module_record(m, p.codec) for m in p.modules]
    return (information_record(p, codepage) + references_record(p) + modules_record(records) +
            struct.pack("<HI", 0x0010, 0))


def project_text(p):
    """The PROJECT stream (2.3.1): ProjectProperties NWLN HostExtenders, with no Workspace section. Each line,
    the last HostExtenderRef included, ends in CR LF; a second NWLN only comes before a [Workspace] section."""
    lines = [f'ID="{p.project_id}"']
    for m in p.modules:
        lines.append({DOCUMENT: f"Document={m.name}/&H00000000", STANDARD: f"Module={m.name}",
                      CLASS: f"Class={m.name}"}[m.kind])
    cmg, dpb, gc = p.seeds
    no_protection, no_password, visible = bytes(4), b"\x00", b"\xff"
    lines += [f'Name="{p.name}"', 'HelpContextID="0"', 'VersionCompatible32="393222000"',
              f'CMG="{encrypt(no_protection, p.project_id, cmg)}"',    # 2.3.1.15
              f'DPB="{encrypt(no_password, p.project_id, dpb)}"',      # 2.3.1.16
              f'GC="{encrypt(visible, p.project_id, gc)}"',            # 2.3.1.17
              "", "[Host Extender Info]", VBE_EXTENDER]
    return "".join(line + "\r\n" for line in lines).encode(p.codec)


def projectwm(p):
    """The PROJECTwm stream (2.3.3): each module name as null-terminated MBCS and UTF-16, then 0x0000."""
    return b"".join(m.name.encode(p.codec) + b"\x00" + m.name.encode("utf-16-le") + b"\x00\x00"
                    for m in p.modules) + b"\x00\x00"


# Reserved1 0x61CC, Version 0xFFFF, Reserved2 0x00, Reserved3 0x0001 (undefined and ignored, 2.3.4.1; the value of
# the 3.1.1 example), and no PerformanceCache.
VBA_PROJECT = struct.pack("<HHBH", 0x61CC, 0xFFFF, 0x00, 0x0001)


def project_streams(p):
    """{stream path: bytes} of the project, in the order they are listed in MS-OVBA 2.2."""
    streams = {"PROJECT": project_text(p), "PROJECTwm": projectwm(p), "VBA/_VBA_PROJECT": VBA_PROJECT,
               "VBA/dir": compress(dir_bytes(p))}
    for m in p.modules:
        streams[f"VBA/{m.stream_name}"] = compress(m.source.encode(p.codec))
    return streams


def vba_project_bin(p):
    return write_cfb(project_streams(p))[0]


# ================================================================== compound file (MS-CFB)
SECTOR, MINI, CUTOFF = 512, 64, 4096
FREESECT, ENDOFCHAIN, FATSECT, NOSTREAM = 0xFFFFFFFF, 0xFFFFFFFE, 0xFFFFFFFD, 0xFFFFFFFF
SIGNATURE = bytes.fromhex("d0cf11e0a1b11ae1")


def _sort_key(name):
    """MS-CFB 2.6.4: shorter names first, then UTF-16 code point by code point after simple upper-casing."""
    units = name.encode("utf-16-le")
    upper = "".join(c.upper() if len(c.upper()) == 1 else c for c in name).encode("utf-16-le")
    return len(units), [int.from_bytes(upper[i:i + 2], "little") for i in range(0, len(upper), 2)]


def write_cfb(streams):
    """A version 3 compound file (512-byte sectors) holding `streams` ({"STORAGE/name": bytes}; storages are
    implied by the paths). Returns (bytes, layout), where layout gives the stream ID of every path
    ("" for the root), the file offset of the directory, and the first sector of the mini stream and of each
    stream, so a caller can damage the file on purpose.

    Sectors, in order: FAT, directory, mini FAT, mini stream, then the streams of 4096 bytes or more. Streams
    under 4096 bytes live in the mini stream (2.6.3). Every sibling tree is a balanced binary search tree
    with every node black, which 2.6.4 names as the simplest valid choice. No timestamps, class IDs or state
    bits are written (all zero, 2.6.1)."""
    # the tree: storages and streams under each storage
    children = {"": []}
    for path in streams:
        parts = path.split("/")
        for i in range(1, len(parts)):
            parent, node = "/".join(parts[:i - 1]), "/".join(parts[:i])
            if node not in children:
                children[node] = []
                children[parent].append(node)
        children["/".join(parts[:-1])].append(path)
    for k in children:
        children[k].sort(key=lambda path: _sort_key(path.rsplit("/", 1)[-1]))
    order = [""]                                  # stream IDs: breadth first, each level in sorted order
    for node in order:
        order += children.get(node, [])
    sid = {path: i for i, path in enumerate(order)}

    def tree(nodes):        # (root sid, {sid: (left, right)}) of a balanced tree over sorted nodes
        links = {}

        def build(lo, hi):
            if lo >= hi:
                return NOSTREAM
            mid = (lo + hi) // 2
            links[sid[nodes[mid]]] = (build(lo, mid), build(mid + 1, hi))
            return sid[nodes[mid]]
        return build(0, len(nodes)), links

    child, siblings = {}, {}
    for node, kids in children.items():
        if node in streams:
            continue
        root, links = tree(kids)
        child[node] = root
        siblings.update(links)

    small = [p for p in order if p in streams and len(streams[p]) < CUTOFF]
    large = [p for p in order if p in streams and len(streams[p]) >= CUTOFF]
    mini_start, mini_fat, mini_data = {}, [], bytearray()
    for p in small:
        data = streams[p]
        n = -(-len(data) // MINI)
        if n:
            mini_start[p] = len(mini_fat)
            mini_fat += list(range(len(mini_fat) + 1, len(mini_fat) + n)) + [ENDOFCHAIN]
            mini_data += data + b"\x00" * (n * MINI - len(data))
        else:
            mini_start[p] = ENDOFCHAIN
    n_dir = -(-len(order) // 4)
    n_minifat = -(-len(mini_fat) // 128)
    n_ministream = -(-len(mini_data) // SECTOR)
    n_large = {p: -(-len(streams[p]) // SECTOR) for p in large}
    body = n_dir + n_minifat + n_ministream + sum(n_large.values())
    n_fat = 1
    while n_fat * 128 < n_fat + body:
        n_fat += 1
    assert n_fat <= 109, "more FAT sectors than the header's DIFAT holds"

    fat, nxt = [FATSECT] * n_fat, n_fat

    def chain(count):
        nonlocal nxt
        if not count:
            return ENDOFCHAIN
        first = nxt
        fat.extend(list(range(nxt + 1, nxt + count)) + [ENDOFCHAIN])
        nxt += count
        return first
    dir_start = chain(n_dir)
    minifat_start = chain(n_minifat)
    ministream_start = chain(n_ministream)
    large_start = {p: chain(n_large[p]) for p in large}
    fat += [FREESECT] * (n_fat * 128 - len(fat))

    def entry(name, kind, left, right, kid, start, size):
        raw = name.encode("utf-16-le")
        if len(raw) > 62:
            raise ValueError(f"{name!r}: a directory entry name is at most 31 UTF-16 code units (MS-CFB 2.6.1)")
        return (raw + b"\x00" * (64 - len(raw)) +
                struct.pack("<HBBIII", len(raw) + 2, kind, 1, left, right, kid) +
                b"\x00" * 16 + struct.pack("<I", 0) + b"\x00" * 16 + struct.pack("<IQ", start, size))
    dir_data = bytearray()
    for path in order:
        left, right = siblings.get(sid[path], (NOSTREAM, NOSTREAM))
        if path == "":
            dir_data += entry("Root Entry", 5, NOSTREAM, NOSTREAM, child[""],
                              ministream_start, len(mini_data))
        elif path in streams:
            start = large_start[path] if path in large_start else mini_start[path]
            dir_data += entry(path.rsplit("/", 1)[-1], 2, left, right, NOSTREAM, start, len(streams[path]))
        else:
            dir_data += entry(path.rsplit("/", 1)[-1], 1, left, right, child[path], 0, 0)
    free = b"\x00" * 64 + struct.pack("<HBBIII", 0, 0, 0, NOSTREAM, NOSTREAM, NOSTREAM) + b"\x00" * 48
    dir_data += free * (n_dir * 4 - len(order))
    assert len(dir_data) == n_dir * SECTOR

    header = (SIGNATURE + b"\x00" * 16 + struct.pack("<HHHHH", 0x003E, 0x0003, 0xFFFE, 9, 6) + b"\x00" * 6 +
              struct.pack("<IIIIIIIII", 0, n_fat, dir_start, 0, CUTOFF,
                          minifat_start if n_minifat else ENDOFCHAIN, n_minifat, ENDOFCHAIN, 0) +
              struct.pack("<109I", *(list(range(n_fat)) + [FREESECT] * (109 - n_fat))))

    def pad(b):
        return bytes(b) + b"\x00" * (-len(b) % SECTOR)
    out = bytearray(header)
    out += struct.pack(f"<{len(fat)}I", *fat)
    out += pad(dir_data)
    out += pad(struct.pack(f"<{len(mini_fat)}I", *mini_fat) + struct.pack("<I", FREESECT) * (-len(mini_fat) % 128))
    out += pad(mini_data)
    for p in large:
        out += pad(streams[p])
    layout = {"sid": {p: sid[p] for p in order}, "dir_offset": (dir_start + 1) * SECTOR,
              "fat_offset": SECTOR, "ministream_start": ministream_start,
              "start": {**{p: s for p, s in mini_start.items()}, **large_start}}
    return bytes(out), layout
