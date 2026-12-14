"""Shared paths, downloads and small helpers for the sample-data build."""
import json
import time
import urllib.request
import xml.etree.ElementTree as ET
from datetime import date, datetime
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CACHE = ROOT / ".cache"
SITE = "https://hypothesis.sh"
PERIODIC_URL = f"{SITE}/datasets/periodic_table"
FIT_INDEX_URL = f"{SITE}/datasets/fit_activities"
IMAGE_FORMATS = ["png", "jpg", "gif", "webp", "avif", "svg", "tiff", "bmp", "heic"]


def ordinal(n):
    """1st, 2nd, 3rd, 4th ... 11th, 12th, 13th ... 21st, 22nd, 23rd ..."""
    return f"{n}{'th' if 10 <= n % 100 <= 20 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')}"


def fetch(url, dest, tries=4):
    """Download url to dest, retrying a few times on a flaky network."""
    req = urllib.request.Request(url, headers={"User-Agent": "sample-data-build/1.0"})
    for attempt in range(1, tries + 1):
        try:
            with urllib.request.urlopen(req, timeout=60) as r:
                data = r.read()
            dest.write_bytes(data)
            return data
        except OSError:
            if attempt == tries:
                raise
            time.sleep(3 * attempt)


def download(refresh=False, retrieved=None):
    """Fill the cache with both datasets and the FIT files. Returns (retrieved date string, FIT ids).

    The retrieval date is written once, when the cache is first filled, so later builds from the same
    cache are identical; pass `retrieved` to set it explicitly."""
    CACHE.mkdir(exist_ok=True)
    (CACHE / "fit").mkdir(exist_ok=True)
    stamp = CACHE / "retrieved.txt"
    pt, fi = CACHE / "periodic_table.json", CACHE / "fit_activities.json"
    fresh = refresh or not (pt.exists() and fi.exists() and stamp.exists())
    if fresh:
        fetch(PERIODIC_URL, pt)
        fetch(FIT_INDEX_URL, fi)
    index = json.loads(fi.read_text(encoding="utf-8"))
    for d in index["data"]:
        f = CACHE / "fit" / f"{d['id']}.fit"
        if fresh or not f.exists() or f.stat().st_size != d["file_size"]:
            fetch(SITE + d["file_url"], f)
        if f.stat().st_size != d["file_size"]:
            raise RuntimeError(f"{f.name}: {f.stat().st_size} bytes, the dataset says {d['file_size']}")
    if retrieved:
        stamp.write_text(retrieved + "\n")
    elif fresh or not stamp.exists():
        stamp.write_text(date.today().isoformat() + "\n")
    return stamp.read_text().strip(), [d["id"] for d in index["data"]]


def fixed_created(retrieved):
    """The fixed document timestamp used for every generated file: midnight of the retrieval date."""
    return datetime.strptime(retrieved, "%Y-%m-%d")


XLSM_MAIN = "application/vnd.ms-excel.sheet.macroEnabled.main+xml"
VBA_PROJECT_TYPE = "application/vnd.ms-office.vbaProject"
VBA_PROJECT_REL = "http://schemas.microsoft.com/office/2006/relationships/vbaProject"


def xlsm_package_problems(z):
    """What a macro-enabled workbook's zip (a zipfile.ZipFile) fails to declare: the macro-enabled main content
    type for xl/workbook.xml, the VBA project content type for xl/vbaProject.bin (by Override or the bin Default),
    exactly one workbook relationship of the vbaProject type, targeting vbaProject.bin, and the part itself."""
    problems = []
    ct_ns = "{http://schemas.openxmlformats.org/package/2006/content-types}"
    types = ET.fromstring(z.read("[Content_Types].xml"))
    overrides = {o.get("PartName"): o.get("ContentType") for o in types.iter(ct_ns + "Override")}
    defaults = {d.get("Extension", "").lower(): d.get("ContentType") for d in types.iter(ct_ns + "Default")}
    if overrides.get("/xl/workbook.xml") != XLSM_MAIN:
        problems.append(f"xl/workbook.xml has content type {overrides.get('/xl/workbook.xml')!r}, not {XLSM_MAIN}")
    if overrides.get("/xl/vbaProject.bin", defaults.get("bin")) != VBA_PROJECT_TYPE:
        problems.append(f"xl/vbaProject.bin has no {VBA_PROJECT_TYPE} content type")
    rel_ns = "{http://schemas.openxmlformats.org/package/2006/relationships}"
    rels = ET.fromstring(z.read("xl/_rels/workbook.xml.rels"))
    vba = [r.get("Target") for r in rels.iter(rel_ns + "Relationship") if r.get("Type") == VBA_PROJECT_REL]
    if vba != ["vbaProject.bin"]:
        problems.append(f"workbook vbaProject relationships target {vba}, not exactly ['vbaProject.bin']")
    if "xl/vbaProject.bin" not in z.namelist():
        problems.append("no xl/vbaProject.bin part")
    return problems
