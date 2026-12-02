"""Shared paths, downloads and small helpers for the sample-data build."""
import json
import time
import urllib.request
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
