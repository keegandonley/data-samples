"""Generate README.md: an index of every output file, built from the files themselves."""
import csv
import json
import re
import xml.etree.ElementTree as ET
import zipfile
from pathlib import Path

from openpyxl import load_workbook
from PIL import Image
import pillow_heif
from pypdf import PdfReader

from common import IMAGE_FORMATS

pillow_heif.register_heif_opener()

FORMAT_NOTES = {
    "xlsx": ("Excel workbooks written with XlsxWriter.",
             ["Every formula cell (totals, unit conversions, shares, counts) stores its cached value, so readers that don't calculate still see numbers.",
              "Real date-time cells with date formats, and durations stored as day fractions with `[h]:mm:ss` / `[m]:ss` formats.",
              "Frozen header rows and autofilters; empty source values are empty cells, never 0.",
              "The ride workbook has {ride_sheets} sheets, including {undoc} sheets for FIT message types the FIT profile doesn't name.",
              "Text with CR LF line breaks is stored as `_x000D_` plus a line feed, the standard workbook escape."]),
    "csv": ("One CSV per workbook sheet, in a folder per dataset.",
            ["UTF-8 with a header row and LF line ends; formula cells hold their values.",
             "Date-times are ISO 8601 (`2025-09-20T07:21:10`) with the UTC offset in the column header or Unit column; durations are `h:mm:ss` text.",
             "Quoted fields with embedded line breaks: the run's session note keeps CR LF inside a quoted cell.",
             "The largest file is {largest_csv} ({largest_csv_size})."]),
    "md": ("One report per dataset in Markdown.",
           ["Tables of summary values, laps, splits, runs and heart-rate zones; the per-second records are left out.",
            "Text with line breaks inside table cells uses `<br>`."]),
    "pdf": ("The same reports as PDFs, with charts.",
            ["Text is extractable; charts are raster images with the same values in a table beside them.",
             "{pdf_meta}"]),
    "png": ("Lossless PNG renders of every image.",
            ["Attribution in iTXt chunks (Title, Description, Copyright, Source).",
             "Includes an 8000 px wide image and one with a transparent (RGBA) background."]),
    "jpg": ("JPEG renders, quality 90.",
            ["Attribution in EXIF (ImageDescription, Copyright, Artist) and a JPEG comment.",
             "Includes a single-channel grayscale JPEG and a progressive JPEG."]),
    "gif": ("GIF renders.",
            ["Still images: one adaptive (median-cut) palette of up to 256 colours per image.",
             "Animations: one route trace per activity, about 60 frames (frames with no change are merged), sharing one "
             "palette of up to 128 colours taken from the final frame; every frame is mapped to its nearest palette colour without dithering.",
             "Attribution in the GIF comment extension."]),
    "webp": ("WebP renders.",
             ["Attribution in EXIF.",
              "One animated route trace per activity."]),
    "avif": ("AVIF renders.", ["Attribution in EXIF; small files from a modern codec."]),
    "svg": ("Vector SVG from matplotlib.",
            ["Text is real `<text>` elements, so labels and numbers can be read from the markup.",
             "Attribution in the Dublin Core `<metadata>` block (title, description, rights, source)."]),
    "tiff": ("LZW-compressed TIFF renders.", ["Attribution in the ImageDescription and Copyright tags."]),
    "bmp": ("Uncompressed BMP renders.",
            ["No metadata at all: the attribution is only in the image footer.",
             "Large files: the periodic table grid is {bmp_grid_size}."]),
    "heic": ("HEIF/HEIC renders (HEVC).", ["Attribution in EXIF."]),
}


def human(n):
    for unit in ("bytes", "KB", "MB", "GB"):
        if n < 1024 or unit == "GB":
            return f"{n:,} bytes" if unit == "bytes" else f"{n:,.1f} {unit}"
        n /= 1024


def link(path, text=None):
    return f"[{text or path}]({path})"


def csv_shape(p):
    with open(p, encoding="utf-8", newline="") as fh:
        rows = list(csv.reader(fh))
    return len(rows), (len(rows[0]) if rows else 0)


def image_facts(p):
    if p.suffix == ".svg":
        root = ET.parse(p).getroot()
        return f"vector, {root.get('width')} × {root.get('height')}"
    im = Image.open(p)
    frames = getattr(im, "n_frames", 1)
    s = f"{im.size[0]} × {im.size[1]}, {im.mode}"
    return s + (f", {frames} frames" if frames > 1 else "")


def workbook_facts(p):
    wb = load_workbook(p, read_only=True)
    parts = [f"{ws.title} ({ws.max_row - 1})" for ws in wb.worksheets]
    wb.close()
    with zipfile.ZipFile(p) as z:
        formulas = sum(len(re.findall(r"<f>", z.read(n).decode("utf-8")))
                       for n in z.namelist() if n.startswith("xl/worksheets/sheet"))
    return parts, formulas


def summary_csv(root, did):
    out = {}
    with open(root / "csv" / did / "summary.csv", encoding="utf-8", newline="") as fh:
        for m, v, u in list(csv.reader(fh))[1:]:
            out.setdefault(m, (v, u))
            out[(m, u)] = (v, u)
    return out


def about_notes(root, did):
    with open(root / "csv" / did / "about.csv", encoding="utf-8", newline="") as fh:
        return {r[0]: r[1] for r in csv.reader(fh) if len(r) > 1}


def pdf_metadata(root):
    """The exact PDF document-info entries, read from the generated PDFs."""
    metas = [{k: str(v) for k, v in (PdfReader(p).metadata or {}).items()} for p in sorted((root / "pdf").glob("*.pdf"))]
    shared = {k: v for k, v in metas[0].items() if k != "/Title" and all(m.get(k) == v for m in metas)}
    parts = ["`/Title` is the report title"]
    for k in sorted(shared):
        v = shared[k]
        parts.append(f"`{k}` is empty" if v == "" else f"`{k}` is `{v}`")
    varying = sorted(set().union(*metas) - set(shared) - {"/Title"})
    note = f"; {', '.join(varying)} vary by file" if varying else ""
    return ("Document info, identical in every PDF apart from the title: " + "; ".join(parts) + note +
            ". The dates and the document ID come from ReportLab's invariant mode, so they are the same in every build.")


def pdf_dates(root):
    """The PDFs' CreationDate and ModDate as stored, or both values if they differ."""
    m = {k: str(v) for k, v in (PdfReader(sorted((root / "pdf").glob("*.pdf"))[0]).metadata or {}).items()}
    c, d = m.get("/CreationDate", ""), m.get("/ModDate", "")
    return c if c == d else f"{c}`, `{d}"


def xlsx_dates(root):
    with zipfile.ZipFile(root / "xlsx" / "periodic-table.xlsx") as z:
        core = z.read("docProps/core.xml").decode("utf-8")
        zip_dates = sorted({i.date_time for i in z.infolist()})
    created = re.search(r"<dcterms:created[^>]*>([^<]+)<", core).group(1)
    modified = re.search(r"<dcterms:modified[^>]*>([^<]+)<", core).group(1)
    zd = ", ".join("{:04d}-{:02d}-{:02d} {:02d}:{:02d}:{:02d}".format(*d) for d in zip_dates)
    return created, modified, zd


def write(root, cache, inventory, retrieved):
    root, cache = Path(root), Path(cache)
    pt = json.loads((cache / "periodic_table.json").read_text(encoding="utf-8"))
    fa = json.loads((cache / "fit_activities.json").read_text(encoding="utf-8"))
    fit_ids = [d["id"] for d in fa["data"]]
    titles = {d["id"]: d["title"] for d in fa["data"]}
    datasets = ["periodic-table"] + fit_ids
    desc = {(d, i): t for d, i, t in inventory}
    L = []

    def files_of(did):
        rows = []
        x = root / "xlsx" / f"{did}.xlsx"
        parts, formulas = workbook_facts(x)
        rows.append((f"xlsx/{did}.xlsx", "XLSX", x.stat().st_size,
                     f"{len(parts)} sheets (data rows): " + ", ".join(parts) + f". {formulas} formula cells, all with cached values."))
        for c in sorted((root / "csv" / did).glob("*.csv")):
            r, k = csv_shape(c)
            rows.append((f"csv/{did}/{c.name}", "CSV", c.stat().st_size, f"{r} rows × {k} columns (header included)"))
        m = root / "md" / f"{did}.md"
        rows.append((f"md/{did}.md", "Markdown", m.stat().st_size, f"Report, {len(m.read_text(encoding='utf-8').splitlines())} lines"))
        pdf = root / "pdf" / f"{did}.pdf"
        rows.append((f"pdf/{did}.pdf", "PDF", pdf.stat().st_size, f"Report with charts, {len(PdfReader(pdf).pages)} pages"))
        for fmt in IMAGE_FORMATS:
            for p in sorted((root / fmt).glob(f"{did}-*")):
                image = p.stem[len(did) + 1:]
                what = desc.get((did, image), "")
                rows.append((f"{fmt}/{p.name}", fmt.upper(), p.stat().st_size, f"{image_facts(p)}. {what}".strip()))
        return rows

    # ------------------------------------------------------------------ intro
    L += ["# Sample data files", "",
          "Generic sample files in many formats, built from two open datasets published by hypothesis.sh: the periodic "
          "table of elements, and four real activity recordings in Garmin's FIT format (a road ride, a ski day, a hike and "
          "a run). Each dataset is turned into a workbook, CSVs, a Markdown report, a PDF report and a set of images in "
          f"{len(IMAGE_FORMATS)} image formats. Every file here is generated by `scripts/build.py`, which also writes this README.", "",
          "## Attribution", "",
          f"- {pt['license']['attribution']} Upstream source: {pt['source']['name']} ({pt['source']['url']}), "
          f"licensed {pt['source']['license']}.",
          f"- {fa['license']['attribution']}", "",
          "Each workbook's About sheet, each report, and each image (as a footer, and in its metadata where the format has "
          "any) carries the attribution for its dataset.", "",
          "## Contents", "",
          "- [Gallery](#gallery)", "- [Datasets](#datasets)"]
    for did in datasets:
        name = "Periodic table of elements" if did == "periodic-table" else titles[did]
        L.append(f"  - [{name}](#{anchor(name)})")
    L += ["- [Formats](#formats)", "- [Special and edge-case files](#special-and-edge-case-files)",
          "- [Data notes](#data-notes)", "- [Rebuild and verify](#rebuild-and-verify)", ""]

    # ------------------------------------------------------------------ gallery
    ride, ski, hike, run = fit_ids
    gallery = [("png/periodic-table-grid.png", "Periodic table, coloured by block"),
               (f"png/{ride}-route.png", "Ride route, coloured by elevation"),
               (f"png/{run}-stats.png", "Run stats card"),
               (f"png/{hike}-elevation.png", "Hike elevation profile"),
               (f"gif/{ski}-route-animation.gif", "Ski day route, animated")]
    L += ["## Gallery", "", "<table>", "<tr>"]
    for i, (p, cap) in enumerate(gallery):
        if i == 3:
            L += ["</tr>", "<tr>"]
        L.append(f'<td align="center"><a href="{p}"><img src="{p}" width="300" alt="{cap}"></a><br>{cap}</td>')
    L += ["</tr>", "</table>", ""]

    # ------------------------------------------------------------------ datasets
    L += ["## Datasets", ""]
    for did in datasets:
        if did == "periodic-table":
            name = "Periodic table of elements"
            L += [f"### {name}", "", f'<img src="png/{did}-grid.png" width="480" alt="Periodic table grid">', "",
                  f"{pt['description']} One row per element with {len(pt['fields'])} fields, built by hypothesis.sh "
                  f"from {pt['source']['name']}.", "",
                  f"- Elements: {len(pt['data'])}",
                  f"- Fields: {len(pt['fields'])} (units in the column headers; the Field Dictionary sheet describes each)",
                  f"- Upstream data retrieved: {pt['source']['retrieved_at'][:10]}",
                  f"- Source: {pt['url'] if pt.get('url', '').startswith('http') else 'https://hypothesis.sh/datasets/periodic_table'}", ""]
        else:
            name = titles[did]
            S = summary_csv(root, did)
            notes = about_notes(root, did)
            start, tz = S["Start Time (local)"]
            sport = S["Sport"][0].replace("_", " ")
            km = float(S[("Distance", "km")][0])
            mi = float(S[("Distance", "mi")][0])
            recs = S["Records"][0]
            laps = S["Laps"][0]
            extra = ""
            if (root / "csv" / did / "runs.csv").exists():
                rr, _ = csv_shape(root / "csv" / did / "runs.csv")
                extra = f" The day has {rr - 2} ski runs, derived from altitude."
            L += [f"### {name}", "", f'<img src="png/{did}-route.png" width="420" alt="{name} route">', "",
                  f"This {sport} recording from the FIT activity recordings dataset covers {km:.2f} km ({mi:.2f} mi) in "
                  f"{S['Moving Time (timer time)'][0]} of moving time and {S['Elapsed Time'][0]} elapsed, starting "
                  f"{start.replace('T', ' ')} local time. The file has {int(recs):,} records (about one per second) and "
                  f"{laps} laps.{extra} Device: {S['Device'][0]}.", "",
                  f"- Sport: {S['Sport'][0]} ({S['Sub-Sport'][0]})",
                  f"- Date: {start[:10]}, start {start[11:16]} local",
                  f"- Local time offset: {tz} (from the file's activity local_timestamp minus timestamp)",
                  f"- Distance: {km:.2f} km / {mi:.2f} mi",
                  f"- Duration: {S['Elapsed Time'][0]} elapsed, {S['Moving Time (timer time)'][0]} moving",
                  f"- Records: {int(recs):,}",
                  f"- Source file: https://hypothesis.sh/datasets/fit_activities/{did}.fit", ""]
            if "Notes (from file)" in S:
                L += [f"The recording's own note is kept as written in `Summary` and `Session` (see {link(f'csv/{did}/session.csv')}).", ""]
        rows = files_of(did)
        L += [f"<details><summary>All {len(rows)} files for this dataset</summary>", "",
              "| Path | Format | Size | Contents |", "|---|---|---|---|"]
        for p, f, size, what in rows:
            L.append(f"| {link(p)} | {f} | {human(size)} | {what.replace('|', '/')} |")
        L += ["", "</details>", ""]

    # ------------------------------------------------------------------ formats
    csvs = sorted((root / "csv").glob("*/*.csv"), key=lambda p: p.stat().st_size)
    ride_parts, _ = workbook_facts(root / "xlsx" / f"{ride}.xlsx")
    fill = {"ride_sheets": len(ride_parts), "undoc": sum("undocumented" in p for p in ride_parts),
            "largest_csv": link(str(csvs[-1].relative_to(root))), "largest_csv_size": human(csvs[-1].stat().st_size),
            "bmp_grid_size": human((root / "bmp" / "periodic-table-grid.bmp").stat().st_size),
            "pdf_meta": pdf_metadata(root)}
    L += ["## Formats", ""]
    for folder in ["xlsx", "csv", "md", "pdf"] + IMAGE_FORMATS:
        d = root / folder
        if not d.exists():
            continue
        fs = [p for p in d.rglob("*") if p.is_file() and not p.name.startswith(".")]
        head, points = FORMAT_NOTES[folder]
        L += [f"### `{folder}/`", "", f"{head} {len(fs)} files, {human(sum(p.stat().st_size for p in fs))} in total.", ""]
        L += [f"- {pt_.format(**fill)}" for pt_ in points]
        L.append("")

    # ------------------------------------------------------------------ special files
    big = root / "png" / "periodic-table-grid-8000px.png"
    xls = sorted((root / "xlsx").glob("*.xlsx"), key=lambda p: p.stat().st_size)
    ski_notes = about_notes(root, ski)
    L += ["## Special and edge-case files", "",
          f"- **Large image:** {link('png/periodic-table-grid-8000px.png')}: {image_facts(big)}, {human(big.stat().st_size)}.",
          f"- **Transparent background:** {link('png/periodic-table-grid-transparent.png')} ({image_facts(root / 'png' / 'periodic-table-grid-transparent.png')}).",
          f"- **Grayscale JPEG:** {link('jpg/periodic-table-grid-grayscale.jpg')} (single channel, mode L).",
          f"- **Progressive JPEG:** {link(f'jpg/{ride}-route-progressive.jpg')}.",
          "- **Animations:** " + ", ".join(
              f"{link(f'{fmt}/{did}-route-animation.{fmt}')} ({image_facts(root / fmt / f'{did}-route-animation.{fmt}').split(', ')[-1]})"
              for did in fit_ids for fmt in ("gif", "webp")) + ".",
          f"- **Largest workbook:** {link(str(xls[-1].relative_to(root)))} ({human(xls[-1].stat().st_size)}, {len(ride_parts)} sheets).",
          f"- **Largest CSV:** {fill['largest_csv']} ({fill['largest_csv_size']}), every record of the ride.",
          f"- **Undocumented FIT messages:** the ride workbook has {fill['undoc']} `Message N (undocumented)` sheets, "
          f"for example {link(f'csv/{ride}/message-22-undocumented.csv')}.",
          f"- **A deliberately blank cell:** `field_67` in {link(f'csv/{ride}/user-profile.csv')} is left empty because the "
          "source value is the account holder's first name.",
          f"- **CR LF inside a CSV cell:** the run's session note in {link(f'csv/{run}/session.csv')} and "
          f"{link(f'csv/{run}/summary.csv')} keeps the source's CR LF line breaks inside a quoted field.",
          f"- **Emoji dropped in PDFs:** the ski day and run notes contain emoji the PDF font has no glyph for; "
          f"{link(f'pdf/{ski}.pdf')} and {link(f'pdf/{run}.pdf')} leave them out, the CSV, Markdown and workbook keep them.",
          f"- **Laps that don't sum to the session:** {ski_notes.get('Laps vs session', '')} See {link(f'csv/{ski}/laps.csv')}.",
          f"- **No timer events:** the hike file has none, so its split moving time equals elapsed time ({link(f'csv/{hike}/splits.csv')}).",
          "- **No metadata:** BMP files carry the attribution only in the image footer.", ""]

    # ------------------------------------------------------------------ data notes
    L += ["## Data notes", "",
          "- **Local time:** the UTC offset is the FIT activity message's `local_timestamp` minus its `timestamp`. No time zone is assumed, and every local-time column names its offset.",
          "- **Moving time:** the session's timer time (`total_timer_time`). In Splits and Runs it is the time with the timer running, from the file's timer start/stop events.",
          "- **Splits:** per km and per mile, from the records. Boundary times are interpolated by distance, and the last split is the partial remainder.",
          "- **Ski runs:** the ski laps don't separate runs from lift rides, so runs are derived from altitude. A run is a descent of at least 100 m that never climbs back 20 m or more.",
          "- **HR zones:** the ride uses the zones stored in the file. The other activities use 50/60/70/80/90/100% bands of their own maximum heart rate. A boundary value belongs to the zone above it, and each record interval counts toward the zone of the heart rate at its end, the convention that reproduces the device's own totals.",
          "- **Descent:** where a file has no descent value, it is computed from the record altitudes with a 2 m threshold.",
          "- **Duplicate columns:** legacy fields that repeat their `enhanced_*` field in every message (`speed`, `altitude`, `avg_speed`, `max_speed`, `total_strokes`) are shown once.",
          "- **Omissions:** fields with no value in any message are left out and listed on the About sheet. Records are never thinned: every record message is a row.",
          "- **Periodic table:** empty cells are unknown or excluded values, never zero. Densities are in kg/m³, the dataset's own unit.", ""]

    # ------------------------------------------------------------------ rebuild
    L += ["## Rebuild and verify", "", "```",
          "python -m venv .venv && .venv/bin/pip install -r requirements.txt && .venv/bin/python scripts/build.py",
          ".venv/bin/python scripts/verify.py", "```", "",
          "`build.py` downloads both datasets and the four `.fit` files into `.cache/` (not committed) on the first run "
          "and reuses them afterwards; `--refresh` downloads them again. The retrieval date written into the outputs "
          "(About sheets, reports) is the date the cache was filled, unless `--retrieved YYYY-MM-DD` is given.", "",
          f"These files record a retrieval date of {retrieved}. To rebuild them byte for byte, pass that date and use the same "
          "upstream data and the pinned versions in `requirements.txt`:", "", "```",
          f".venv/bin/python scripts/build.py --retrieved {retrieved}", "```", "",
          "Timestamps inside the files:",
          f"- Workbooks: the document properties' created and modified times are fixed to the retrieval date "
          f"(`{xlsx_dates(root)[0]}` and `{xlsx_dates(root)[1]}`), and every zip entry carries XlsxWriter's fixed date "
          f"(`{xlsx_dates(root)[2]}`).",
          "- PDFs: the creation and modification dates and the document ID come from ReportLab's invariant mode, which uses "
          f"a fixed date (`{pdf_dates(root)}`), not the retrieval date.",
          "- Images, CSVs and Markdown: no timestamps are written.", "",
          "`verify.py` checks:",
          "- CSV row and column counts against the sheets.",
          "- Cached values on every formula cell.",
          "- CR LF line breaks kept in text.",
          "- Century ordinals.",
          "- PDF and Markdown text and attribution.",
          "- That every image opens, with its attribution metadata and animation sizes.",
          "- That every link and image path in this README resolves.",
          "- A blocked-word scan of every file.", ""]
    (root / "README.md").write_text("\n".join(L), encoding="utf-8")


def anchor(title):
    """GitHub heading anchor: lowercase, spaces to hyphens, punctuation other than hyphens dropped."""
    return re.sub(r"[^\w\- ]", "", title.lower()).replace(" ", "-")
