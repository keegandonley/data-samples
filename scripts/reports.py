"""Report-style Markdown and PDF for each dataset, built from the workbook's own cell text."""
import csv
import io
import os

import matplotlib
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.ticker import FuncFormatter  # noqa: E402
from fontTools.ttLib import TTFont  # noqa: E402
from reportlab.lib import colors  # noqa: E402
from reportlab.lib.enums import TA_LEFT  # noqa: E402
from reportlab.lib.pagesizes import A4, landscape  # noqa: E402
from reportlab.lib.styles import ParagraphStyle  # noqa: E402
from reportlab.lib.units import mm  # noqa: E402
from reportlab.lib.utils import ImageReader  # noqa: E402
from reportlab.pdfbase import pdfmetrics  # noqa: E402
from reportlab.pdfbase.ttfonts import TTFont as RLTTFont  # noqa: E402
from reportlab.platypus import Image, KeepTogether, LongTable, Paragraph, SimpleDocTemplate, Spacer, TableStyle  # noqa: E402
from xml.sax.saxutils import escape  # noqa: E402

BLUE, ORANGE, AQUA, YELLOW = "#257de0", "#f47230", "#00b894", "#f2a600"
RAMP7 = ["#84b9f3", "#519ced", "#338ced", "#257de0", "#2370cd", "#1757ac", "#0e3d7e"]
INK, INK2, GRID, AXIS, HEAD_BG = "#191919", "#666666", "#e7e7e7", "#c2c2c2", "#DDE7F0"
plt.rcParams.update({"font.family": "DejaVu Sans", "axes.labelcolor": INK2, "axes.labelsize": 8})

FONT_DIR = os.path.join(os.path.dirname(matplotlib.__file__), "mpl-data", "fonts", "ttf")
pdfmetrics.registerFont(RLTTFont("DejaVu", os.path.join(FONT_DIR, "DejaVuSans.ttf")))
pdfmetrics.registerFont(RLTTFont("DejaVu-Bold", os.path.join(FONT_DIR, "DejaVuSans-Bold.ttf")))
CMAP = set(TTFont(os.path.join(FONT_DIR, "DejaVuSans.ttf"))["cmap"].getBestCmap())
PAGE = landscape(A4)
AVAIL = PAGE[0] - 30 * mm
ST = {
    "title": ParagraphStyle("t", fontName="DejaVu-Bold", fontSize=17, leading=21, textColor=INK, spaceAfter=6),
    "h": ParagraphStyle("h", fontName="DejaVu-Bold", fontSize=12.5, leading=16, textColor=INK, spaceBefore=10,
                        spaceAfter=5, keepWithNext=1),
    "p": ParagraphStyle("p", fontName="DejaVu", fontSize=9, leading=12, textColor=INK, spaceAfter=5, keepWithNext=1),
    "note": ParagraphStyle("n", fontName="DejaVu", fontSize=7.5, leading=10, textColor=INK2, spaceAfter=6),
    "cell": ParagraphStyle("c", fontName="DejaVu", fontSize=7, leading=8.6, textColor=INK, alignment=TA_LEFT),
    "head": ParagraphStyle("hd", fontName="DejaVu-Bold", fontSize=7, leading=8.6, textColor=INK),
}


class Report:
    """Blocks of content written out twice: as Markdown (no charts) and as a PDF (with charts)."""

    def __init__(self, book):
        self.book = book
        self.blocks = []
        rows = self.disp("About")
        self.title = rows[0][0]
        self.info, self.sheets, self.notes = [], [], []
        part = "info"
        for r in rows[1:]:
            a, b = (r + ["", ""])[:2]
            if not a and not b:
                continue
            if a == "Sheet" and b == "Contents":
                part = "sheets"
                continue
            if a == "Note" and b == "Details":
                part = "notes"
                continue
            {"info": self.info, "sheets": self.sheets, "notes": self.notes}[part].append((a, b))
        self.dropped = set()

    def disp(self, sheet):
        return [[c[2] for c in row] for row in self.book[sheet]]

    def raw(self, sheet):
        return [[c[0] for c in row] for row in self.book[sheet]]

    def select(self, sheet, wanted):
        rows = self.disp(sheet)
        head = rows[0]
        idx = [head.index(h) for h in wanted if h in head]
        return [head[i] for i in idx], [[r[i] for i in idx] for r in rows[1:]]

    def H(self, t):
        self.blocks.append(("h", t))

    def P(self, t):
        self.blocks.append(("p", t))

    def T(self, head, rows, note=None):
        self.blocks.append(("table", head, rows, note))

    def C(self, fig, caption):
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=170, bbox_inches="tight", facecolor="white")
        plt.close(fig)
        self.blocks.append(("chart", buf.getvalue(), caption))

    # -------------------------------------------------------------- Markdown
    def markdown(self, charts_note):
        def cell(s):
            return str(s).replace("|", "\\|").replace("\r\n", "\n").replace("\n", "<br>")

        md = [f"# {self.title}", ""]
        for b in self.blocks:
            if b[0] == "h":
                md += [f"## {b[1]}", ""]
            elif b[0] == "p":
                md += [b[1], ""]
            elif b[0] == "table":
                _, head, rows, note = b
                md.append("| " + " | ".join(cell(h) for h in head) + " |")
                md.append("|" + "|".join("---" for _ in head) + "|")
                for r in rows:
                    md.append("| " + " | ".join(cell(c) for c in r) + " |")
                md.append("")
                if note:
                    md += [f"_{note}_", ""]
        text = "\n".join(md).rstrip() + "\n"
        old, new = charts_note
        return text.replace(old, new)

    # -------------------------------------------------------------- PDF
    def clean(self, s):
        """Escape for reportlab; characters the PDF font has no glyph for (emoji) are left out of the PDF only."""
        s = str(s).replace("\r\n", "\n")
        out = []
        for ch in s:
            if ch == "\n" or ord(ch) in CMAP:
                out.append(ch)
            elif ord(ch) not in (0xFE0F, 0x200D):
                self.dropped.add(ch)
        return escape("".join(out)).replace("\n", "<br/>")

    def table(self, head, rows):
        lens = []
        for i in range(len(head)):
            word = max((len(w) for w in str(head[i]).split()), default=1) * 1.15
            L = [len(str(head[i])) * 0.8, word] + [len(str(r[i])) for r in rows]
            lens.append(min(max(L), 70) + 2)
        total = sum(lens)
        widths = [AVAIL * l / total for l in lens]
        data = [[Paragraph(self.clean(h), ST["head"]) for h in head]] + \
               [[Paragraph(self.clean(c), ST["cell"]) for c in r] for r in rows]
        t = LongTable(data, colWidths=widths, repeatRows=1)
        t.setStyle(TableStyle([
            ("BACKGROUND", (0, 0), (-1, 0), colors.HexColor(HEAD_BG)),
            ("LINEBELOW", (0, 0), (-1, -1), 0.3, colors.HexColor(AXIS)),
            ("VALIGN", (0, 0), (-1, -1), "TOP"),
            ("TOPPADDING", (0, 0), (-1, -1), 1.5), ("BOTTOMPADDING", (0, 0), (-1, -1), 1.5),
            ("LEFTPADDING", (0, 0), (-1, -1), 2.5), ("RIGHTPADDING", (0, 0), (-1, -1), 2.5),
        ]))
        return t

    def pdf(self, path):
        story = [Paragraph(self.clean(self.title), ST["title"])]
        blocks = self.blocks
        for k, b in enumerate(blocks):
            if b[0] == "h":
                if k + 1 < len(blocks) and blocks[k + 1][0] == "chart":
                    continue  # drawn together with the chart below, so it never sits alone at a page end
                story.append(Paragraph(self.clean(b[1]), ST["h"]))
            elif b[0] == "p":
                story.append(Paragraph(self.clean(b[1]), ST["p"]))
            elif b[0] == "table":
                _, head, rows, note = b
                story.append(self.table(head, rows))
                if note:
                    story.append(Paragraph(self.clean(note), ST["note"]))
                story.append(Spacer(1, 4))
            elif b[0] == "chart":
                _, png, caption = b
                iw, ih = ImageReader(io.BytesIO(png)).getSize()
                w = AVAIL * 0.72
                group = [Image(io.BytesIO(png), width=w, height=w * ih / iw), Paragraph(self.clean(caption), ST["note"])]
                if k > 0 and blocks[k - 1][0] == "h":
                    group.insert(0, Paragraph(self.clean(blocks[k - 1][1]), ST["h"]))
                story.append(KeepTogether(group))
        title = self.title

        def footer(canvas, doc):
            canvas.saveState()
            canvas.setFont("DejaVu", 7)
            canvas.setFillColor(colors.HexColor(INK2))
            canvas.drawString(15 * mm, 8 * mm, self.clean(title)[:120])
            canvas.drawRightString(PAGE[0] - 15 * mm, 8 * mm, f"Page {doc.page}")
            canvas.restoreState()

        doc = SimpleDocTemplate(str(path), pagesize=PAGE, leftMargin=15 * mm, rightMargin=15 * mm, topMargin=13 * mm,
                                bottomMargin=14 * mm, title=title, author="", subject="", creator="", keywords="",
                                invariant=1)
        doc.build(story, onFirstPage=footer, onLaterPages=footer)


def style_axes(ax, title=None):
    for side in ("top", "right"):
        ax.spines[side].set_visible(False)
    for side in ("left", "bottom"):
        ax.spines[side].set_color(AXIS)
    ax.tick_params(colors=INK2, labelsize=8, length=0)
    ax.grid(axis="y", color=GRID, linewidth=0.6)
    ax.set_axisbelow(True)
    if title:
        ax.set_title(title, loc="left", fontsize=10, color=INK)


def hms_to_s(t):
    s = 0.0
    for p in str(t).split(":"):
        s = s * 60 + float(p)
    return s


def _header(rep):
    rep.P(dict(rep.info).get("Description", ""))
    rep.T(["Item", "Details"], [[k, v] for k, v in rep.info if k != "Description"])


# ====================================================================== FIT
RECORD_MEANING = {
    "Local Time": "Time of the record, local time at the activity",
    "Elapsed (s)": "Seconds since the first record (clock time, pauses included)",
    "Latitude (°)": "Latitude in decimal degrees (converted from FIT semicircles)",
    "Longitude (°)": "Longitude in decimal degrees (converted from FIT semicircles)",
    "Altitude (m)": "Altitude above sea level",
    "Distance (m)": "Cumulative distance from the start",
    "Speed (m/s)": "Instantaneous speed",
    "Heart Rate (bpm)": "Heart rate",
    "Cadence (rpm)": "Cadence (pedal or stride revolutions per minute)",
    "Fractional Cadence (rpm)": "Fractional part of the cadence",
    "Power (W)": "Instantaneous power",
    "Accumulated Power (W)": "Running total of power, as recorded",
    "Temperature (°C)": "Device temperature",
    "Respiration Rate (breaths/min)": "Respiration rate estimate",
}


def fit_report(book, csv_dir, did, out_md, out_pdf):
    rep = Report(book)
    _header(rep)
    rep.H("Summary")
    rep.T(*rep.select("Summary", ["Metric", "Value", "Unit"]))

    rec_path = os.path.join(csv_dir, did, "records.csv")
    with open(rec_path, encoding="utf-8", newline="") as fh:
        rd = csv.reader(fh)
        rhead = next(rd)
        iD, iA, iH = rhead.index("Distance (m)"), rhead.index("Altitude (m)"), rhead.index("Heart Rate (bpm)")
        xs, alt, hr = [], [], []
        n_records = 0
        for r in rd:
            n_records += 1
            if r[iD] and r[iA] and r[iH]:
                xs.append(float(r[iD]) / 1000)
                alt.append(float(r[iA]))
                hr.append(float(r[iH]))

    rep.H("Charts")
    fig, (a1, a2) = plt.subplots(2, 1, figsize=(10, 4.6), sharex=True)
    a1.plot(xs, alt, color=BLUE, linewidth=1.2)
    style_axes(a1, "Elevation (m)")
    a2.plot(xs, hr, color=ORANGE, linewidth=0.8)
    style_axes(a2, "Heart rate (bpm)")
    a2.set_xlabel("Distance (km)")
    fig.tight_layout()
    rep.C(fig, "Elevation and heart rate over distance, from every record. Two panels share the distance axis.")

    sp_all = rep.disp("Splits")
    sp_head, sp_rows = sp_all[0], sp_all[1:]
    sp_raw = rep.raw("Splits")
    pace = "Pace (min/km)" in sp_head
    km_idx = [i for i, r in enumerate(sp_rows) if r[0] == "km"]
    ys = [hms_to_s(sp_rows[i][sp_head.index("Pace (min/km)")]) / 60 if pace
          else float(sp_raw[1 + i][sp_head.index("Speed (km/h)")]) for i in km_idx]
    fig, ax = plt.subplots(figsize=(10, 3.2))
    ax.bar([int(sp_rows[i][1]) for i in km_idx], ys, color=BLUE, width=0.8, edgecolor="white", linewidth=0.6)
    style_axes(ax, "Pace per km split (min/km; lower is faster)" if pace else "Speed per km split (km/h)")
    ax.set_xlabel("Split (km)")
    if pace:
        ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{int(v)}:{int(round((v % 1) * 60)):02d}"))
    fig.tight_layout()
    rep.C(fig, "Per-kilometre splits; the last bar is the partial remainder. Values are in the Splits table below.")

    z = rep.disp("HR Zones")
    zrows = z[1:8]
    mins = [hms_to_s(r[5]) / 60 for r in zrows]
    fig, ax = plt.subplots(figsize=(10, 2.9))
    ax.barh(range(len(zrows)), mins, color=RAMP7, height=0.7, edgecolor="white", linewidth=0.6)
    ax.set_yticks(range(len(zrows)), [r[0] for r in zrows])
    ax.invert_yaxis()
    for i, m in enumerate(mins):
        ax.text(m, i, f"  {zrows[i][5]}", va="center", fontsize=7.5, color=INK)
    style_axes(ax, "Time in heart-rate zones (minutes)")
    ax.grid(axis="x", color=GRID, linewidth=0.6)
    ax.grid(axis="y", visible=False)
    ax.set_xlim(0, max(mins) * 1.15 if max(mins) else 1)
    fig.tight_layout()
    rep.C(fig, "Time in each heart-rate zone; labels show h:mm:ss. The zone basis is described under HR Zones.")

    if "Runs" in book:
        runs = rep.disp("Runs")[1:-1]
        fig, ax = plt.subplots(figsize=(10, 2.9))
        ax.bar([int(r[0]) for r in runs], [float(r[7]) for r in runs], color=BLUE, width=0.7, edgecolor="white")
        style_axes(ax, "Vertical drop per run (m)")
        ax.set_xlabel("Run #")
        ax.set_xticks([int(r[0]) for r in runs])
        fig.tight_layout()
        rep.C(fig, "Vertical drop of each derived ski run. Values are in the Runs table below.")

    rep.H("Laps")
    lap_head = rep.disp("Laps")[0]
    want = ["Lap #"] + [h for h in lap_head if h.startswith("Start Time")] + [
        "Elapsed Time (h:mm:ss)", "Timer Time (h:mm:ss)", "Distance (km)", "Distance (mi)",
        "Avg Pace (min/km)", "Avg Pace (min/mi)", "Avg Speed (km/h)", "Max Speed (km/h)", "Ascent (m)",
        "Descent (m)", "Avg HR (bpm)", "Max HR (bpm)", "Avg Power (W)", "Normalized Power (W)", "Calories (kcal)"]
    if "Avg Pace (min/km)" in lap_head:
        want.remove("Avg Speed (km/h)")
    head, rows = rep.select("Laps", want)
    rep.T(head, rows, f"Key columns only. All {len(lap_head)} lap columns are in the Laps sheet and laps.csv.")

    rep.H("Splits")
    for unit in ("km", "mi"):
        cols = ["Split #", f"Split Distance ({unit})", sp_head[4], "Elapsed Time", "Moving Time",
                f"Pace (min/{unit})" if pace else ("Speed (km/h)" if unit == "km" else "Speed (mph)"),
                "Elevation Change (m)", "Avg HR (bpm)", "Max HR (bpm)"]
        head, rows = rep.select("Splits", cols)
        rows = [r for r, src in zip(rows, sp_rows) if src[0] == unit]
        rep.P(f"Per-{'kilometre' if unit == 'km' else 'mile'} splits ({len(rows)}):")
        rep.T(head, rows)

    if "Runs" in book:
        rep.H("Ski runs")
        rr = rep.disp("Runs")
        rep.T(rr[0], rr[1:])

    rep.H("HR Zones")
    rep.T(z[0], z[1:])
    rep.P(next((d for s_, d in rep.sheets if s_ == "HR Zones"), ""))

    rep.H("Field dictionary")
    rep.P("Columns of the Records sheet (records.csv): one row per record message, about one per second.")
    fd = []
    for h in rhead:
        key = "Local Time" if h.startswith("Local Time") else h
        fd.append([h, RECORD_MEANING.get(key, "A field the FIT profile doesn't name; raw value" if h.startswith("Undocumented") else "")])
    rep.T(["Column", "Meaning"], fd)
    rep.P("Every other FIT message in the file has its own sheet in the workbook and its own CSV, with each field raw "
          "and its unit in the header. The workbook's sheets:")
    rep.T(["Sheet", "Contents"], [[a, b] for a, b in rep.sheets])
    rep.H("Method notes")
    rep.T(["Note", "Details"], [[a, b] for a, b in rep.notes])
    rep.H("Data files")
    rep.P(f"The {n_records:,} per-second records are not reproduced here. They are in the Records sheet of "
          f"xlsx/{did}.xlsx and in csv/{did}/records.csv, alongside every other sheet as its own CSV.")

    with open(out_md, "w", encoding="utf-8") as fh:
        fh.write(rep.markdown(("## Charts\n\n", "## Charts\n\nThe charts (elevation and heart rate over distance, "
                                                "split pace or speed, time in zones) are in the PDF version of this report.\n\n")))
    rep.pdf(out_pdf)
    return rep.dropped


# ====================================================================== periodic table
def periodic_report(book, did, out_md, out_pdf):
    rep = Report(book)
    _header(rep)
    E = rep.raw("Elements")
    eh = E[0]
    els = [dict(zip(eh, r)) for r in E[1:]]

    def num(e, h):
        v = e.get(h)
        return v if isinstance(v, (int, float)) and not isinstance(v, bool) else None

    def pick(h, best):
        cand = [e for e in els if num(e, h) is not None]
        return best(cand, key=lambda e: num(e, h))

    def show(v):
        if isinstance(v, float):
            return f"{v:,.6g}" if abs(v) >= 10000 else f"{v:.6g}"
        if isinstance(v, int):
            return f"{v:,}" if abs(v) >= 10000 else str(v)
        return str(v)

    rep.H("Highlights")
    W, MP, D, EN, IE, Y = ("Atomic Weight (u)", "Melting Point (K)", "Density (kg/m³)",
                           "Electronegativity (Pauling)", "First Ionization Energy (eV)", "Discovery Year (negative = BCE)")
    hl = [("Lightest (atomic weight)", pick(W, min), W), ("Heaviest (atomic weight)", pick(W, max), W),
          ("Highest melting point", pick(MP, max), MP), ("Lowest melting point", pick(MP, min), MP),
          ("Densest", pick(D, max), D), ("Most electronegative", pick(EN, max), EN),
          ("Highest first ionization energy", pick(IE, max), IE),
          ("Earliest known (discovery year)", pick(Y, min), Y), ("Most recently discovered", pick(Y, max), Y)]
    rep.T(["Highlight", "Element", "Value", "Field"],
          [[a, f"{e['Name']} ({e['Symbol']}, {e['Atomic Number']})", show(num(e, h)), h] for a, e, h in hl],
          "Computed from the Elements sheet, ignoring empty (unknown) values. Ties go to the lowest atomic number.")
    rep.P("A few element rows (selected columns):")
    cols = ["Atomic Number", "Symbol", "Name", "Period", "Group", "Block", W, D, MP, "Boiling Point (K)", EN, Y]
    sample = [e for e in els if e["Symbol"] in ("H", "C", "O", "Fe", "Au", "Hg", "U", "Og")]
    rep.T(cols, [[show(e.get(c)) if e.get(c) not in (None, "") else "" for c in cols] for e in sample],
          "Empty cells are unknown or excluded values, never zero. All 118 rows are in the Elements sheet and elements.csv.")

    rep.H("Elements by period and block")
    pb, pbr = rep.disp("By Period and Block"), rep.raw("By Period and Block")
    periods = [int(r[0]) for r in pbr[1:8]]
    fig, ax = plt.subplots(figsize=(10, 3.4))
    bottom = [0] * 7
    for j, (b, colr) in enumerate(zip(["s", "p", "d", "f"], [BLUE, ORANGE, AQUA, YELLOW]), start=1):
        vals = [r[j] for r in pbr[1:8]]
        ax.bar(periods, vals, bottom=bottom, color=colr, width=0.62, edgecolor="white", linewidth=1.2, label=f"{b}-block")
        bottom = [a + v for a, v in zip(bottom, vals)]
    for p, t in zip(periods, bottom):
        ax.text(p, t + 0.4, str(int(t)), ha="center", fontsize=8, color=INK)
    style_axes(ax, "Elements per period, by block")
    ax.set_xlabel("Period")
    ax.set_xticks(periods)
    ax.legend(frameon=False, fontsize=8, ncol=4, loc="upper left", labelcolor=INK2)
    ax.set_ylim(0, max(bottom) * 1.18)
    fig.tight_layout()
    rep.C(fig, "Stacked counts per period; totals above each bar. Exact counts are in the table below.")
    rep.T(pb[0], pb[1:])

    rep.H("Discoveries by century")
    dc, dcr = rep.disp("By Discovery Century"), rep.raw("By Discovery Century")
    bands = dcr[1:-1]
    fig, ax = plt.subplots(figsize=(10, 3.2))
    labels = [r[0].replace(" (before 1000)", "\n(before 1000)").replace(" century", "") for r in bands]
    vals = [r[3] for r in bands]
    ax.bar(range(len(bands)), vals, color=[AXIS if r[0] == "Year unknown" else BLUE for r in bands], width=0.62,
           edgecolor="white")
    for i, v in enumerate(vals):
        ax.text(i, v + 0.5, str(v), ha="center", fontsize=8, color=INK)
    ax.set_xticks(range(len(bands)), labels, fontsize=8)
    style_axes(ax, "Elements discovered per century")
    ax.set_ylim(0, max(vals) * 1.18)
    fig.tight_layout()
    rep.C(fig, "Elements by century of discovery; elements with no discovery year are the grey bar. Values are in the table below.")
    rep.T(dc[0], dc[1:])

    rep.H("Field dictionary")
    fdr = rep.disp("Field Dictionary")
    body = []
    for r in fdr[1:]:
        if r[0] == "Dataset notes":
            break
        if any(r):
            body.append(r)
    after = fdr[1 + len(body):]
    ds_notes = [r[1] for r in after if r and r[0] not in ("", "Dataset notes") and r[1]]
    rep.T(fdr[0], body)
    rep.P("Dataset notes:")
    rep.T(["#", "Note"], [[str(i), t] for i, t in enumerate(ds_notes, start=1)])
    rep.H("Workbook sheets")
    rep.T(["Sheet", "Contents"], [[a, b] for a, b in rep.sheets])
    rep.H("Data files")
    rep.P(f"All 118 element rows are in the Elements sheet of xlsx/{did}.xlsx and in csv/{did}/elements.csv.")

    with open(out_md, "w", encoding="utf-8") as fh:
        fh.write(rep.markdown(("\n## Elements by period and block\n\n",
                               "\n## Elements by period and block\n\n_The PDF version of this report has charts of these counts._\n\n")))
    rep.pdf(out_pdf)
    return rep.dropped
