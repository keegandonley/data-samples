"""Sample images from both datasets in many formats.

Periodic-table images come from the dataset JSON; activity images from the exported CSVs, so every number
matches the workbooks. Each image carries the CC BY attribution as a footer and, where the format has
metadata, in its metadata too. Nothing time-dependent is written into any file."""
import csv
import io
import json
import math
import os
from datetime import datetime

import matplotlib
import numpy as np
matplotlib.use("Agg")
import matplotlib.pyplot as plt  # noqa: E402
from matplotlib.collections import LineCollection  # noqa: E402
from matplotlib.colors import LinearSegmentedColormap  # noqa: E402
from matplotlib.ticker import FuncFormatter  # noqa: E402
from PIL import Image, PngImagePlugin  # noqa: E402
import pillow_heif  # noqa: E402

pillow_heif.register_heif_opener()
def render_all(data_dir, csv_dir, out):
    """Write every image into the format folders under `out`; returns (dataset, image, description) rows."""
    FORMATS = ["png", "jpg", "gif", "webp", "avif", "svg", "tiff", "bmp", "heic"]
    for f in FORMATS:
        os.makedirs(os.path.join(out, f), exist_ok=True)

    plt.rcParams.update({"font.family": "DejaVu Sans", "svg.fonttype": "none", "svg.hashsalt": "sample-images", "axes.labelcolor": "#666666",
                         "axes.labelsize": 10, "xtick.labelsize": 9, "ytick.labelsize": 9})
    BLUE, ORANGE, AQUA, YELLOW = "#257de0", "#f47230", "#00b894", "#f2a600"
    RAMP7 = ["#84b9f3", "#519ced", "#338ced", "#257de0", "#2370cd", "#1757ac", "#0e3d7e"]
    INK, INK2, GRID, AXIS = "#191919", "#666666", "#e7e7e7", "#c2c2c2"
    ELEV_CMAP = LinearSegmentedColormap.from_list("elev", ["#b6d5f8", "#519ced", "#1757ac", "#0e3d7e"])
    DPI = 150

    PT = json.load(open(os.path.join(data_dir, "periodic_table.json"), encoding="utf-8"))
    FA = json.load(open(os.path.join(data_dir, "fit_activities.json"), encoding="utf-8"))
    ATTR = {"periodic-table": PT["license"]["attribution"]}
    for d in FA["data"]:
        ATTR[d["id"]] = FA["license"]["attribution"]
    SOURCE = {"periodic-table": "https://hypothesis.sh/datasets/periodic_table"}
    for d in FA["data"]:
        SOURCE[d["id"]] = "https://hypothesis.sh" + d["file_url"]
    TITLES = {d["id"]: d["title"] for d in FA["data"]}
    inventory = []  # (dataset, image, description)


    def ordinal(n):
        return f"{n}{'th' if 10 <= n % 100 <= 20 else {1: 'st', 2: 'nd', 3: 'rd'}.get(n % 10, 'th')}"


    def style(ax, title=None, grid="y"):
        for s in ("top", "right"):
            ax.spines[s].set_visible(False)
        for s in ("left", "bottom"):
            ax.spines[s].set_color(AXIS)
        ax.tick_params(colors=INK2, length=0)
        if grid:
            ax.grid(axis=grid, color=GRID, linewidth=0.7)
        ax.set_axisbelow(True)
        if title:
            ax.set_title(title, loc="left", fontsize=14, color=INK, pad=12, fontweight="bold")


    def footer(fig, ds, extra=None):
        text = ATTR[ds] if not extra else f"{extra}   {ATTR[ds]}"
        fig.text(0.01, 0.008, text, fontsize=7, color=INK2, ha="left", va="bottom", wrap=True)


    def exif_for(title, desc, ds):
        ex = Image.Exif()
        ex[0x010E] = f"{title}. {desc}"[:1800]   # ImageDescription
        ex[0x8298] = ATTR[ds]                    # Copyright
        ex[0x013B] = "hypothesis.sh"             # Artist
        return ex.tobytes()


    def to_palette(img, pal):
        """Map an RGB image onto pal's colours exactly (nearest colour per unique pixel value), no dithering.
        Pillow's quantize(palette=...) maps through an approximate lookup that turned pure white off-white."""
        pv = np.array(pal.getpalette()[:768], dtype=np.int32).reshape(-1, 3)
        arr = np.asarray(img, dtype=np.int32)
        uniq, inv = np.unique(arr.reshape(-1, 3), axis=0, return_inverse=True)
        nearest = ((uniq[:, None, :] - pv[None, :, :]) ** 2).sum(-1).argmin(1).astype(np.uint8)
        out_ = Image.fromarray(nearest[inv.reshape(-1)].reshape(arr.shape[:2]), "P")
        out_.putpalette(pal.getpalette())
        return out_


    def ascii_(s):
        return s.encode("ascii", "replace").decode()


    def save_all(fig, ds, image, desc):
        """Save one figure in every format with the attribution in its metadata where the format has any."""
        name = f"{ds}-{image}"
        title = f"{TITLES.get(ds, 'Periodic table of elements')}: {image.replace('-', ' ')}"
        title, desc_a = ascii_(title), ascii_(desc)
        # SVG: real vector, text as text, Dublin Core metadata
        fig.savefig(os.path.join(out, "svg", f"{name}.svg"), format="svg", facecolor="white",
                    metadata={"Title": title, "Description": desc_a, "Rights": ATTR[ds], "Source": SOURCE[ds],
                              "Creator": "hypothesis.sh sample images", "Date": None})
        buf = io.BytesIO()
        fig.savefig(buf, format="png", dpi=DPI, facecolor="white")
        buf.seek(0)
        img = Image.open(buf).convert("RGB")
        exif = exif_for(title, desc_a, ds)
        info = PngImagePlugin.PngInfo()
        info.add_itxt("Title", title)
        info.add_itxt("Description", desc_a)
        info.add_itxt("Copyright", ATTR[ds])
        info.add_itxt("Source", SOURCE[ds])
        img.save(os.path.join(out, "png", f"{name}.png"), "PNG", pnginfo=info, optimize=True)
        img.save(os.path.join(out, "jpg", f"{name}.jpg"), "JPEG", quality=90, exif=exif, comment=ATTR[ds])
        img.quantize(colors=256, method=Image.Quantize.MEDIANCUT).save(
            os.path.join(out, "gif", f"{name}.gif"), "GIF", comment=ATTR[ds])
        img.save(os.path.join(out, "webp", f"{name}.webp"), "WEBP", quality=85, exif=exif)
        img.save(os.path.join(out, "avif", f"{name}.avif"), "AVIF", quality=75, exif=exif)
        img.save(os.path.join(out, "tiff", f"{name}.tiff"), "TIFF", compression="tiff_lzw",
                 tiffinfo={270: f"{title}. {desc_a}", 33432: ATTR[ds], 315: "hypothesis.sh"})
        img.save(os.path.join(out, "bmp", f"{name}.bmp"), "BMP")
        img.save(os.path.join(out, "heic", f"{name}.heic"), "HEIF", quality=80, exif=exif)
        inventory.append((ds, image, desc))
        return img


    # =============================================================================== periodic table
    els = sorted(PT["data"], key=lambda e: e["atomic_number"])
    BLOCK_COL = {"s": BLUE, "p": ORANGE, "d": AQUA, "f": YELLOW}


    def lum(hexc):
        c = [int(hexc[i:i + 2], 16) / 255 for i in (1, 3, 5)]
        c = [x / 12.92 if x <= 0.03928 else ((x + 0.055) / 1.055) ** 2.4 for x in c]
        return 0.2126 * c[0] + 0.7152 * c[1] + 0.0722 * c[2]


    def text_on(hexc):
        """White or near-black, whichever has the higher contrast on the fill."""
        L = lum(hexc)
        return "#ffffff" if (1.05 / (L + 0.05)) >= ((L + 0.05) / (lum("#0b0b0b") + 0.05)) else "#0b0b0b"


    def grid_figure(transparent=False):
        fig = plt.figure(figsize=(16, 10.4))
        ax = fig.add_axes([0.03, 0.06, 0.95, 0.84])
        ax.set_xlim(0.5, 18.5)
        ax.set_ylim(10.6, 0.3)
        ax.axis("off")
        for e in els:
            x, y = e["grid_column"], e["grid_row"]
            col = BLOCK_COL[e["block"]]
            ink = text_on(col)
            ax.add_patch(plt.Rectangle((x - 0.46, y - 0.46), 0.92, 0.92, facecolor=col, edgecolor="white", linewidth=1.5))
            ax.text(x - 0.40, y - 0.36, str(e["atomic_number"]), fontsize=7.5, color=ink, va="top", ha="left")
            ax.text(x, y - 0.02, e["symbol"], fontsize=15, color=ink, ha="center", va="center", fontweight="bold")
            ax.text(x, y + 0.24, e["name"], fontsize=5.6, color=ink, ha="center", va="center")
            ax.text(x, y + 0.38, f"{e['atomic_weight']:.6g}", fontsize=5.2, color=ink, ha="center", va="center")
        for g in range(1, 19):
            ax.text(g, 0.42, str(g), ha="center", va="bottom", fontsize=9, color=INK2)
        for p in range(1, 8):
            ax.text(0.47, p, str(p), ha="right", va="center", fontsize=9, color=INK2)
        ax.text(2.6, 9, "La–Yb", ha="right", va="center", fontsize=8, color=INK2)
        ax.text(2.6, 10, "Ac–No", ha="right", va="center", fontsize=8, color=INK2)
        for i, (b, c) in enumerate(BLOCK_COL.items()):
            ax.add_patch(plt.Rectangle((3 + i * 1.6, 0.85), 0.35, 0.35, facecolor=c))
            ax.text(3.45 + i * 1.6, 1.03, f"{b}-block", va="center", fontsize=10, color=INK)
        ax.text(3, 1.55, "Group numbers across the top, periods down the side.\nEach cell: atomic number, symbol, name, "
                "atomic weight (u).", fontsize=9, color=INK2, va="center")
        fig.text(0.03, 0.955, "Periodic table of elements, coloured by electron block", fontsize=18,
                 fontweight="bold", color=INK)
        footer(fig, "periodic-table", "Layout: IUPAC 2021, Lu and Lr in group 3.")
        return fig


    fig = grid_figure()
    save_all(fig, "periodic-table", "grid", "All 118 elements in the 18-column layout, coloured by s/p/d/f block, "
             "with atomic number, symbol, name and atomic weight in each cell.")
    # extras: an ~8000 px wide PNG, a transparent PNG, a grayscale JPEG
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=500, facecolor="white")
    buf.seek(0)
    big = Image.open(buf).convert("RGB")
    info = PngImagePlugin.PngInfo()
    info.add_itxt("Title", "Periodic table of elements: grid (8000 px)")
    info.add_itxt("Copyright", ATTR["periodic-table"])
    info.add_itxt("Source", SOURCE["periodic-table"])
    big.save(os.path.join(out, "png", "periodic-table-grid-8000px.png"), "PNG", pnginfo=info, optimize=True)
    inventory.append(("periodic-table", "grid-8000px", f"The grid at {big.size[0]} x {big.size[1]} px (PNG only)."))
    gray = Image.open(os.path.join(out, "png", "periodic-table-grid.png")).convert("L")
    gray.save(os.path.join(out, "jpg", "periodic-table-grid-grayscale.jpg"), "JPEG", quality=90,
              exif=exif_for("Periodic table of elements: grid (grayscale)", "Grayscale copy of the grid.", "periodic-table"),
              comment=ATTR["periodic-table"])
    inventory.append(("periodic-table", "grid-grayscale", "Single-channel (L) grayscale JPEG of the grid (JPEG only)."))
    plt.close(fig)
    fig = grid_figure()
    buf = io.BytesIO()
    fig.savefig(buf, format="png", dpi=DPI, transparent=True)
    buf.seek(0)
    tr = Image.open(buf)
    info = PngImagePlugin.PngInfo()
    info.add_itxt("Title", "Periodic table of elements: grid (transparent background)")
    info.add_itxt("Copyright", ATTR["periodic-table"])
    info.add_itxt("Source", SOURCE["periodic-table"])
    tr.save(os.path.join(out, "png", "periodic-table-grid-transparent.png"), "PNG", pnginfo=info, optimize=True)
    inventory.append(("periodic-table", "grid-transparent", "The grid on a transparent background, RGBA (PNG only)."))
    plt.close(fig)

    Z = [e["atomic_number"] for e in els]


    def trend(field, label, title, image, desc, log=False, annotate=None, extra=None):
        fig, ax = plt.subplots(figsize=(12, 6.5))
        pts = [(e["atomic_number"], e[field], e["symbol"]) for e in els if e[field] is not None]
        xs, ys, ss = zip(*pts)
        ax.plot(xs, ys, color=BLUE, linewidth=1.2, alpha=0.5)
        ax.scatter(xs, ys, color=BLUE, s=22, zorder=3, edgecolor="white", linewidth=0.6)
        if extra:
            extra(ax)
        style(ax, title)
        ax.set_xlabel("Atomic number")
        ax.set_ylabel(label)
        if log:
            ax.set_yscale("log")
        ax.set_xlim(0, 120)
        for sym in (annotate or []):
            e = next(e for e in els if e["symbol"] == sym)
            if e[field] is not None:
                ax.annotate(f"{sym} {e[field]:g}", (e["atomic_number"], e[field]), textcoords="offset points",
                            xytext=(0, 8), ha="center", fontsize=8.5, color=INK)
        missing = len(els) - len(pts)
        fig.text(0.01, 0.045, f"{len(pts)} elements plotted; {missing} have no value in the dataset and are left out.",
                 fontsize=8, color=INK2)
        footer(fig, "periodic-table")
        fig.subplots_adjust(bottom=0.16)
        save_all(fig, "periodic-table", image, desc)
        plt.close(fig)


    trend("electronegativity", "Pauling electronegativity", "Electronegativity by atomic number", "electronegativity",
          "Pauling electronegativity against atomic number, with the extremes labelled.",
          annotate=["F", "O", "Cl", "Cs", "Fr", "Au", "H"])
    trend("ionization_energy", "First ionization energy (eV)", "First ionization energy by atomic number",
          "ionization-energy", "First ionization energy against atomic number; noble-gas peaks and alkali-metal "
          "troughs are labelled.", annotate=["He", "Ne", "Ar", "Kr", "Xe", "Rn", "Li", "Na", "K", "Rb", "Cs"])
    trend("density", "Density (kg/m³, log scale)", "Density by atomic number (log scale)", "density",
          "Measured density in the standard state against atomic number on a log scale; the densest and lightest "
          "elements are labelled.", log=True, annotate=["H", "He", "Li", "Os", "Ir", "Re", "Pt", "Au"])


    def melt_boil(ax):
        pts = [(e["atomic_number"], e["boiling_point"]) for e in els if e["boiling_point"] is not None]
        ax.plot(*zip(*pts), color=ORANGE, linewidth=1.2, alpha=0.5)
        ax.scatter(*zip(*pts), color=ORANGE, s=22, zorder=3, edgecolor="white", linewidth=0.6, label="Boiling point")
        ax.scatter([], [], color=BLUE, s=22, label="Melting point")
        ax.legend(frameon=False, loc="upper right", fontsize=10, labelcolor=INK)


    trend("melting_point", "Temperature (K)", "Melting and boiling points by atomic number", "melting-boiling",
          "Melting point (blue) and boiling point (orange) in kelvin against atomic number; the highest melting "
          "point is labelled.", annotate=["W", "C", "He", "Hg"], extra=melt_boil)

    # counts by period and block
    fig, ax = plt.subplots(figsize=(12, 6.5))
    bottom = [0] * 7
    for b, c in BLOCK_COL.items():
        vals = [sum(1 for e in els if e["period"] == p and e["block"] == b) for p in range(1, 8)]
        ax.bar(range(1, 8), vals, bottom=bottom, color=c, width=0.62, edgecolor="white", linewidth=1.5, label=f"{b}-block")
        for p, v, b0 in zip(range(1, 8), vals, bottom):
            if v:
                ax.text(p, b0 + v / 2, str(v), ha="center", va="center", fontsize=9, color=text_on(c))
        bottom = [a + v for a, v in zip(bottom, vals)]
    for p, t in zip(range(1, 8), bottom):
        ax.text(p, t + 0.5, f"{t} total", ha="center", fontsize=9.5, color=INK)
    style(ax, "Elements per period, by electron block")
    ax.set_xlabel("Period")
    ax.set_ylabel("Elements")
    ax.set_xticks(range(1, 8))
    ax.set_ylim(0, 36)
    ax.legend(frameon=False, ncol=4, loc="upper left", fontsize=10, labelcolor=INK)
    footer(fig, "periodic-table")
    fig.subplots_adjust(bottom=0.13)
    save_all(fig, "periodic-table", "blocks-by-period", "Stacked bar of element counts per period split by "
             "s/p/d/f block, with segment counts and period totals labelled.")
    plt.close(fig)

    # discoveries by century (same bands as the workbook)
    bands = [("Antiquity\n(before 1000)", None, 999)]
    for c in range(11, 22):
        lo, hi = (c - 1) * 100, c * 100 - 1
        if any(e["discovery_year"] is not None and lo <= e["discovery_year"] <= hi for e in els):
            bands.append((f"{ordinal(c)}\ncentury", lo, hi))
    counts = [sum(1 for e in els if e["discovery_year"] is not None and (lo is None or e["discovery_year"] >= lo)
                  and e["discovery_year"] <= hi) for _, lo, hi in bands]
    labels = [b[0] for b in bands] + ["Year\nunknown"]
    counts.append(sum(1 for e in els if e["discovery_year"] is None))
    assert sum(counts) == 118
    fig, ax = plt.subplots(figsize=(12, 6.5))
    ax.bar(range(len(labels)), counts, color=[BLUE] * (len(labels) - 1) + [AXIS], width=0.62, edgecolor="white")
    for i, v in enumerate(counts):
        ax.text(i, v + 0.8, str(v), ha="center", fontsize=10, color=INK)
    ax.set_xticks(range(len(labels)), labels)
    style(ax, "Elements discovered per century")
    ax.set_ylabel("Elements")
    ax.set_ylim(0, max(counts) * 1.15)
    footer(fig, "periodic-table")
    fig.subplots_adjust(bottom=0.17)
    save_all(fig, "periodic-table", "discoveries-by-century", "Number of elements discovered in each century, "
             "with ancient elements grouped and elements without a discovery year shown in grey.")
    plt.close(fig)


    # =============================================================================== activities
    def read_csv(ds, name):
        with open(os.path.join(csv_dir, ds, f"{name}.csv"), encoding="utf-8", newline="") as fh:
            return list(csv.reader(fh))


    def hms(t):
        s = 0.0
        for p in str(t).split(":"):
            s = s * 60 + float(p)
        return s


    def fmt_hms(s, sec=True):
        s = int(round(s))
        return f"{s // 3600}:{s % 3600 // 60:02d}:{s % 60:02d}" if sec else f"{s // 3600}:{s % 3600 // 60:02d}"


    def fmt_pace(minutes):
        m = int(minutes)
        s = int(round((minutes - m) * 60))
        if s == 60:
            m, s = m + 1, 0
        return f"{m}:{s:02d}"


    for ds in [d["id"] for d in FA["data"]]:
        title = TITLES[ds]
        rec = read_csv(ds, "records")
        h = rec[0]
        tz = h[0][h[0].index("(") + 1:-1]
        col = {k: h.index(k) for k in ("Elapsed (s)", "Latitude (°)", "Longitude (°)", "Altitude (m)", "Distance (m)",
                                        "Heart Rate (bpm)")}
        R = []
        for r in rec[1:]:
            try:
                R.append(dict(t=r[0], el=float(r[col["Elapsed (s)"]]), lat=float(r[col["Latitude (°)"]]),
                              lon=float(r[col["Longitude (°)"]]), alt=float(r[col["Altitude (m)"]]),
                              d=float(r[col["Distance (m)"]]) / 1000,
                              hr=float(r[col["Heart Rate (bpm)"]]) if r[col["Heart Rate (bpm)"]] else None))
            except ValueError:
                continue  # a record without a position (one in the ride) is skipped on the map
        summ = read_csv(ds, "summary")[1:]

        def S(metric, unit=None):
            for m, v, u in summ:
                if m == metric and (unit is None or u == unit):
                    return v
            return None

        sport = S("Sport")
        pace = sport in ("running", "hiking")
        start = datetime.fromisoformat(S("Start Time (local)"))
        date_s = f"{start:%Y-%m-%d %H:%M} ({tz})"

        # ---- route map coloured by elevation
        lat0 = sum(p["lat"] for p in R) / len(R)
        k = math.cos(math.radians(lat0))
        xs = [p["lon"] * k for p in R]
        ys = [p["lat"] for p in R]

        def route_axes(ax):
            ax.set_aspect("equal")
            ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: f"{v / k:.3f}"))
            ax.set_xlabel("Longitude (°)")
            ax.set_ylabel("Latitude (°)")
            for s in ax.spines.values():
                s.set_color(AXIS)
            ax.tick_params(colors=INK2, length=0, labelsize=8)
            span_km = (max(xs) - min(xs)) * 111.32
            nice = next(v for v in (0.5, 1, 2, 5, 10, 20, 50) if v >= span_km / 6)
            x0 = min(xs) + (max(xs) - min(xs)) * 0.03
            y0 = min(ys) - (max(ys) - min(ys)) * 0.04
            ax.plot([x0, x0 + nice / 111.32], [y0, y0], color=INK, linewidth=2.5, solid_capstyle="butt")
            ax.text(x0 + nice / 222.64, y0, f"{nice:g} km\n", ha="center", va="bottom", fontsize=9, color=INK)

        fig, ax = plt.subplots(figsize=(10, 9))
        pts = list(zip(xs, ys))
        seg = [pts[i:i + 2] for i in range(len(pts) - 1)]
        lc = LineCollection(seg, cmap=ELEV_CMAP, linewidth=2.2, capstyle="round")
        lc.set_array([(R[i]["alt"] + R[i + 1]["alt"]) / 2 for i in range(len(R) - 1)])
        ax.add_collection(lc)
        ax.autoscale()
        ax.margins(0.08)
        cb = fig.colorbar(lc, ax=ax, shrink=0.6, pad=0.02)
        cb.set_label("Elevation (m)", color=INK2)
        cb.outline.set_visible(False)
        ax.plot(xs[0], ys[0], "o", color=INK, markersize=9, markeredgecolor="white", zorder=5)
        ax.plot(xs[-1], ys[-1], "s", color=INK, markersize=8, markeredgecolor="white", zorder=5)
        same = abs(xs[0] - xs[-1]) + abs(ys[0] - ys[-1]) < (max(ys) - min(ys)) * 0.03
        ax.annotate("Start", (xs[0], ys[0]), xytext=(10, 8), textcoords="offset points", fontsize=10, color=INK, fontweight="bold")
        ax.annotate("Finish", (xs[-1], ys[-1]), xytext=(10, -16 if same else 8), textcoords="offset points",
                    fontsize=10, color=INK, fontweight="bold")
        route_axes(ax)
        ax.set_title(f"{title}\nRoute coloured by elevation ({float(S('Distance', 'km')):.1f} km)", loc="left",
                     fontsize=13, color=INK, fontweight="bold")
        footer(fig, ds, "GPS track only; no map tiles.")
        fig.subplots_adjust(bottom=0.1)
        save_all(fig, ds, "route", "GPS track drawn from every record, coloured by elevation, with start, finish and a "
                 "scale bar; no map background.")
        plt.close(fig)

        # ---- elevation profile
        fig, ax = plt.subplots(figsize=(12, 5.5))
        dd = [p["d"] for p in R]
        aa = [p["alt"] for p in R]
        lo_a = min(aa)
        ax.fill_between(dd, aa, lo_a - (max(aa) - lo_a) * 0.08, color="#cce3fd")
        ax.plot(dd, aa, color=BLUE, linewidth=1.4)
        imax, imin = aa.index(max(aa)), aa.index(min(aa))
        ax.annotate(f"Highest {max(aa):,.0f} m at {dd[imax]:.1f} km", (dd[imax], aa[imax]), xytext=(0, 10),
                    textcoords="offset points", ha="center", fontsize=9.5, color=INK)
        ax.annotate(f"Lowest {min(aa):,.0f} m at {dd[imin]:.1f} km", (dd[imin], aa[imin]), xytext=(0, -16),
                    textcoords="offset points", ha="center", fontsize=9.5, color=INK)
        style(ax, f"{title}: elevation profile")
        ax.set_xlabel("Distance (km)")
        ax.set_ylabel("Elevation (m)")
        ax.set_ylim(lo_a - (max(aa) - lo_a) * 0.08, max(aa) + (max(aa) - lo_a) * 0.15)
        ax.set_xlim(0, max(dd))
        asc = S("Total Ascent")
        desc_ = S("Total Descent") or S("Total Descent (computed from records)")
        fig.text(0.01, 0.06, f"Total ascent {int(float(asc)):,} m · total descent {int(float(desc_)):,} m", fontsize=9,
                 color=INK2)
        footer(fig, ds)
        fig.subplots_adjust(bottom=0.2)
        save_all(fig, ds, "elevation", "Elevation against distance from every record, with the highest and lowest points "
                 "and the total ascent and descent labelled.")
        plt.close(fig)

        # ---- heart rate over time
        fig, ax = plt.subplots(figsize=(12, 5.5))
        hp = [(p["el"] / 3600, p["hr"]) for p in R if p["hr"] is not None]
        ax.plot(*zip(*hp), color=ORANGE, linewidth=0.8)
        avg = float(S("Avg Heart Rate"))
        mx = float(S("Max Heart Rate"))
        ax.axhline(avg, color=INK2, linestyle="--", linewidth=1)
        ax.text(hp[-1][0], avg + 1.5, f"Average {avg:.0f} bpm", ha="right", va="bottom", fontsize=9.5, color=INK)
        tmax = next(t for t, v in hp if v == max(v for _, v in hp))
        ax.annotate(f"Max {max(v for _, v in hp):.0f} bpm at {fmt_hms(tmax * 3600, False)}", (tmax, max(v for _, v in hp)),
                    xytext=(0, 8), textcoords="offset points", ha="center", fontsize=9.5, color=INK)
        style(ax, f"{title}: heart rate over time")
        ax.xaxis.set_major_formatter(FuncFormatter(lambda v, _: fmt_hms(v * 3600, False)))
        ax.set_xlabel("Elapsed time (h:mm, clock time including pauses)")
        ax.set_ylabel("Heart rate (bpm)")
        ax.set_ylim(min(v for _, v in hp) - 10, mx + 15)
        footer(fig, ds)
        fig.subplots_adjust(bottom=0.15)
        save_all(fig, ds, "heart-rate", "Heart rate against elapsed time from every record, with the average and the "
                 "maximum labelled.")
        plt.close(fig)

        # ---- splits
        sp = read_csv(ds, "splits")
        sh = sp[0]
        km = [r for r in sp[1:] if r[0] == "km"]
        nums = [int(r[1]) for r in km]
        fig, ax = plt.subplots(figsize=(12, 5.8))
        if pace:
            vals = [hms(r[sh.index("Pace (min/km)")]) / 60 for r in km]
            lab = [r[sh.index("Pace (min/km)")] for r in km]
            what = "pace (min/km; lower is faster)"
        else:
            vals = [float(r[sh.index("Speed (km/h)")]) for r in km]
            lab = [f"{v:.1f}" for v in vals]
            what = "speed (km/h)"
        ax.bar(nums, vals, color=BLUE, width=0.78, edgecolor="white", linewidth=0.5)
        if len(km) <= 30:
            for x, v, t in zip(nums, vals, lab):
                ax.text(x, v, t, ha="center", va="bottom", fontsize=8, color=INK)
            ax.set_xticks(nums)
        best = (min if pace else max)(range(len(vals)), key=lambda i: vals[i])
        worst = (max if pace else min)(range(len(vals)), key=lambda i: vals[i])
        fig.text(0.01, 0.06, f"Fastest: km {nums[best]} ({lab[best]}). Slowest: km {nums[worst]} ({lab[worst]}). "
                 f"Last split is the partial remainder ({float(km[-1][2]):.2f} km). Times are moving time.",
                 fontsize=9, color=INK2)
        style(ax, f"{title}: per-km split {what}")
        ax.set_xlabel("Split (km)")
        ax.set_ylabel("Pace (min/km)" if pace else "Speed (km/h)")
        if pace:
            ax.yaxis.set_major_formatter(FuncFormatter(lambda v, _: fmt_pace(v)))
        ax.set_ylim(0, max(vals) * 1.12)
        footer(fig, ds)
        fig.subplots_adjust(bottom=0.2)
        save_all(fig, ds, "splits", f"Per-kilometre split {what} from the Splits sheet, with the fastest and slowest "
                 "splits named.")
        plt.close(fig)

        # ---- HR zones
        zz = read_csv(ds, "hr-zones")
        zr = zz[1:8]
        mins = [hms(r[5]) / 60 for r in zr]
        ylab = []
        for r in zr:
            rng = f"{r[1]}–{r[2]} bpm" if r[1] and r[2] else (f"≤ {r[2]} bpm" if r[2] else f"≥ {r[1]} bpm")
            ylab.append(f"{r[0]}\n{rng}")
        fig, ax = plt.subplots(figsize=(12, 6))
        ax.barh(range(7), mins, color=RAMP7, height=0.68, edgecolor="white")
        ax.set_yticks(range(7), ylab)
        ax.invert_yaxis()
        for i, r in enumerate(zr):
            ax.text(mins[i], i, f"  {r[5]}  ({float(r[6]) * 100:.1f}%)", va="center", fontsize=9.5, color=INK)
        style(ax, f"{title}: time in heart-rate zones", grid="x")
        ax.set_xlabel("Minutes")
        ax.set_xlim(0, max(mins) * 1.25 if max(mins) else 1)
        basis = "Zones stored in the file" if ds.startswith("fort-worth") else \
            f"Zones are 50/60/70/80/90/100% bands of this activity's max HR ({S('Max Heart Rate')} bpm)"
        fig.text(0.01, 0.06, f"{basis}. Times are h:mm:ss with share of the total.", fontsize=9, color=INK2)
        footer(fig, ds)
        fig.subplots_adjust(bottom=0.18, left=0.13)
        save_all(fig, ds, "hr-zones", "Time spent in each heart-rate zone as horizontal bars, with bpm ranges, h:mm:ss "
                 "times and percentage shares labelled.")
        plt.close(fig)

        # ---- stats card
        fig = plt.figure(figsize=(12, 6.75))
        fig.patch.set_facecolor("white")
        fig.text(0.04, 0.9, title, fontsize=22, fontweight="bold", color=INK)
        fig.text(0.04, 0.84, f"{sport.replace('_', ' ').title()} · {date_s}", fontsize=13, color=INK2)
        dist_km = float(S("Distance", "km"))
        tiles = [("Distance", f"{dist_km:.2f} km", f"{float(S('Distance', 'mi')):.2f} mi"),
                 ("Moving time", S("Moving Time (timer time)"), f"Elapsed {S('Elapsed Time')}"),
                 ("Elevation gain", f"{int(float(S('Total Ascent'))):,} m", f"Descent {int(float(desc_)):,} m")]
        if pace:
            p_km = hms(S("Moving Time (timer time)")) / dist_km / 60   # moving minutes per km
            tiles.append(("Avg pace", f"{fmt_pace(p_km)} /km", f"{fmt_pace(p_km * 1.609344)} /mi"))
        else:
            tiles.append(("Avg speed", f"{float(S('Avg Speed (moving)', 'km/h')):.1f} km/h",
                          f"{float(S('Avg Speed (moving)', 'mph')):.1f} mph"))
        tiles += [("Avg heart rate", f"{S('Avg Heart Rate')} bpm", f"Max {S('Max Heart Rate')} bpm"),
                  ("Calories", f"{int(float(S('Calories'))):,} kcal", "")]
        if sport == "cycling":
            tiles += [("Avg power", f"{S('Avg Power')} W", f"Normalized {S('Normalized Power')} W"),
                      ("Max speed", f"{float(S('Max Speed', 'km/h')):.1f} km/h", f"{float(S('Max Speed', 'mph')):.1f} mph")]
        elif sport == "alpine_skiing":
            runs = read_csv(ds, "runs")
            tiles += [("Ski runs", f"{len(runs) - 2}", f"{int(float(runs[-1][7])):,} m vertical drop"),
                      ("Max speed", f"{float(S('Max Speed', 'km/h')):.1f} km/h", f"{float(S('Max Speed', 'mph')):.1f} mph")]
        elif sport == "running":
            tiles += [("Avg power", f"{S('Avg Power')} W", f"Max {S('Max Power')} W"),
                      ("Avg cadence (steps/min)", f"{S('Avg Cadence', 'steps/min')}", f"Max {S('Max Cadence', 'steps/min')} steps/min")]
        else:
            tiles += [("Highest point", f"{int(float(S('Max Altitude'))):,} m", f"Lowest {int(float(S('Min Altitude'))):,} m"),
                      ("Avg cadence (rpm)", f"{S('Avg Cadence')}", f"Max {S('Max Cadence')} rpm")]
        for i, (lbl, val, sub) in enumerate(tiles):
            cx, cy = 0.04 + (i % 4) * 0.235, 0.47 - (i // 4) * 0.33
            fig.patches.append(plt.Rectangle((cx, cy), 0.215, 0.29, transform=fig.transFigure, facecolor="#f4f7fb",
                                             edgecolor="#dde7f0", linewidth=1))
            fig.text(cx + 0.015, cy + 0.225, lbl.upper(), fontsize=10.5, color=INK2, fontweight="bold")
            fig.text(cx + 0.015, cy + 0.11, val, fontsize=23 if len(val) <= 11 else 18, color=INK, fontweight="bold")
            if sub:
                fig.text(cx + 0.015, cy + 0.04, sub, fontsize=11, color=INK2)
        footer(fig, ds, f"Device: {S('Device')}.")
        save_all(fig, ds, "stats", "Stats card with the activity's key numbers as large text: distance, moving and "
                 "elapsed time, elevation gain, average pace or speed, heart rate, calories and two sport-specific values.")
        plt.close(fig)

        # ---- ski runs
        if sport == "alpine_skiing":
            runs = read_csv(ds, "runs")
            rh, rr = runs[0], runs[1:-1]
            fig, ax = plt.subplots(figsize=(12, 6))
            drops = [float(r[7]) for r in rr]
            ax.bar(range(1, len(rr) + 1), drops, color=BLUE, width=0.66, edgecolor="white")
            for i, r in enumerate(rr, start=1):
                ax.text(i, float(r[7]) + 5, f"{int(float(r[7]))} m", ha="center", va="bottom", fontsize=9.5, color=INK)
            ax.set_xticks(range(1, len(rr) + 1),
                          [f"Run {r[0]}\n{r[1][11:16]}\n{float(r[10]):.0f} km/h" for r in rr], fontsize=8.5)
            style(ax, f"{title}: vertical drop of each ski run")
            ax.set_ylabel("Vertical drop (m)")
            ax.set_ylim(0, max(drops) * 1.25)
            fig.text(0.01, 0.06, f"Under each bar: run number, start time and top speed. {len(rr)} runs, "
                     f"{int(float(runs[-1][7])):,} m total drop.\nRuns are derived from "
                     f"altitude: a descent of at least 100 m with no climb of 20 m or more. Times are local ({tz}).",
                     fontsize=9, color=INK2)
            footer(fig, ds)
            fig.subplots_adjust(bottom=0.25)
            save_all(fig, ds, "runs", "Vertical drop of each derived ski run, with the drop above each bar and the "
                     "start time and top speed under it.")
            plt.close(fig)

            fig, ax = plt.subplots(figsize=(10, 9))
            ax.plot(xs, ys, color=AXIS, linewidth=1.2, label="Lifts and other movement")
            times = [p["t"] for p in R]
            placed = []
            near = 0.045 * max(max(xs) - min(xs), max(ys) - min(ys))
            for j, r in enumerate(rr):
                a = next(i for i, t in enumerate(times) if t >= r[1])
                b = next((i for i, t in enumerate(times) if t >= r[2]), len(times) - 1)
                ax.plot(xs[a:b + 1], ys[a:b + 1], color=BLUE, linewidth=2.2, label="Ski runs" if j == 0 else None)
                # label each run on its own trail, at the first point along it that is clear of earlier labels
                spot = None
                for frac in (0.5, 0.35, 0.65, 0.2, 0.8, 0.1, 0.9, 0.45, 0.55, 0.3, 0.7):
                    i = a + int((b - a) * frac)
                    if all(math.hypot(xs[i] - px, ys[i] - py) > near for px, py in placed):
                        spot = i
                        break
                if spot is None:
                    spot = a + (b - a) // 2
                placed.append((xs[spot], ys[spot]))
                ax.annotate(f"Run {r[0]}", (xs[spot], ys[spot]), ha="center", va="center", fontsize=9.5,
                            fontweight="bold", color=INK, bbox=dict(boxstyle="round,pad=0.2", fc="white", ec=BLUE, lw=0.8))
            route_axes(ax)
            ax.legend(frameon=False, loc="upper left", fontsize=10, labelcolor=INK)
            ax.set_title(f"{title}\nSki runs (each labelled on its trail) and lift rides", loc="left",
                         fontsize=13, color=INK, fontweight="bold")
            footer(fig, ds, "GPS track only; no map tiles.")
            fig.subplots_adjust(bottom=0.1)
            save_all(fig, ds, "runs-map", "The day's GPS track with the derived ski runs in blue, numbered at their "
                     "start, and lift rides and other movement in grey.")
            plt.close(fig)

        # ---- animated route (GIF + WebP)
        N = 60
        fig, ax = plt.subplots(figsize=(8, 8), dpi=100)
        ax.plot(xs, ys, color="#e7e7e7", linewidth=2)
        line, = ax.plot([], [], color=BLUE, linewidth=2.2)
        dot, = ax.plot([], [], "o", color=ORANGE, markersize=9, markeredgecolor="white")
        route_axes(ax)
        ax.set_title(f"{title}\nRoute traced over time", loc="left", fontsize=11.5, color=INK, fontweight="bold")
        label = ax.text(0.02, 0.98, "", transform=ax.transAxes, va="top", fontsize=11, color=INK,
                        bbox=dict(boxstyle="round,pad=0.3", fc="white", ec="#dde7f0"))
        fig.text(0.01, 0.008, ATTR[ds], fontsize=6.5, color=INK2, ha="left", va="bottom", wrap=True)
        fig.subplots_adjust(bottom=0.12)
        frames = []
        total_t = R[-1]["el"]
        for f in range(N + 1):
            tt = total_t * f / N
            i = max(j for j in range(len(R)) if R[j]["el"] <= tt) if f < N else len(R) - 1
            line.set_data(xs[:i + 1], ys[:i + 1])
            dot.set_data([xs[i]], [ys[i]])
            label.set_text(f"{R[i]['t'][11:19]} {tz}\nElapsed {fmt_hms(R[i]['el'])}\n{R[i]['d']:.1f} km")
            fig.canvas.draw()
            frames.append(Image.frombuffer("RGBA", fig.canvas.get_width_height(), bytes(fig.canvas.buffer_rgba())).convert("RGB"))
        plt.close(fig)
        durations = [90] * N + [2000]
        pal = frames[-1].quantize(colors=128, method=Image.Quantize.MEDIANCUT)
        gframes = [to_palette(fr, pal) for fr in frames]
        gname = os.path.join(out, "gif", f"{ds}-route-animation.gif")
        gframes[0].save(gname, "GIF", save_all=True, append_images=gframes[1:], duration=durations, loop=0,
                        optimize=True, comment=ATTR[ds])
        wname = os.path.join(out, "webp", f"{ds}-route-animation.webp")
        frames[0].save(wname, "WEBP", save_all=True, append_images=frames[1:], duration=durations, loop=0, quality=80,
                       method=4, exif=exif_for(f"{title}: route animation", "Route traced over time.", ds))
        inventory.append((ds, "route-animation", f"Animated route trace, {len(frames)} frames, GIF and WebP only."))

    # progressive JPEG (one)
    ride = "fort-worth-trek-100-texas-2025-09-20"
    Image.open(os.path.join(out, "png", f"{ride}-route.png")).convert("RGB").save(
        os.path.join(out, "jpg", f"{ride}-route-progressive.jpg"), "JPEG", quality=90, progressive=True,
        exif=exif_for(f"{TITLES[ride]}: route (progressive JPEG)", "Progressive-scan copy of the route image.", ride),
        comment=ATTR[ride])
    inventory.append((ride, "route-progressive", "Progressive-scan JPEG copy of the ride's route (JPEG only)."))
    return inventory
