"""Periodic-table workbook: Elements, two summary sheets, a field dictionary and About."""
import json
from collections import Counter
from datetime import datetime

import xlsxwriter
from xlsxwriter.utility import xl_col_to_name

from common import fixed_created, ordinal


def build(src, out, retrieved):
    """Write the workbook at `out` from the dataset JSON at `src`."""
    ds = json.load(open(src, encoding="utf-8"))
    rows = sorted(ds["data"], key=lambda r: r["atomic_number"])
    fields = ds["fields"]
    assert len(rows) == 118, len(rows)

    # Readable header per field; units come from the dataset's own field metadata.
    LABEL = {
        "atomic_number": "Atomic Number",
        "symbol": "Symbol",
        "name": "Name",
        "period": "Period",
        "group": "Group",
        "block": "Block",
        "grid_row": "Grid Row",
        "grid_column": "Grid Column",
        "atomic_weight": "Atomic Weight",
        "electron_configuration": "Electron Configuration",
        "oxidation_states": "Oxidation States",
        "common_oxidation_states": "Common Oxidation States",
        "standard_state": "Standard State (25 °C, 1 atm)",
        "crystal_system": "Crystal System",
        "melting_point": "Melting Point",
        "boiling_point": "Boiling Point",
        "density": "Density",
        "specific_heat": "Specific Heat",
        "thermal_conductivity": "Thermal Conductivity",
        "electrical_conductivity": "Electrical Conductivity",
        "speed_of_sound": "Speed of Sound",
        "electronegativity": "Electronegativity (Pauling)",
        "ionization_energy": "First Ionization Energy",
        "atomic_radius": "Atomic Radius",
        "covalent_radius": "Covalent Radius",
        "mohs_hardness": "Mohs Hardness (0–10)",
        "discovery_year": "Discovery Year (negative = BCE)",
        "discovered_by": "Discovered By",
        "cas_number": "CAS Number",
        "pubchem_cid": "PubChem CID",
        "ec_number": "EC Number",
        "wikidata_id": "Wikidata ID",
    }
    assert set(LABEL) == {f["name"] for f in fields}, "dataset fields changed"


    def header(f):
        base = LABEL[f["name"]]
        return f"{base} ({f['unit']})" if f["unit"] else base


    def ox(states):
        return ", ".join(f"+{s}" if s > 0 else str(s) for s in states)


    wb = xlsxwriter.Workbook(out)
    wb.set_properties({"title": ds["title"], "comments": ds["license"]["attribution"],
                       "created": fixed_created(retrieved)})
    H = wb.add_format({"bold": True, "bg_color": "#DDE7F0", "bottom": 1, "text_wrap": True, "valign": "top"})
    TITLE = wb.add_format({"bold": True, "font_size": 14})
    BOLD = wb.add_format({"bold": True})
    WRAP = wb.add_format({"text_wrap": True, "valign": "top"})
    DATE = wb.add_format({"num_format": "yyyy-mm-dd", "align": "left"})
    DATETIME = wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss", "align": "left"})
    INT = wb.add_format({"num_format": "0"})
    THOU = wb.add_format({"num_format": "#,##0"})
    DEC = wb.add_format({"num_format": "General"})
    PCT = wb.add_format({"num_format": "0.0%"})
    TOT = wb.add_format({"bold": True, "top": 1})
    TOT_INT = wb.add_format({"bold": True, "top": 1, "num_format": "0"})

    NUM_FMT = {
        "integer": INT,
        "number": DEC,
    }
    SPECIAL = {"electrical_conductivity": THOU, "pubchem_cid": INT}
    WIDTH = {"name": 14, "electron_configuration": 26, "oxidation_states": 24, "common_oxidation_states": 14,
             "discovered_by": 40, "standard_state": 12, "crystal_system": 13}

    # ---------------------------------------------------------------- Elements
    ws = wb.add_worksheet("Elements")
    col_of = {}
    for c, f in enumerate(fields):
        col_of[f["name"]] = c
        ws.write(0, c, header(f), H)
        ws.set_column(c, c, WIDTH.get(f["name"], 13))
    for r, row in enumerate(rows, start=1):
        for c, f in enumerate(fields):
            v = row[f["name"]]
            if v is None:
                continue  # null stays an empty cell, never 0
            if f["type"] == "integer[]":
                ws.write_string(r, c, ox(v))
            elif f["type"] == "string[]":
                if v:
                    ws.write_string(r, c, "; ".join(v))
            elif f["type"] in NUM_FMT:
                ws.write_number(r, c, v, SPECIAL.get(f["name"], NUM_FMT[f["type"]]))
            else:
                ws.write_string(r, c, str(v))
    ws.set_row(0, 45)
    ws.freeze_panes(1, 0)
    ws.autofilter(0, 0, len(rows), len(fields) - 1)
    LAST = len(rows) + 1  # last data row, 1-based


    def rng(name):
        col = xl_col_to_name(col_of[name])
        return f"Elements!${col}$2:${col}${LAST}"


    # ---------------------------------------------------------------- By Period and Block
    ws = wb.add_worksheet("By Period and Block")
    blocks = ["s", "p", "d", "f"]
    heads = ["Period"] + [f"{b}-block" for b in blocks] + ["Total", "First Element", "Last Element", "Avg Atomic Weight (u)"]
    for c, h in enumerate(heads):
        ws.write(0, c, h, H)
    ws.set_column(0, 0, 10)
    ws.set_column(1, 5, 10)
    ws.set_column(6, 7, 14)
    ws.set_column(8, 8, 14)
    cnt = Counter((r["period"], r["block"]) for r in rows)
    for i, p in enumerate(range(1, 8), start=1):
        xr = i + 1  # Excel row
        ws.write_number(i, 0, p, INT)
        for j, b in enumerate(blocks, start=1):
            ws.write_formula(i, j, f'=COUNTIFS({rng("period")},$A{xr},{rng("block")},"{b}")', INT, cnt[(p, b)])
        tot = sum(cnt[(p, b)] for b in blocks)
        ws.write_formula(i, 5, f"=SUM(B{xr}:E{xr})", INT, tot)
        pr = [r for r in rows if r["period"] == p]
        ws.write_string(i, 6, f"{pr[0]['name']} ({pr[0]['symbol']})")
        ws.write_string(i, 7, f"{pr[-1]['name']} ({pr[-1]['symbol']})")
        avg = sum(r["atomic_weight"] for r in pr) / len(pr)
        ws.write_formula(i, 8, f'=AVERAGEIFS({rng("atomic_weight")},{rng("period")},$A{xr})',
                         wb.add_format({"num_format": "0.00"}), round(avg, 10))
    ws.write_string(8, 0, "Total", TOT)
    for j in range(1, 6):
        col = xl_col_to_name(j)
        val = sum(cnt[(p, blocks[j - 1])] for p in range(1, 8)) if j <= 4 else len(rows)
        ws.write_formula(8, j, f"=SUM({col}2:{col}8)", TOT_INT, val)
    ws.freeze_panes(1, 1)

    # ---------------------------------------------------------------- By Discovery Century
    ws = wb.add_worksheet("By Discovery Century")
    heads = ["Period of Discovery", "From Year", "To Year", "Elements", "Share of Total", "Elements Discovered"]
    for c, h in enumerate(heads):
        ws.write(0, c, h, H)
    ws.set_column(0, 0, 24)
    ws.set_column(1, 4, 11)
    ws.set_column(5, 5, 90)
    bands = [("Antiquity (before 1000)", None, 999)] + [
        (f"{ordinal(c)} century", (c - 1) * 100, c * 100 - 1) for c in range(11, 22)
        if any(r["discovery_year"] is not None and (c - 1) * 100 <= r["discovery_year"] <= c * 100 - 1 for r in rows)
    ]
    yr = rng("discovery_year")
    total_row = 1 + len(bands) + 1 + 1  # header, bands, "Year unknown", then the total (1-based)
    out_r = 1
    for lbl, lo, hi in bands:
        members = [r for r in rows if r["discovery_year"] is not None
                   and (lo is None or r["discovery_year"] >= lo) and r["discovery_year"] <= hi]
        xr = out_r + 1
        ws.write_string(out_r, 0, lbl)
        if lo is not None:
            ws.write_number(out_r, 1, lo, INT)
        ws.write_number(out_r, 2, hi, INT)
        if lo is None:
            f = f'=COUNTIFS({yr},"<="&C{xr})'
        else:
            f = f'=COUNTIFS({yr},">="&B{xr},{yr},"<="&C{xr})'
        ws.write_formula(out_r, 3, f, INT, len(members))
        ws.write_formula(out_r, 4, f"=D{xr}/$D${total_row}", PCT, len(members) / len(rows))
        ws.write_string(out_r, 5, ", ".join(r["symbol"] for r in members), WRAP)
        out_r += 1
    unknown = [r for r in rows if r["discovery_year"] is None]
    xr = out_r + 1
    ws.write_string(out_r, 0, "Year unknown")
    ws.write_formula(out_r, 3, f'=COUNTBLANK({yr})', INT, len(unknown))
    ws.write_formula(out_r, 4, f"=D{xr}/$D${total_row}", PCT, len(unknown) / len(rows))
    ws.write_string(out_r, 5, ", ".join(r["symbol"] for r in unknown), WRAP)
    out_r += 1
    assert out_r + 1 == total_row
    ws.write_string(out_r, 0, "Total", TOT)
    ws.write_formula(out_r, 3, f"=SUM(D2:D{out_r})", TOT_INT, len(rows))
    ws.write_formula(out_r, 4, f"=SUM(E2:E{out_r})", wb.add_format({"bold": True, "top": 1, "num_format": "0.0%"}), 1.0)
    ws.freeze_panes(1, 1)

    # ---------------------------------------------------------------- Field Dictionary
    ws = wb.add_worksheet("Field Dictionary")
    heads = ["Field", "Column Header (Elements sheet)", "Type", "Unit", "Nullable", "Description"]
    for c, h in enumerate(heads):
        ws.write(0, c, h, H)
    ws.set_column(0, 0, 24)
    ws.set_column(1, 1, 34)
    ws.set_column(2, 4, 10)
    ws.set_column(5, 5, 90)
    for r, f in enumerate(fields, start=1):
        ws.write_string(r, 0, f["name"])
        ws.write_string(r, 1, header(f))
        ws.write_string(r, 2, f["type"])
        if f["unit"]:
            ws.write_string(r, 3, f["unit"])
        ws.write_boolean(r, 4, bool(f["nullable"]))
        ws.write_string(r, 5, f["description"], WRAP)
    nr = len(fields) + 2
    ws.write_string(nr, 0, "Dataset notes", BOLD)
    for i, n in enumerate(ds["notes"], start=1):
        ws.write_number(nr + i, 0, i, wb.add_format({"num_format": "0", "align": "left"}))
        ws.write_string(nr + i, 1, n)
    ws.freeze_panes(1, 0)

    # ---------------------------------------------------------------- About
    ws = wb.add_worksheet("About")
    ws.set_column(0, 0, 26)
    ws.set_column(1, 1, 110)
    src_url = "https://hypothesis.sh/datasets/periodic_table"
    ws.write_string(0, 0, ds["title"], TITLE)
    info = [
        ("Description", ds["description"]),
        ("Source", src_url),
        ("License", f"{ds['license']['name']} ({ds['license']['url']})"),
        ("Attribution", ds["license"]["attribution"]),
        ("Upstream source", f"{ds['source']['name']} ({ds['source']['url']}), licensed {ds['source']['license']}"),
        ("Upstream retrieved (UTC)", datetime.strptime(ds["source"]["retrieved_at"][:19], "%Y-%m-%dT%H:%M:%S")),
        ("Retrieved from hypothesis.sh", datetime.strptime(retrieved, "%Y-%m-%d")),
        ("Primary key", ds["primary_key"]),
        ("Element count", len(rows)),
    ]
    r = 2
    for k, v in info:
        ws.write_string(r, 0, k, BOLD)
        if isinstance(v, datetime):
            ws.write_datetime(r, 1, v, DATETIME if v.hour or v.minute or v.second else DATE)
        elif isinstance(v, int):
            ws.write_number(r, 1, v, wb.add_format({"num_format": "0", "align": "left"}))
        elif v.startswith("https://"):
            ws.write_url(r, 1, v, string=v)
        else:
            ws.write_string(r, 1, v, WRAP)
        r += 1
    r += 1
    ws.write_string(r, 0, "Sheet", H)
    ws.write_string(r, 1, "Contents", H)
    sheets = [
        ("Elements", "All 118 elements, one row each, with every field from the dataset. Empty cells are unknown or excluded values (the dataset's null), never zero. Oxidation states are listed with signs; multiple discoverers are separated by semicolons."),
        ("By Period and Block", "Element counts per period (rows) and electron block (columns), with the first and last element of each period and its average atomic weight. Counts and averages are formulas over the Elements sheet."),
        ("By Discovery Century", "Element counts by the century of discovery. Elements known since antiquity (negative or pre-1000 years) are grouped together; elements with no discovery year are counted separately. Counts are formulas over the Elements sheet."),
        ("Field Dictionary", "One row per field: the dataset field name, its column header here, type, unit, whether it can be empty, and its description; then the dataset's notes."),
        ("About", "This sheet: source, license and attribution, and how the workbook was built."),
    ]
    for name, desc in sheets:
        r += 1
        ws.write_string(r, 0, name, BOLD)
        ws.write_string(r, 1, desc, WRAP)
    wb.close()
