"""Read a finished workbook back (cached values and number formats) and export every sheet as CSV.

CSV rules: UTF-8, header row, one line per sheet row (LF line ends), formula cells as their cached values,
date-times as ISO 8601 (the UTC offset is in the column header or the Unit column), durations as h:mm:ss text,
booleans as true/false, numbers in their shortest round-trip form, text exactly as stored (CR LF kept).
The display text used by the reports follows each cell's number format.
"""
import math
import re
from datetime import date, datetime, time, timedelta
from decimal import Decimal
from pathlib import Path

from openpyxl import load_workbook


# ------------------------------------------------------------------ number text
def num_text(v):
    """Shortest round-trip text for a number, in the ECMAScript Number-to-String layout
    (plain digits from 1e-6 up to 1e21, exponent form outside that range)."""
    if isinstance(v, bool):
        return "true" if v else "false"
    if isinstance(v, int):
        return str(v)
    if v == 0:
        return "0"
    if not math.isfinite(v):
        return "NaN" if v != v else ("Infinity" if v > 0 else "-Infinity")
    sign = "-" if v < 0 else ""
    t = Decimal(repr(abs(v))).as_tuple()
    digits = "".join(map(str, t.digits)).rstrip("0") or "0"
    k = len(digits)
    n = len(t.digits) + t.exponent          # decimal point position: value = 0.d1d2... x 10^n
    if k <= n <= 21:
        return sign + digits + "0" * (n - k)
    if 0 < n <= 21:
        return sign + digits[:n] + "." + digits[n:]
    if -6 < n <= 0:
        return sign + "0." + "0" * (-n) + digits
    e = n - 1
    mant = digits[0] + ("." + digits[1:] if k > 1 else "")
    return f"{sign}{mant}e{'+' if e >= 0 else '-'}{abs(e)}"


def _half_up(x, places):
    """Round a non-negative float half-up at `places` decimals, the way spreadsheet number formats display."""
    return math.floor(x * 10 ** places + 0.5)


def fixed(v, places, thousands=False):
    neg = v < 0
    q = _half_up(abs(v), places)
    whole, frac = divmod(q, 10 ** places)
    w = f"{whole:,}" if thousands else str(whole)
    s = w + ("." + str(frac).zfill(places) if places else "")
    return ("-" if neg else "") + s


def general(v):
    """The 'General' number format: up to 11 characters, trailing zeros dropped."""
    if isinstance(v, int) or float(v).is_integer() and abs(v) < 1e11:
        return str(int(v))

    def strip(s):
        if "e" in s or "E" in s:
            m, e = s.lower().split("e")
            if "." in m:
                m = m.rstrip("0").rstrip(".")
            return f"{m}E{'+' if int(e) >= 0 else '-'}{abs(int(e)):02d}"
        return s.rstrip("0").rstrip(".") if "." in s else s

    V = math.floor(math.log10(abs(v)))
    if -4 <= V <= -1:
        o = f"{v:.{10 + V}g}"
        o = strip(f"{float(o):.{-V + 9}f}") if "e" not in o else strip(o)
    elif abs(V) <= 9:
        o = strip(f"{v:.12f}")
        if len(o) > (12 if v < 0 else 11):
            o = strip(f"{v:.10g}")
            if "e" in o or len(o) > (12 if v < 0 else 11):
                o = strip(f"{v:.5e}")
    elif V == 10:
        o = strip(f"{v:.10f}"[:12])
    else:
        o = strip(f"{v:.5e}")
    return o


def number_display(v, fmt):
    f = fmt or "General"
    if f == "General":
        return general(v)
    if f.endswith("%"):
        body = f[:-1]
        places = len(body.split(".")[1]) if "." in body else 0
        return fixed(v * 100, places) + "%"
    thousands = f.startswith("#,##")
    places = len(f.split(".")[1]) if "." in f else 0
    if set(f.replace("#", "").replace(",", "").replace(".", "")) <= {"0"}:
        return fixed(v, places, thousands)
    return num_text(v)


# ------------------------------------------------------------------ dates and durations
# Spreadsheet date-times and durations are day fractions. Seconds come from the stored day fraction the way
# number formats compute them (86400 x fraction, floor, then round a remainder above .5 up), so a pace of
# exactly 26:02.5 stored as a fraction of a day shows 26:02, as a spreadsheet does.
EPOCH = datetime(1899, 12, 30)


def _serial(v):
    if isinstance(v, timedelta):
        return v.total_seconds() / 86400
    if isinstance(v, time):
        return (v.hour * 3600 + v.minute * 60 + v.second + v.microsecond / 1e6) / 86400
    if not isinstance(v, datetime):
        v = datetime.combine(v, time())
    d = v - EPOCH
    return d.days + (d.seconds + d.microseconds / 1e6) / 86400


def _whole_seconds(serial):
    """(days, seconds into the day), rounded as number formats round them."""
    day = math.trunc(serial)
    secs = 86400 * (serial - day)
    t = math.floor(secs)
    u = secs - t
    if abs(u) < 1e-6:
        u = 0
    if u > 0.9999:
        u, t = 0, t + 1
    if u > 0.5:   # an exact half second stays down, matching what spreadsheet formats display
        t += 1
    if t >= 86400:
        day, t = day + 1, t - 86400
    return day, t


def date_text(v, fmt):
    day, t = _whole_seconds(_serial(v))
    dt = EPOCH + timedelta(days=day, seconds=t)
    has_time = any(ch in fmt.replace('"', "").lower() for ch in "hs")
    return dt.strftime("%Y-%m-%dT%H:%M:%S") if has_time else dt.strftime("%Y-%m-%d")


def duration_text(td, fmt):
    day, t = _whole_seconds(_serial(td))
    whole = day * 86400 + t
    if fmt.lower().startswith("[m"):
        return f"{whole // 60}:{whole % 60:02d}"
    return f"{whole // 3600}:{whole % 3600 // 60:02d}:{whole % 60:02d}"


_ESCAPED = re.compile(r"_x([0-9A-Fa-f]{4})_")


def unescape_text(s):
    """Decode the workbook text escapes (_x000D_ is a carriage return; _x005F_ a literal underscore)."""
    return _ESCAPED.sub(lambda m: chr(int(m.group(1), 16)), s)


# ------------------------------------------------------------------ cells
def cell_texts(value, fmt):
    """(raw, csv text, display text) for one cell. raw is the number for plain numbers, else the csv text."""
    fmt = fmt or "General"
    if value is None:
        return "", "", ""
    if isinstance(value, bool):
        return ("true" if value else "false"), ("true" if value else "false"), ("TRUE" if value else "FALSE")
    if isinstance(value, timedelta):
        t = duration_text(value, fmt)
        return t, t, t
    if isinstance(value, (datetime, date, time)):
        t = date_text(value, fmt)
        return t, t, t.replace("T", " ")
    if isinstance(value, (int, float)):
        return value, num_text(value), number_display(value, fmt)
    t = unescape_text(str(value))
    return t, t, t


def read_book(path):
    """{sheet name: rows of (raw, csv, display)} for every sheet, cached formula values included."""
    wb = load_workbook(path, read_only=True, data_only=True)
    book = {}
    for ws in wb.worksheets:
        max_r, max_c = ws.max_row, ws.max_column
        rows = []
        for row in ws.iter_rows(min_row=1, max_row=max_r, max_col=max_c):
            cells = list(row) + [None] * (max_c - len(row))
            rows.append([cell_texts(getattr(c, "value", None), getattr(c, "number_format", "General")) for c in cells])
        book[ws.title] = rows
    wb.close()
    return book


def slug(s):
    out, prev_dash = [], False
    for ch in s.lower():
        if ch.isascii() and ch.isalnum():
            out.append(ch)
            prev_dash = False
        elif not prev_dash:
            out.append("-")
            prev_dash = True
    return "".join(out).strip("-")


def csv_field(s):
    return '"' + s.replace('"', '""') + '"' if any(ch in s for ch in '",\r\n') or s[:1].isspace() or s[-1:].isspace() else s


def export_csv(book, out_dir):
    """Write one CSV per sheet; returns {sheet: (file name, rows, columns)}."""
    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    counts, used = {}, set()
    for name, rows in book.items():
        s = slug(name)
        if s in used:
            raise ValueError(f"duplicate CSV name {s}")
        used.add(s)
        text = "".join(",".join(csv_field(c[1]) for c in r) + "\n" for r in rows)
        (out_dir / f"{s}.csv").write_bytes(text.encode("utf-8"))
        counts[name] = (f"{s}.csv", len(rows), len(rows[0]) if rows else 0)
    return counts
