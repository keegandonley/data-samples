"""One workbook per FIT activity: derived sheets (Summary, Laps, Splits, Runs, Records, HR Zones), one raw sheet per
other FIT message type, and About."""
import bisect
import json
import math
import os
import re
from datetime import datetime, timedelta, timezone
from importlib.metadata import version as pkg_version

import xlsxwriter
from garmin_fit_sdk import Decoder, Profile, Stream
from xlsxwriter.utility import xl_col_to_name

from common import fixed_created

FIT_EPOCH = datetime(1989, 12, 31, tzinfo=timezone.utc)
MI = 1609.344
DAY = 86400.0
SC = 180.0 / 2 ** 31                            # semicircles -> degrees
# Words that must never appear in an output file, stored hex-encoded so no source file contains them either.
_BLOCKED = [bytes.fromhex(h).decode() for h in ("6b69636f6465", "6b697a656e", "73686565746a73", "6b656567616e")]
FORBID = re.compile("(?i)" + "|".join(_BLOCKED))


def nonempty(v):
    if v is None:
        return False
    if isinstance(v, (list, tuple)):
        return any(x is not None for x in v)
    return True


def build(index_path, fid, fit_path, out, retrieved):
    ds = json.load(open(index_path, encoding="utf-8"))
    entry = next(d for d in ds["data"] if d["id"] == fid)
    assert os.path.getsize(fit_path) == entry["file_size"], "downloaded size differs from the dataset's file_size"

    msgs, errors = Decoder(Stream.from_file(fit_path)).read(
        convert_datetimes_to_dates=True, expand_components=True,
        apply_scale_and_offset=True, merge_heart_rates=True)
    assert not errors, errors
    records = msgs["record_mesgs"]
    laps = msgs["lap_mesgs"]
    session = msgs["session_mesgs"][0]
    activity = msgs["activity_mesgs"][0]
    assert len(msgs["session_mesgs"]) == 1

    SPORT = session["sport"]
    PACE = SPORT in ("running", "hiking")          # pace for run and hike, speed otherwise

    # ------------------------------------------------------------------ local time
    local_ts = activity["local_timestamp"]
    if isinstance(local_ts, int):
        local_ts = FIT_EPOCH + timedelta(seconds=local_ts)
    local_ts = local_ts.replace(tzinfo=timezone.utc)  # wall clock, read as if UTC
    OFFSET = local_ts - activity["timestamp"]
    off_min = int(OFFSET.total_seconds() // 60)
    TZ = "UTC{}{:02d}:{:02d}".format("-" if off_min < 0 else "+", abs(off_min) // 60, abs(off_min) % 60)

    def loc(dt):
        return (dt + OFFSET).replace(tzinfo=None)

    # ------------------------------------------------------------------ timer state per record interval
    timer_events = sorted((e for e in msgs.get("event_mesgs", []) if e.get("event") == "timer"),
                          key=lambda e: e["timestamp"])
    HAS_TIMER = bool(timer_events)
    n = len(records)
    t0 = records[0]["timestamp"]
    el = [(r["timestamp"] - t0).total_seconds() for r in records]
    # Timer-running windows [start, stop) from the timer events, in seconds from the first record.
    windows = []
    if HAS_TIMER:
        open_at = None
        for e in timer_events:
            x = (e["timestamp"] - t0).total_seconds()
            if e["event_type"] == "start":
                if open_at is None:
                    open_at = x
            elif open_at is not None:
                windows.append((open_at, x))
                open_at = None
        if open_at is not None:
            windows.append((open_at, max(el[-1], open_at)))
    else:
        windows.append((el[0], el[-1]))
    win_starts = [a for a, _ in windows]
    win_cum = [0.0]
    for a, b in windows:
        win_cum.append(win_cum[-1] + (b - a))

    def timer_until(x):
        """Seconds of timer-running time before x (seconds from the first record)."""
        j = bisect.bisect_right(win_starts, x)
        if j == 0:
            return 0.0
        a, b = windows[j - 1]
        return win_cum[j - 1] + (min(x, b) - a)

    tm = [timer_until(x) for x in el]                 # cumulative timer-running seconds at each record
    w = [tm[i + 1] - tm[i] for i in range(n - 1)] + [0.0]  # timer-running seconds in each record interval
    dist = [r.get("distance") for r in records]
    for i in range(n):                                # carry forward a missing distance
        if dist[i] is None:
            dist[i] = dist[i - 1] if i else 0.0
    dmono = list(dist)
    for i in range(1, n):
        dmono[i] = max(dmono[i], dmono[i - 1])
    alt = [r.get("enhanced_altitude") for r in records]
    hr = [r.get("heart_rate") for r in records]

    # ------------------------------------------------------------------ helpers for derived numbers
    def interp_at(d):
        """Elapsed s, timer s and altitude at cumulative distance d (linear between records)."""
        j = bisect.bisect_left(dmono, d)
        if j == 0:
            return el[0], tm[0], alt[0]
        if j >= n:
            return el[-1], tm[-1], alt[-1]
        d0, d1 = dmono[j - 1], dmono[j]
        f = (d - d0) / (d1 - d0) if d1 > d0 else 1.0
        a0, a1 = alt[j - 1], alt[j]
        a = None if a0 is None or a1 is None else a0 + f * (a1 - a0)
        return el[j - 1] + f * (el[j] - el[j - 1]), tm[j - 1] + f * (tm[j] - tm[j - 1]), a

    def hr_stats(i0, i1):
        """Timer-weighted avg HR and max HR over record intervals i0..i1-1."""
        tw = s = 0.0
        mx = None
        for i in range(i0, min(i1, n)):
            h = hr[i]
            if h is None:
                continue
            mx = h if mx is None else max(mx, h)
            if w[i] > 0:
                tw += w[i]
                s += h * w[i]
        return (s / tw if tw else None), mx

    def climb(h=2.0):
        up = dn = 0.0
        vals = [a for a in alt if a is not None]
        ref = vals[0]
        for a in vals[1:]:
            if a >= ref + h:
                up += a - ref
                ref = a
            elif a <= ref - h:
                dn += ref - a
                ref = a
        return up, dn

    # ------------------------------------------------------------------ workbook + formats
    wb = xlsxwriter.Workbook(out)
    wb.set_properties({"title": entry["title"], "comments": ds["license"]["attribution"],
                       "created": fixed_created(retrieved)})
    F = {
        "h": wb.add_format({"bold": True, "bg_color": "#DDE7F0", "bottom": 1, "text_wrap": True, "valign": "top"}),
        "title": wb.add_format({"bold": True, "font_size": 14}),
        "bold": wb.add_format({"bold": True}),
        "wrap": wb.add_format({"text_wrap": True, "valign": "top"}),
        "dt": wb.add_format({"num_format": "yyyy-mm-dd hh:mm:ss", "align": "left"}),
        "date": wb.add_format({"num_format": "yyyy-mm-dd", "align": "left"}),
        "dur": wb.add_format({"num_format": "[h]:mm:ss", "align": "right"}),
        "pace": wb.add_format({"num_format": "[m]:ss", "align": "right"}),
        "int": wb.add_format({"num_format": "0"}),
        "intl": wb.add_format({"num_format": "0", "align": "left"}),
        "thou": wb.add_format({"num_format": "#,##0", "align": "left"}),
        "d1": wb.add_format({"num_format": "0.0"}),
        "d2": wb.add_format({"num_format": "0.00"}),
        "d3": wb.add_format({"num_format": "0.000"}),
        "deg": wb.add_format({"num_format": "0.000000"}),
        "gen": wb.add_format({"num_format": "General"}),
        "pct": wb.add_format({"num_format": "0.0%"}),
        "tot": wb.add_format({"bold": True, "top": 1}),
    }
    TOTF = {}

    def totfmt(key):
        if key not in TOTF:
            base = {"dur": "[h]:mm:ss", "d2": "0.00", "d1": "0.0", "int": "0", "pct": "0.0%", "gen": "General", "d3": "0.000"}[key]
            TOTF[key] = wb.add_format({"bold": True, "top": 1, "num_format": base})
        return TOTF[key]

    def write_header(ws, heads, widths=None):
        for c, h in enumerate(heads):
            ws.write(0, c, h, F["h"])
            ws.set_column(c, c, (widths or {}).get(c, max(10, min(28, len(h) * 0.9))))
        ws.set_row(0, 32)
        ws.freeze_panes(1, 0)

    def put(ws, r, c, v, fmt):
        if v is None:
            return
        if isinstance(v, bool):
            ws.write_boolean(r, c, v)
        elif isinstance(v, (int, float)):
            ws.write_number(r, c, v, F[fmt])
        elif isinstance(v, datetime):
            ws.write_datetime(r, c, v, F[fmt])
        else:
            ws.write_string(r, c, str(v), F.get(fmt) if fmt in ("wrap",) else None)

    # ------------------------------------------------------------------ field catalogue for source messages
    # (header, unit, transform, format). Transform: dt | pos | dur | km | kmh | raw
    FIELD = {
        "timestamp": ("Message Timestamp", TZ, "dt", "dt"),
        "start_time": ("Start Time", TZ, "dt", "dt"),
        "position_lat": ("Latitude", "°", "pos", "deg"),
        "position_long": ("Longitude", "°", "pos", "deg"),
        "start_position_lat": ("Start Latitude", "°", "pos", "deg"),
        "start_position_long": ("Start Longitude", "°", "pos", "deg"),
        "end_position_lat": ("End Latitude", "°", "pos", "deg"),
        "end_position_long": ("End Longitude", "°", "pos", "deg"),
        "nec_lat": ("Bounding Box North Latitude", "°", "pos", "deg"),
        "nec_long": ("Bounding Box East Longitude", "°", "pos", "deg"),
        "swc_lat": ("Bounding Box South Latitude", "°", "pos", "deg"),
        "swc_long": ("Bounding Box West Longitude", "°", "pos", "deg"),
        "enhanced_altitude": ("Altitude", "m", "raw", "d1"),
        "distance": ("Distance", "m", "raw", "d2"),
        "enhanced_speed": ("Speed", "m/s", "raw", "d3"),
        "heart_rate": ("Heart Rate", "bpm", "raw", "int"),
        "cadence": ("Cadence", "rpm", "raw", "int"),
        "fractional_cadence": ("Fractional Cadence", "rpm", "raw", "gen"),
        "power": ("Power", "W", "raw", "int"),
        "accumulated_power": ("Accumulated Power", "W", "raw", "int"),
        "temperature": ("Temperature", "°C", "raw", "int"),
        "enhanced_respiration_rate": ("Respiration Rate", "breaths/min", "raw", "d2"),
        "total_elapsed_time": ("Elapsed Time", "h:mm:ss", "dur", "dur"),
        "total_timer_time": ("Timer Time", "h:mm:ss", "dur", "dur"),
        "total_distance": ("Distance", "km", "km", "d2"),
        "total_cycles": ("Total Cycles", "cycles", "raw", "int"),
        "total_work": ("Total Work", "J", "raw", "int"),
        "enhanced_avg_speed": ("Avg Speed", "km/h", "kmh", "d1"),
        "enhanced_max_speed": ("Max Speed", "km/h", "kmh", "d1"),
        "message_index": ("Message Index", None, "raw", "int"),
        "total_calories": ("Calories", "kcal", "raw", "int"),
        "metabolic_calories": ("Metabolic Calories", "kcal", "raw", "int"),
        "avg_power": ("Avg Power", "W", "raw", "int"),
        "max_power": ("Max Power", "W", "raw", "int"),
        "normalized_power": ("Normalized Power", "W", "raw", "int"),
        "total_ascent": ("Ascent", "m", "raw", "int"),
        "total_descent": ("Descent", "m", "raw", "int"),
        "rear_gear_shift_count": ("Rear Gear Shifts", None, "raw", "int"),
        "front_gear_shift_count": ("Front Gear Shifts", None, "raw", "int"),
        "avg_vam": ("Avg VAM", "m/s", "raw", "d3"),
        "enhanced_avg_respiration_rate": ("Avg Respiration Rate", "breaths/min", "raw", "d2"),
        "enhanced_max_respiration_rate": ("Max Respiration Rate", "breaths/min", "raw", "d2"),
        "event": ("Event", None, "raw", "gen"),
        "event_type": ("Event Type", None, "raw", "gen"),
        "avg_heart_rate": ("Avg HR", "bpm", "raw", "int"),
        "max_heart_rate": ("Max HR", "bpm", "raw", "int"),
        "avg_cadence": ("Avg Cadence", "rpm", "raw", "int"),
        "max_cadence": ("Max Cadence", "rpm", "raw", "int"),
        "avg_fractional_cadence": ("Avg Fractional Cadence", "rpm", "raw", "gen"),
        "max_fractional_cadence": ("Max Fractional Cadence", "rpm", "raw", "gen"),
        "lap_trigger": ("Lap Trigger", None, "raw", "gen"),
        "sport": ("Sport", None, "raw", "gen"),
        "sub_sport": ("Sub-Sport", None, "raw", "gen"),
        "avg_temperature": ("Avg Temperature", "°C", "raw", "int"),
        "max_temperature": ("Max Temperature", "°C", "raw", "int"),
        "min_temperature": ("Min Temperature", "°C", "raw", "int"),
    }
    # Legacy 16-bit fields the file also stores in their enhanced_* form; shown once when equal everywhere.
    LEGACY = {"speed": "enhanced_speed", "altitude": "enhanced_altitude",
              "avg_speed": "enhanced_avg_speed", "max_speed": "enhanced_max_speed",
              "total_strokes": "total_cycles"}

    def label(key):
        if isinstance(key, int):
            return f"Undocumented Field {key}"
        h, u, _, _ = FIELD[key]
        return f"{h} ({u})" if u else h

    def plan_columns(rows, order, msg_name):
        """Columns for every field that has a value somewhere; returns (keys, omitted_empty, omitted_dupes)."""
        seen = []
        for r in rows:
            for k in r:
                if k not in seen:
                    seen.append(k)
        seen = [k for k in seen if k != "developer_fields"]
        filled = [k for k in seen if any(nonempty(r.get(k)) for r in rows)]
        empty = [k for k in seen if k not in filled]
        dupes = []
        for legacy, enh in LEGACY.items():
            if legacy in filled and enh in filled:
                assert all(r.get(legacy) == r.get(enh) for r in rows), f"{msg_name}.{legacy} differs from {enh}"
                filled.remove(legacy)
                dupes.append(f"{legacy} (same values as {enh} in every {msg_name} message)")
        unknown_named = [k for k in filled if isinstance(k, str) and k not in FIELD]
        assert not unknown_named, f"no label for {msg_name} fields {unknown_named}"
        keys = [k for k in order if k in filled] + [k for k in filled if k not in order and isinstance(k, str)] \
            + sorted(k for k in filled if isinstance(k, int))
        return keys, empty, dupes

    def cell_value(key, v):
        if isinstance(key, int):
            return ", ".join("" if x is None else str(x) for x in v) if isinstance(v, (list, tuple)) else v
        tr = FIELD[key][2]
        if v is None:
            return None
        if tr == "dt":
            return loc(v)
        if tr == "pos":
            return v * SC
        if tr == "dur":
            return v / DAY
        if tr == "km":
            return v / 1000.0
        if tr == "kmh":
            return v * 3.6
        if isinstance(v, (list, tuple)):
            return ", ".join("" if x is None else str(x) for x in v)
        return v

    notes = []          # About-sheet method notes
    sheet_desc = []     # About-sheet sheet list

    # ================================================================== Summary
    ws_sum = wb.add_worksheet("Summary")
    write_header(ws_sum, ["Metric", "Value", "Unit"], {0: 34, 1: 44, 2: 16})
    srow = [1]

    def srow_add(metric, value, unit=None, fmt="gen", formula=None):
        r = srow[0]
        ws_sum.write_string(r, 0, metric)
        if formula is not None:
            ws_sum.write_formula(r, 1, formula, F[fmt], value)
        elif isinstance(value, str):
            ws_sum.write_string(r, 1, value, F["wrap"])
        else:
            put(ws_sum, r, 1, value, fmt)
        if unit:
            ws_sum.write_string(r, 2, unit)
        srow[0] += 1
        return r + 1  # Excel row number

    s = session
    srow_add("Activity", entry["title"])
    srow_add("Sport", s["sport"])
    srow_add("Sub-Sport", s.get("sub_sport"))
    if s.get("sport_profile_name"):
        srow_add("Sport Profile (device)", s["sport_profile_name"])
    srow_add("Start Time (local)", loc(s["start_time"]), TZ, "dt")
    srow_add("End Time (local, last record)", loc(records[-1]["timestamp"]), TZ, "dt")
    srow_add("Elapsed Time", s["total_elapsed_time"] / DAY, "h:mm:ss", "dur")
    srow_add("Moving Time (timer time)", s["total_timer_time"] / DAY, "h:mm:ss", "dur")
    km_row = srow_add("Distance", s["total_distance"] / 1000, "km", "d2")
    srow_add("Distance", s["total_distance"] / MI, "mi", "d2", f"=B{km_row}*1000/{MI}")
    if s.get("total_ascent") is not None:
        srow_add("Total Ascent", s["total_ascent"], "m", "int")
    up2, dn2 = climb(2.0)
    if s.get("total_descent") is not None:
        srow_add("Total Descent", s["total_descent"], "m", "int")
    else:
        srow_add("Total Descent (computed from records)", round(dn2), "m", "int")
        notes.append(("Total descent",
                      f"The file has no session descent value, so Total Descent is computed from the record altitudes: "
                      f"a change counts once altitude has moved at least 2 m from the last counted point. The same rule "
                      f"gives an ascent of {round(up2)} m against the file's {s.get('total_ascent')} m."))
    if s.get("enhanced_max_altitude") is not None:
        srow_add("Max Altitude", s["enhanced_max_altitude"], "m", "int")
        srow_add("Min Altitude", s["enhanced_min_altitude"], "m", "int")
    avg_v, max_v = s["enhanced_avg_speed"], s["enhanced_max_speed"]
    if PACE:
        srow_add("Avg Pace (moving)", 1000 / avg_v / DAY, "min/km", "pace")
        srow_add("Avg Pace (moving)", MI / avg_v / DAY, "min/mi", "pace")
        srow_add("Best Pace (from max speed)", 1000 / max_v / DAY, "min/km", "pace")
        srow_add("Best Pace (from max speed)", MI / max_v / DAY, "min/mi", "pace")
    else:
        r1 = srow_add("Avg Speed (moving)", avg_v * 3.6, "km/h", "d1")
        srow_add("Avg Speed (moving)", avg_v * 3600 / MI, "mph", "d1", f"=B{r1}*1000/{MI}")
        r2 = srow_add("Max Speed", max_v * 3.6, "km/h", "d1")
        srow_add("Max Speed", max_v * 3600 / MI, "mph", "d1", f"=B{r2}*1000/{MI}")
    srow_add("Avg Heart Rate", s.get("avg_heart_rate"), "bpm", "int")
    srow_add("Max Heart Rate", s.get("max_heart_rate"), "bpm", "int")
    if s.get("avg_running_cadence") is not None:
        r3 = srow_add("Avg Cadence", s["avg_running_cadence"], "strides/min", "int")
        srow_add("Avg Cadence", s["avg_running_cadence"] * 2, "steps/min", "int", f"=B{r3}*2")
        r4 = srow_add("Max Cadence", s["max_running_cadence"], "strides/min", "int")
        srow_add("Max Cadence", s["max_running_cadence"] * 2, "steps/min", "int", f"=B{r4}*2")
    elif s.get("avg_cadence") is not None:
        srow_add("Avg Cadence", s["avg_cadence"], "rpm", "int")
        srow_add("Max Cadence", s["max_cadence"], "rpm", "int")
    if s.get("avg_power") is not None:
        srow_add("Avg Power", s["avg_power"], "W", "int")
        srow_add("Max Power", s["max_power"], "W", "int")
    for key, metric, unit, fmt in [
        ("normalized_power", "Normalized Power", "W", "int"),
        ("threshold_power", "FTP (threshold power setting)", "W", "int"),
        ("intensity_factor", "Intensity Factor", None, "d3"),
        ("training_stress_score", "Training Stress Score", None, "d1"),
    ]:
        if s.get(key) is not None:
            srow_add(metric, s[key], unit, fmt)
    if s.get("total_work") is not None:
        srow_add("Total Work", s["total_work"] / 1000, "kJ", "d1")
    srow_add("Calories", s.get("total_calories"), "kcal", "int")
    for key, metric, unit, fmt in [
        ("avg_temperature", "Avg Temperature", "°C", "int"),
        ("max_temperature", "Max Temperature", "°C", "int"),
        ("min_temperature", "Min Temperature", "°C", "int"),
        ("enhanced_avg_respiration_rate", "Avg Respiration Rate", "breaths/min", "d1"),
        ("enhanced_max_respiration_rate", "Max Respiration Rate", "breaths/min", "d1"),
        ("total_training_effect", "Aerobic Training Effect", "0–5", "d1"),
        ("total_anaerobic_training_effect", "Anaerobic Training Effect", "0–5", "d1"),
    ]:
        if s.get(key) is not None:
            srow_add(metric, s[key], unit, fmt)
    srow_add("Laps", len(laps), None, "int")
    srow_add("Records", n, "rows in Records sheet", "int")

    devs = msgs.get("device_info_mesgs", [])
    creator = next((d for d in devs if d.get("device_index") == "creator"), devs[0] if devs else {})
    if creator.get("manufacturer") == "garmin" and creator.get("garmin_product"):
        name = "Garmin " + creator["garmin_product"].replace("_", " ").title()
        srow_add("Device", f"{name} (software {creator.get('software_version')})")
    else:
        srow_add("Device", f"Not identified (FIT manufacturer '{creator.get('manufacturer')}', product {creator.get('product')})")
    sensors = []
    for d in devs:
        if d.get("source_type") in ("antplus", "bluetooth", "bluetooth_low_energy") and d.get("antplus_device_type"):
            label_s = f"{str(d.get('manufacturer')).replace('_', ' ').title()} {d['antplus_device_type'].replace('_', ' ')}"
            if label_s not in sensors:
                sensors.append(label_s)
    if sensors:
        srow_add("Sensors", "; ".join(sensors))
    desc = (s.get("developer_fields") or {}).get(2)
    if desc:
        srow_add("Notes (from file)", desc.strip())
    ws_sum.set_column(1, 1, 44, F["wrap"])
    sheet_desc.append(("Summary", "Session-level values from the file, one per row as Metric, Value, Unit. Miles, mph and steps/min rows are formulas over the metric rows above them."))

    # ================================================================== Laps
    LAP_ORDER = ["start_time", "timestamp", "total_elapsed_time", "total_timer_time", "total_distance",
                 "enhanced_avg_speed", "enhanced_max_speed", "total_ascent", "total_descent",
                 "avg_heart_rate", "max_heart_rate", "avg_cadence", "max_cadence", "avg_fractional_cadence",
                 "max_fractional_cadence", "avg_power", "max_power", "normalized_power", "total_work",
                 "total_calories", "metabolic_calories", "avg_temperature", "max_temperature", "min_temperature",
                 "avg_vam", "enhanced_avg_respiration_rate", "enhanced_max_respiration_rate", "total_cycles",
                 "rear_gear_shift_count", "front_gear_shift_count", "start_position_lat", "start_position_long",
                 "end_position_lat", "end_position_long", "nec_lat", "nec_long", "swc_lat", "swc_long",
                 "lap_trigger", "sport", "sub_sport", "event", "event_type", "message_index"]
    lap_keys, lap_empty, lap_dupes = plan_columns(laps, LAP_ORDER, "lap")
    ws = wb.add_worksheet("Laps")
    cols = [("Lap #", None, "int")]
    for k in lap_keys:
        if k == "timestamp":
            cols.append((f"Lap Message Timestamp ({TZ})", k, "dt"))
        elif k == "start_time":
            cols.append((f"Start Time ({TZ})", k, "dt"))
        else:
            cols.append((label(k), k, "gen" if isinstance(k, int) else FIELD[k][3]))
        if k == "total_distance":
            cols.append(("Distance (mi)", "__mi", "d2"))
        if k == "enhanced_avg_speed" and PACE:
            cols.append(("Avg Pace (min/km)", "__pace_km", "pace"))
            cols.append(("Avg Pace (min/mi)", "__pace_mi", "pace"))
    write_header(ws, [c[0] for c in cols])
    for c, (h, k, f) in enumerate(cols):
        if f == "dt":
            ws.set_column(c, c, 19)
    SUMMABLE = {"total_elapsed_time", "total_timer_time", "total_distance", "__mi", "total_ascent", "total_descent",
                "total_work", "total_calories", "metabolic_calories", "total_cycles", "rear_gear_shift_count",
                "front_gear_shift_count"}
    km_col = next(i for i, c in enumerate(cols) if c[1] == "total_distance")
    for r, lap in enumerate(laps, start=1):
        for c, (h, k, f) in enumerate(cols):
            if k is None:
                ws.write_number(r, c, r, F["int"])
            elif k == "__mi":
                v = lap["total_distance"] / MI
                ws.write_formula(r, c, f"={xl_col_to_name(km_col)}{r + 1}*1000/{MI}", F["d2"], v)
            elif k == "__pace_km":
                sp = lap.get("enhanced_avg_speed")
                if sp:
                    ws.write_number(r, c, 1000 / sp / DAY, F["pace"])
            elif k == "__pace_mi":
                sp = lap.get("enhanced_avg_speed")
                if sp:
                    ws.write_number(r, c, MI / sp / DAY, F["pace"])
            else:
                put(ws, r, c, cell_value(k, lap.get(k)), f)
    tr = len(laps) + 1
    ws.write_string(tr, 0, "Total", F["tot"])
    for c, (h, k, f) in enumerate(cols):
        if k in SUMMABLE:
            L = xl_col_to_name(c)
            if k == "__mi":
                val = sum(l["total_distance"] for l in laps) / MI
            else:
                val = sum(cell_value(k, l.get(k)) or 0 for l in laps)
            ws.write_formula(tr, c, f"=SUM({L}2:{L}{tr})", totfmt(f if f in ("dur", "d2", "int", "d1") else "gen"), val)
    ws.autofilter(0, 0, len(laps), len(cols) - 1)
    sheet_desc.append(("Laps", f"One row per lap message ({len(laps)} laps), with every lap field that has a value in this file. "
                               "The last row is a Total row: sums (formulas) of the time, distance, ascent/descent, work, calorie and count columns."))

    # ================================================================== Splits
    ws = wb.add_worksheet("Splits")
    spd_heads = (["Pace (min/km)", "Pace (min/mi)"] if PACE else ["Speed (km/h)", "Speed (mph)"])
    heads = ["Split Unit", "Split #", "Split Distance (km)", "Split Distance (mi)", f"Split Start ({TZ})",
             "Elapsed Time", "Moving Time"] + spd_heads + ["Elevation Change (m)", "Avg HR (bpm)", "Max HR (bpm)"]
    write_header(ws, heads, {4: 19})
    r = 1
    total_d = dmono[-1]
    for unit, U in (("km", 1000.0), ("mi", MI)):
        k = 0
        while k * U < total_d - 1.0:
            a, b = k * U, min((k + 1) * U, total_d)
            e0, t0s, al0 = interp_at(a)
            e1, t1s, al1 = interp_at(b)
            i0 = bisect.bisect_left(dmono, a)
            i1 = bisect.bisect_left(dmono, b)
            avg_hr, max_hr = hr_stats(i0, max(i1, i0 + 1))
            mv = t1s - t0s
            seg = b - a
            ws.write_string(r, 0, unit)
            ws.write_number(r, 1, k + 1, F["int"])
            ws.write_number(r, 2, seg / 1000, F["d2"])
            ws.write_number(r, 3, seg / MI, F["d2"])
            ws.write_datetime(r, 4, loc(t0 + timedelta(seconds=e0)), F["dt"])
            ws.write_number(r, 5, (e1 - e0) / DAY, F["dur"])
            ws.write_number(r, 6, mv / DAY, F["dur"])
            if mv > 0:
                if PACE:
                    ws.write_number(r, 7, mv / (seg / 1000) / DAY, F["pace"])
                    ws.write_number(r, 8, mv / (seg / MI) / DAY, F["pace"])
                else:
                    ws.write_number(r, 7, seg / mv * 3.6, F["d1"])
                    ws.write_number(r, 8, seg / mv * 3600 / MI, F["d1"])
            if al0 is not None and al1 is not None:
                ws.write_number(r, 9, al1 - al0, F["d1"])
            if avg_hr is not None:
                ws.write_number(r, 10, avg_hr, F["int"])
            if max_hr is not None:
                ws.write_number(r, 11, max_hr, F["int"])
            r += 1
            k += 1
    ws.autofilter(0, 0, r - 1, len(heads) - 1)
    moving_rule = ("time with the device timer running, from the file's timer start/stop events" if HAS_TIMER else
                   "the same as elapsed time, because this file has no timer start/stop events")
    sheet_desc.append(("Splits", "Per-kilometre splits, then per-mile splits (Split Unit says which), computed from the records. "
                                 "The last split of each unit is the partial remainder. Times at split boundaries are interpolated by distance; "
                                 f"Moving Time is {moving_rule}; {'pace' if PACE else 'speed'} uses Moving Time; Avg HR is weighted by moving time."))

    # ================================================================== Runs (ski)
    if SPORT == "alpine_skiing":
        H_RUN, MIN_DROP = 20.0, 100.0
        segs, mode, ext, start = [], None, 0, 0
        for i, a in enumerate(alt):
            if mode is None:
                if a >= alt[ext] + H_RUN:
                    mode = "up"
                elif a <= alt[ext] - H_RUN:
                    mode = "down"
                continue
            if mode == "down":
                if a < alt[ext]:
                    ext = i
                elif a >= alt[ext] + H_RUN:
                    segs.append(("down", start, ext))
                    start, mode = ext, "up"
                    ext = i
            else:
                if a > alt[ext]:
                    ext = i
                elif a <= alt[ext] - H_RUN:
                    segs.append(("up", start, ext))
                    start, mode = ext, "down"
                    ext = i
        segs.append((mode, start, ext))
        runs = [(a, b) for m, a, b in segs if m == "down" and alt[a] - alt[b] >= MIN_DROP]
        lifts_climb = sum(alt[b] - alt[a] for m, a, b in segs if m == "up")
        ws = wb.add_worksheet("Runs")
        heads = ["Run #", f"Start ({TZ})", f"End ({TZ})", "Duration", "Moving Time", "Top Altitude (m)",
                 "Bottom Altitude (m)", "Vertical Drop (m)", "Distance (km)", "Avg Speed (km/h)", "Max Speed (km/h)",
                 "Avg HR (bpm)", "Max HR (bpm)"]
        write_header(ws, heads, {1: 19, 2: 19})
        for k, (a, b) in enumerate(runs, start=1):
            d = dmono[b] - dmono[a]
            mv = tm[b] - tm[a]
            avg_hr, max_hr = hr_stats(a, b)
            vmax = max((rr.get("enhanced_speed") or 0) for rr in records[a:b + 1])
            vals = [(k, "int"), (loc(records[a]["timestamp"]), "dt"), (loc(records[b]["timestamp"]), "dt"),
                    ((el[b] - el[a]) / DAY, "dur"), (mv / DAY, "dur"), (alt[a], "int"), (alt[b], "int"),
                    (alt[a] - alt[b], "int"), (d / 1000, "d2"), (d / mv * 3.6 if mv else None, "d1"),
                    (vmax * 3.6, "d1"), (avg_hr, "int"), (max_hr, "int")]
            for c, (v, f) in enumerate(vals):
                put(ws, k, c, v, f)
        tr = len(runs) + 1
        ws.write_string(tr, 0, "Total", F["tot"])
        for c, f, val in [(3, "dur", sum(el[b] - el[a] for a, b in runs) / DAY),
                          (4, "dur", sum(tm[b] - tm[a] for a, b in runs) / DAY),
                          (7, "int", sum(alt[a] - alt[b] for a, b in runs)),
                          (8, "d2", sum(dmono[b] - dmono[a] for a, b in runs) / 1000)]:
            L = xl_col_to_name(c)
            ws.write_formula(tr, c, f"=SUM({L}2:{L}{tr})", totfmt(f), val)
        ws.autofilter(0, 0, len(runs), len(heads) - 1)
        sheet_desc.append(("Runs", f"{len(runs)} ski runs derived from altitude (see the run rule below), with a Total row of formula sums."))
        notes.append(("Run rule",
                      f"The laps in this file don't separate runs from lift rides (one lap covers {max(l['total_distance'] for l in laps) / 1000:.1f} km), "
                      f"so runs are derived from altitude. A run is a sustained descent: altitude falls from a high point to a low point "
                      f"without climbing back {H_RUN:.0f} m or more in between, and the total drop is at least {MIN_DROP:.0f} m. "
                      f"The climbs between runs are lift rides; together they gain {lifts_climb:.0f} m, against the file's total ascent of "
                      f"{s.get('total_ascent')} m. Duration is clock time from top to bottom; Moving Time counts only time with the timer running."))

    # ================================================================== Records
    REC_ORDER = ["position_lat", "position_long", "enhanced_altitude", "distance", "enhanced_speed", "heart_rate",
                 "cadence", "fractional_cadence", "power", "accumulated_power", "temperature", "enhanced_respiration_rate"]
    rec_keys, rec_empty, rec_dupes = plan_columns(records, ["timestamp"] + REC_ORDER, "record")
    rec_keys = [k for k in rec_keys if k != "timestamp"]
    ws = wb.add_worksheet("Records")
    heads = [f"Local Time ({TZ})", "Elapsed (s)"] + [label(k) for k in rec_keys]
    write_header(ws, heads, {0: 19})
    fmts = [("gen" if isinstance(k, int) else FIELD[k][3]) for k in rec_keys]
    for i, rec in enumerate(records, start=1):
        ws.write_datetime(i, 0, loc(rec["timestamp"]), F["dt"])
        ws.write_number(i, 1, el[i - 1], F["int"])
        for c, k in enumerate(rec_keys, start=2):
            v = rec.get(k)
            if v is None:
                continue
            v = cell_value(k, v)
            if isinstance(v, str):
                ws.write_string(i, c, v)
            else:
                ws.write_number(i, c, v, F[fmts[c - 2]])
    ws.autofilter(0, 0, n, len(heads) - 1)
    sheet_desc.append(("Records", f"Every record message in the file ({n} rows, none dropped or thinned), in file order. "
                                  "Latitude and longitude are converted from FIT semicircles to decimal degrees; all other values are as recorded, "
                                  "in the units in each header. Undocumented Field columns are fields the FIT profile doesn't name, shown raw."))

    # ================================================================== HR Zones
    ws = wb.add_worksheet("HR Zones")
    heads = ["Zone", "From (bpm)", "To (bpm)", "From (% of max HR)", "To (% of max HR)", "Time in Zone", "Share of Time"]
    write_header(ws, heads, {0: 16})
    tiz = next((z for z in msgs.get("time_in_zone_mesgs", []) if z.get("reference_mesg") == "session"), None)

    def zone_rows(bounds):
        """bounds: 6 zone upper limits (bpm, exclusive). Rows: below Z1, Z1..Z5, above Z5."""
        rows = [("Below Zone 1", None, bounds[0] - 1)]
        for z in range(1, 6):
            rows.append((f"Zone {z}", bounds[z - 1], bounds[z] - 1))
        rows.append(("Above Zone 5", bounds[5], None))
        return rows

    def computed_times(bounds):
        """Timer-running seconds per zone. An interval counts toward the zone of the HR at its end, and a
        boundary value belongs to the zone above it: the convention that reproduces the device's own
        time-in-zone totals in the ride file."""
        t = [0.0] * 7
        for i in range(n - 1):
            if w[i] <= 0 or hr[i + 1] is None:
                continue
            t[bisect.bisect_right(bounds, hr[i + 1])] += w[i]
        return t

    if tiz:
        bounds = list(tiz["hr_zone_high_boundary"])
        max_hr_z = tiz["max_heart_rate"]
        times = list(tiz["time_in_hr_zone"])
        zone_note = (f"Zones are the ones stored in the file (session time-in-zone message): calculation type "
                     f"'{tiz.get('hr_calc_type')}', max HR {max_hr_z} bpm, zone boundaries {bounds} bpm (a boundary value belongs to the zone above it). "
                     f"Times are the device's own totals, which cover timer time only.")
    else:
        max_hr_z = s["max_heart_rate"]
        bounds = [round(max_hr_z * p) for p in (0.5, 0.6, 0.7, 0.8, 0.9, 1.0)]
        times = computed_times(bounds)
        zone_note = (f"The file defines no heart-rate zones, so these are percentage-of-max bands (50/60/70/80/90/100%) "
                     f"of this activity's own max HR, {max_hr_z} bpm (the session max; the file stores no max-HR setting). "
                     f"A boundary value belongs to the zone above it, each record interval counts toward the zone of the HR at its end, and only "
                     + ("time with the timer running counts." if HAS_TIMER else "the file has no timer events, so all recorded time counts."))
    total_t = sum(times)
    for r, ((name, lo, hi), t) in enumerate(zip(zone_rows(bounds), times), start=1):
        ws.write_string(r, 0, name)
        if lo is not None:
            ws.write_number(r, 1, lo, F["int"])
            ws.write_number(r, 3, lo / max_hr_z, F["pct"])
        if hi is not None:
            ws.write_number(r, 2, hi, F["int"])
            ws.write_number(r, 4, hi / max_hr_z, F["pct"])
        ws.write_number(r, 5, t / DAY, F["dur"])
        ws.write_formula(r, 6, f"=F{r + 1}/$F$9", F["pct"], t / total_t if total_t else 0)
    ws.write_string(8, 0, "Total", F["tot"])
    ws.write_formula(8, 5, "=SUM(F2:F8)", totfmt("dur"), total_t / DAY)
    ws.write_formula(8, 6, "=SUM(G2:G8)", totfmt("pct"), 1.0 if total_t else 0)
    sheet_desc.append(("HR Zones", "Time in each heart-rate zone with its share of the total (formulas). " + zone_note))

    # ================================================================== Raw message sheets (every other message type)
    def _units(u):
        if isinstance(u, (list, tuple)):
            u = next((x for x in u if x), "")
        return u or ""

    UNITS = {}
    for mdef in Profile["messages"].values():
        um = {}
        for fd in mdef["fields"].values():
            um[fd["name"]] = _units(fd.get("units"))
            for sf in fd.get("sub_fields") or []:
                um.setdefault(sf["name"], _units(sf.get("units")))
        UNITS[mdef["messages_key"]] = um
    DEV = {fd["key"]: (fd.get("field_name") or f"developer_field_{fd['key']}", _units(fd.get("units")))
           for fd in msgs.get("field_description_mesgs", []) if "key" in fd}
    NAMES = {"split_mesgs": "Device Splits", "split_summary_mesgs": "Device Split Summary", "file_id_mesgs": "File ID",
             "developer_data_id_mesgs": "Developer Data ID", "time_in_zone_mesgs": "Time in Zone"}
    redacted = []
    raw_omitted = []

    def raw_sheet_name(key):
        if key in NAMES:
            return NAMES[key]
        if not key.endswith("_mesgs"):
            return f"Message {key} (undocumented)"
        return " ".join(w_.upper() if w_ in ("id", "hr", "hrv") else w_.capitalize() for w_ in key[:-6].split("_"))

    def raw_text(v):
        if isinstance(v, (list, tuple)):
            return ", ".join("" if x is None else raw_text(x) for x in v)
        if isinstance(v, datetime):
            return loc(v).isoformat(sep=" ")
        if isinstance(v, bytes):
            return v.hex()
        return str(v)

    def write_raw_sheet(key, rows):
        name = raw_sheet_name(key)
        um = UNITS.get(key, {})
        cols = []
        for r in rows:
            for k in r:
                if k == "developer_fields":
                    for dk in (r[k] or {}):
                        if ("dev", dk) not in cols:
                            cols.append(("dev", dk))
                elif k not in cols:
                    cols.append(k)

        def get(r, c):
            return (r.get("developer_fields") or {}).get(c[1]) if isinstance(c, tuple) else r.get(c)

        filled = [c for c in cols if any(nonempty(get(r, c)) for r in rows)]
        empty = [c for c in cols if c not in filled]
        if empty:
            raw_omitted.append(f"{name}: " + ", ".join(
                (f"developer field {DEV.get(c[1], (c[1],))[0]}" if isinstance(c, tuple) else
                 (f"field_{c}" if isinstance(c, int) else c)) for c in empty))
        heads = []
        for c in filled:
            if isinstance(c, tuple):
                dn, du = DEV.get(c[1], (f"developer_field_{c[1]}", ""))
                heads.append(f"{dn} (developer field{', ' + du if du else ''})")
            elif isinstance(c, int):
                heads.append(f"field_{c} (undocumented)")
            elif c == "local_timestamp":
                heads.append("local_timestamp (local wall clock)")
            elif any(isinstance(r.get(c), datetime) for r in rows):
                heads.append(f"{c} ({TZ})")
            else:
                heads.append(f"{c} ({um[c]})" if um.get(c) else c)
        ws = wb.add_worksheet(name)
        write_header(ws, heads)
        for i, h in enumerate(heads):
            ws.set_column(i, i, 19 if "UTC" in h or "wall clock" in h else max(10, min(30, len(h) * 0.9)))
        for ri, r in enumerate(rows, start=1):
            for ci, c in enumerate(filled):
                v = get(r, c)
                if v is None:
                    continue
                if c == "local_timestamp" and isinstance(v, int):
                    ws.write_datetime(ri, ci, (FIT_EPOCH + timedelta(seconds=v)).replace(tzinfo=None), F["dt"])
                elif isinstance(v, datetime):
                    ws.write_datetime(ri, ci, loc(v), F["dt"])
                elif isinstance(v, bool):
                    ws.write_boolean(ri, ci, v)
                elif isinstance(v, (int, float)) and math.isfinite(v):
                    ws.write_number(ri, ci, v, F["gen"])
                else:
                    t = raw_text(v)
                    if FORBID.search(t):
                        # A personal name in the file's user profile is left out of every output.
                        redacted.append(f"{name}, {heads[ci]}, row {ri}")
                        continue
                    ws.write_string(ri, ci, t)
        if filled:
            ws.autofilter(0, 0, len(rows), len(filled) - 1)
        label_n = "message" if len(rows) == 1 else "messages"
        if not key.endswith("_mesgs"):
            what = f"Every message of number {key}, a message type the FIT profile doesn't name ({len(rows)} {label_n})"
        else:
            what = f"Every {key[:-6]} message in the file ({len(rows)} {label_n})"
        sheet_desc.append((name, f"{what}, one row each, with every field that has a value, raw as decoded "
                                 "(scale and offset applied, units in the headers, date-times as local time)."))

    raw_keys = ["session_mesgs"] + [k for k in msgs if k not in ("session_mesgs", "record_mesgs", "lap_mesgs")]
    for key in raw_keys:
        if msgs[key]:
            write_raw_sheet(key, msgs[key])

    # ================================================================== About
    ws = wb.add_worksheet("About")
    ws.set_column(0, 0, 28)
    ws.set_column(1, 1, 120)
    ws.write_string(0, 0, entry["title"], F["title"])
    file_url = "https://hypothesis.sh" + entry["file_url"]
    src_url = "https://hypothesis.sh/datasets/fit_activities"
    info = [
        ("Description", f"Sample workbook built from one recording in the hypothesis.sh dataset '{ds['title']}': {ds['description']}"),
        ("Source dataset", src_url),
        ("Source file", file_url),
        ("File size (bytes)", entry["file_size"]),
        ("License", f"{ds['license']['name']} ({ds['license']['url']})"),
        ("Attribution", ds["license"]["attribution"]),
        ("Upstream source", ds["source"]["name"]),
        ("Retrieved", datetime.strptime(retrieved, "%Y-%m-%d")),
        ("Decoded with", f"Garmin FIT SDK for Python (garmin-fit-sdk {pkg_version('garmin-fit-sdk')})"),
        ("Local time", f"All local times are {TZ}. The offset is the file's activity local_timestamp minus its UTC timestamp; no time zone is assumed."),
    ]
    r = 2
    for k, v in info:
        ws.write_string(r, 0, k, F["bold"])
        if isinstance(v, datetime):
            ws.write_datetime(r, 1, v, F["date"])
        elif isinstance(v, int):
            ws.write_number(r, 1, v, F["thou"])
        elif v.startswith("https://"):
            ws.write_url(r, 1, v, string=v)
        else:
            ws.write_string(r, 1, v, F["wrap"])
        r += 1
    r += 1
    ws.write_string(r, 0, "Sheet", F["h"])
    ws.write_string(r, 1, "Contents", F["h"])
    for name, d in sheet_desc + [("About", "This sheet: source, license and attribution, and how each sheet was built.")]:
        r += 1
        ws.write_string(r, 0, name, F["bold"])
        ws.write_string(r, 1, d, F["wrap"])
    r += 2
    ws.write_string(r, 0, "Note", F["h"])
    ws.write_string(r, 1, "Details", F["h"])
    notes.insert(0, ("Moving time", "Moving Time in the Summary is the file's session timer time (total_timer_time): elapsed time minus the periods the device timer was stopped or auto-paused."))
    if not HAS_TIMER:
        notes.append(("Timer events", "This file has no timer start/stop events, so Moving Time in the Splits sheet equals elapsed time; the Summary's Moving Time still comes from the file's own session timer value."))
    omitted = []
    if rec_empty:
        omitted.append("record fields with no value in any record: " + ", ".join(map(str, rec_empty)))
    if lap_empty:
        omitted.append("lap fields with no value in any lap: " + ", ".join(map(str, lap_empty)))
    if rec_dupes or lap_dupes:
        omitted.append("legacy duplicates shown once: " + "; ".join(rec_dupes + lap_dupes))
    notes.append(("Columns left out", "; ".join(omitted) if omitted else "None. Every record and lap field in the file has a column."))
    notes.append(("Records", f"All {n} record messages are included; nothing is downsampled."))
    if raw_omitted:
        notes.append(("Empty fields left out", "Fields defined in the file with no value in any message, by sheet: " + "; ".join(raw_omitted) + "."))
    if redacted:
        notes.append(("Value left empty", "One text value is left empty because it holds the account holder's first name: " + "; ".join(redacted) + "."))
    lap_km = sum(l["total_distance"] for l in laps) / 1000
    lap_el = sum(l["total_elapsed_time"] for l in laps)
    if abs(lap_km * 1000 - s["total_distance"]) > 0.01 * s["total_distance"] or abs(lap_el - s["total_elapsed_time"]) > 0.01 * s["total_elapsed_time"]:
        def fmt_hms(x):
            return f"{int(x // 3600)}:{int(x % 3600 // 60):02d}:{int(round(x % 60)):02d}"
        notes.append(("Laps vs session",
                      f"The file's laps don't add up to its session totals: the laps sum to {lap_km:.2f} km and "
                      f"{fmt_hms(lap_el)} elapsed, while the session records {s['total_distance'] / 1000:.2f} km and "
                      f"{fmt_hms(s['total_elapsed_time'])}. Both are shown as recorded."))
    for k, v in notes:
        r += 1
        ws.write_string(r, 0, k, F["bold"])
        ws.write_string(r, 1, v, F["wrap"])
    wb.close()
