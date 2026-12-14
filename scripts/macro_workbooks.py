"""The workbooks again as macro-enabled .xlsm files, each with a small VBA project about its own data.

Each .xlsm is written by the same builder as its .xlsx (periodic.py or fit.py), so its sheets, cells, formats and
document properties are the same. The builder is run with a Workbook subclass whose close() first gives every
sheet a code name and adds the vbaProject.bin that vba.py writes. Nothing in periodic.py or fit.py changes.

The VBA project has one document module per sheet and for the workbook (only their Attribute lines and Option
Explicit, plus one helper in ThisWorkbook), one standard module and one class module. The code only reads cells
and returns values. No module has an event handler, so nothing runs when the file opens. There is no file,
network or shell access.
"""
import contextlib
import io
import re
import types
import uuid

import fit
import periodic
import vba

# Project IDs are name-based UUIDs (RFC 9562 version 5), so they are the same in every build.
ID_NAMESPACE = uuid.UUID("6ba7b812-9dad-11d1-80b4-00c04fd430c8")   # the RFC's OID namespace


def project_id(did):
    return "{" + str(uuid.uuid5(ID_NAMESPACE, f"sample-files/xlsm/{did}")).upper() + "}"


def code_names(sheet_names):
    """A VBA code name per sheet: "sh" and the sheet name's letters and digits in CamelCase, at most 31
    characters, made unique with a number. "HR Zones" -> shHRZones, "Message 22 (undocumented)" ->
    shMessage22Undocumented."""
    out, taken = [], {"thisworkbook"}
    for name in sheet_names:
        words = re.findall(r"[A-Za-z0-9]+", name)
        base = ("sh" + "".join(w[0].upper() + w[1:] for w in words))[:31]
        code, n = base, 2
        while code.lower() in taken:
            code = f"{base[:31 - len(str(n))]}{n}"
            n += 1
        taken.add(code.lower())
        out.append(code)
    return out


def lines(*text):
    return "".join(t + "\r\n" for t in text)


THIS_WORKBOOK = lines(
    "Option Explicit",
    "",
    "' The workbook's sheet names in tab order, separated by commas.",
    "Public Function SheetNames() As String",
    "    Dim ws As Worksheet",
    "    Dim names As String",
    "    For Each ws In Me.Worksheets",
    "        If Len(names) > 0 Then names = names & \", \"",
    "        names = names & ws.Name",
    "    Next ws",
    "    SheetNames = names",
    "End Function")

FIND_COLUMN = (
    "' The column whose header (row 1) is exactly `header`. Columns are found by name, so the code",
    "' keeps working if columns are added or moved.",
    "Public Function FindColumn(ByVal sheet As Worksheet, ByVal header As String) As Long",
    "    Dim found As Range",
    "    Set found = sheet.Rows(1).Find(What:=header, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=False)",
    "    If found Is Nothing Then",
    "        Err.Raise vbObjectError + 513, \"FindColumn\", \"No column headed \" & header & \" on \" & sheet.Name",
    "    End If",
    "    FindColumn = found.Column",
    "End Function")

PERIODIC_MODULE = lines(
    "Option Explicit",
    "",
    "' Lookups over the Elements sheet: one row per element, in atomic-number order, under a header row.",
    "",
    *FIND_COLUMN,
    "",
    "' The cells of one Elements column below the header row.",
    "Private Function DataCells(ByVal header As String) As Range",
    "    Dim col As Long",
    "    col = FindColumn(shElements, header)",
    "    Set DataCells = shElements.Range(shElements.Cells(2, col), shElements.Cells(shElements.Rows.Count, col))",
    "End Function",
    "",
    "' The Elements row of a symbol such as \"Fe\" (case-sensitive), or 0 if there is none. The header row is",
    "' not searched, so the word \"Symbol\" itself is not found.",
    "Private Function RowOfSymbol(ByVal symbol As String) As Long",
    "    Dim found As Range",
    "    Set found = DataCells(\"Symbol\").Find(What:=symbol, LookIn:=xlValues, LookAt:=xlWhole, MatchCase:=True)",
    "    If Not found Is Nothing Then RowOfSymbol = found.Row",
    "End Function",
    "",
    "' The element's name, for example ElementName(\"Fe\") = \"Iron\"; #N/A for an unknown symbol.",
    "Public Function ElementName(ByVal symbol As String) As Variant",
    "    Dim r As Long",
    "    r = RowOfSymbol(symbol)",
    "    If r = 0 Then",
    "        ElementName = CVErr(xlErrNA)",
    "    Else",
    "        ElementName = shElements.Cells(r, FindColumn(shElements, \"Name\")).Value",
    "    End If",
    "End Function",
    "",
    "' Standard atomic weight in u, for example AtomicWeightOf(\"Fe\") = 55.845; #N/A when unknown.",
    "Public Function AtomicWeightOf(ByVal symbol As String) As Variant",
    "    Dim r As Long",
    "    r = RowOfSymbol(symbol)",
    "    If r = 0 Then",
    "        AtomicWeightOf = CVErr(xlErrNA)",
    "    ElseIf IsEmpty(shElements.Cells(r, FindColumn(shElements, \"Atomic Weight (u)\")).Value) Then",
    "        AtomicWeightOf = CVErr(xlErrNA)",
    "    Else",
    "        AtomicWeightOf = shElements.Cells(r, FindColumn(shElements, \"Atomic Weight (u)\")).Value",
    "    End If",
    "End Function",
    "",
    "' How many elements are in a block (\"s\", \"p\", \"d\" or \"f\").",
    "Public Function CountInBlock(ByVal block As String) As Long",
    "    CountInBlock = Application.WorksheetFunction.CountIf(DataCells(\"Block\"), block)",
    "End Function",
    "",
    "' The element with an atomic number from 1 to 118. Row 1 is the header, so element n is on row n + 1.",
    "Public Function ElementAt(ByVal atomicNumber As Long) As clsElement",
    "    Dim e As New clsElement",
    "    e.LoadFromRow shElements, atomicNumber + 1",
    "    Set ElementAt = e",
    "End Function",
    "",
    "' A one-line description, for example ElementSummary(26) = \"Iron (Fe), atomic number 26, d-block, 55.845 u\".",
    "Public Function ElementSummary(ByVal atomicNumber As Long) As String",
    "    ElementSummary = ElementAt(atomicNumber).Describe()",
    "End Function")

PERIODIC_CLASS = lines(
    "Option Explicit",
    "",
    "' One element, read from a row of the Elements sheet.",
    "Public AtomicNumber As Long",
    "Public Symbol As String",
    "Public FullName As String",
    "Public Block As String",
    "Public AtomicWeight As Variant",
    "",
    "Public Sub LoadFromRow(ByVal sheet As Worksheet, ByVal r As Long)",
    "    AtomicNumber = sheet.Cells(r, FindColumn(sheet, \"Atomic Number\")).Value",
    "    Symbol = sheet.Cells(r, FindColumn(sheet, \"Symbol\")).Value",
    "    FullName = sheet.Cells(r, FindColumn(sheet, \"Name\")).Value",
    "    Block = sheet.Cells(r, FindColumn(sheet, \"Block\")).Value",
    "    AtomicWeight = sheet.Cells(r, FindColumn(sheet, \"Atomic Weight (u)\")).Value",
    "End Sub",
    "",
    "Public Function Describe() As String",
    "    Dim s As String",
    "    s = FullName & \" (\" & Symbol & \"), atomic number \" & AtomicNumber & \", \" & Block & \"-block\"",
    "    If Not IsEmpty(AtomicWeight) Then s = s & \", \" & Format(AtomicWeight, \"0.000\") & \" u\"",
    "    Describe = s",
    "End Function")

FIT_MODULE = lines(
    "Option Explicit",
    "",
    "' Unit conversions and lap summaries for an activity recording. Speeds are in km/h and",
    "' distances in km, as on the Laps sheet.",
    "",
    "Public Const KM_PER_MILE As Double = 1.609344",
    "",
    *FIND_COLUMN,
    "",
    "Public Function KmToMiles(ByVal km As Double) As Double",
    "    KmToMiles = km / KM_PER_MILE",
    "End Function",
    "",
    "Public Function MetersPerSecondToKmh(ByVal metersPerSecond As Double) As Double",
    "    MetersPerSecondToKmh = metersPerSecond * 3.6",
    "End Function",
    "",
    "' Pace in minutes per km for a speed in km/h, as a fraction of a day for a [m]:ss number format.",
    "Public Function PacePerKm(ByVal kmh As Double) As Variant",
    "    If kmh <= 0 Then",
    "        PacePerKm = CVErr(xlErrDiv0)",
    "    Else",
    "        PacePerKm = (60# / kmh) / 1440#",
    "    End If",
    "End Function",
    "",
    "' Pace in minutes per mile for a speed in km/h, in the same form.",
    "Public Function PacePerMile(ByVal kmh As Double) As Variant",
    "    If kmh <= 0 Then",
    "        PacePerMile = CVErr(xlErrDiv0)",
    "    Else",
    "        PacePerMile = (60# * KM_PER_MILE / kmh) / 1440#",
    "    End If",
    "End Function",
    "",
    "' The number of laps: the numbered rows under the Laps header, not counting the Total row.",
    "Public Function LapCount() As Long",
    "    Dim r As Long",
    "    r = 2",
    "    Do While Not IsEmpty(shLaps.Cells(r, 1).Value) And IsNumeric(shLaps.Cells(r, 1).Value)",
    "        r = r + 1",
    "    Loop",
    "    LapCount = r - 2",
    "End Function",
    "",
    "Public Function LapAt(ByVal lapNumber As Long) As clsLap",
    "    Dim lap As New clsLap",
    "    lap.LoadFromRow shLaps, lapNumber + 1",
    "    Set LapAt = lap",
    "End Function",
    "",
    "' The lap count, the total distance and the fastest lap by average speed, as one line of text.",
    "Public Function LapSummary() As String",
    "    Dim i As Long, n As Long, km As Double",
    "    Dim lap As clsLap, fastest As clsLap",
    "    n = LapCount()",
    "    For i = 1 To n",
    "        Set lap = LapAt(i)",
    "        km = km + lap.DistanceKm",
    "        If fastest Is Nothing Then",
    "            Set fastest = lap",
    "        ElseIf lap.AvgSpeedKmh > fastest.AvgSpeedKmh Then",
    "            Set fastest = lap",
    "        End If",
    "    Next i",
    "    LapSummary = n & \" laps, \" & Format(km, \"0.00\") & \" km\"",
    "    If Not fastest Is Nothing Then",
    "        LapSummary = LapSummary & \"; fastest is lap \" & fastest.Number & \" at \" & _",
    "            Format(fastest.AvgSpeedKmh, \"0.0\") & \" km/h\"",
    "    End If",
    "End Function")

RUNS_FUNCTION = lines(
    "",
    "' The total vertical drop of the ski runs on the Runs sheet, in metres.",
    "Public Function TotalVerticalDrop() As Double",
    "    Dim r As Long, col As Long, total As Double",
    "    col = FindColumn(shRuns, \"Vertical Drop (m)\")",
    "    r = 2",
    "    Do While Not IsEmpty(shRuns.Cells(r, 1).Value) And IsNumeric(shRuns.Cells(r, 1).Value)",
    "        total = total + shRuns.Cells(r, col).Value",
    "        r = r + 1",
    "    Loop",
    "    TotalVerticalDrop = total",
    "End Function")

FIT_CLASS = lines(
    "Option Explicit",
    "",
    "' One lap, read from a row of the Laps sheet.",
    "Public Number As Long",
    "Public DistanceKm As Double",
    "Public AvgSpeedKmh As Double",
    "Public TimerTime As Double",
    "",
    "Public Sub LoadFromRow(ByVal sheet As Worksheet, ByVal r As Long)",
    "    Number = sheet.Cells(r, FindColumn(sheet, \"Lap #\")).Value",
    "    DistanceKm = sheet.Cells(r, FindColumn(sheet, \"Distance (km)\")).Value",
    "    AvgSpeedKmh = sheet.Cells(r, FindColumn(sheet, \"Avg Speed (km/h)\")).Value",
    "    TimerTime = sheet.Cells(r, FindColumn(sheet, \"Timer Time (h:mm:ss)\")).Value",
    "End Sub",
    "",
    "Public Function DistanceMiles() As Double",
    "    DistanceMiles = KmToMiles(DistanceKm)",
    "End Function",
    "",
    "' Average pace over the lap's moving time, as a fraction of a day per km.",
    "Public Function Pace() As Variant",
    "    Pace = PacePerKm(AvgSpeedKmh)",
    "End Function")


def module(name, kind, body, base=None):
    return vba.Module(name, kind, vba.attribute_lines(name, kind, base) + body)


def project(did, sheet_names):
    """The VBA project of a dataset's .xlsm, given the workbook's sheet names in order: ThisWorkbook, a
    document module per sheet, then the standard and class modules."""
    mods = [module("ThisWorkbook", vba.DOCUMENT, THIS_WORKBOOK, vba.WORKBOOK_BASE)]
    mods += [module(code, vba.DOCUMENT, lines("Option Explicit"), vba.WORKSHEET_BASE)
             for code in code_names(sheet_names)]
    if did == "periodic-table":
        mods += [module("modElements", vba.STANDARD, PERIODIC_MODULE),
                 module("clsElement", vba.CLASS, PERIODIC_CLASS)]
    else:
        body = FIT_MODULE + (RUNS_FUNCTION if "Runs" in sheet_names else "")
        mods += [module("modActivity", vba.STANDARD, body), module("clsLap", vba.CLASS, FIT_CLASS)]
    return vba.Project(project_id(did), tuple(mods))


@contextlib.contextmanager
def macro_enabled(builder, did):
    """Run `builder` (the periodic or fit module) with a Workbook whose close() adds the VBA project."""
    real = builder.xlsxwriter

    class MacroWorkbook(real.Workbook):
        def close(self):
            sheets = self.worksheets()
            names = [ws.get_name() for ws in sheets]
            self.add_vba_project(io.BytesIO(vba.vba_project_bin(project(did, names))), is_stream=True)
            self.set_vba_name("ThisWorkbook")
            for ws, code in zip(sheets, code_names(names)):
                ws.set_vba_name(code)
            return super().close()

    builder.xlsxwriter = types.SimpleNamespace(Workbook=MacroWorkbook)
    try:
        yield
    finally:
        builder.xlsxwriter = real


def build_periodic(src, out, retrieved):
    with macro_enabled(periodic, "periodic-table"):
        periodic.build(src, out, retrieved)


def build_fit(index_path, fid, fit_path, out, retrieved):
    with macro_enabled(fit, fid):
        fit.build(index_path, fid, fit_path, out, retrieved)
