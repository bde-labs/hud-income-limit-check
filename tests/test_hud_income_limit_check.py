"""Tests for hud_income_limit_check. Every workbook is built in memory from invented numbers."""
import io
import json
import unittest
import zipfile
from typing import Dict, List, Optional, Tuple
from xml.sax.saxutils import escape

from hud_income_limit_check.cli import FOOTER, USAGE, main
from hud_income_limit_check.model import MAX_SHOWN
from hud_income_limit_check.xlsx import InputError

TEXT = ["fips", "stusps", "state", "state_name", "hud_area_code", "hud_area_name",
        "county", "County_Name", "county_town_name"]
SIZED = ["%s_%d" % (limit, size) for limit in ("l50", "ELI", "l80") for size in range(1, 9)]

# Six invented areas: (fips this year, fips last year, area name).
AREAS = [
    ("9900199999", "9900199999", "EXAMPLE AREA 1"),
    ("9900299999", "9900299999", "EXAMPLE AREA 2"),
    ("9900399999", "9900399999", "EXAMPLE AREA 3"),
    ("9900499999", "9900499999", "EXAMPLE AREA 4"),
    ("9900500002", "9900500001", "EXAMPLE AREA 5"),
    ("9900699999", "9900699999", "EXAMPLE AREA 6"),
]
# median, l50_1..8, ELI_1..8, l80_1..8. Last year's four-person limits: 40000, 36000, 44000, 40000, 40000, 38000.
PRIOR = [
    [80000, 28000, 32000, 36000, 40000, 43200, 46400, 49600, 52800, 15650, 21150, 26650, 32150, 37650, 43150, 48650, 52800, 44800, 51200, 57600, 64000, 69150, 74250, 79400, 84500],
    [72000, 25200, 28800, 32400, 36000, 38900, 41800, 44650, 47550, 15650, 21150, 26650, 32150, 37650, 41800, 44650, 47550, 40350, 46100, 51850, 57600, 62250, 66850, 71450, 76050],
    [88000, 30800, 35200, 39600, 44000, 47550, 51050, 54600, 58100, 15650, 21150, 26650, 32150, 37650, 43150, 48650, 54150, 49300, 56350, 63400, 70400, 76050, 81700, 87300, 92950],
    [80000, 28000, 32000, 36000, 40000, 43200, 46400, 49600, 52800, 15650, 21150, 26650, 32150, 37650, 43150, 48650, 52800, 44800, 51200, 57600, 64000, 69150, 74250, 79400, 84500],
    [80000, 28000, 32000, 36000, 40000, 43200, 46400, 49600, 52800, 15650, 21150, 26650, 32150, 37650, 43150, 48650, 52800, 44800, 51200, 57600, 64000, 69150, 74250, 79400, 84500],
    [76000, 26600, 30400, 34200, 38000, 41050, 44100, 47150, 50200, 15650, 21150, 26650, 32150, 37650, 43150, 47150, 50200, 42600, 48650, 54750, 60800, 65700, 70550, 75400, 80300],
]
# This year: area 2 is held at the cap, area 3 at the floor, area 4 rose 5 percent, the rest are unchanged.
CURRENT = [
    [80000, 28000, 32000, 36000, 40000, 43200, 46400, 49600, 52800, 15650, 21150, 26650, 32150, 37650, 43150, 48650, 52800, 44800, 51200, 57600, 64000, 69150, 74250, 79400, 84500],
    [90000, 27700, 31650, 35600, 39600, 42750, 45950, 49100, 52300, 15650, 21150, 26650, 32150, 37650, 43150, 48650, 52300, 44350, 50700, 57000, 63350, 68450, 73500, 78550, 83650],
    [80000, 29300, 33450, 37650, 41800, 45200, 48500, 51900, 55200, 15650, 21150, 26650, 32150, 37650, 43150, 48650, 54150, 46850, 53550, 60250, 66900, 72300, 77650, 83000, 88350],
    [84000, 29400, 33600, 37800, 42000, 45400, 48750, 52100, 55450, 15650, 21150, 26650, 32150, 37650, 43150, 48650, 54150, 47050, 53800, 60500, 67200, 72600, 78000, 83350, 88750],
    [80000, 28000, 32000, 36000, 40000, 43200, 46400, 49600, 52800, 15650, 21150, 26650, 32150, 37650, 43150, 48650, 52800, 44800, 51200, 57600, 64000, 69150, 74250, 79400, 84500],
    [76000, 26600, 30400, 34200, 38000, 41050, 44100, 47150, 50200, 15650, 21150, 26650, 32150, 37650, 43150, 47150, 50200, 42600, 48650, 54750, 60800, 65700, 70550, 75400, 80300],
]

Cell = Optional[Tuple[str, str]]


def header(year: int) -> List[str]:
    return TEXT + ["metro", "median%d" % year] + SIZED


def column(name: str) -> int:
    """1-based column number of a column name; 'median' means the median column."""
    names = header(2026)
    return 11 if name == "median" else names.index(name) + 1


def letters(number: int) -> str:
    text = ""
    while number:
        number, rest = divmod(number - 1, 26)
        text = chr(65 + rest) + text
    return text


def grid(year: int, table: List[List[int]], prior: bool = False) -> Dict[int, Dict[int, Cell]]:
    rows: Dict[int, Dict[int, Cell]] = {1: {i: ("s", name) for i, name in enumerate(header(year), start=1)}}
    for number, (area, values) in enumerate(zip(AREAS, table), start=2):
        fips = area[1] if prior else area[0]
        county = "Example County %d" % (number - 1)
        texts = [fips, "EX", "99", "Example State", "EXAMPLE%04d" % (number - 1), area[2],
                 fips[2:5], county, county]
        row: Dict[int, Cell] = {i: ("s", text) for i, text in enumerate(texts, start=1)}
        row[10] = ("n", "1")
        for offset, value in enumerate(values):
            row[11 + offset] = ("n", str(value))
        rows[number] = row
    return rows


def package(rows: Dict[int, Dict[int, Cell]], core: str = "2026-03-09T14:53:17Z",
            parts: Optional[Dict[str, Optional[bytes]]] = None) -> bytes:
    strings: List[str] = []
    index: Dict[str, int] = {}
    xml_rows = []
    for number in sorted(rows):
        cells = []
        for col in sorted(rows[number]):
            cell = rows[number][col]
            if cell is None:
                continue
            kind, text = cell
            ref = "%s%d" % (letters(col), number)
            if kind == "s":
                if text not in index:
                    index[text] = len(strings)
                    strings.append(text)
                cells.append('<c r="%s" t="s"><v>%d</v></c>' % (ref, index[text]))
            elif kind == "n":
                cells.append('<c r="%s"><v>%s</v></c>' % (ref, escape(text)))
            elif kind == "inlineStr":
                cells.append('<c r="%s" t="inlineStr"><is><t>%s</t></is></c>' % (ref, escape(text)))
            else:
                cells.append('<c r="%s" t="%s"><v>%s</v></c>' % (ref, kind, escape(text)))
        xml_rows.append('<row r="%d">%s</row>' % (number, "".join(cells)))
    main_ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    rel_ns = 'xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"'
    content = {
        "[Content_Types].xml": '<?xml version="1.0" encoding="UTF-8"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"/>',
        "_rels/.rels": '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"/>',
        "docProps/core.xml": '<?xml version="1.0" encoding="UTF-8"?><cp:coreProperties xmlns:cp="urn:example:cp" xmlns:dcterms="http://purl.org/dc/terms/"><dcterms:modified>%s</dcterms:modified></cp:coreProperties>' % core,
        "xl/workbook.xml": '<?xml version="1.0" encoding="UTF-8"?><workbook %s %s><sheets><sheet name="Section8-Example" sheetId="1" r:id="rId1"/><sheet name="Field_Descriptions" sheetId="2" r:id="rId2"/></sheets></workbook>' % (main_ns, rel_ns),
        "xl/_rels/workbook.xml.rels": '<?xml version="1.0" encoding="UTF-8"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId2" Type="worksheet" Target="worksheets/sheet2.xml"/><Relationship Id="rId1" Type="worksheet" Target="worksheets/sheet1.xml"/></Relationships>',
        "xl/sharedStrings.xml": '<?xml version="1.0" encoding="UTF-8"?><sst %s>%s</sst>' % (
            main_ns, "".join("<si><t>%s</t></si>" % escape(text) for text in strings)),
        "xl/worksheets/sheet1.xml": '<?xml version="1.0" encoding="UTF-8"?><worksheet %s><sheetData>%s</sheetData></worksheet>' % (
            main_ns, "".join(xml_rows)),
        "xl/worksheets/sheet2.xml": '<?xml version="1.0" encoding="UTF-8"?><worksheet %s><sheetData/></worksheet>' % main_ns,
    }
    data: Dict[str, Optional[bytes]] = {name: text.encode("utf-8") for name, text in content.items()}
    data.update(parts or {})
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as archive:
        for name, body in data.items():
            if body is not None:
                archive.writestr(name, body)
    return buffer.getvalue()


def current(changes: Optional[Dict[Tuple[int, str], Cell]] = None, **options) -> bytes:
    rows = grid(2026, CURRENT)
    for (number, name), cell in (changes or {}).items():
        rows.setdefault(number, {})[column(name)] = cell
    return package(rows, **options)


def prior(changes: Optional[Dict[Tuple[int, str], Cell]] = None, year: int = 2025) -> bytes:
    rows = grid(year, PRIOR, prior=True)
    for (number, name), cell in (changes or {}).items():
        rows.setdefault(number, {})[column(name)] = cell
    return package(rows)


def run(argv: List[str], files: Dict[str, bytes]) -> Tuple[int, str, str]:
    def opener(path: str):
        if path not in files:
            raise InputError(path, "cannot read the file")
        return io.BytesIO(files[path])

    out, err = io.StringIO(), io.StringIO()
    code = main(argv, out, err, opener=opener)
    return code, out.getvalue(), err.getvalue()


def check(argv: List[str], files: Dict[str, bytes]) -> Tuple[int, List[str]]:
    code, out, err = run(argv, files)
    lines = out.splitlines()
    assert err == "", err
    assert lines[-1] == FOOTER, lines[-1]
    return code, lines[:-1]


LAYOUT_26 = 'FY26.xlsx - layout info: sheet "Section8-Example": year 2026 from column median2026; 6 areas'
LAYOUT_25 = 'FY25.xlsx - layout info: sheet "Section8-Example": year 2025 from column median2025; 6 areas'
SIZE_FACTOR = ("FY26.xlsx - size-factor info: %d of 42 very low-income and %d of 42 low-income values differ from "
               "the four-person limit times the size factor, rounded up to $50; the cap and floor can move a value "
               "(see --prior)")
CAP_FLOOR = ("FY26.xlsx - cap-floor info: 5 areas matched by fips and 1 by county code and area name; 96 values "
             "compared with a %s%% cap; at-cap 1 at-floor 1 for the four-person very low-income limit")
CLEAN = [
    LAYOUT_26,
    LAYOUT_25,
    "FY26.xlsx 9900299999 size-factor-differs info: l50_1 27700 (rule 27750), l50_2 31650 (rule 31700), "
    "l50_3 35600 (rule 35650), l50_5 42750 (rule 42800), l50_7 49100 (rule 49150), l80_3 57000 (rule 57050), "
    "l80_7 78550 (rule 78600) differ from the four-person limit times the size factor, rounded up to $50",
    "FY26.xlsx 9900399999 size-factor-differs info: l50_5 45200 (rule 45150), l50_7 51900 (rule 51850) differ "
    "from the four-person limit times the size factor, rounded up to $50",
    SIZE_FACTOR % (7, 2),
    CAP_FLOOR % "10",
    "result errors=0 warnings=0 infos=6",
]


class WorkbookTests(unittest.TestCase):
    def test_clean_files_only_info(self) -> None:
        code, lines = check(["--prior", "FY25.xlsx", "FY26.xlsx"], {"FY26.xlsx": current(), "FY25.xlsx": prior()})
        self.assertEqual(code, 0)
        self.assertEqual(lines, CLEAN)

    def test_without_prior(self) -> None:
        code, lines = check(["FY26.xlsx"], {"FY26.xlsx": current()})
        self.assertEqual(code, 0)
        self.assertEqual(lines, [LAYOUT_26] + CLEAN[2:-2] + ["result errors=0 warnings=0 infos=4"])

    def test_bad_core_properties_and_other_text_cells_still_read(self) -> None:
        changes = {(2, "state_name"): ("inlineStr", "Example State"), (3, "stusps"): ("str", "EX")}
        data = current(changes, core="2024- 2-13T21:10:34Z")
        code, lines = check(["--prior", "FY25.xlsx", "FY26.xlsx"], {"FY26.xlsx": data, "FY25.xlsx": prior()})
        self.assertEqual(code, 0)
        self.assertEqual(lines, CLEAN)
        broken = package(grid(2026, CURRENT), parts={"docProps/core.xml": b"<!DOCTYPE x><broken"})
        self.assertEqual(check(["FY26.xlsx"], {"FY26.xlsx": broken})[0], 0)
        rows = grid(2026, CURRENT)
        sheet = package(rows)
        part = zipfile.ZipFile(io.BytesIO(sheet)).read("xl/worksheets/sheet1.xml")
        with_bom = package(rows, parts={"xl/worksheets/sheet1.xml": b"\xef\xbb\xbf" + part})
        self.assertEqual(check(["FY26.xlsx"], {"FY26.xlsx": with_bom})[1], check(["FY26.xlsx"], {"FY26.xlsx": sheet})[1])

    def test_input_errors(self) -> None:
        base = grid(2026, CURRENT)
        sheet = "xl/worksheets/sheet1.xml"
        cases = [
            (b"PK not really", "the file is not an .xlsx workbook (not a zip package)"),
            (package(base, parts={"xl/workbook.xml": None}), "the workbook has no part xl/workbook.xml"),
            (package(base, parts={sheet: b'<!DOCTYPE worksheet [<!ENTITY a "b">]><worksheet/>'}),
             "part xl/worksheets/sheet1.xml contains <!; DOCTYPE, ENTITY, comment and CDATA sections are not read"),
            (package(base, parts={sheet: b"<worksheet><!-- note --></worksheet>"}),
             "part xl/worksheets/sheet1.xml contains <!; DOCTYPE, ENTITY, comment and CDATA sections are not read"),
            (package(base, parts={sheet: b"<worksheet>\n<sheetData>"}),
             "part xl/worksheets/sheet1.xml is not well-formed XML (line 2)"),
            (package(base, parts={sheet: b"<worksheet>\xff</worksheet>"}),
             "part xl/worksheets/sheet1.xml is not UTF-8"),
            (package(base, parts={"xl/workbook.xml": b"<workbook/>"}), "xl/workbook.xml lists no sheet"),
            (package(base, parts={"xl/_rels/workbook.xml.rels": b"<Relationships/>"}),
             "the first sheet has no relationship in xl/_rels/workbook.xml.rels"),
            (package(base, parts={"xl/_rels/workbook.xml.rels": (
                b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                b'<Relationship Id="rId1" Target="../../outside.xml"/></Relationships>')}),
             "the first sheet's part \"../../outside.xml\" is not a worksheet part this tool reads"),
            (package(base, parts={"xl/sharedStrings.xml": None}),
             'cell A1 names shared string "0", which does not exist'),
            (package({1: {1: ("e", "#N/A")}, 2: {1: ("x", "1")}}), 'cell A2 has the type "x", which this tool does not read'),
            (package({1: {1: ("n", "1")}}, parts={sheet: (
                b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row>'
                b'<c r="a1"><v>1</v></c></row></sheetData></worksheet>')}),
             'a cell in xl/worksheets/sheet1.xml has the reference "a1"'),
            (package({1: {1: ("n", "1")}}, parts={sheet: (
                b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row>'
                b'<c r="B2"><v>1</v></c><c r="B2"><v>2</v></c></row></sheetData></worksheet>')}),
             "cell B2 appears twice"),
            (package({1: {1: ("n", "1")}}, parts={sheet: (
                b'<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheetData><row>'
                b'<c r="B2"/><c r="B2"><v>2</v></c></row></sheetData></worksheet>')}),
             "cell B2 appears twice"),
            (package(base, parts={"xl/workbook.xml": (
                b'<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"><sheets>'
                b'<sheet name="Section8-Example"/></sheets></workbook>'),
                "xl/_rels/workbook.xml.rels": (
                b'<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">'
                b'<Relationship Target="worksheets/sheet1.xml"/></Relationships>')}),
             "the first sheet has no relationship in xl/_rels/workbook.xml.rels"),
        ]
        good = package(base)
        start = good.index(sheet.encode()) + len(sheet)
        damaged = good[:start + 40] + bytes(255 - b for b in good[start + 40:start + 80]) + good[start + 80:]
        cases.extend([
            (b"0" * (32 * 1024 * 1024 + 1), "the file is larger than 32 MB"),
            (package(base, parts={"xl/sharedStrings.xml": b" " * (64 * 1024 * 1024 + 1)}),
             "part xl/sharedStrings.xml is larger than 64 MB"),
            (damaged, "the zip package is damaged (xl/worksheets/sheet1.xml)"),
        ])
        for data, message in cases:
            with self.subTest(message=message):
                code, out, err = run(["FY26.xlsx"], {"FY26.xlsx": data})
                self.assertEqual((code, out, err), (2, "", "FY26.xlsx: input error: %s\n" % message))
        code, out, err = run(["--prior", "missing.xlsx", "FY26.xlsx"], {"FY26.xlsx": current()})
        self.assertEqual((code, out, err), (2, "", "missing.xlsx: input error: cannot read the file\n"))


class LayoutTests(unittest.TestCase):
    def test_header_problem_stops(self) -> None:
        cases = [
            ({(1, "l50_3"): ("s", "L50_3")}, 'row 1 column N is "L50_3"; expected l50_3'),
            ({(1, "median"): ("s", "median")}, 'row 1 column K is "median"; expected median<year>'),
            ({(1, "ELI_8"): None}, "row 1 column AA is empty; expected ELI_8"),
            ({(1, "fips"): ("n", "fips")}, "row 1 column A is not a text cell; expected fips"),
        ]
        for changes, message in cases:
            with self.subTest(message=message):
                code, lines = check(["--prior", "FY25.xlsx", "FY26.xlsx"],
                                    {"FY26.xlsx": current(changes), "FY25.xlsx": prior()})
                self.assertEqual(code, 1)
                self.assertEqual(lines, ["FY26.xlsx - layout error: " + message, LAYOUT_25,
                                         "result errors=1 warnings=0 infos=1"])
        rows = grid(2026, CURRENT)
        rows[1][36] = ("s", "notes")
        code, lines = check(["FY26.xlsx"], {"FY26.xlsx": package(rows)})
        self.assertEqual(lines, ['FY26.xlsx - layout error: row 1 column AJ holds "notes"; only 35 columns are expected',
                                 "result errors=1 warnings=0 infos=0"])

    def test_numeric_fips(self) -> None:
        code, lines = check(["FY26.xlsx"], {"FY26.xlsx": current({(2, "fips"): ("n", "900199999")})})
        self.assertEqual(code, 1)
        self.assertEqual(lines[0], 'FY26.xlsx row-2 layout error: row 2: fips is stored as a number ("900199999"), '
                                   'not as text; a leading zero may be lost')
        self.assertEqual(lines[1], LAYOUT_26)
        self.assertEqual(lines[-1], "result errors=1 warnings=0 infos=4")

    def test_row_layout_problems(self) -> None:
        rows = grid(2026, CURRENT)
        rows[2][column("fips")] = ("s", "990019999")
        rows[3][column("fips")] = ("s", "9900199999")
        rows[4][column("county")] = ("s", "004")
        rows[5][column("County_Name")] = None
        rows[5][column("l50_2")] = ("n", "33600.5")
        rows[6][column("l80_1")] = ("s", "44800")
        rows[6][column("metro")] = ("b", "1")
        rows[6][column("stusps")] = ("e", "#N/A")
        rows[7][36] = ("n", "1")
        rows[9] = dict(rows[7])
        rows[9][column("fips")] = ("s", "9900799999")
        rows[9][column("county")] = ("s", "007")
        del rows[9][36]
        code, lines = check(["FY26.xlsx"], {"FY26.xlsx": package(rows)})
        self.assertEqual(code, 1)
        self.assertEqual(lines, [
            'FY26.xlsx row-2 layout error: row 2: fips "990019999" is not 10 digits',
            'FY26.xlsx 9900199999 layout error: row 3: fips 9900199999 starts with 99001, but state and county give "99002"',
            'FY26.xlsx 9900399999 layout error: row 4: fips 9900399999 starts with 99003, but state and county give "99004"',
            "FY26.xlsx 9900499999 layout error: row 5: County_Name is empty",
            'FY26.xlsx 9900499999 layout error: row 5: l50_2 "33600.5" is not a whole number',
            "FY26.xlsx 9900500002 layout error: row 6: stusps is not a text cell",
            "FY26.xlsx 9900500002 layout error: row 6: metro is not a number cell",
            "FY26.xlsx 9900500002 layout error: row 6: l80_1 is not a number cell",
            "FY26.xlsx 9900699999 layout error: row 7: column AJ holds a value; only 35 columns are expected",
            "FY26.xlsx row-8 layout error: row 8: the row is empty",
            'FY26.xlsx - layout info: sheet "Section8-Example": year 2026 from column median2026; 7 areas',
            SIZE_FACTOR.replace("42", "7") % (0, 0),
            "result errors=10 warnings=0 infos=2",
        ])
        dup = grid(2026, CURRENT)
        dup[3] = dict(dup[2])
        code, lines = check(["FY26.xlsx"], {"FY26.xlsx": package(dup)})
        self.assertEqual(lines[0], "FY26.xlsx 9900199999 layout error: row 3: fips 9900199999 also appears on row 2")

    def test_no_area_rows(self) -> None:
        code, lines = check(["FY26.xlsx"], {"FY26.xlsx": package({1: grid(2026, CURRENT)[1]})})
        self.assertEqual(code, 1)
        self.assertEqual(lines, ["FY26.xlsx - layout error: the sheet has no area rows", "result errors=1 warnings=0 infos=0"])

    def test_integral_numeric_spellings_accepted(self) -> None:
        changes: Dict[Tuple[int, str], Cell] = {
            (2, "metro"): ("n", "1.0"),
            (2, "median"): ("n", "8E4"),
            (2, "l50_4"): ("n", "40000.0"),
            (3, "l50_4"): ("n", "3.96E+4"),
            (4, "l50_4"): ("n", "418000E-1"),
            (5, "l50_4"): ("n", "42000.0000000000000000000000000000000"),
        }
        code, lines = check(["--prior", "FY25.xlsx", "FY26.xlsx"],
                            {"FY26.xlsx": current(changes), "FY25.xlsx": prior()})
        self.assertEqual(code, 0)
        self.assertEqual(lines, CLEAN)

    def test_non_integral_or_out_of_range_numeric_spellings_rejected(self) -> None:
        for bad in ("40000.5", "-40000", "-0", "-0.0", "-0E2", "NaN", "Infinity", "1E9", "1E999999999",
                    "1E-999999999", "40_000", "40000.0000000000000000000000000000001"):
            with self.subTest(bad=bad):
                code, lines = check(["FY26.xlsx"], {"FY26.xlsx": current({(2, "l50_4"): ("n", bad)})})
                self.assertEqual(code, 1)
                self.assertEqual(lines[0], 'FY26.xlsx 9900199999 layout error: row 2: l50_4 %s is not a whole number' % json.dumps(bad[:40]))


class RowTests(unittest.TestCase):
    def errors(self, changes: Dict[Tuple[int, str], Cell], check_id: str) -> List[str]:
        code, lines = check(["FY26.xlsx"], {"FY26.xlsx": current(changes)})
        self.assertEqual(code, 1)
        return [line for line in lines if " %s error: " % check_id in line]

    def test_median_100(self) -> None:
        self.assertEqual(self.errors({(4, "median"): ("n", "84050")}, "median-100"),
                         ["FY26.xlsx 9900399999 median-100 error: median2026 84050 is not a multiple of 100"])

    def test_step_50(self) -> None:
        changes = {(2, "l50_2"): ("n", "32010"), (3, "l80_4"): ("n", "63360")}
        code, lines = check(["FY26.xlsx"], {"FY26.xlsx": current(changes)})
        self.assertEqual(code, 1)
        self.assertEqual(lines, [
            LAYOUT_26,
            "FY26.xlsx 9900199999 step-50 error: l50_2 32010 is not a multiple of 50",
            "FY26.xlsx 9900299999 step-50 error: l80_4 63360 is not a multiple of 50",
            "FY26.xlsx 9900199999 size-factor-differs info: l50_2 32010 (rule 32000) differ from the four-person "
            "limit times the size factor, rounded up to $50",
            "FY26.xlsx 9900299999 size-factor-differs info: l50_1 27700 (rule 27750), l50_2 31650 (rule 31700), "
            "l50_3 35600 (rule 35650), l50_5 42750 (rule 42800), l50_7 49100 (rule 49150), l80_1 44350 (rule 44400), "
            "l80_3 57000 (rule 57050), l80_7 78550 (rule 78600) differ from the four-person limit times the size "
            "factor, rounded up to $50",
            CLEAN[3],
            SIZE_FACTOR % (8, 3),
            "result errors=2 warnings=0 infos=5",
        ])

    def test_order(self) -> None:
        changes = {(2, "l50_5"): ("n", "39950"), (3, "ELI_3"): ("n", "21100"), (5, "l80_6"): ("n", "72600"),
                   (6, "ELI_2"): ("n", "15650")}
        self.assertEqual(self.errors(changes, "order"), [
            "FY26.xlsx 9900199999 order error: l50_5 39950 is not above l50_4 40000",
            "FY26.xlsx 9900299999 order error: ELI_3 21100 is below ELI_2 21150",
            "FY26.xlsx 9900499999 order error: l80_6 72600 is not above l80_5 72600",
        ])

    def test_eli_over(self) -> None:
        self.assertEqual(self.errors({(7, "ELI_7"): ("n", "47200")}, "eli-over"),
                         ["FY26.xlsx 9900699999 eli-over error: ELI_7 47200 is above l50_7 47150"])


class CapFloorTests(unittest.TestCase):
    def cap_floor(self, changes: Dict[Tuple[int, str], Cell], prior_changes=None, extra: Optional[List[str]] = None,
                  year: int = 2025) -> Tuple[int, List[str]]:
        argv = (extra or []) + ["--prior", "FY25.xlsx", "FY26.xlsx"]
        return check(argv, {"FY26.xlsx": current(changes), "FY25.xlsx": prior(prior_changes, year)})

    def test_cap_exceeded(self) -> None:
        code, lines = self.cap_floor({(3, "l50_2"): ("n", "31700")})
        self.assertEqual(code, 1)
        self.assertIn("FY26.xlsx 9900299999 cap-floor error: l50_2 is 31700; the rule gives 31650 "
                      "(the cap: last year's 28800 times 1.1, rounded down to $50)", lines)
        self.assertEqual(lines[-1], "result errors=1 warnings=0 infos=6")

    def test_floor_missed(self) -> None:
        code, lines = self.cap_floor({(4, "l50_7"): ("n", "51850")})
        self.assertEqual(code, 1)
        self.assertIn("FY26.xlsx 9900399999 cap-floor error: l50_7 is 51850; the rule gives 51900 "
                      "(the floor: last year's 54600 times 0.95, rounded up to $50)", lines)
        self.assertEqual(lines[-1], "result errors=1 warnings=0 infos=6")

    def test_reason_when_bounds_meet(self) -> None:
        cases = [
            ((4, "l50_6"), "48450", "FY26.xlsx 9900399999 cap-floor error: l50_6 is 48450; the rule gives 48500 "
                                    "(1.16 times the four-person 41800, rounded up to $50)"),
            ((3, "l50_6"), "46000", "FY26.xlsx 9900299999 cap-floor error: l50_6 is 46000; the rule gives 45950 "
                                    "(1.16 times the four-person 39600, rounded up to $50)"),
        ]
        for place, value, line in cases:
            with self.subTest(line=line):
                code, lines = self.cap_floor({place: ("n", value)})
                self.assertEqual(code, 1)
                self.assertEqual([found for found in lines if " cap-floor error: " in found], [line])

    def test_size_factor_missed(self) -> None:
        code, lines = self.cap_floor({(5, "l80_3"): ("n", "60550")})
        self.assertEqual(code, 1)
        self.assertIn("FY26.xlsx 9900499999 cap-floor error: l80_3 is 60550; the rule gives 60500 "
                      "(0.90 times the four-person 67200, rounded up to $50)", lines)
        self.assertIn("FY26.xlsx 9900499999 size-factor-differs info: l80_3 60550 (rule 60500) differ from the "
                      "four-person limit times the size factor, rounded up to $50", lines)
        self.assertEqual(lines[-1], "result errors=1 warnings=0 infos=7")

    def test_unmatched_area(self) -> None:
        code, lines = self.cap_floor({}, {(7, "hud_area_name"): ("s", "EXAMPLE AREA 7"),
                                          (7, "fips"): ("s", "9900699998")})
        self.assertEqual(code, 0)
        self.assertEqual(lines[-4:], [
            'FY26.xlsx 9900699999 unmatched-area warning: no area in the prior workbook has this fips or county code '
            '99006 with area name "EXAMPLE AREA 6"',
            'FY25.xlsx 9900699998 unmatched-area warning: no area in the workbook has this fips or county code '
            '99006 with area name "EXAMPLE AREA 7"',
            "FY26.xlsx - cap-floor info: 4 areas matched by fips and 1 by county code and area name; 80 values "
            "compared with a 10% cap; at-cap 1 at-floor 1 for the four-person very low-income limit",
            "result errors=0 warnings=2 infos=6",
        ])

    def test_county_and_name_must_be_unique(self) -> None:
        rows = grid(2026, CURRENT)
        rows[8] = dict(rows[6])
        rows[8][column("fips")] = ("s", "9900500003")
        code, lines = check(["--prior", "FY25.xlsx", "FY26.xlsx"], {"FY26.xlsx": package(rows), "FY25.xlsx": prior()})
        self.assertEqual(code, 0)
        warnings = [line for line in lines if "unmatched-area" in line]
        self.assertEqual(warnings, [
            'FY26.xlsx 9900500002 unmatched-area warning: no area in the prior workbook has this fips or county code '
            '99005 with area name "EXAMPLE AREA 5"',
            'FY26.xlsx 9900500003 unmatched-area warning: no area in the prior workbook has this fips or county code '
            '99005 with area name "EXAMPLE AREA 5"',
            'FY25.xlsx 9900500001 unmatched-area warning: no area in the workbook has this fips or county code '
            '99005 with area name "EXAMPLE AREA 5"',
        ])

    def test_prior_year_warning(self) -> None:
        code, lines = self.cap_floor({}, year=2024)
        self.assertEqual(code, 0)
        self.assertIn("FY25.xlsx - prior-year warning: the prior workbook is for 2024; expected 2025", lines)

    def test_cap_percent(self) -> None:
        code, lines = self.cap_floor({}, extra=["--cap-percent", "9.5"])
        self.assertEqual(code, 1)
        errors = [line for line in lines if " cap-floor error: " in line]
        self.assertEqual(errors[0], "FY26.xlsx 9900299999 cap-floor error: l50_1 is 27700; the rule gives 27550 "
                                    "(the cap: last year's 25200 times 1.095, rounded down to $50)")
        self.assertIn(CAP_FLOOR.replace("at-cap 1", "at-cap 0") % "9.5", lines)

    def test_prior_layout_error_skips_cap_floor(self) -> None:
        code, lines = self.cap_floor({}, {(1, "l80_8"): ("s", "l80_9")})
        self.assertEqual(code, 1)
        self.assertEqual(lines[:2], [LAYOUT_26, 'FY25.xlsx - layout error: row 1 column AI is "l80_9"; expected l80_8'])
        self.assertFalse([line for line in lines if "cap-floor" in line])


class CliTests(unittest.TestCase):
    def test_usage_errors(self) -> None:
        cases = [
            ([], "a workbook file is required"),
            (["--json", "--json", "a"], "--json given twice"),
            (["--prior", "a", "--prior", "b", "c"], "--prior given twice"),
            (["--prior", "a", "--cap-percent", "9", "--cap-percent", "9", "c"], "--cap-percent given twice"),
            (["a", "--prior"], "--prior needs a value"),
            (["a", "--cap-percent"], "--cap-percent needs a value"),
            (["a", "b"], 'unexpected argument "b"'),
            (["-x", "a"], 'unexpected argument "-x"'),
            (["--prior", "b", "--cap-percent", "0", "a"],
             '--cap-percent "0" is not a number above 0 and below 100 with at most 4 decimals'),
            (["--prior", "b", "--cap-percent", "100", "a"],
             '--cap-percent "100" is not a number above 0 and below 100 with at most 4 decimals'),
            (["--prior", "b", "--cap-percent", "9.12345", "a"],
             '--cap-percent "9.12345" is not a number above 0 and below 100 with at most 4 decimals'),
            (["--cap-percent", "9.23", "a"], "--cap-percent needs --prior"),
        ]
        for argv, problem in cases:
            with self.subTest(argv=argv):
                self.assertEqual(run(argv, {}), (2, "", "error: %s\n%s\n" % (problem, USAGE)))

    def test_not_shown_cap(self) -> None:
        rows = grid(2026, CURRENT)
        for number in range(2, 8):
            for name in ("l50_1", "l50_2"):
                rows[number][column(name)] = ("n", str(int(rows[number][column(name)][1]) + 10))
        code, lines = check(["FY26.xlsx"], {"FY26.xlsx": package(rows)})
        self.assertEqual(code, 1)
        step = [line for line in lines if " step-50 " in line]
        self.assertEqual(len(step), MAX_SHOWN + 1)
        self.assertEqual(step[-1], "FY26.xlsx - step-50 error: 2 more not shown")
        self.assertEqual(lines[-1], "result errors=12 warnings=0 infos=8")

    def test_json_output(self) -> None:
        code, out, err = run(["--json", "--prior", "FY25.xlsx", "FY26.xlsx"],
                             {"FY26.xlsx": current({(3, "l50_2"): ("n", "31700")}), "FY25.xlsx": prior()})
        self.assertEqual((code, err), (1, ""))
        data = json.loads(out)
        self.assertEqual(list(data), ["files", "findings", "not_shown", "errors", "warnings", "infos", "not_checked"])
        self.assertEqual(data["files"], {"workbook": "FY26.xlsx", "prior": "FY25.xlsx"})
        self.assertEqual(data["findings"][0], {"file": "FY26.xlsx", "place": "-", "check": "layout", "severity": "info",
                                               "message": LAYOUT_26.split("info: ", 1)[1]})
        self.assertEqual((data["errors"], data["warnings"], data["infos"]), (1, 0, 6))
        self.assertEqual(data["not_shown"], [])
        self.assertEqual(data["not_checked"], FOOTER)
        self.assertTrue(out.endswith("}\n"))


if __name__ == "__main__":
    unittest.main()
