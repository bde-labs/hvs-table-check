"""Tests for hvs_table_check. Every workbook is made up and built in memory."""
import io
import json
import unittest
import zipfile
from typing import Dict, List, Optional, Sequence, Tuple
from xml.sax.saxutils import escape

from hvs_table_check.cli import FOOTER, USAGE, InputError, main

LEADERS = (
    "All housing units\u2026\u2026\u2026\u2026\u2026", "..Vacant\u2026\u2026\u2026\u2026\u2026..", "\u2026.Year-round vacant\u2026\u2026\u2026.",
    "\u2026...For rent\u2026\u2026\u2026\u2026..", "\u2026...For sale only\u2026\u2026\u2026\u2026", "\u2026...Rented or sold\u2026\u2026\u2026\u2026",
    "\u2026...Held off market\u2026\u2026\u2026\u2026.", "\u2026\u2026...Occ'l use\u2026\u2026\u2026\u2026\u2026.", "\u2026\u2026...URE\u2026\u2026\u2026\u2026\u2026",
    "\u2026\u2026...Other\u2026\u2026\u2026\u2026\u2026", "\u2026.Seasonal\u2026\u2026\u2026\u2026\u2026.", "..Total occupied\u2026\u2026\u2026\u2026\u2026.",
    "\u2026.Owner\u2026\u2026\u2026\u2026\u2026..", "\u2026.Renter\u2026\u2026\u2026\u2026\u2026\u2026",
)
QTRS = ("1st Qtr", "2nd Qtr", "3rd Qtr", "4th Qtr")

Cells = Dict[Tuple[int, int], object]


def column(owner: int, renter: int, for_rent: int, for_sale: int, rented_sold: int,
           occl: int, ure: int, other: int, seasonal: int) -> List[int]:
    """The 14 counts of one quarter, in label order, with every identity exact."""
    held = occl + ure + other
    year_round = for_rent + for_sale + rented_sold + held
    vacant = year_round + seasonal
    occupied = owner + renter
    return [vacant + occupied, vacant, year_round, for_rent, for_sale, rented_sold, held,
            occl, ure, other, seasonal, occupied, owner, renter]


def letters(col: int) -> str:
    return "ABCDEFGH"[col - 1]


def xlsx(cells: Cells, merges: Sequence[str] = (), edit: Tuple[str, str] = ("", "")) -> bytes:
    """A minimal workbook: str goes to sharedStrings; int and ("n", text) become number cells.
    edit replaces one piece of the sheet XML before it is zipped."""
    strings: List[str] = []
    rows: Dict[int, List[str]] = {}
    for (r, c), value in sorted(cells.items()):
        ref = letters(c) + str(r)
        if isinstance(value, tuple):  # ("n", "65.1") forces a number cell with that text
            xml = '<c r="{}"><v>{}</v></c>'.format(ref, value[1])
        elif isinstance(value, int):
            xml = '<c r="{}"><v>{}</v></c>'.format(ref, value)
        else:
            strings.append(str(value))
            xml = '<c r="{}" t="s"><v>{}</v></c>'.format(ref, len(strings) - 1)
        rows.setdefault(r, []).append(xml)
    body = "".join('<row r="{}">{}</row>'.format(r, "".join(x)) for r, x in sorted(rows.items()))
    merge_xml = ""
    if merges:
        merge_xml = '<mergeCells count="{}">{}</mergeCells>'.format(
            len(merges), "".join('<mergeCell ref="{}"/>'.format(m) for m in merges))
    ns = 'xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"'
    sheet = '<?xml version="1.0"?><worksheet {}><sheetData>{}</sheetData>{}</worksheet>'.format(
        ns, body, merge_xml)
    if edit[0]:
        assert edit[0] in sheet
        sheet = sheet.replace(edit[0], edit[1], 1)
    shared = '<?xml version="1.0"?><sst {}>{}</sst>'.format(
        ns, "".join("<si><t>{}</t></si>".format(escape(s)) for s in strings))
    buf = io.BytesIO()
    with zipfile.ZipFile(buf, "w") as z:
        z.writestr("xl/worksheets/sheet1.xml", sheet)
        z.writestr("xl/sharedStrings.xml", shared)
    return buf.getvalue()


def block(cells: Cells, top: int, year: object, quarters: Sequence[Optional[List[int]]],
          year_col: int = 2) -> None:
    """One year block: year row, quarter row, then the 14 labels with a blank row after the first."""
    cells[(top, year_col)] = year
    for i, q in enumerate(QTRS):
        cells[(top + 1, 2 + i)] = q
    r = top + 2
    for k, label in enumerate(LEADERS):
        cells[(r, 1)] = label
        for i, values in enumerate(quarters):
            if values is not None:
                cells[(r, 2 + i)] = values[k]
        r += 2 if k == 0 else 1


BASE = {
    1970: [column(36000, 21000, 1700, 500, 300, 450, 350, 1000, 1800) for _ in range(4)],
    2001: [column(72000 + q, 34000, 3000, 1300, 900, 1100, 600, 2000, 3300) for q in range(4)],
    2002: [column(73000, 34500, 3300, 1300, 900, 1200, 600, 2100, 3400) for _ in range(4)],
    "2002r4": [column(68000, 35000, 3200, 1250, 850, 1150, 600, 2000, 3300) for _ in range(3)] + [None],
}


def table8(changes: Optional[Dict[Tuple[object, int, int], int]] = None, drop_label: bool = False,
           extra: Optional[Cells] = None, merged: bool = True, edit: Tuple[str, str] = ("", ""),
           drop: Sequence[Tuple[int, int]] = ()) -> bytes:
    """Four made-up blocks: 19701 (footnote), 2001 (year in column D), 2002 (a stale year hidden
    under a B:E merge) and 2002r4 (revised, its 4th quarter a placeholder)."""
    data = {k: [None if v is None else list(v) for v in vals] for k, vals in BASE.items()}
    for (key, q, k), delta in (changes or {}).items():
        data[key][q][k] += delta
    cells: Cells = {(1, 1): "Table 8. Made-up housing inventory", (2, 1): "(Numbers in thousands)"}
    block(cells, 4, "19701", data[1970])
    block(cells, 24, 2001, data[2001], year_col=4)
    block(cells, 44, 2002, data[2002])
    cells[(44, 3)] = 1981
    block(cells, 64, "2002r4", data["2002r4"])
    cells[(65, 5)] = "*4th Qtr"
    cells[(84, 1)] = "Source: made up for tests."
    if drop_label:
        for c in range(1, 6):
            cells.pop((53, c), None)
    cells.update(extra or {})
    for key in drop:
        cells.pop(key, None)
    return xlsx(cells, merges=["B44:E44", "B64:E64"] if merged else [], edit=edit)


def table14(rows: Dict[str, Sequence[object]]) -> bytes:
    cells: Cells = {(1, 1): "Table 14. Made-up homeownership rates", (3, 1): "Year and Area",
                    (3, 2): "First  Quarter", (3, 3): "Second Quarter", (3, 4): "Third Quarter",
                    (3, 5): "Fourth   Quarter"}
    r = 5
    for year, rates in rows.items():
        cells[(r, 1)] = int(year) if year.isdigit() else year
        cells[(r + 1, 1)] = "United States\u2026\u2026\u2026."
        cells[(r + 2, 1)] = "Northeast\u2026\u2026\u2026\u2026\u2026"
        for i, rate in enumerate(rates):
            if rate is not None:
                cells[(r + 1, 2 + i)] = rate
                cells[(r + 2, 2 + i)] = ("n", "50")
        r += 4
    return xlsx(cells)


def table2(rows: Dict[str, Sequence[object]]) -> bytes:
    cells: Cells = {(1, 1): "Table 2. Made-up homeowner vacancy rates", (3, 1): "Year and Quarter",
                    (3, 2): "United States ", (3, 3): "Northeast"}
    r = 5
    for year, rates in rows.items():
        cells[(r, 1)] = int(year) if year.isdigit() else year
        for i, rate in enumerate(rates):
            label = ("1st\u2026\u2026\u2026\u2026.....", "2nd\u2026\u2026\u2026.......", "3rd\u2026\u2026\u2026.\u2026\u2026", "4th*\u2026\u2026..........")[i]
            cells[(r + 1 + i, 1)] = label
            if rate is not None:
                cells[(r + 1 + i, 2)] = rate
            cells[(r + 1 + i, 3)] = ("n", "1.1000000000000001")
        r += len(rates) + 2
    return xlsx(cells)


def run(argv: List[str], files: Dict[str, bytes]) -> Tuple[int, str, str]:
    out, err = io.StringIO(), io.StringIO()

    def reader(path: str) -> bytes:
        if path not in files:
            raise InputError("cannot read the file")
        return files[path]

    code = main(argv, out, err, reader=reader)
    return code, out.getvalue(), err.getvalue()


def findings(text: str, check: Optional[str] = None) -> List[str]:
    """Finding lines (every made-up file name starts with t), optionally only one check id."""
    lines = [ln for ln in text.splitlines() if ln.startswith("t")]
    return [ln for ln in lines if check is None or ln.split(" ")[3] == check]


LAYOUT_INFO = ("t8.xlsx - - layout info: 4 blocks, 16 quarter columns, 12 distinct quarters, "
               "15 complete columns, 1 cells hidden inside merged ranges ignored")


class LayoutTests(unittest.TestCase):
    def test_clean_workbook_only_info(self) -> None:
        code, out, err = run(["t8.xlsx"], {"t8.xlsx": table8()})
        self.assertEqual((code, err), (0, ""))
        self.assertEqual(out.splitlines(), [
            "t8.xlsx 2002Q4 r4 placeholder info: all 14 values are empty",
            "t8.xlsx 2002Q1 - revised info: published in vintages orig, r4",
            "t8.xlsx 2002Q2 - revised info: published in vintages orig, r4",
            "t8.xlsx 2002Q3 - revised info: published in vintages orig, r4",
            "t8.xlsx 2002Q4 - revised info: published in vintages orig, r4",
            LAYOUT_INFO,
            "result errors=0 warnings=0 infos=6",
            "counts layout=1 placeholder=1 revised=4",
            FOOTER,
        ])

    def test_footnote_year_header(self) -> None:
        code, out, _ = run(["--json", "t8.xlsx"], {"t8.xlsx": table8(changes={(1970, 0, 3): -400})})
        self.assertEqual(code, 0)
        pre = [f for f in json.loads(out)["findings"] if f["check"] == "sum-pre1973"]
        self.assertEqual([(f["file"], f["period"], f["vintage"]) for f in pre], [("t8.xlsx", "1970Q1", "orig")])

    def test_year_header_in_column_d(self) -> None:
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": table8(changes={(2001, 2, 13): 6})})
        self.assertEqual(code, 1)
        self.assertEqual(findings(out, "sum"), [
            "t8.xlsx 2001Q3 orig sum error: occupied: Total occupied 106002 but Owner 72002 + "
            "Renter 34006 = 106008 (difference -6)"])

    def test_hidden_merged_year_ignored(self) -> None:
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": table8(merged=False)})
        self.assertEqual(code, 1)
        self.assertEqual(findings(out, "layout"), [
            "t8.xlsx - - layout error: block at row 44: the row above the quarter headers does not hold "
            "exactly one visible year",
            "t8.xlsx - - layout info: 3 blocks, 12 quarter columns, 12 distinct quarters, "
            "11 complete columns, 0 cells hidden inside merged ranges ignored"])

    def test_revised_block_keeps_both(self) -> None:
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": table8(changes={("2002r4", 1, 12): 9})})
        self.assertEqual(code, 1)
        self.assertEqual(findings(out, "sum"), [
            "t8.xlsx 2002Q2 r4 sum error: occupied: Total occupied 103000 but Owner 68009 + "
            "Renter 35000 = 103009 (difference -9)"])

    def test_missing_label_is_layout(self) -> None:
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": table8(drop_label=True)})
        self.assertEqual(code, 1)
        self.assertEqual(findings(out, "layout"), [
            "t8.xlsx - orig layout error: block at row 44: row 54 should be the label Held off market",
            "t8.xlsx - - layout info: 3 blocks, 12 quarter columns, 12 distinct quarters, "
            "11 complete columns, 1 cells hidden inside merged ranges ignored"])

    def test_bad_values_are_layout(self) -> None:
        cases = [
            ({(49, 3): "9400"}, "t8.xlsx - orig layout error: block at row 44: row 49 (Year-round vacant) "
             "holds a value that is not a whole number stored as a number"),
            ({(49, 3): ("n", "4.5")}, "t8.xlsx - orig layout error: block at row 44: row 49 (Year-round vacant) "
             "holds a value that is not a whole number stored as a number"),
            ({(44, 2): 1964}, "t8.xlsx - orig layout error: block at row 44: year 1964 is outside 1965 to 2099"),
            ({(48, 6): 7}, "t8.xlsx - orig layout error: block at row 44: row 48 has a value outside "
             "the quarter columns"),
            ({(45, 3): "Q2"}, "t8.xlsx - orig layout error: block at row 44: row 45 is not the four "
             "quarter headers 1st Qtr to 4th Qtr"),
            ({(64, 2): "2002"}, "t8.xlsx 2002Q1 orig layout error: this quarter already appears in the "
             "block at row 44"),
            ({(62, 1): "Note"}, "t8.xlsx - - layout error: row 62 is between year blocks but is not part of one"),
        ]
        for extra, message in cases:
            with self.subTest(message=message):
                code, out, _ = run(["t8.xlsx"], {"t8.xlsx": table8(extra=extra)})
                self.assertEqual(code, 1)
                self.assertIn(message, findings(out, "layout"))
        partial = table8(edit=('<c r="C60"><v>34500</v></c>', ""))
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": partial})
        self.assertEqual(code, 1)
        self.assertIn("t8.xlsx 2002Q2 orig layout error: some of the 14 values are empty", findings(out, "layout"))

    def test_missing_final_block_year_is_layout(self) -> None:
        no_year = table8(changes={("2002r4", 1, 12): 9}, drop=[(64, 2)])
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": no_year})
        self.assertEqual(code, 1)
        self.assertIn(
            "t8.xlsx - - layout error: block at row 65: quarter headers have no valid year row above them",
            findings(out, "layout"),
        )
        no_year_or_qtr = table8(extra={(65, 2): "Q1"}, drop=[(64, 2)])
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": no_year_or_qtr})
        self.assertEqual(code, 1)
        self.assertIn(
            "t8.xlsx - - layout error: row 66 looks like trailing table data without a valid year and quarter header",
            findings(out, "layout"),
        )
        footer_label = table8(extra={(85, 1): "All housing units", (86, 1): "Vacant", (87, 1): "Other", (88, 1): "Source note."})
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": footer_label})
        self.assertEqual(code, 0)
        self.assertEqual(findings(out, "layout"), [LAYOUT_INFO])

    def test_orphaned_leading_table8_block_is_layout(self) -> None:
        damaged_first = table8(changes={(1970, 0, 12): -6}, extra={(5, 2): "Q1"}, drop=[(4, 2)])
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": damaged_first})
        self.assertEqual(code, 1)
        self.assertIn(
            "t8.xlsx - - layout error: row 6 looks like leading table data without a valid year and quarter header",
            findings(out, "layout"),
        )
        bad_year_and_qtr = table8(extra={(4, 2): "197X", (5, 2): "Q1"})
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": bad_year_and_qtr})
        self.assertEqual(code, 1)
        self.assertIn(
            "t8.xlsx - - layout error: row 6 looks like leading table data without a valid year and quarter header",
            findings(out, "layout"),
        )

    def test_unreadable_workbook_exit_2(self) -> None:
        no_sheet = io.BytesIO()
        with zipfile.ZipFile(no_sheet, "w") as z:
            z.writestr("xl/workbook.xml", "<workbook/>")
        doctype = io.BytesIO()
        with zipfile.ZipFile(doctype, "w") as z:
            z.writestr("xl/worksheets/sheet1.xml", '<!DOCTYPE x [<!ENTITY a "b">]><worksheet/>')
        utf16 = io.BytesIO()
        with zipfile.ZipFile(utf16, "w") as z:
            z.writestr("xl/worksheets/sheet1.xml", '<?xml version="1.0" encoding="UTF-16"?><worksheet/>'.encode("utf-16"))
        bogus = io.BytesIO()
        with zipfile.ZipFile(bogus, "w") as z:
            z.writestr("xl/worksheets/sheet1.xml", '<?xml version="1.0" encoding="bogus"?><worksheet/>')
        cases = [
            (b"not a zip", "not a zip package"),
            (bogus.getvalue(), "xl/worksheets/sheet1.xml is not well-formed XML"),
            (utf16.getvalue(), "xl/worksheets/sheet1.xml is not UTF-8 XML"),
            (table8(edit=('ref="B44:E44"', 'ref="A1:Z500"')), "a merged range covers more than 10000 cells"),
            (no_sheet.getvalue(), "the package has no xl/worksheets/sheet1.xml"),
            (doctype.getvalue(), "xl/worksheets/sheet1.xml has a DOCTYPE or ENTITY declaration"),
            (table8(edit=('t="s"><v>0</v>', 't="s"><v>999</v>')), "cell A1 points to a missing shared string"),
            (table8(edit=('<c r="A2"', '<c r="A0"')), "a cell reference is not like B12"),
            (table8(edit=('<c r="A2"', '<c r="A1"')), "cell A1 appears twice"),
            (table8(edit=('<row r="1">', '<row r="1"><c r="A1"/>')), "cell A1 appears twice"),
            (table8(edit=('ref="B44:E44"', 'ref="E44:B44"')), "a merged range is reversed"),
        ]
        for data, reason in cases:
            with self.subTest(reason=reason):
                code, out, err = run(["t8.xlsx"], {"t8.xlsx": data})
                self.assertEqual((code, out), (2, ""))
                self.assertEqual(err, "t8.xlsx: input error: not a readable workbook: {}\n".format(reason))


class HierarchyTests(unittest.TestCase):
    def test_for_rent_plus_5_gives_sum(self) -> None:
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": table8(changes={(2002, 3, 3): 5})})
        self.assertEqual(code, 1)
        self.assertEqual(findings(out, "sum"), [
            "t8.xlsx 2002Q4 orig sum error: year-round: Year-round vacant 9400 but For rent 3305 + "
            "For sale only 1300 + Rented or sold 900 + Held off market 3900 = 9405 (difference -5)"])

    def test_owner_6_low_gives_sum(self) -> None:
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": table8(changes={(2002, 0, 12): -6})})
        self.assertEqual(code, 1)
        self.assertEqual(findings(out, "sum"), [
            "t8.xlsx 2002Q1 orig sum error: occupied: Total occupied 107500 but Owner 72994 + "
            "Renter 34500 = 107494 (difference +6)"])

    def test_tolerance_2_passes(self) -> None:
        changes = {(2002, 0, 0): 2, (2002, 1, 6): -2, (2002, 2, 1): 3}
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": table8(changes=changes)})
        self.assertEqual(code, 1)
        self.assertEqual(findings(out, "sum"), [
            "t8.xlsx 2002Q3 orig sum error: all: All housing units 120300 but Vacant 12803 + "
            "Total occupied 107500 = 120303 (difference -3)",
            "t8.xlsx 2002Q3 orig sum error: vacant: Vacant 12803 but Year-round vacant 9400 + "
            "Seasonal 3400 = 12800 (difference +3)"])

    def test_pre1973_short_gives_info(self) -> None:
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": table8(changes={(1970, 1, 3): -400})})
        self.assertEqual(code, 0)
        self.assertEqual(findings(out, "sum"), [])
        self.assertEqual(findings(out, "sum-pre1973"), [
            "t8.xlsx 1970Q2 orig sum-pre1973 info: year-round: Year-round vacant 4300 but For rent 1300 + "
            "For sale only 500 + Rented or sold 300 + Held off market 1800 = 3900 (difference +400); "
            "footnote 1: before 1973 the types do not add to the total"])
        code, out, _ = run(["t8.xlsx"], {"t8.xlsx": table8(changes={(1970, 2, 6): 3})})
        self.assertEqual(code, 1)
        self.assertEqual(findings(out, "sum"), [
            "t8.xlsx 1970Q3 orig sum error: held-off-market: Held off market 1803 but Occ'l use 450 + "
            "URE 350 + Other 1000 = 1800 (difference +3)"])


FOR_SALE = {(2001, 1, 4): 6000, (2001, 1, 2): 6000, (2001, 1, 1): 6000, (2001, 1, 0): 6000}
HALF = {(1970, 2, 12): -10700, (1970, 2, 13): -6300, (1970, 2, 11): -17000, (1970, 2, 0): -17000}


class RateTests(unittest.TestCase):
    def test_homeownership_half_point_off_gives_rate(self) -> None:
        files = {"t8.xlsx": table8(), "t14.xlsx": table14({"2002": [67.9, 67.9, 68.4, 67.9]})}
        code, out, _ = run(["--homeownership", "t14.xlsx", "t8.xlsx"], files)
        self.assertEqual(code, 0)
        self.assertEqual(findings(out, "rate"), [
            "t14.xlsx 2002Q3 orig rate warning: published homeownership rate 68.4 but Table 8 gives "
            "67.9 (orig), 66.0 (r4)"])
        self.assertIn("t14.xlsx - - rates info: 4 published homeownership rate values compared with "
                      "Table 8; 0 have no complete Table 8 quarter", out)
        self.assertIn("result errors=0 warnings=1 infos=7", out)

    def test_rate_matching_only_revised_gives_rate_vintage(self) -> None:
        files = {"t8.xlsx": table8(), "t14.xlsx": table14({"2002": [66.0, 67.9, 67.9, 67.9]})}
        code, out, _ = run(["--homeownership", "t14.xlsx", "t8.xlsx"], files)
        self.assertEqual(code, 0)
        self.assertEqual(findings(out, "rate"), [])
        self.assertEqual(findings(out, "rate-vintage"), [
            "t14.xlsx 2002Q1 orig rate-vintage info: published homeownership rate 66.0 matches Table 8 r4 "
            "but not its own pair orig; Table 8 gives 67.9 (orig), 66.0 (r4)"])

    def test_rate_table_quirks(self) -> None:
        t14 = table14({"19691": [63.0, 63.0, 63.0, 63.0], "2002": [67.9, 67.9, 67.9, "*67.9"],
                       "2002r3": [66.0, 66.0, 66.0, None]})
        t2 = table2({"19691": [1.2, 1.2, 1.2, 1.2], "2001": [None, 9.2],
                     "2002": [1.7, "NA", ("n", "1.7000000000000002"), None], "2002r5": [1.8, 1.8, 1.8]})
        files = {"t8.xlsx": table8(changes=FOR_SALE), "t14.xlsx": t14, "t2.xlsx": t2}
        code, out, _ = run(["--homeowner-vacancy", "t2.xlsx", "--homeownership", "t14.xlsx", "t8.xlsx"], files)
        self.assertEqual(code, 0)
        self.assertEqual([ln for ln in findings(out) if ln.startswith(("t14", "t2"))], [
            "t14.xlsx - - rates info: 7 published homeownership rate values compared with Table 8; "
            "4 have no complete Table 8 quarter",
            "t2.xlsx - - rates info: 6 published homeowner vacancy rate values compared with Table 8; "
            "4 have no complete Table 8 quarter"])

    def test_rate_table_layout_errors(self) -> None:
        no_header = xlsx({(1, 1): "Table 14", (3, 1): "Year", (5, 1): 2002})
        bad_rate = table2({"2002": [1.7, "1.x", 1.7, 1.7]})
        files = {"t8.xlsx": table8(), "t14.xlsx": no_header, "t2.xlsx": bad_rate}
        code, out, _ = run(["--homeownership", "t14.xlsx", "--homeowner-vacancy", "t2.xlsx", "t8.xlsx"], files)
        self.assertEqual(code, 1)
        self.assertEqual([ln for ln in findings(out, "layout") if ln.startswith(("t14", "t2"))], [
            "t14.xlsx - - layout error: no Year and Area header row",
            "t2.xlsx 2002Q2 orig layout error: row 7: the United States rate is not a number like 63.1"])

    def test_malformed_table2_quarter_label_is_layout(self) -> None:
        bad_q2 = xlsx({
            (1, 1): "Table 2", (3, 1): "Year and Quarter", (3, 2): "United States", (3, 3): "Northeast",
            (5, 1): 2002,
            (6, 1): "1st...", (6, 2): ("n", "1.7"), (6, 3): ("n", "1.1"),
            (7, 1): "2nx...", (7, 2): ("n", "9.9"), (7, 3): ("n", "1.1"),
            (8, 1): "3rd...", (8, 2): ("n", "9.9"), (8, 3): ("n", "1.1"),
            (9, 1): "4th...", (9, 2): ("n", "9.9"), (9, 3): ("n", "1.1"),
        })
        code, out, _ = run(["--homeowner-vacancy", "t2.xlsx", "t8.xlsx"], {"t8.xlsx": table8(), "t2.xlsx": bad_q2})
        self.assertEqual(code, 1)
        self.assertEqual([ln for ln in findings(out, "layout") if ln.startswith("t2")], [
            "t2.xlsx - orig layout error: block at row 5: row 7 should be 2nd"])

        bad_q4 = xlsx({
            (1, 1): "Table 2", (3, 1): "Year and Quarter", (3, 2): "United States", (3, 3): "Northeast",
            (5, 1): 2002,
            (6, 1): "1st...", (6, 2): ("n", "1.7"),
            (7, 1): "2nd...", (7, 2): ("n", "1.7"),
            (8, 1): "3rd...", (8, 2): ("n", "1.7"),
            (9, 1): "4tx...", (9, 2): ("n", "9.9"),
        })
        code, out, _ = run(["--homeowner-vacancy", "t2.xlsx", "t8.xlsx"], {"t8.xlsx": table8(), "t2.xlsx": bad_q4})
        self.assertEqual(code, 1)
        self.assertEqual([ln for ln in findings(out, "layout") if ln.startswith("t2")], [
            "t2.xlsx - orig layout error: block at row 5: row 9 should be 4th"])

        partial_with_source = xlsx({
            (1, 1): "Table 2", (3, 1): "Year and Quarter", (3, 2): "United States",
            (5, 1): 2002,
            (6, 1): "1st...", (6, 2): ("n", "1.7"),
            (7, 1): "2nd...", (7, 2): ("n", "1.7"),
            (9, 1): "Source: made up for tests.",
            (10, 1): "1", (10, 2): "Footnote text in column B.",
        })
        code, out, _ = run(["--homeowner-vacancy", "t2.xlsx", "t8.xlsx"], {"t8.xlsx": table8(), "t2.xlsx": partial_with_source})
        self.assertEqual(code, 0)
        self.assertEqual([ln for ln in findings(out, "layout") if ln.startswith("t2")], [])

    def test_malformed_rate_year_header_is_layout(self) -> None:
        bad_t14 = table14({"2001": [67.9, 67.9, 67.9, 67.9], "200X": [99.9, 99.9, 99.9, 99.9]})
        code, out, _ = run(["--homeownership", "t14.xlsx", "t8.xlsx"], {"t8.xlsx": table8(), "t14.xlsx": bad_t14})
        self.assertEqual(code, 1)
        self.assertEqual([ln for ln in findings(out, "layout") if ln.startswith("t14")], [
            "t14.xlsx - - layout error: row 10: United States rate row has no valid year header above it"])

        bad_t2 = table2({"2001": [1.7, 1.7, 1.7, 1.7], "200X": [9.9, 9.9, 9.9, 9.9]})
        code, out, _ = run(["--homeowner-vacancy", "t2.xlsx", "t8.xlsx"], {"t8.xlsx": table8(), "t2.xlsx": bad_t2})
        self.assertEqual(code, 1)
        self.assertEqual([ln for ln in findings(out, "layout") if ln.startswith("t2")], [
            "t2.xlsx - - layout error: row 12: quarter rate row has no valid year header above it"])

        leading_bad_t14 = table14({"200X": [99.9, 99.9, 99.9, 99.9], "2001": [67.9, 67.9, 67.9, 67.9]})
        code, out, _ = run(["--homeownership", "t14.xlsx", "t8.xlsx"], {"t8.xlsx": table8(), "t14.xlsx": leading_bad_t14})
        self.assertEqual(code, 1)
        self.assertEqual([ln for ln in findings(out, "layout") if ln.startswith("t14")], [
            "t14.xlsx - - layout error: row 6: United States rate row has no valid year header above it"])

    def test_half_up_rounding(self) -> None:
        for published, expected in ((63.4, []), (63.1, [
                "t14.xlsx 1970Q3 orig rate warning: published homeownership rate 63.1 but Table 8 gives 63.3 (orig)"])):
            with self.subTest(published=published):
                files = {"t8.xlsx": table8(changes=HALF),
                         "t14.xlsx": table14({"1970": [63.2, 63.2, published, 63.2]})}
                _, out, _ = run(["--homeownership", "t14.xlsx", "t8.xlsx"], files)
                self.assertEqual(findings(out, "rate"), expected)


class CliTests(unittest.TestCase):
    def test_usage_errors(self) -> None:
        cases = [
            ([], "exactly one TABLE8.xlsx is required"),
            (["a.xlsx", "b.xlsx"], "exactly one TABLE8.xlsx is required"),
            (["--json", "--json", "a.xlsx"], "--json given twice"),
            (["--homeownership"], "--homeownership needs a file name"),
            (["--homeowner-vacancy", "x", "--homeowner-vacancy", "y", "a.xlsx"], "--homeowner-vacancy given twice"),
            (["--homeownership=x", "a.xlsx"], 'unexpected option "--homeownership=x"'),
            (["-", "a.xlsx"], 'unexpected option "-"'),
        ]
        for argv, problem in cases:
            with self.subTest(argv=argv):
                code, out, err = run(argv, {})
                self.assertEqual((code, out, err), (2, "", "error: {}\n{}\n".format(problem, USAGE)))

    def test_input_errors(self) -> None:
        code, out, err = run(["missing.xlsx"], {})
        self.assertEqual((code, out, err), (2, "", "missing.xlsx: input error: cannot read the file\n"))
        code, out, err = run(["--json", "--homeownership", "gone.xlsx", "t8.xlsx"], {"t8.xlsx": table8()})
        self.assertEqual((code, err), (2, "gone.xlsx: input error: cannot read the file\n"))
        payload = json.loads(out)
        self.assertEqual(payload["input_error"], "gone.xlsx: input error: cannot read the file")
        self.assertEqual((payload["findings"], payload["errors"], payload["counts"]), ([], 0, {}))

    def test_json_output(self) -> None:
        code, out, err = run(["--json", "t8.xlsx"], {"t8.xlsx": table8(changes={(2002, 0, 12): -6})})
        self.assertEqual((code, err), (1, ""))
        payload = json.loads(out)
        self.assertEqual(sorted(payload), ["counts", "errors", "findings", "infos", "input_error",
                                           "not_checked", "warnings"])
        self.assertEqual((payload["errors"], payload["warnings"], payload["infos"]), (1, 0, 6))
        self.assertEqual(payload["counts"], {"layout": 1, "placeholder": 1, "revised": 4, "sum": 1})
        self.assertEqual(payload["findings"][-1], {
            "file": "t8.xlsx", "period": "2002Q1", "vintage": "orig", "check": "sum", "severity": "error",
            "message": "occupied: Total occupied 107500 but Owner 72994 + Renter 34500 = 107494 (difference +6)"})
        self.assertEqual(payload["not_checked"], FOOTER)
        self.assertTrue(out.endswith("}\n"))


if __name__ == "__main__":
    unittest.main()
