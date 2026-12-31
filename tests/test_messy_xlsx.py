from datetime import time, datetime

from pyexcel_xlsxr.messy_xlsx import (
    parse_row,
    find_sheets,
    parse_styles,
    get_sheet_index,
    column_to_number,
    parse_xfs_styles,
    parse_shared_strings,
    parse_book_properties,
)


def test_get_sheet_index():
    samples = [
        "xl/worksheets/sheet1.xml",
        "xl/worksheets/worksheet2.xml",
        "xl/worksheets/sheet.xml",
        "xl/worksheets/worksheet.xml",
    ]
    expected = [0, 1, 0, 0]
    actual = [get_sheet_index(file_name) for file_name in samples]
    assert actual == expected


def test_list_one():
    test_sample = [
        "_rels/.rels",
        "xl/_rels/workbook.xml.rels",
        "xl/worksheets/sheet2.xml",
        "xl/worksheets/sheet3.xml",
        "xl/worksheets/sheet1.xml",
        "xl/sharedStrings.xml",
        "xl/workbook.xml",
        "xl/styles.xml",
        "docProps/app.xml",
        "docProps/core.xml",
        "[Content_Types].xml",
    ]

    expected = [
        "xl/worksheets/sheet2.xml",
        "xl/worksheets/sheet3.xml",
        "xl/worksheets/sheet1.xml",
    ]

    sheet_files = find_sheets(test_sample)
    assert sheet_files == expected


def test_alternative_file_list():
    test_sample = [
        "_rels/.rels",
        "xl/_rels/workbook.xml.rels",
        "xl/worksheets/worksheet2.xml",
        "xl/worksheets/worksheet3.xml",
        "xl/worksheets/worksheet1.xml",
        "xl/sharedStrings.xml",
        "xl/workbook.xml",
        "xl/styles.xml",
        "docProps/app.xml",
        "docProps/core.xml",
        "[Content_Types].xml",
    ]

    expected = [
        "xl/worksheets/worksheet2.xml",
        "xl/worksheets/worksheet3.xml",
        "xl/worksheets/worksheet1.xml",
    ]

    sheet_files = find_sheets(test_sample)
    assert sheet_files == expected


def test_single_sheet():
    test_sample = [
        "_rels/.rels",
        "xl/_rels/workbook.xml.rels",
        "xl/worksheets/sheet.xml",
        "xl/sharedStrings.xml",
        "xl/workbook.xml",
        "xl/styles.xml",
        "docProps/app.xml",
        "docProps/core.xml",
        "[Content_Types].xml",
    ]

    expected = ["xl/worksheets/sheet.xml"]

    sheet_files = find_sheets(test_sample)
    assert sheet_files == expected


def test_alternative_single_sheet():
    test_sample = [
        "_rels/.rels",
        "xl/_rels/workbook.xml.rels",
        "xl/worksheets/worksheet.xml",
        "xl/sharedStrings.xml",
        "xl/workbook.xml",
        "xl/styles.xml",
        "docProps/app.xml",
        "docProps/core.xml",
        "[Content_Types].xml",
    ]

    expected = ["xl/worksheets/worksheet.xml"]

    sheet_files = find_sheets(test_sample)
    assert sheet_files == expected


def test_parse_row():
    xml_string = b"""
       <row collapsed="false" customFormat="false"
         customHeight="false" hidden="false" ht="12.75" outlineLevel="0" r="4">
          <c r="A4" s="1" t="n"><v>42005</v></c><c r="B4" s="2" t="n">
          <v>0.550844907407407</v>
          </c>
        </row>""".replace(
        b"\n", b" "
    )

    class Book:
        def __init__(self):
            self.xfs_styles = [1, 1, 2]
            self.styles = {"1": "dd/mm/yy", "2": "h:mm:ss;@"}
            self.properties = {"date1904": False}

    data = parse_row(xml_string, Book())
    assert [cell for cell in data] == [
        datetime(year=2015, month=1, day=1),
        time(hour=13, minute=13, second=13),
    ]


def test_numeric_date_styles():
    class Book:
        xfs_styles = [0, 14, 164, 21, 19, 46]
        styles = {"164": "yyyy-mm-dd hh:mm:ss"}
        properties = {}
        shared_strings = ["label"]

    row = b"""
        <row>
          <c r="A1" s="1"><v>43879</v></c>
          <c r="B1" s="2"><v>43879.5</v></c>
          <c r="C1" s="1" t="n"><v>43879</v></c>
          <c r="D1" s="3"><v>0.5003472222222222</v></c>
          <c r="E1" s="0"><v>43879</v></c>
          <c r="F1" s="1" t="s"><v>0</v></c>
          <c r="G1" s="4"><v>0.5</v></c>
          <c r="H1" s="1"><v/></c>
          <c r="I1" s="5"><v>1.5</v></c>
        </row>"""
    assert parse_row(row, Book()) == [
        datetime(2020, 2, 18),
        datetime(2020, 2, 18, 12),
        datetime(2020, 2, 18),
        time(12, 0, 30),
        "43879",
        "label",
        time(12),
        None,
        "1.5",
    ]


def test_numeric_date_around_excel_leap_day():
    class Book:
        xfs_styles = [0, 14]
        styles = {}
        properties = {}

    row = b"""
        <row>
          <c r="A1" s="1"><v>1</v></c>
          <c r="B1" s="1"><v>59.5</v></c>
          <c r="C1" s="1"><v>60</v></c>
          <c r="D1" s="1"><v>61</v></c>
        </row>"""
    assert parse_row(row, Book()) == [
        datetime(1900, 1, 1),
        datetime(1900, 2, 28, 12),
        datetime(1900, 2, 28),
        datetime(1900, 3, 1),
    ]


def test_numeric_date_with_1904_epoch():
    class Book:
        xfs_styles = [0, 14]
        styles = {}
        properties = parse_book_properties(b'<workbookPr date1904="1"/>')

    row = b'<row><c r="A1" s="1"><v>1</v></c></row>'
    assert parse_row(row, Book()) == [datetime(1904, 1, 2)]


def test_parse_row_with_leading_empty_cells():
    row = b'<row r="3"><c r="B3"><v>2</v></c><c r="C3"><v>3</v></c></row>'
    assert parse_row(row, None) == ["", "2", "3"]


def test_parse_sparse_row_with_implicit_column():
    row = (
        b'<row r="2"><c r="C2"><v>x</v></c><c><v>y</v></c>'
        b'<c r="F2"><v>z</v></c></row>'
    )
    assert parse_row(row, None) == ["", "", "x", "y", "", "z"]


def test_parse_row_starting_after_z():
    row = b'<row r="1"><c r="AA1"><v>value</v></c></row>'
    assert parse_row(row, None) == [""] * 26 + ["value"]


def test_parse_row_ignores_out_of_range_column_for_padding():
    row = b'<row r="1"><c r="XFE1"><v>value</v></c></row>'
    assert parse_row(row, None) == ["value"]


def test_parse_styles():
    sample = b"""
     <styleSheet
       xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
     <numFmts count="3"><numFmt formatCode="GENERAL" numFmtId="164"/>
     <numFmt formatCode="DD/MM/YY" numFmtId="165"/>
     <numFmt formatCode="H:MM:SS;@" numFmtId="166"/>
     </numFmts><fonts count="4"><font>
    <name val="Arial"/>""".replace(
        b"\n", b" "
    )
    styles = parse_styles(sample)
    assert list(styles.values()) == ["general", "dd/mm/yy", "h:mm:ss;@"]


def test_parse_properties():
    sample = b"""
     <workbook
       xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main"
    xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
         <fileVersion appName="Calc"/>
         <workbookPr backupFile="false" showObjects="all" date1904="false"/>
    <workbookProtection/>""".replace(
        b"\n", b" "
    )
    properties = parse_book_properties(sample)
    assert properties == {"date1904": False, "sheets": []}


def test_parse_sheet_properties():
    sample = b"""
     </bookViews><sheets>
        <sheet name="Sheet1" sheetId="1" state="visible" r:id="rId2"/>
        <sheet name="Sheet2" sheetId="2" state="visible" r:id="rId3"/>
        <sheet name="Sheet3" sheetId="3" state="visible" r:id="rId4"/>
        </sheets>
    <calcPr iterateCount="100" refMode="A1"
    iterate="false" iterateDelta="0.001"/>""".replace(
        b"\n", b" "
    )
    properties = parse_book_properties(sample)
    assert properties == {"sheets": ["Sheet1", "Sheet2", "Sheet3"]}


def test_parse_xfs_styles():
    sample = b"""
    <cellXfs count="3">
      <xf applyAlignment="false"
          applyBorder="false" applyFont="false"
          applyProtection="false"
          borderId="0" fillId="0" fontId="0" numFmtId="164" xfId="0">
      </xf>
     <xf applyAlignment="false"
         applyBorder="false" applyFont="false"
         applyProtection="false"
         borderId="0" fillId="0" fontId="0" numFmtId="165" xfId="0">
     </xf>
     <xf applyAlignment="false"
         applyBorder="false" applyFont="false"
         applyProtection="false"
         borderId="0" fillId="0" fontId="0" numFmtId="166" xfId="0">
     </xf>
    </cellXfs><cellStyles count="6">""".replace(
        b"\n", b" "
    )
    xfs_styles = parse_xfs_styles(sample)
    assert xfs_styles == [164, 165, 166]


def test_parse_shared_strings():
    sample = b"""
    <sst count="2" uniqueCount="2"
       xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">
    <si><t>Date</t></si><si><t>Time</t></si></sst>""".replace(
        b"\n", b" "
    )
    content = parse_shared_strings(sample)
    assert list(content) == ["Date", "Time"]


def test_parse_shared_strings_with_formatted_runs():
    sample = (
        '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/'
        '2006/main">'
        '<si><r><t xml:space="preserve">Do </t></r>'
        "<r><rPr><b/></rPr><t>NOT</t></r>"
        '<r><rPr><sz val="11"/></rPr>'
        '<t xml:space="preserve"> exceed 5 mm</t></r></si>'
        "<si><t>plain</t></si>"
        "<si><t>\u8ab2\u9577</t>"
        '<rPh sb="0" eb="2"><t>\u30ab\u30c1\u30e7\u30a6</t></rPh>'
        '<phoneticPr fontId="1"/></si>'
        "<si/>"
        "</sst>"
    ).encode("utf-8")
    assert list(parse_shared_strings(sample)) == [
        "Do NOT exceed 5 mm",
        "plain",
        "\u8ab2\u9577",
        "",
    ]


def test_parse_row_with_formatted_inline_string():
    row = (
        b'<row r="1">'
        b'<c r="A1" t="inlineStr"><is><t>plain</t></is></c>'
        b'<c r="B1" t="inlineStr"><is><r><t>Do </t></r>'
        b"<r><rPr><b/></rPr><t>NOT</t></r></is></c>"
        b'<c r="C1"><v>7</v></c></row>'
    )
    assert [str(value) for value in parse_row(row, None)] == [
        "plain",
        "Do NOT",
        "7",
    ]


def test_column_to_number_a1():
    assert column_to_number("A1") == 1


def test_column_to_number_z1():
    assert column_to_number("Z1") == 26


def test_column_to_number_aa2():
    assert column_to_number("AA2") == 27


def test_column_to_number_lowercase_az1():
    assert column_to_number("az1") == 52


def test_column_to_number_lowercase_ba1():
    assert column_to_number("ba1") == 53


def test_column_to_number_aaa():
    assert column_to_number("AAA1") == 703


def test_column_to_number_xfd():
    assert column_to_number("XFD1") == 16384
