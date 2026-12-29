from io import BytesIO
from zipfile import ZipFile

from pyexcel_xlsxr.xlsxr import XLSXBookInContent


def test_sheet_names_follow_workbook_relationships():
    data = BytesIO()
    with ZipFile(data, "w") as book:
        book.writestr("xl/styles.xml", "<styleSheet/>")
        book.writestr(
            "xl/workbook.xml",
            '<workbook xmlns:r="http://schemas.openxmlformats.org/'
            'officeDocument/2006/relationships"><sheets>'
            '<sheet name="Sales" sheetId="2" r:id="rId5"/>'
            '<sheet name="Costs" sheetId="1" r:id="rId3"/>'
            "</sheets></workbook>",
        )
        rel = "http://schemas.openxmlformats.org/officeDocument/2006/"
        book.writestr(
            "xl/_rels/workbook.xml.rels",
            '<Relationships xmlns="http://schemas.openxmlformats.org/'
            'package/2006/relationships">'
            '<Relationship Id="rId3" Type="{0}relationships/worksheet" '
            'Target="worksheets/sheet1.xml"/>'
            '<Relationship Id="rId5" Type="{0}relationships/worksheet" '
            'Target="/xl/worksheets/sheet2.xml"/>'
            "</Relationships>".format(rel),
        )
        for index, value in [(1, 40), (2, 100)]:
            book.writestr(
                "xl/worksheets/sheet%d.xml" % index,
                '<worksheet><sheetData><row r="1"><c r="A1"><v>%d</v>'
                "</c></row></sheetData></worksheet>" % value,
            )

    reader = XLSXBookInContent(data.getvalue(), "xlsx")
    try:
        assert [s.name for s in reader.content_array] == ["Sales", "Costs"]
        for index, expected in enumerate([100, 40]):
            sheet = reader.read_sheet(index)
            row = next(sheet.row_iterator())
            assert list(sheet.column_iterator(row)) == [expected]
    finally:
        reader.close()


def test_numeric_order_without_workbook_relationships():
    data = BytesIO()
    with ZipFile(data, "w") as book:
        book.writestr("xl/styles.xml", "<styleSheet/>")
        sheets = []
        for index in range(1, 11):
            sheets.append('<sheet name="Tab%d"/>' % index)
            book.writestr("xl/worksheets/sheet%d.xml" % index, "<worksheet/>")
        book.writestr(
            "xl/workbook.xml",
            "<workbook><sheets>%s</sheets></workbook>" % "".join(sheets),
        )

    reader = XLSXBookInContent(data.getvalue(), "xlsx")
    try:
        assert [s.name for s in reader.content_array] == [
            "Tab%d" % i for i in range(1, 11)
        ]
    finally:
        reader.close()
