import os

from pyexcel_io._compact import OrderedDict

from pyexcel_xlsxr import get_data


def test_read_xlsm_file(tmp_path):
    source = os.path.join("tests", "fixtures", "date_field.xlsx")
    xlsm = tmp_path / "date_field.xlsm"
    xlsm.write_bytes(open(source, "rb").read())

    data = get_data(str(xlsm), library="pyexcel-xlsxr")
    assert isinstance(data, OrderedDict)
    assert list(data.keys()) == ["Sheet1", "Sheet2", "Sheet3"]
    assert data["Sheet1"][0] == ["Date", "Time"]


def test_read_xlsm_content(tmp_path):
    source = os.path.join("tests", "fixtures", "date_field.xlsx")
    content = open(source, "rb").read()

    data = get_data(None, file_type="xlsm", file_content=content, library="pyexcel-xlsxr")
    assert list(data.keys()) == ["Sheet1", "Sheet2", "Sheet3"]
    assert data["Sheet1"][1][0].year == 2014
