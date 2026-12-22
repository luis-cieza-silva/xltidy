import pytest
import xlsxwriter
import xlwt


@pytest.fixture
def xlsx_file(tmp_path):
    path = tmp_path / "report.xlsx"
    with xlsxwriter.Workbook(path) as workbook:
        workbook.add_worksheet().write("A1", "Region")
    return path


@pytest.fixture
def xls_file(tmp_path):
    path = tmp_path / "report.xls"
    workbook = xlwt.Workbook()
    workbook.add_sheet("Sheet1").write(0, 0, "Region")
    workbook.save(path)
    return path
