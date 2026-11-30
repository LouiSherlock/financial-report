from openpyxl import load_workbook

from financial_report.core.excel_exporter import export_tables_to_excel
from financial_report.core.pdf_extractor import ExtractedTable


def test_exports_tables_and_sources_without_formulas(tmp_path):
    destination = tmp_path / "output.xlsx"
    table = ExtractedTable(
        page=1,
        index=1,
        rows=[["字段", "表达式"], ["编号", "=1+1"]],
        strategy="lines",
    )

    export_tables_to_excel(destination, [("report.pdf", [table])])

    workbook = load_workbook(destination, data_only=False)
    data_sheet = workbook["report_P1_T1"]
    assert data_sheet["B2"].value == "=1+1"
    assert data_sheet["B2"].data_type == "s"
    assert "数据来源" in workbook.sheetnames
    assert workbook["数据来源"]["A2"].value == "report.pdf"
    assert workbook["数据来源"]["B2"].value == "pdfplumber"
    assert workbook["数据来源"]["C2"].value == "lines"


def test_empty_export_is_still_a_valid_workbook(tmp_path):
    destination = tmp_path / "empty.xlsx"
    export_tables_to_excel(destination, [])

    workbook = load_workbook(destination)
    assert workbook.sheetnames == ["数据来源", "说明"]
    assert workbook["说明"]["A1"].value
