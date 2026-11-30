from financial_report.core.pdf_extractor import extract_pdf_tables


class FakePage:
    def __init__(self, tables):
        self.tables = tables

    def extract_tables(self, table_settings=None):
        del table_settings
        return self.tables


class FakePdf:
    def __init__(self):
        self.pages = [
            FakePage([[["Name", "Amount"], ["A", "12"]], [[None, ""]]]),
            FakePage([]),
        ]

    def __enter__(self):
        return self

    def __exit__(self, *_args):
        return False


def test_extracts_non_empty_tables_and_reports_page_progress(monkeypatch):
    import pdfplumber

    monkeypatch.setattr(pdfplumber, "open", lambda _path: FakePdf())
    progress = []

    page_count, tables = extract_pdf_tables(
        "anything.pdf", on_page=lambda current, total: progress.append((current, total))
    )

    assert page_count == 2
    assert len(tables) == 1
    assert tables[0].page == 1
    assert tables[0].rows[1] == ["A", "12"]
    assert tables[0].strategy == "lines"
    assert progress == [(1, 2), (2, 2)]


def test_camelot_engine_uses_selected_strategy_and_tracks_engine(monkeypatch):
    import camelot
    import pandas as pd
    import pdfplumber

    calls = []
    long_header = "本报告期比上年同期增减变动幅度(%)"

    class FakeCamelotTable:
        df = pd.DataFrame([[long_header, "Amount"], ["A", "12"]])

    def fake_read_pdf(path, pages, flavor, suppress_stdout):
        calls.append((path, pages, flavor, suppress_stdout))
        return [FakeCamelotTable()] if pages == "1" else []

    monkeypatch.setattr(camelot, "read_pdf", fake_read_pdf)
    monkeypatch.setattr(pdfplumber, "open", lambda _path: FakePdf())

    page_count, tables = extract_pdf_tables(
        "anything.pdf", engine="camelot", strategy="stream"
    )

    assert page_count == 2
    assert tables[0].engine == "camelot"
    assert tables[0].rows[0][0] == long_header
    assert tables[0].strategy == "stream"
    assert tables[0].rows[1] == ["A", "12"]
    assert [call[1:3] for call in calls] == [("1", "stream"), ("2", "stream")]


def test_camelot_rejects_unknown_strategy():
    import pytest

    with pytest.raises(ValueError, match="Lattice 或 Stream"):
        extract_pdf_tables("anything.pdf", engine="camelot", strategy="auto")
