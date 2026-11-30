from __future__ import annotations

import os
import shutil
from pathlib import Path

import pytest

from financial_report.core.pdf_extractor import extract_pdf_tables

SAMPLE_PDF = Path(__file__).resolve().parents[1] / "pdf" / "12144312.pdf"


@pytest.mark.skipif(os.name != "nt", reason="仅 Windows 会拒绝重命名仍被映射的文件")
def test_camelot_releases_the_pdf_after_extraction(tmp_path):
    pytest.importorskip("camelot")
    if not SAMPLE_PDF.is_file():
        pytest.skip("缺少示例 PDF")

    target = tmp_path / "sample.pdf"
    shutil.copy2(SAMPLE_PDF, target)

    extract_pdf_tables(target, engine="camelot", strategy="lattice")

    moved = target.with_name("moved.pdf")
    target.rename(moved)
    assert moved.is_file()
