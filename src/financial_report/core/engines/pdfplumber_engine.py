from __future__ import annotations

from pathlib import Path
from typing import Callable

import pdfplumber

from financial_report.core.engines.base import BaseExtractor, ExtractConfig, ExtractResult
from financial_report.core.pdf_extractor import ExtractedTable


class PdfPlumberEngine(BaseExtractor):
    @property
    def name(self) -> str:
        return "pdfplumber"

    def extract(
        self,
        pdf_path: str | Path,
        config: ExtractConfig,
        on_page: Callable[[int, int], None] | None = None,
    ) -> ExtractResult:
        extracted: list[ExtractedTable] = []
        with pdfplumber.open(pdf_path) as pdf:
            page_count = len(pdf.pages)
            for page_number, page in enumerate(pdf.pages, start=1):
                strategy = config.strategy
                if strategy not in {"lines", "text"}:
                    raise ValueError("pdfplumber 策略必须是 lines 或 text。")
                table_settings = {
                    "vertical_strategy": strategy,
                    "horizontal_strategy": strategy,
                }
                for table_index, rows in enumerate(
                    page.extract_tables(table_settings=table_settings) or [], start=1
                ):
                    if not rows or not any(
                        cell is not None and str(cell).strip()
                        for row in rows
                        for cell in row
                    ):
                        continue
                    extracted.append(
                        ExtractedTable(
                            page=page_number,
                            index=table_index,
                            rows=[
                                [None if cell is None else str(cell) for cell in row]
                                for row in rows
                            ],
                            engine=self.name,
                            strategy=strategy,
                        )
                    )
                if on_page is not None:
                    on_page(page_number, page_count)
        return ExtractResult(page_count, extracted)
