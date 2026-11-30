from __future__ import annotations

import gc
from pathlib import Path
from typing import Callable

import pdfplumber

from financial_report.core.engines.base import BaseExtractor, ExtractConfig, ExtractResult
from financial_report.core.pdf_extractor import ExtractedTable


class CamelotEngine(BaseExtractor):
    @property
    def name(self) -> str:
        return "camelot"

    def extract(
        self,
        pdf_path: str | Path,
        config: ExtractConfig,
        on_page: Callable[[int, int], None] | None = None,
    ) -> ExtractResult:
        if config.strategy not in {"lattice", "stream"}:
            raise ValueError("Camelot 策略必须是 Lattice 或 Stream。")

        import camelot
        import pandas as pd

        extracted: list[ExtractedTable] = []
        try:
            with pdfplumber.open(pdf_path) as pdf:
                page_count = len(pdf.pages)
                for page_number, page in enumerate(pdf.pages, start=1):
                    flavor = config.strategy
                    page_tables = camelot.read_pdf(
                        str(pdf_path),
                        pages=str(page_number),
                        flavor=flavor,
                        suppress_stdout=True,
                    )
                    for table_index, table in enumerate(page_tables, start=1):
                        rows: list[list[str | None]] = []
                        for values in table.df.values.tolist():
                            row: list[str | None] = []
                            for value in values:
                                try:
                                    empty = bool(pd.isna(value))
                                except (TypeError, ValueError):
                                    empty = False
                                row.append(None if empty else str(value))
                            rows.append(row)
                        if not rows or not any(
                            cell is not None and cell.strip()
                            for row in rows
                            for cell in row
                        ):
                            continue
                        extracted.append(
                            ExtractedTable(
                                page=page_number,
                                index=table_index,
                                rows=rows,
                                engine=self.name,
                                strategy=flavor,
                            )
                        )
                    if on_page is not None:
                        on_page(page_number, page_count)
        finally:
            # Camelot 2.x reads the PDF through playa, which memory-maps the
            # file and never unmaps it on close. On Windows the mapping keeps
            # the file locked, so moving or deleting the project fails with
            # WinError 32 until the document is garbage collected.
            gc.collect()
        return ExtractResult(page_count, extracted)
