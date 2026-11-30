from __future__ import annotations

from dataclasses import asdict, dataclass
from pathlib import Path
from typing import Callable


@dataclass(slots=True)
class ExtractedTable:
    page: int
    index: int
    rows: list[list[str | None]]
    engine: str = "pdfplumber"
    strategy: str = ""

    def to_dict(self) -> dict:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict) -> "ExtractedTable":
        return cls(
            page=int(data["page"]),
            index=int(data["index"]),
            rows=[
                [None if value is None else str(value) for value in row]
                for row in data.get("rows", [])
            ],
            engine=str(data.get("engine", "pdfplumber")),
            strategy=str(data.get("strategy", "")),
        )


def extract_pdf_tables(
    file_path: str | Path,
    on_page: Callable[[int, int], None] | None = None,
    engine: str = "pdfplumber",
    strategy: str | None = None,
) -> tuple[int, list[ExtractedTable]]:
    """Extract tables with a registered engine and preserve raw cell values."""
    from financial_report.core.engines.base import ExtractConfig
    from financial_report.core.engines.registry import EngineRegistry

    selected_strategy = strategy or (
        "lattice" if engine == "camelot" else "lines"
    )
    result = EngineRegistry().get(engine).extract(
        file_path,
        ExtractConfig(engine=engine, strategy=selected_strategy),
        on_page=on_page,
    )
    return result.page_count, result.tables
