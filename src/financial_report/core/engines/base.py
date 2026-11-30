from __future__ import annotations

from abc import ABC, abstractmethod
from dataclasses import dataclass
from pathlib import Path
from typing import Callable

from financial_report.core.pdf_extractor import ExtractedTable


@dataclass(frozen=True, slots=True)
class ExtractConfig:
    engine: str = "pdfplumber"
    strategy: str = "lines"


@dataclass(slots=True)
class ExtractResult:
    page_count: int
    tables: list[ExtractedTable]


class BaseExtractor(ABC):
    @property
    @abstractmethod
    def name(self) -> str:
        raise NotImplementedError

    @abstractmethod
    def extract(
        self,
        pdf_path: str | Path,
        config: ExtractConfig,
        on_page: Callable[[int, int], None] | None = None,
    ) -> ExtractResult:
        raise NotImplementedError
