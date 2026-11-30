from __future__ import annotations

from financial_report.core.engines.base import BaseExtractor
from financial_report.core.engines.camelot_engine import CamelotEngine
from financial_report.core.engines.pdfplumber_engine import PdfPlumberEngine


class EngineRegistry:
    def __init__(self, engines: list[BaseExtractor] | None = None):
        self._engines: dict[str, BaseExtractor] = {}
        for engine in engines or [PdfPlumberEngine(), CamelotEngine()]:
            self.register(engine)

    def register(self, engine: BaseExtractor) -> None:
        self._engines[engine.name] = engine

    def get(self, name: str) -> BaseExtractor:
        try:
            return self._engines[name]
        except KeyError as error:
            raise ValueError(f"未知 PDF 提取引擎：{name}") from error

    def available(self) -> list[str]:
        return list(self._engines)
