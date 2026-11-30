from __future__ import annotations

from PySide6.QtCore import QObject, QRunnable, Signal

from financial_report.core.pdf_extractor import extract_pdf_tables


class ExtractionSignals(QObject):
    progress = Signal(str, int, int)
    succeeded = Signal(str, int, object, str)
    failed = Signal(str, str)


class PdfExtractionWorker(QRunnable):
    def __init__(
        self,
        document_id: str,
        path: str,
        engine: str = "pdfplumber",
        strategy: str = "lattice",
    ):
        super().__init__()
        self.document_id = document_id
        self.path = path
        self.engine = engine
        self.strategy = strategy
        self.signals = ExtractionSignals()
        self.setAutoDelete(False)

    def run(self) -> None:
        try:
            page_count, tables = extract_pdf_tables(
                self.path,
                engine=self.engine,
                strategy=self.strategy,
                on_page=lambda current, total: self.signals.progress.emit(
                    self.document_id, current, total
                ),
            )
            self.signals.succeeded.emit(
                self.document_id, page_count, tables, self.engine
            )
        except Exception as error:  # A single bad PDF must not stop the batch.
            self.signals.failed.emit(self.document_id, str(error))
