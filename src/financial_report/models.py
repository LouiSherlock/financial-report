from __future__ import annotations

from dataclasses import dataclass


@dataclass(slots=True)
class Project:
    id: str
    name: str
    path: str
    created_at: str


@dataclass(slots=True)
class Document:
    id: str
    name: str
    relative_path: str
    sha256: str
    status: str = "待提取"
    page_count: int = 0
    table_count: int = 0
    error: str = ""
    engine: str = "pdfplumber"
