from __future__ import annotations

import hashlib
import json
import os
import re
import shutil
import sqlite3
import uuid
from contextlib import contextmanager
from datetime import datetime
from pathlib import Path
from typing import Iterator

from financial_report.core.pdf_extractor import ExtractedTable
from financial_report.models import Document, Project


class ProjectRepository:
    """SQLite-backed project metadata and extracted-table storage."""

    def __init__(self, root: str | Path | None = None):
        if root is None:
            root = Path(os.environ.get("APPDATA", Path.home())) / "PDFDataStudio" / "projects"
        self.root = Path(root).resolve()
        self.root.mkdir(parents=True, exist_ok=True)
        self.trash_root = self.root / ".trash"
        self.trash_root.mkdir(exist_ok=True)
        self.database_path = self.root.parent / "financial_report.sqlite3"
        self._initialize_database()

    @staticmethod
    def validate_data_root(path: str | Path) -> Path:
        root = Path(path).expanduser()
        if not root.exists() or not root.is_dir():
            raise ValueError("请选择已存在的文件夹。")
        root = root.resolve()
        probe = root / f".pdfdatastudio-write-check-{uuid.uuid4().hex}"
        try:
            with probe.open("xb"):
                pass
        except OSError as error:
            raise ValueError(f"无法写入所选文件夹：{error}") from error
        finally:
            probe.unlink(missing_ok=True)
        return root

    @contextmanager
    def _connection(self) -> Iterator[sqlite3.Connection]:
        connection = sqlite3.connect(self.database_path, timeout=30)
        connection.row_factory = sqlite3.Row
        connection.execute("PRAGMA foreign_keys = ON")
        try:
            yield connection
            connection.commit()
        except Exception:
            connection.rollback()
            raise
        finally:
            connection.close()

    def _initialize_database(self) -> None:
        with self._connection() as connection:
            connection.executescript(
                """
                CREATE TABLE IF NOT EXISTS projects (
                    id TEXT PRIMARY KEY,
                    name TEXT NOT NULL,
                    path TEXT NOT NULL,
                    original_path TEXT,
                    created_at TEXT NOT NULL,
                    deleted_at TEXT
                );

                CREATE TABLE IF NOT EXISTS documents (
                    id TEXT PRIMARY KEY,
                    project_id TEXT NOT NULL REFERENCES projects(id) ON DELETE CASCADE,
                    name TEXT NOT NULL,
                    relative_path TEXT NOT NULL,
                    sha256 TEXT NOT NULL,
                    status TEXT NOT NULL DEFAULT '待提取',
                    page_count INTEGER NOT NULL DEFAULT 0,
                    table_count INTEGER NOT NULL DEFAULT 0,
                    error TEXT NOT NULL DEFAULT '',
                    engine TEXT NOT NULL DEFAULT 'pdfplumber',
                    UNIQUE(project_id, sha256)
                );

                CREATE TABLE IF NOT EXISTS extracted_tables (
                    document_id TEXT NOT NULL REFERENCES documents(id) ON DELETE CASCADE,
                    page INTEGER NOT NULL,
                    table_index INTEGER NOT NULL,
                    engine TEXT NOT NULL,
                    payload TEXT NOT NULL,
                    PRIMARY KEY(document_id, page, table_index)
                );

                CREATE INDEX IF NOT EXISTS idx_projects_deleted
                    ON projects(deleted_at);
                CREATE INDEX IF NOT EXISTS idx_documents_project
                    ON documents(project_id);
                """
            )

    @staticmethod
    def _project_from_row(row: sqlite3.Row) -> Project:
        return Project(
            id=row["id"],
            name=row["name"],
            path=row["path"],
            created_at=row["created_at"],
        )

    @staticmethod
    def _document_from_row(row: sqlite3.Row) -> Document:
        return Document(
            id=row["id"],
            name=row["name"],
            relative_path=row["relative_path"],
            sha256=row["sha256"],
            status=row["status"],
            page_count=row["page_count"],
            table_count=row["table_count"],
            error=row["error"],
            engine=row["engine"],
        )

    @staticmethod
    def _hash_file(path: Path) -> str:
        digest = hashlib.sha256()
        with path.open("rb") as source:
            for chunk in iter(lambda: source.read(1024 * 1024), b""):
                digest.update(chunk)
        return digest.hexdigest()

    def list_projects(self) -> list[Project]:
        with self._connection() as connection:
            rows = connection.execute(
                "SELECT * FROM projects WHERE deleted_at IS NULL ORDER BY created_at DESC"
            ).fetchall()
        return [self._project_from_row(row) for row in rows]

    def list_trash(self) -> list[Project]:
        with self._connection() as connection:
            rows = connection.execute(
                "SELECT * FROM projects WHERE deleted_at IS NOT NULL ORDER BY deleted_at DESC"
            ).fetchall()
        return [self._project_from_row(row) for row in rows]

    def create_project(self, name: str) -> Project:
        normalized_name = name.strip()
        if not normalized_name:
            raise ValueError("项目名称不能为空。")
        if not all(
            character.isalnum() or character in {" ", "_", "-"}
            for character in normalized_name
        ):
            raise ValueError("项目名称仅支持中文、字母、数字、空格、下划线和连字符。")

        project_id = uuid.uuid4().hex
        safe_name = re.sub(r'[<>:"/\\|?*\x00-\x1f]', "_", normalized_name).strip(" .")
        if not safe_name:
            safe_name = "未命名项目"
        folder = self.root / f"{safe_name[:48]}-{project_id[:8]}"
        folder.mkdir(parents=True)
        (folder / "pdfs").mkdir()
        (folder / "exports").mkdir()
        created_at = datetime.now().astimezone().isoformat(timespec="seconds")
        project = Project(project_id, normalized_name, str(folder), created_at)
        try:
            with self._connection() as connection:
                connection.execute(
                    """
                    INSERT INTO projects(id, name, path, created_at)
                    VALUES (?, ?, ?, ?)
                    """,
                    (project.id, project.name, project.path, project.created_at),
                )
        except Exception:
            shutil.rmtree(folder, ignore_errors=True)
            raise
        return project

    def _project_folder(self, project: Project) -> Path:
        with self._connection() as connection:
            row = connection.execute(
                "SELECT path, deleted_at FROM projects WHERE id = ?", (project.id,)
            ).fetchone()
        if row is None or row["deleted_at"] is not None:
            raise ValueError("项目不存在。")
        folder = Path(row["path"]).resolve()
        try:
            folder.relative_to(self.root)
        except ValueError as error:
            raise ValueError("项目目录不在项目存储区内。") from error
        if not folder.is_dir():
            raise ValueError("项目目录不存在。")
        return folder

    def list_documents(self, project: Project) -> list[Document]:
        self._project_folder(project)
        with self._connection() as connection:
            rows = connection.execute(
                "SELECT * FROM documents WHERE project_id = ? ORDER BY rowid",
                (project.id,),
            ).fetchall()
        return [self._document_from_row(row) for row in rows]

    def add_pdfs(
        self, project: Project, paths: list[str | Path]
    ) -> tuple[list[Document], list[str]]:
        folder = self._project_folder(project)
        with self._connection() as connection:
            known_hashes = {
                row["sha256"]
                for row in connection.execute(
                    "SELECT sha256 FROM documents WHERE project_id = ?", (project.id,)
                )
            }

        added: list[Document] = []
        duplicates: list[str] = []
        copied_files: list[Path] = []
        try:
            with self._connection() as connection:
                for source in paths:
                    source = Path(source)
                    if not source.is_file() or source.suffix.lower() != ".pdf":
                        continue
                    digest = self._hash_file(source)
                    if digest in known_hashes:
                        duplicates.append(source.name)
                        continue

                    document_id = uuid.uuid4().hex
                    target = folder / "pdfs" / f"{digest[:10]}_{source.name}"
                    shutil.copy2(source, target)
                    copied_files.append(target)
                    document = Document(
                        id=document_id,
                        name=source.name,
                        relative_path=str(target.relative_to(folder)),
                        sha256=digest,
                    )
                    connection.execute(
                        """
                        INSERT INTO documents(
                            id, project_id, name, relative_path, sha256, status,
                            page_count, table_count, error, engine
                        )
                        VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """,
                        (
                            document.id,
                            project.id,
                            document.name,
                            document.relative_path,
                            document.sha256,
                            document.status,
                            document.page_count,
                            document.table_count,
                            document.error,
                            document.engine,
                        ),
                    )
                    known_hashes.add(digest)
                    added.append(document)
        except Exception:
            for path in copied_files:
                path.unlink(missing_ok=True)
            raise
        return added, duplicates

    def document_path(self, project: Project, document: Document) -> Path:
        folder = self._project_folder(project)
        path = (folder / document.relative_path).resolve()
        try:
            path.relative_to(folder)
        except ValueError as error:
            raise ValueError("PDF 文件路径无效。") from error
        return path

    def save_extraction(
        self,
        project: Project,
        document_id: str,
        page_count: int,
        tables: list[ExtractedTable],
        engine: str | None = None,
    ) -> None:
        self._project_folder(project)
        selected_engine = engine or (tables[0].engine if tables else "pdfplumber")
        with self._connection() as connection:
            updated = connection.execute(
                """
                UPDATE documents
                SET status = '已完成', page_count = ?, table_count = ?, error = '', engine = ?
                WHERE id = ? AND project_id = ?
                """,
                (page_count, len(tables), selected_engine, document_id, project.id),
            )
            if updated.rowcount == 0:
                raise ValueError("找不到对应的 PDF 文件。")
            connection.execute(
                "DELETE FROM extracted_tables WHERE document_id = ?", (document_id,)
            )
            connection.executemany(
                """
                INSERT INTO extracted_tables(document_id, page, table_index, engine, payload)
                VALUES (?, ?, ?, ?, ?)
                """,
                [
                    (
                        document_id,
                        table.page,
                        table.index,
                        table.engine,
                        json.dumps(table.to_dict(), ensure_ascii=False),
                    )
                    for table in tables
                ],
            )

    def save_error(self, project: Project, document_id: str, message: str) -> None:
        self._project_folder(project)
        with self._connection() as connection:
            updated = connection.execute(
                """
                UPDATE documents SET status = '失败', error = ?
                WHERE id = ? AND project_id = ?
                """,
                (message, document_id, project.id),
            )
            if updated.rowcount == 0:
                raise ValueError("找不到对应的 PDF 文件。")

    def load_extraction(
        self, project: Project, document_id: str
    ) -> tuple[int, list[ExtractedTable]]:
        self._project_folder(project)
        with self._connection() as connection:
            document = connection.execute(
                "SELECT page_count FROM documents WHERE id = ? AND project_id = ?",
                (document_id, project.id),
            ).fetchone()
            if document is None:
                raise ValueError("找不到对应的 PDF 文件。")
            rows = connection.execute(
                """
                SELECT payload FROM extracted_tables
                WHERE document_id = ?
                ORDER BY page, table_index
                """,
                (document_id,),
            ).fetchall()
        return int(document["page_count"]), [
            ExtractedTable.from_dict(json.loads(row["payload"])) for row in rows
        ]

    def remove_documents(self, project: Project, document_ids: set[str]) -> None:
        folder = self._project_folder(project)
        paths: list[Path] = []
        with self._connection() as connection:
            for document_id in document_ids:
                row = connection.execute(
                    """
                    SELECT relative_path FROM documents
                    WHERE id = ? AND project_id = ?
                    """,
                    (document_id, project.id),
                ).fetchone()
                if row is None:
                    continue
                paths.append((folder / row["relative_path"]).resolve())
                connection.execute(
                    "DELETE FROM documents WHERE id = ? AND project_id = ?",
                    (document_id, project.id),
                )
        for path in paths:
            try:
                path.relative_to(folder)
            except ValueError:
                continue
            path.unlink(missing_ok=True)

    def move_to_trash(self, project: Project) -> Project:
        folder = self._project_folder(project)
        destination = self.trash_root / project.id
        if destination.exists():
            raise FileExistsError("该项目已在回收站中。")
        deleted_at = datetime.now().astimezone().isoformat(timespec="seconds")
        try:
            folder.replace(destination)
        except PermissionError:
            # Windows may reject a directory rename while a project file is open.
            # Keep the files in place and use the SQLite trash flag instead.
            with self._connection() as connection:
                updated = connection.execute(
                    """
                    UPDATE projects
                    SET path = ?, original_path = ?, deleted_at = ?
                    WHERE id = ? AND deleted_at IS NULL
                    """,
                    (str(folder), str(folder), deleted_at, project.id),
                )
                if updated.rowcount == 0:
                    raise ValueError("项目不存在。")
            return Project(project.id, project.name, str(folder), project.created_at)
        try:
            with self._connection() as connection:
                updated = connection.execute(
                    """
                    UPDATE projects
                    SET path = ?, original_path = ?, deleted_at = ?
                    WHERE id = ? AND deleted_at IS NULL
                    """,
                    (str(destination), str(folder), deleted_at, project.id),
                )
                if updated.rowcount == 0:
                    raise ValueError("项目不存在。")
        except Exception:
            destination.replace(folder)
            raise
        return Project(project.id, project.name, str(destination), project.created_at)

    def _trash_entry(self, project: Project) -> tuple[Path, str]:
        with self._connection() as connection:
            row = connection.execute(
                "SELECT path, original_path FROM projects WHERE id = ? AND deleted_at IS NOT NULL",
                (project.id,),
            ).fetchone()
        if row is None:
            raise ValueError("回收站项目不存在。")
        folder = Path(row["path"]).resolve()
        if folder.parent not in {self.root.resolve(), self.trash_root.resolve()}:
            raise ValueError("回收站项目路径无效。")
        return folder, row["original_path"]

    def _trash_folder(self, project: Project) -> tuple[Path, str]:
        folder, original_path = self._trash_entry(project)
        if not folder.is_dir():
            raise ValueError("回收站项目路径无效。")
        return folder, original_path

    def restore_from_trash(self, project: Project) -> Project:
        folder, original_path = self._trash_folder(project)
        destination = Path(original_path).resolve() if original_path else self.root / folder.name
        try:
            destination.relative_to(self.root)
        except ValueError as error:
            raise ValueError("还原目录无效。") from error
        same_location = folder == destination
        if not same_location and destination.exists():
            raise FileExistsError("项目目录已存在，无法还原。")
        if not same_location:
            folder.replace(destination)
        try:
            with self._connection() as connection:
                connection.execute(
                    """
                    UPDATE projects
                    SET path = ?, original_path = NULL, deleted_at = NULL
                    WHERE id = ?
                    """,
                    (str(destination), project.id),
                )
        except Exception:
            if not same_location:
                destination.replace(folder)
            raise
        return Project(project.id, project.name, str(destination), project.created_at)

    def permanently_delete(self, project: Project) -> None:
        folder, _ = self._trash_entry(project)
        if folder.is_dir():
            shutil.rmtree(folder)
        with self._connection() as connection:
            connection.execute("DELETE FROM projects WHERE id = ?", (project.id,))

    def empty_trash(self) -> tuple[int, list[tuple[str, OSError | ValueError]]]:
        """Delete every trashed project, keeping going when one stays locked."""
        deleted = 0
        failures: list[tuple[str, OSError | ValueError]] = []
        for project in self.list_trash():
            try:
                self.permanently_delete(project)
            except (OSError, ValueError) as error:
                failures.append((project.name, error))
            else:
                deleted += 1
        return deleted, failures
