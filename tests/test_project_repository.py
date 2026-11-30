from __future__ import annotations

import shutil
from pathlib import Path

import pytest

from financial_report.core.pdf_extractor import ExtractedTable
from financial_report.project_repository import ProjectRepository


def test_project_data_is_isolated(tmp_path):
    source_pdf = tmp_path / "report.pdf"
    source_pdf.write_bytes(b"%PDF test content")
    repository = ProjectRepository(tmp_path / "workspace")
    first = repository.create_project("第一份报表")
    second = repository.create_project("第二份报表")

    added, duplicates = repository.add_pdfs(first, [source_pdf])
    assert len(added) == 1
    assert duplicates == []
    assert repository.list_documents(second) == []
    assert repository.document_path(first, added[0]).read_bytes() == b"%PDF test content"

    table = ExtractedTable(page=2, index=1, rows=[["名称", "金额"], ["A", "10"]])
    repository.save_extraction(first, added[0].id, 3, [table])
    assert repository.load_extraction(first, added[0].id) == (3, [table])
    assert repository.list_documents(first)[0].status == "已完成"
    assert repository.list_documents(second) == []


def test_data_root_must_be_an_existing_writable_directory(tmp_path):
    root = tmp_path / "PDFDataStudio"
    root.mkdir()

    assert ProjectRepository.validate_data_root(root) == root.resolve()

    file_path = tmp_path / "not-a-directory"
    file_path.write_text("x", encoding="utf-8")
    with pytest.raises(ValueError, match="已存在的文件夹"):
        ProjectRepository.validate_data_root(file_path)


def test_duplicate_pdf_is_skipped_per_project(tmp_path):
    source = tmp_path / "same.pdf"
    source.write_bytes(b"same file")
    repository = ProjectRepository(tmp_path / "workspace")
    project = repository.create_project("报表")

    added, _ = repository.add_pdfs(project, [source])
    duplicate_added, duplicates = repository.add_pdfs(project, [source])

    assert len(added) == 1
    assert duplicate_added == []
    assert duplicates == ["same.pdf"]
    assert len(repository.list_documents(project)) == 1


def test_project_names_can_be_reused_including_trash(tmp_path):
    repository = ProjectRepository(tmp_path / "workspace")
    first = repository.create_project("Quarterly Report")
    second = repository.create_project("Quarterly Report")
    assert first.id != second.id

    repository.move_to_trash(first)
    third = repository.create_project("Quarterly Report")
    assert third.id not in {first.id, second.id}


@pytest.mark.parametrize("name", ["项目/报表", "Project:2026", "项目!"])
def test_project_names_reject_special_characters(tmp_path, name):
    repository = ProjectRepository(tmp_path / "workspace")

    with pytest.raises(ValueError, match="仅支持中文、字母、数字"):
        repository.create_project(name)


def test_trash_restore_and_permanent_delete(tmp_path):
    repository = ProjectRepository(tmp_path / "workspace")
    project = repository.create_project("暂存项目")

    repository.move_to_trash(project)
    assert repository.list_projects() == []
    trashed = repository.list_trash()
    assert len(trashed) == 1
    assert trashed[0].id == project.id
    assert (tmp_path / "workspace" / ".trash" / project.id).exists()

    restored = repository.restore_from_trash(trashed[0])
    assert repository.list_projects()[0].id == project.id
    assert repository.list_trash() == []

    repository.move_to_trash(restored)
    repository.permanently_delete(repository.list_trash()[0])
    assert repository.list_trash() == []


def test_trash_falls_back_to_database_when_windows_denies_rename(
    tmp_path, monkeypatch
):
    repository = ProjectRepository(tmp_path / "workspace")
    project = repository.create_project("占用中的项目")
    original_path = Path(project.path)
    replace = Path.replace

    def deny_project_rename(path, target):
        if path == original_path:
            raise PermissionError(5, "Access is denied", str(path))
        return replace(path, target)

    monkeypatch.setattr(Path, "replace", deny_project_rename)

    trashed = repository.move_to_trash(project)

    assert Path(trashed.path) == original_path
    assert repository.list_projects() == []
    assert repository.list_trash()[0].id == project.id
    assert original_path.is_dir()

    repository.restore_from_trash(repository.list_trash()[0])
    assert repository.list_projects()[0].id == project.id


def test_empty_trash_removes_all_trashed_projects(tmp_path):
    repository = ProjectRepository(tmp_path / "workspace")
    first = repository.create_project("项目一")
    second = repository.create_project("项目二")
    repository.move_to_trash(first)
    repository.move_to_trash(second)

    deleted, failures = repository.empty_trash()

    assert (deleted, failures) == (2, [])
    assert repository.list_trash() == []
    assert repository.list_projects() == []


def test_empty_trash_keeps_going_when_a_project_stays_locked(tmp_path, monkeypatch):
    repository = ProjectRepository(tmp_path / "workspace")
    locked = repository.create_project("被占用")
    deletable = repository.create_project("可删除")
    repository.move_to_trash(locked)
    repository.move_to_trash(deletable)
    locked_folder = (tmp_path / "workspace" / ".trash" / locked.id).resolve()
    deletable_folder = (tmp_path / "workspace" / ".trash" / deletable.id).resolve()
    real_rmtree = shutil.rmtree

    def deny_locked(path, *args, **kwargs):
        if Path(path).resolve() == locked_folder:
            raise PermissionError(32, "file is in use", str(path))
        return real_rmtree(path, *args, **kwargs)

    monkeypatch.setattr(shutil, "rmtree", deny_locked)

    deleted, failures = repository.empty_trash()

    assert deleted == 1
    assert [name for name, _ in failures] == ["被占用"]
    assert [project.id for project in repository.list_trash()] == [locked.id]
    assert locked_folder.is_dir()
    assert not deletable_folder.exists()


def test_permanently_delete_cleans_entry_when_folder_is_missing(tmp_path):
    repository = ProjectRepository(tmp_path / "workspace")
    project = repository.create_project("目录已丢失")
    repository.move_to_trash(project)
    shutil.rmtree(tmp_path / "workspace" / ".trash" / project.id)

    repository.permanently_delete(repository.list_trash()[0])

    assert repository.list_trash() == []
    assert repository.list_projects() == []


def test_sqlite_keeps_projects_and_extractions_after_reopen(tmp_path):
    source = tmp_path / "persist.pdf"
    source.write_bytes(b"pdf")
    root = tmp_path / "workspace"
    repository = ProjectRepository(root)
    project = repository.create_project("持久化项目")
    document = repository.add_pdfs(project, [source])[0][0]
    table = ExtractedTable(
        page=1,
        index=1,
        rows=[["A"], ["1"]],
        engine="camelot",
        strategy="lattice",
    )
    repository.save_extraction(project, document.id, 1, [table], engine="camelot")

    reopened_repository = ProjectRepository(root)
    reopened_project = reopened_repository.list_projects()[0]
    assert reopened_repository.database_path.is_file()
    assert reopened_project.id == project.id
    assert reopened_repository.list_documents(reopened_project)[0].engine == "camelot"
    assert reopened_repository.load_extraction(reopened_project, document.id) == (1, [table])
