from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import (
    QItemSelectionModel,
    QPoint,
    QRegularExpression,
    QSize,
    QSettings,
    Qt,
    QStandardPaths,
    QThreadPool,
    QTimer,
)
from PySide6.QtGui import (
    QColor,
    QFont,
    QFontMetrics,
    QKeySequence,
    QPainter,
    QPolygon,
    QRegularExpressionValidator,
)
from PySide6.QtWidgets import (
    QAbstractItemView,
    QApplication,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressBar,
    QPushButton,
    QSizePolicy,
    QStackedWidget,
    QStyle,
    QTabBar,
    QTabWidget,
    QTableWidget,
    QTableWidgetItem,
    QVBoxLayout,
    QWidget,
    QLineEdit,
)

from financial_report.core.excel_exporter import export_tables_to_excel
from financial_report.models import Document, Project
from financial_report.project_repository import ProjectRepository
from financial_report.workers import PdfExtractionWorker


STYLE = """
QWidget { background: #f4f7fb; color: #243247; font-family: "Segoe UI", "Microsoft YaHei UI"; font-size: 13px; }
QMainWindow { background: #f4f7fb; }
QLabel { background: transparent; }
QFrame#surface, QWidget#surface { background: #ffffff; border: 1px solid #e0e7ef; border-radius: 12px; }
QFrame#projectCard { background: #ffffff; border: 1px solid #e0e7ef; border-radius: 10px; }
QFrame#warningBanner { background: #fff7dc; border: 1px solid #f0d98a; border-radius: 9px; }
QLabel#warningText { background: transparent; color: #765b12; font-weight: 600; }
QLabel#projectName { color: #172334; font-size: 16px; font-weight: 650; }
QLabel#toast { background: #243247; color: #ffffff; border-radius: 8px; padding: 9px 16px; }
QLabel#eyebrow { color: #718198; font-size: 11px; font-weight: 700; letter-spacing: 1px; }
QLabel#title { color: #172334; font-size: 25px; font-weight: 700; }
QLabel#subtitle { color: #718198; font-size: 13px; }
QLabel#metric { color: #172334; font-size: 22px; font-weight: 700; }
QLabel#muted { color: #718198; }
QPushButton { background: #ffffff; color: #30435a; border: 1px solid #d6e0ea; border-radius: 8px; padding: 9px 14px; font-weight: 600; }
QPushButton:hover { background: #f0f5fa; border-color: #b8c9da; }
QPushButton:pressed { background: #e8eff6; }
QPushButton:disabled { background: #f1f4f7; color: #9aa8b7; border-color: #e2e8ef; }
QPushButton#primary { background: #2878d0; color: #ffffff; border: 1px solid #2878d0; }
QPushButton#primary:hover { background: #1f6cbe; border-color: #1f6cbe; }
QPushButton#primary:disabled { background: #e6ebf1; color: #9aa8b7; border-color: #dce3eb; }
QPushButton#quiet { background: transparent; border-color: transparent; color: #64768c; }
QPushButton#quiet:hover { background: #eaf0f6; color: #243247; }
QPushButton#danger { background: #ffffff; color: #b54747; border-color: #eed0d0; }
QPushButton#danger:hover { background: #fff3f2; border-color: #dfaaaa; }
QLineEdit { background: #ffffff; border: 1px solid #d6e0ea; border-radius: 7px; padding: 8px; color: #243247; }
QComboBox {
    background: #ffffff;
    border: 1px solid #d6e0ea;
    border-radius: 8px;
    padding: 8px 36px 8px 11px;
    min-height: 20px;
    color: #243247;
    selection-background-color: #e4f0fc;
}
QComboBox:hover { border-color: #afc4d9; background: #fbfdff; }
QComboBox:focus { border: 1px solid #4d97df; }
QComboBox:disabled { background: #f1f4f7; color: #9aa8b7; border-color: #e2e8ef; }
QComboBox::drop-down {
    subcontrol-origin: padding;
    subcontrol-position: top right;
    width: 30px;
    border-left: 1px solid #e7edf3;
    border-top-right-radius: 7px;
    border-bottom-right-radius: 7px;
    background: #f8fafc;
}
QComboBox::drop-down:hover { background: #edf4fb; }
QComboBox::down-arrow {
    image: none;
    width: 0;
    height: 0;
}
QComboBox QAbstractItemView {
    background: #ffffff;
    color: #243247;
    border: 1px solid #d6e0ea;
    border-radius: 8px;
    padding: 5px;
    outline: 0;
    selection-background-color: #eaf3fd;
    selection-color: #172334;
}
QComboBox QAbstractItemView::item { min-height: 30px; padding: 7px 10px; margin: 2px; border-radius: 5px; }
QComboBox QAbstractItemView::item:hover { background: #f2f7fc; color: #172334; }
QComboBox QAbstractItemView::item:selected { background: #e7f1fc; color: #1d5f9f; }
QComboBox QAbstractItemView QScrollBar:vertical { background: #ffffff; width: 8px; }
QComboBox QAbstractItemView QScrollBar::handle:vertical { background: #c7d2de; border-radius: 4px; min-height: 24px; }
QTabWidget::pane { border: 1px solid #e0e7ef; border-radius: 0 10px 10px 10px; background: #ffffff; top: -1px; }
QTabBar::tab {
    background: #f7f9fc;
    color: #43536a;
    border: 1px solid #e0e7ef;
    border-bottom-color: #e0e7ef;
    border-top-left-radius: 8px;
    border-top-right-radius: 8px;
    padding: 9px 16px;
    margin-right: 3px;
}
QTabBar::tab:hover:!selected { background: #eef3f8; }
QTabBar::tab:selected {
    background: #ffffff;
    color: #2878d0;
    border-bottom-color: #ffffff;
}
QTabBar#sheetBar { background: #ffffff; border-bottom: 1px solid #e0e7ef; }
QTabBar#sheetBar::tab {
    background: #f7f9fc;
    color: #43536a;
    border: 1px solid #e0e7ef;
    border-bottom-color: #e0e7ef;
    border-top-left-radius: 0;
    border-top-right-radius: 0;
    border-bottom-left-radius: 7px;
    border-bottom-right-radius: 7px;
    padding: 7px 14px;
    margin-right: 3px;
}
QTabBar#sheetBar::tab:selected {
    background: #ffffff;
    color: #2878d0;
    border-top-color: #ffffff;
}
QTabBar#sheetBar::tab:hover:!selected { background: #eef3f8; }
QTableWidget { background: #ffffff; alternate-background-color: #f7f9fc; border: 1px solid #e0e7ef; border-radius: 9px; gridline-color: #e8edf3; selection-background-color: #e1effd; selection-color: #172334; }
QHeaderView::section { background: #f0f4f8; color: #61738a; border: 1px solid #dfe6ee; padding: 10px 8px; font-weight: 600; }
QProgressBar { background: #e8eef5; border: 0; border-radius: 5px; height: 9px; text-align: center; }
QProgressBar::chunk { background: #3488df; border-radius: 5px; }
QListWidget { background: transparent; border: none; outline: none; }
QListWidget::item { background: transparent; border: none; margin: 0; padding: 0; }
QListWidget::item:hover, QListWidget::item:selected { background: transparent; border: none; }
QScrollBar:vertical { background: #f0f4f8; width: 10px; }
QScrollBar::handle:vertical { background: #c7d2de; border-radius: 5px; min-height: 28px; }
QScrollBar::handle:vertical:hover { background: #aebdcb; }
QScrollBar::add-line:vertical, QScrollBar::sub-line:vertical { height: 0; background: transparent; }
QScrollBar::add-page:vertical, QScrollBar::sub-page:vertical { background: transparent; }
QScrollBar:horizontal { background: #f0f4f8; height: 10px; border-radius: 5px; }
QScrollBar::handle:horizontal { background: #c7d2de; border-radius: 5px; min-width: 28px; }
QScrollBar::handle:horizontal:hover { background: #aebdcb; }
QScrollBar::add-line:horizontal, QScrollBar::sub-line:horizontal { width: 0; background: transparent; }
QScrollBar::add-page:horizontal, QScrollBar::sub-page:horizontal { background: transparent; }
QToolTip { background: #ffffff; color: #243247; border: 1px solid #d6e0ea; padding: 5px; }
QMenu { background: #ffffff; color: #243247; border: 1px solid #d6e0ea; padding: 4px; }
QMenu::item { padding: 7px 22px; border-radius: 4px; }
QMenu::item:selected { background: #eaf3fd; color: #1d5f9f; }
"""


def show_message(parent: QWidget, icon: QMessageBox.Icon, title: str, text: str) -> None:
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.setMinimumWidth(360)
    layout = QVBoxLayout(dialog)
    message = QHBoxLayout()
    style_icons = {
        QMessageBox.Icon.Information: QStyle.StandardPixmap.SP_MessageBoxInformation,
        QMessageBox.Icon.Warning: QStyle.StandardPixmap.SP_MessageBoxWarning,
        QMessageBox.Icon.Critical: QStyle.StandardPixmap.SP_MessageBoxCritical,
        QMessageBox.Icon.Question: QStyle.StandardPixmap.SP_MessageBoxQuestion,
    }
    icon_label = QLabel()
    if icon in style_icons:
        icon_label.setPixmap(
            parent.style().standardIcon(style_icons[icon]).pixmap(28, 28)
        )
    message.addWidget(icon_label, alignment=Qt.AlignmentFlag.AlignTop)
    text_label = QLabel(text)
    text_label.setWordWrap(True)
    text_label.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
    text_label.setSizePolicy(
        QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred
    )
    message.addWidget(text_label, 1)
    layout.addLayout(message)

    buttons = QHBoxLayout()
    buttons.addStretch()
    confirm_button = QPushButton("确定")
    confirm_button.setObjectName("primary")
    confirm_button.clicked.connect(dialog.accept)
    buttons.addWidget(confirm_button)
    layout.addLayout(buttons)
    dialog.exec()


def show_toast(parent: QWidget, text: str) -> None:
    toast = QLabel(text, parent)
    toast.setObjectName("toast")
    toast.setAttribute(Qt.WidgetAttribute.WA_TransparentForMouseEvents)
    toast.adjustSize()
    toast.move(
        (parent.width() - toast.width()) // 2,
        parent.height() - toast.height() - 20,
    )
    toast.show()
    toast.raise_()
    QTimer.singleShot(1600, toast.deleteLater)


def filesystem_error_text(error: OSError) -> str:
    if getattr(error, "winerror", None) in {32, 33}:
        return "文件正被其他程序占用，请关闭相关 PDF 或 Excel 后重试。"
    return str(error)


def confirm_action(
    parent: QWidget,
    title: str,
    text: str,
    confirm_text: str = "移除",
) -> bool:
    dialog = QDialog(parent)
    dialog.setWindowTitle(title)
    dialog.setMinimumWidth(360)
    layout = QVBoxLayout(dialog)
    text_label = QLabel(text)
    text_label.setWordWrap(True)
    text_label.setSizePolicy(
        QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred
    )
    layout.addWidget(text_label)

    buttons = QHBoxLayout()
    cancel = QPushButton("取消")
    cancel.setDefault(True)
    cancel.clicked.connect(dialog.reject)
    buttons.addWidget(cancel)
    buttons.addStretch()
    confirm = QPushButton(confirm_text)
    confirm.setObjectName("primary")
    confirm.clicked.connect(dialog.accept)
    buttons.addWidget(confirm)
    layout.addLayout(buttons)
    return dialog.exec() == QDialog.DialogCode.Accepted


class ProjectNameDialog(QDialog):
    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self.setWindowTitle("新建项目")

        layout = QVBoxLayout(self)
        layout.addWidget(QLabel("项目名称"))
        self.name_input = QLineEdit()
        self.name_input.setValidator(
            QRegularExpressionValidator(
                QRegularExpression(r"[\p{L}\p{N}_ -]*"), self.name_input
            )
        )
        layout.addWidget(self.name_input)

        buttons = QHBoxLayout()
        buttons.addStretch()
        cancel_button = QPushButton("取消")
        cancel_button.clicked.connect(self.reject)
        buttons.addWidget(cancel_button)
        self.create_button = QPushButton("创建")
        self.create_button.setObjectName("primary")
        self.create_button.setEnabled(False)
        self.create_button.clicked.connect(self.accept)
        buttons.addWidget(self.create_button)
        layout.addLayout(buttons)
        self.name_input.textChanged.connect(
            lambda text: self.create_button.setEnabled(bool(text.strip()))
        )


class ArrowComboBox(QComboBox):
    """A light-themed combo box with an explicit, consistently visible arrow."""

    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self.setMaxVisibleItems(8)
        self.view().setMouseTracking(True)
        self.view().setUniformItemSizes(True)

    def paintEvent(self, event) -> None:
        super().paintEvent(event)
        painter = QPainter(self)
        painter.setRenderHint(QPainter.RenderHint.Antialiasing)
        color = QColor("#75869a" if self.isEnabled() else "#aab5c0")
        center_x = self.width() - 15
        center_y = self.height() // 2
        painter.setPen(Qt.PenStyle.NoPen)
        painter.setBrush(color)
        painter.drawPolygon(
            QPolygon(
                [
                    QPoint(center_x - 4, center_y - 2),
                    QPoint(center_x + 4, center_y - 2),
                    QPoint(center_x, center_y + 3),
                ]
            )
        )


class CopyableTableWidget(QTableWidget):
    def __init__(self, parent: QWidget | None = None):
        super().__init__(parent)
        self.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectItems)
        self.setSelectionMode(QAbstractItemView.SelectionMode.ExtendedSelection)
        self.setContextMenuPolicy(Qt.ContextMenuPolicy.CustomContextMenu)
        self.customContextMenuRequested.connect(self.show_copy_menu)

    def keyPressEvent(self, event) -> None:
        if event.matches(QKeySequence.StandardKey.Copy):
            self.copy_selection()
            event.accept()
            return
        super().keyPressEvent(event)

    def show_copy_menu(self, position) -> None:
        index = self.indexAt(position)
        if index.isValid() and not self.selectionModel().isSelected(index):
            self.setCurrentCell(
                index.row(),
                index.column(),
                QItemSelectionModel.SelectionFlag.ClearAndSelect,
            )
        if not self.selectedIndexes():
            return
        menu = QMenu(self)
        menu.addAction("复制", self.copy_selection)
        menu.exec(self.viewport().mapToGlobal(position))

    def copy_selection(self) -> None:
        indexes = self.selectedIndexes()
        if not indexes:
            return
        selected = {(index.row(), index.column()) for index in indexes}
        rows = range(min(row for row, _ in selected), max(row for row, _ in selected) + 1)
        columns = range(
            min(column for _, column in selected),
            max(column for _, column in selected) + 1,
        )
        copied_rows = []
        for row in rows:
            values = []
            for column in columns:
                item = self.item(row, column)
                value = item.text() if item is not None else ""
                values.append(value.replace("\r\n", " ").replace("\n", " "))
            copied_rows.append("\t".join(values))
        QApplication.clipboard().setText("\n".join(copied_rows))
        show_toast(self, "复制成功")


class ProjectCard(QFrame):
    def __init__(self, project: Project, document_count: int, open_project, remove_project):
        super().__init__()
        self.setObjectName("projectCard")
        self.setMinimumHeight(76)
        layout = QHBoxLayout(self)
        layout.setContentsMargins(16, 10, 12, 10)
        layout.setSpacing(12)

        labels = QVBoxLayout()
        labels.setSpacing(4)
        name = QLabel(project.name)
        name.setObjectName("projectName")
        details = QLabel(f"{document_count} 个 PDF  ·  创建于 {project.created_at[:10]}")
        details.setObjectName("muted")
        labels.addWidget(name)
        labels.addWidget(details)
        layout.addLayout(labels, 1)

        open_button = QPushButton("打开")
        open_button.clicked.connect(lambda: open_project(project))
        layout.addWidget(open_button)
        remove_button = QPushButton("移除")
        remove_button.setObjectName("danger")
        remove_button.clicked.connect(lambda: remove_project(project))
        layout.addWidget(remove_button)


class TrashDialog(QDialog):
    def __init__(self, repository: ProjectRepository, on_changed, parent: QWidget | None = None):
        super().__init__(parent)
        self.repository = repository
        self.on_changed = on_changed
        self.setWindowTitle("回收站")
        self.resize(620, 420)

        layout = QVBoxLayout(self)
        self.items = QTableWidget(0, 2)
        self.items.setHorizontalHeaderLabels(["项目", "创建时间"])
        self.items.setSelectionBehavior(QAbstractItemView.SelectionBehavior.SelectRows)
        self.items.setSelectionMode(QAbstractItemView.SelectionMode.SingleSelection)
        self.items.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.items.verticalHeader().setVisible(False)
        self.items.horizontalHeader().setSectionResizeMode(
            0, QHeaderView.ResizeMode.Stretch
        )
        self.items.horizontalHeader().setSectionResizeMode(
            1, QHeaderView.ResizeMode.ResizeToContents
        )
        self.items.itemSelectionChanged.connect(self.update_buttons)
        layout.addWidget(self.items, 1)

        buttons = QHBoxLayout()
        close_button = QPushButton("关闭")
        close_button.clicked.connect(self.accept)
        buttons.addWidget(close_button)
        buttons.addStretch()
        self.restore_button = QPushButton("还原")
        self.restore_button.setObjectName("primary")
        self.restore_button.clicked.connect(self.restore_selected)
        self.delete_button = QPushButton("永久删除")
        self.delete_button.setObjectName("danger")
        self.delete_button.clicked.connect(self.delete_selected)
        buttons.addWidget(self.delete_button)
        self.empty_button = QPushButton("清空回收站")
        self.empty_button.setObjectName("danger")
        self.empty_button.clicked.connect(self.empty_trash)
        buttons.addWidget(self.empty_button)
        buttons.addWidget(self.restore_button)
        layout.addLayout(buttons)
        self.refresh()

    def refresh(self) -> None:
        projects = self.repository.list_trash()
        self.items.setRowCount(max(len(projects), 1))
        if not projects:
            empty_item = QTableWidgetItem("回收站为空")
            empty_item.setFlags(Qt.ItemFlag.NoItemFlags)
            self.items.setItem(0, 0, empty_item)
            self.items.setItem(0, 1, QTableWidgetItem(""))
        for row, project in enumerate(projects):
            name_item = QTableWidgetItem(project.name)
            name_item.setData(Qt.ItemDataRole.UserRole, project.id)
            self.items.setItem(row, 0, name_item)
            self.items.setItem(row, 1, QTableWidgetItem(project.created_at[:10]))
        self.update_buttons()

    def selected_project(self) -> Project | None:
        rows = self.items.selectionModel().selectedRows()
        if not rows:
            return None
        project_id = self.items.item(rows[0].row(), 0).data(Qt.ItemDataRole.UserRole)
        return next(
            (project for project in self.repository.list_trash() if project.id == project_id),
            None,
        )

    def update_buttons(self) -> None:
        has_selection = self.selected_project() is not None
        self.restore_button.setEnabled(has_selection)
        self.delete_button.setEnabled(has_selection)
        self.empty_button.setEnabled(bool(self.repository.list_trash()))

    def restore_selected(self) -> None:
        project = self.selected_project()
        if project is None:
            return
        try:
            self.repository.restore_from_trash(project)
            self.refresh()
            self.on_changed()
        except (OSError, ValueError) as error:
            show_message(self, QMessageBox.Icon.Critical, "还原失败", str(error))

    def delete_selected(self) -> None:
        project = self.selected_project()
        if project is None:
            return
        confirmed = confirm_action(
            self,
            "永久删除",
            f"确实删除“{project.name}”吗？此操作无法撤销。",
            confirm_text="确实删除",
        )
        if not confirmed:
            return
        try:
            self.repository.permanently_delete(project)
            self.refresh()
            self.on_changed()
        except (OSError, ValueError) as error:
            self.refresh()
            show_message(
                self,
                QMessageBox.Icon.Critical,
                "删除失败",
                filesystem_error_text(error)
                if isinstance(error, OSError)
                else str(error),
            )

    def empty_trash(self) -> None:
        if not self.repository.list_trash():
            return
        confirmed = confirm_action(
            self,
            "清空回收站",
            "确定清空回收站吗？其中的项目将被永久删除，无法还原。",
            confirm_text="确定清空",
        )
        if not confirmed:
            return
        try:
            self.repository.empty_trash()
            self.refresh()
            self.on_changed()
        except OSError as error:
            self.refresh()
            self.on_changed()
            show_message(
                self,
                QMessageBox.Icon.Critical,
                "清空失败",
                filesystem_error_text(error),
            )


class SettingsPage(QWidget):
    def __init__(
        self,
        data_root: Path | None,
        choose_root,
        back,
    ):
        super().__init__()
        self.data_root = data_root
        self.choose_root = choose_root
        self.back = back

        root = QVBoxLayout(self)
        root.setContentsMargins(40, 28, 40, 28)
        root.setSpacing(18)
        header = QHBoxLayout()
        back_button = QPushButton("‹  返回项目")
        back_button.setObjectName("quiet")
        back_button.clicked.connect(self.back)
        header.addWidget(back_button)
        title = QLabel("设置")
        title.setObjectName("title")
        header.addWidget(title)
        header.addStretch()
        root.addLayout(header)

        self.root_warning = QFrame()
        self.root_warning.setObjectName("warningBanner")
        warning_layout = QHBoxLayout(self.root_warning)
        warning_layout.setContentsMargins(14, 8, 14, 8)
        warning_text = QLabel(
            "请先选择软件工作目录，建议选择非 C 盘目录"
        )
        warning_text.setObjectName("warningText")
        warning_layout.addWidget(warning_text)
        root.addWidget(self.root_warning)

        self.rows_layout = QVBoxLayout()
        self.rows_layout.setSpacing(10)
        root.addLayout(self.rows_layout)
        root.addStretch(1)
        self.refresh()

    def set_data_root(self, data_root: Path) -> None:
        self.data_root = data_root
        self.refresh()

    def refresh(self) -> None:
        self.root_warning.setVisible(self.data_root is None)
        while self.rows_layout.count():
            item = self.rows_layout.takeAt(0)
            widget = item.widget()
            if widget:
                widget.deleteLater()

        cache_path = QStandardPaths.writableLocation(
            QStandardPaths.StandardLocation.CacheLocation
        )
        root_path = self.data_root
        project_pattern = root_path / "projects" / "<项目目录>" if root_path else None
        database_path = root_path / "financial_report.sqlite3" if root_path else None

        root_card = QFrame()
        root_card.setObjectName("surface")
        root_row = QHBoxLayout(root_card)
        root_row.setContentsMargins(16, 12, 16, 12)
        root_label = QLabel("PDFDataStudio 根目录")
        root_label.setMinimumWidth(150)
        root_label.setObjectName("muted")
        root_value = QLabel(str(root_path) if root_path else "未设置")
        root_value.setTextInteractionFlags(Qt.TextInteractionFlag.TextSelectableByMouse)
        root_value.setWordWrap(True)
        root_value.setMinimumWidth(0)
        root_value.setSizePolicy(
            QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred
        )
        select_button = QPushButton("选择目录")
        select_button.setObjectName("primary")
        select_button.clicked.connect(self.choose_root)
        root_row.addWidget(root_label)
        root_row.addWidget(root_value, 1)
        root_row.addWidget(select_button)
        self.rows_layout.addWidget(root_card)

        values = [
            ("SQLite 数据库", str(database_path) if database_path else "—"),
            ("PDF 文件", str(project_pattern / "pdfs") if project_pattern else "—"),
            (
                "提取结果",
                f"{database_path} · extracted_tables" if database_path else "—",
            ),
            ("Excel 导出", str(project_pattern / "exports") if project_pattern else "—"),
            (
                "回收站",
                str(project_pattern.parent / ".trash") if project_pattern else "—",
            ),
            ("缓存目录", cache_path or "未设置"),
        ]
        for title, value in values:
            card = QFrame()
            card.setObjectName("surface")
            row = QHBoxLayout(card)
            row.setContentsMargins(16, 12, 16, 12)
            label = QLabel(title)
            label.setMinimumWidth(110)
            label.setObjectName("muted")
            value_label = QLabel(value)
            value_label.setTextInteractionFlags(
                Qt.TextInteractionFlag.TextSelectableByMouse
            )
            value_label.setWordWrap(True)
            value_label.setMinimumWidth(0)
            value_label.setSizePolicy(
                QSizePolicy.Policy.Ignored, QSizePolicy.Policy.Preferred
            )
            row.addWidget(label)
            row.addWidget(value_label, 1)
            self.rows_layout.addWidget(card)


class ProjectHub(QWidget):
    def __init__(
        self,
        repository: ProjectRepository | None,
        open_project,
        open_settings,
    ):
        super().__init__()
        self.repository = repository
        self.open_project = open_project
        self.open_settings = open_settings
        layout = QVBoxLayout(self)
        layout.setContentsMargins(48, 34, 48, 34)
        layout.setSpacing(18)

        top = QHBoxLayout()
        top.addWidget(self._label("项目", "title"), alignment=Qt.AlignmentFlag.AlignBottom)
        top.addStretch()
        settings_button = QPushButton("设置")
        settings_button.clicked.connect(self.open_settings)
        top.addWidget(settings_button, alignment=Qt.AlignmentFlag.AlignBottom)
        self.trash_button = QPushButton("回收站")
        self.trash_button.clicked.connect(self.open_trash)
        top.addWidget(self.trash_button, alignment=Qt.AlignmentFlag.AlignBottom)
        create = QPushButton("＋  新建项目")
        create.setObjectName("primary")
        create.setMinimumHeight(42)
        create.clicked.connect(self.create_project)
        top.addWidget(create, alignment=Qt.AlignmentFlag.AlignBottom)
        layout.addLayout(top)

        self.projects = QListWidget()
        self.projects.setHorizontalScrollBarPolicy(
            Qt.ScrollBarPolicy.ScrollBarAlwaysOff
        )
        self.projects.setSpacing(6)
        layout.addWidget(self.projects, 1)
        self.refresh()

    def set_repository(self, repository: ProjectRepository | None) -> None:
        self.repository = repository
        self.refresh()

    @staticmethod
    def _label(text: str, object_name: str) -> QLabel:
        label = QLabel(text)
        label.setObjectName(object_name)
        return label

    def refresh(self) -> None:
        projects = self.repository.list_projects() if self.repository else []
        self.projects.clear()
        trash_count = len(self.repository.list_trash()) if self.repository else 0
        self.trash_button.setText(f"回收站 ({trash_count})")
        self.trash_button.setEnabled(self.repository is not None)
        if not projects:
            item = QListWidgetItem("暂无项目")
            item.setFlags(Qt.ItemFlag.NoItemFlags)
            self.projects.addItem(item)
            return
        for project in projects:
            documents = self.repository.list_documents(project)
            item = QListWidgetItem()
            item.setSizeHint(QSize(0, 76))
            self.projects.addItem(item)
            self.projects.setItemWidget(
                item,
                ProjectCard(
                    project,
                    len(documents),
                    self.open_project,
                    self.remove_project,
                ),
            )
        self._sync_project_card_widths()

    def _sync_project_card_widths(self) -> None:
        if not self.projects.isVisible():
            return
        width = self.projects.viewport().width()
        if width <= 0:
            return
        for row in range(self.projects.count()):
            item = self.projects.item(row)
            item.setSizeHint(QSize(width, 76))
            card = self.projects.itemWidget(item)
            if card is not None:
                card.setFixedWidth(width)
        self.projects.doItemsLayout()
        if self.projects.viewport().width() != width:
            QTimer.singleShot(0, self._sync_project_card_widths)

    def resizeEvent(self, event) -> None:
        super().resizeEvent(event)
        QTimer.singleShot(0, self._sync_project_card_widths)

    def remove_project(self, project: Project) -> None:
        if self.repository is None:
            self.open_settings()
            return
        confirmed = confirm_action(
            self,
            "移至回收站",
            f"确定移除“{project.name}”吗？项目将移至回收站，可还原。",
            confirm_text="移除",
        )
        if not confirmed:
            return
        try:
            trashed_project = self.repository.move_to_trash(project)
            self.refresh()
            if Path(trashed_project.path).resolve() == Path(project.path).resolve():
                show_toast(self, "已移入回收站，文件暂留原目录")
        except (OSError, ValueError) as error:
            show_message(self, QMessageBox.Icon.Critical, "移除失败", str(error))

    def open_trash(self) -> None:
        if self.repository is None:
            self.open_settings()
            return
        dialog = TrashDialog(self.repository, self.refresh, self)
        dialog.exec()
        self.refresh()

    def create_project(self) -> None:
        if self.repository is None:
            self.open_settings()
            return
        dialog = ProjectNameDialog(self)
        if dialog.exec() != QDialog.DialogCode.Accepted:
            return
        name = dialog.name_input.text()
        try:
            project = self.repository.create_project(name)
            self.refresh()
            self.open_project(project)
        except (OSError, ValueError) as error:
            show_message(self, QMessageBox.Icon.Warning, "无法创建项目", str(error))

class Workspace(QWidget):
    def __init__(self, repository: ProjectRepository, project: Project, back, open_settings):
        super().__init__()
        self.repository = repository
        self.project = project
        self.back = back
        self.open_settings = open_settings
        self._workers: dict[str, PdfExtractionWorker] = {}
        self._queued = 0
        self._completed = 0
        self._run_failed = 0
        self._is_extracting = False

        root = QVBoxLayout(self)
        root.setContentsMargins(24, 18, 24, 18)
        root.setSpacing(14)

        header = QHBoxLayout()
        self.back_button = QPushButton("‹  所有项目")
        self.back_button.setObjectName("quiet")
        self.back_button.clicked.connect(self.back)
        header.addWidget(self.back_button)
        divider = QLabel("/")
        divider.setObjectName("muted")
        header.addWidget(divider)
        project_block = QVBoxLayout()
        project_block.setSpacing(2)
        project_block.addWidget(self._label(project.name, "title"))
        header.addLayout(project_block)
        header.addStretch()
        self.add_button = QPushButton("＋  添加 PDF")
        self.add_button.clicked.connect(self.add_pdfs)
        header.addWidget(self.add_button)
        self.export_button = QPushButton("导出 Excel")
        self.export_button.clicked.connect(self.export_excel)
        header.addWidget(self.export_button)
        settings_button = QPushButton("设置")
        settings_button.clicked.connect(self.open_settings)
        header.addWidget(settings_button)
        self.extract_button = QPushButton("全部提取")
        self.extract_button.setObjectName("primary")
        self.extract_button.clicked.connect(self.extract_pdfs)
        header.addWidget(self.extract_button)
        root.addLayout(header)

        engine_settings = QHBoxLayout()
        self.engine_label = QLabel("提取引擎")
        self.engine_label.setObjectName("muted")
        engine_settings.addWidget(self.engine_label)
        self.engine_combo = ArrowComboBox()
        self.engine_combo.addItem("pdfplumber", "pdfplumber")
        self.engine_combo.addItem("Camelot", "camelot")
        self.engine_combo.setCurrentIndex(1)
        engine_settings.addWidget(self.engine_combo)
        self.strategy_label = QLabel("表格类型")
        self.strategy_label.setObjectName("muted")
        engine_settings.addWidget(self.strategy_label)
        self.strategy_value = QLabel("有边框")
        self.strategy_value.setObjectName("muted")
        engine_settings.addWidget(self.strategy_value)
        engine_settings.addStretch()
        root.addLayout(engine_settings)

        self.stats_row = QHBoxLayout()
        self.stats_labels: dict[str, QLabel] = {}
        for key, title in (
            ("documents", "PDF 文件"),
            ("tables", "已识别表格"),
            ("errors", "需要检查"),
        ):
            card = QFrame()
            card.setObjectName("surface")
            card_layout = QHBoxLayout(card)
            card_layout.setContentsMargins(14, 10, 14, 10)
            val = QLabel("0")
            val.setObjectName("metric")
            self.stats_labels[key] = val
            text_layout = QVBoxLayout()
            text_layout.addWidget(QLabel(title))
            text_layout.addWidget(val)
            card_layout.addLayout(text_layout)
            self.stats_row.addWidget(card)
        root.addLayout(self.stats_row)

        self.tabs = QTabWidget()
        files_page = QWidget()
        files_layout = QVBoxLayout(files_page)
        files_layout.setContentsMargins(14, 12, 14, 12)
        toolbar = QHBoxLayout()
        toolbar.addWidget(self._label("PDF 文件", "title"))
        toolbar.addStretch()
        files_layout.addLayout(toolbar)
        self.file_table = QTableWidget()
        self.file_table.setColumnCount(7)
        self.file_table.setHorizontalHeaderLabels(
            ["文件名", "页数", "表格数", "状态", "引擎", "错误信息", "操作"]
        )
        self.file_table.setSelectionMode(QAbstractItemView.SelectionMode.NoSelection)
        self.file_table.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.file_table.setAlternatingRowColors(True)
        self.file_table.verticalHeader().setVisible(False)
        file_header = self.file_table.horizontalHeader()
        file_header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        file_header.setSectionResizeMode(5, QHeaderView.ResizeMode.Stretch)
        file_header.setSectionResizeMode(6, QHeaderView.ResizeMode.Interactive)
        file_header.setMinimumSectionSize(56)
        file_header.setStretchLastSection(False)
        for column, width in enumerate((260, 68, 76, 88, 100, 220, 220)):
            self.file_table.setColumnWidth(column, width)
        files_layout.addWidget(self.file_table, 1)
        self.tabs.addTab(files_page, "PDF 文件")

        self.preview_page = QWidget()
        preview_layout = QVBoxLayout(self.preview_page)
        preview_layout.setContentsMargins(14, 12, 14, 12)
        preview_bar = QHBoxLayout()
        preview_bar.addWidget(self._label("提取预览", "title"))
        preview_bar.addStretch()
        self.preview_document = ArrowComboBox()
        self.preview_document.setMaximumWidth(280)
        self.preview_document.currentIndexChanged.connect(self.refresh_preview_tables)
        preview_bar.addWidget(self.preview_document)
        self.preview_table = ArrowComboBox()
        self.preview_table.setMaximumWidth(220)
        self.preview_table.currentIndexChanged.connect(self.show_preview)
        preview_bar.addWidget(self.preview_table)
        preview_layout.addLayout(preview_bar)
        self.preview_hint = self._label("暂无数据", "muted")
        preview_layout.addWidget(self.preview_hint)
        self.preview_grid = CopyableTableWidget()
        self.preview_grid.setEditTriggers(QAbstractItemView.EditTrigger.NoEditTriggers)
        self.preview_grid.setAlternatingRowColors(True)
        self.preview_grid.setWordWrap(True)
        self.preview_grid.setTextElideMode(Qt.TextElideMode.ElideNone)
        self.preview_grid.verticalHeader().setVisible(True)
        preview_header = self.preview_grid.horizontalHeader()
        preview_header.setSectionResizeMode(QHeaderView.ResizeMode.Interactive)
        preview_header.setMinimumSectionSize(56)
        preview_header.setDefaultSectionSize(150)
        preview_header.setStretchLastSection(True)
        preview_layout.addWidget(self.preview_grid, 1)
        self.sheet_bar = QTabBar()
        self.sheet_bar.setObjectName("sheetBar")
        self.sheet_bar.setShape(QTabBar.Shape.RoundedSouth)
        self.sheet_bar.setExpanding(False)
        self.sheet_bar.setFixedHeight(32)
        self.sheet_bar.currentChanged.connect(self.show_preview)
        self.sheet_bar.setVisible(False)
        preview_layout.addWidget(self.sheet_bar)
        self._preview_tables = []
        self.tabs.addTab(self.preview_page, "表格预览")
        root.addWidget(self.tabs, 1)

        footer = QHBoxLayout()
        self.progress_label = self._label("就绪", "muted")
        footer.addWidget(self.progress_label)
        footer.addStretch()
        self.progress = QProgressBar()
        self.progress.setMinimumWidth(100)
        self.progress.setMaximumWidth(210)
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        footer.addWidget(self.progress)
        root.addLayout(footer)
        self.refresh()

    @staticmethod
    def _label(text: str, object_name: str) -> QLabel:
        label = QLabel(text)
        label.setObjectName(object_name)
        return label

    def update_extract_button(self) -> None:
        documents = self.repository.list_documents(self.project)
        self.extract_button.setText("全部提取")
        can_extract = any(document.status != "已完成" for document in documents)
        self.extract_button.setEnabled(can_extract and not self._is_extracting)

    def refresh(self) -> None:
        documents = self.repository.list_documents(self.project)
        self.file_table.setRowCount(len(documents))
        for row, document in enumerate(documents):
            values = [
                document.name,
                str(document.page_count) if document.page_count else "—",
                str(document.table_count) if document.status == "已完成" else "—",
                document.status,
                document.engine if document.status == "已完成" else "—",
                document.error,
            ]
            for column, value in enumerate(values):
                item = QTableWidgetItem(value)
                item.setData(Qt.ItemDataRole.UserRole, document.id)
                if column in (1, 2, 3):
                    item.setTextAlignment(Qt.AlignmentFlag.AlignCenter)
                self.file_table.setItem(row, column, item)
            actions = QWidget()
            action_layout = QHBoxLayout(actions)
            action_layout.setContentsMargins(8, 0, 8, 0)
            action_layout.setSpacing(8)
            remove_button = QPushButton("移除")
            remove_button.setObjectName("danger")
            remove_button.clicked.connect(
                lambda _checked=False, document_id=document.id: self.remove_document(
                    document_id
                )
            )
            remove_button.setMinimumHeight(34)
            action_layout.addWidget(remove_button)
            action_layout.addStretch()
            if document.status == "已完成":
                if document.table_count:
                    primary_button = QPushButton("查看结果")
                    primary_button.clicked.connect(
                        lambda _checked=False, document_id=document.id: self.view_results(
                            document_id
                        )
                    )
                else:
                    primary_button = self._create_extract_action(
                        document, "重新提取"
                    )
            else:
                extract_label = "重试" if document.status == "失败" else "提取"
                primary_button = self._create_extract_action(document, extract_label)
            primary_button.setObjectName("primary")
            primary_button.setMinimumWidth(88)
            primary_button.setMinimumHeight(34)
            action_layout.addWidget(primary_button)
            remove_button.setMinimumWidth(76)
            self.file_table.setCellWidget(row, 6, actions)
            self.file_table.setRowHeight(row, 44)
        self.stats_labels["documents"].setText(str(len(documents)))
        self.stats_labels["tables"].setText(
            str(sum(document.table_count for document in documents))
        )
        self.stats_labels["errors"].setText(
            str(sum(document.status == "失败" for document in documents))
        )
        self.update_extract_button()
        self.export_button.setEnabled(any(document.status == "已完成" for document in documents))
        self.refresh_preview_documents(documents)

    def _create_extract_action(self, document: Document, label: str) -> QPushButton:
        button = QPushButton(label)
        button.clicked.connect(
            lambda _checked=False, document_id=document.id: self.extract_document(
                document_id
            )
        )
        return button

    def view_results(self, document_id: str) -> None:
        index = self.preview_document.findData(document_id)
        if index < 0:
            return
        self.tabs.setCurrentWidget(self.preview_page)
        self.preview_document.blockSignals(True)
        self.preview_document.setCurrentIndex(index)
        self.preview_document.blockSignals(False)
        self.refresh_preview_tables()

    def refresh_preview_documents(self, documents: list[Document] | None = None) -> None:
        if documents is None:
            documents = self.repository.list_documents(self.project)
        available = [item for item in documents if item.status == "已完成" and item.table_count]
        selected_id = self.preview_document.currentData()
        self.preview_document.blockSignals(True)
        self.preview_document.clear()
        for document in available:
            self.preview_document.addItem(document.name, document.id)
        if selected_id:
            index = self.preview_document.findData(selected_id)
            if index >= 0:
                self.preview_document.setCurrentIndex(index)
        self.preview_document.blockSignals(False)
        self.refresh_preview_tables()

    def refresh_preview_tables(self) -> None:
        document_id = self.preview_document.currentData()
        self.preview_table.blockSignals(True)
        self.preview_table.clear()
        self.sheet_bar.blockSignals(True)
        while self.sheet_bar.count():
            self.sheet_bar.removeTab(0)
        self._preview_tables = []
        if document_id:
            _, self._preview_tables = self.repository.load_extraction(
                self.project, document_id
            )
            for table in self._preview_tables:
                self.preview_table.addItem(
                    f"第 {table.page} 页 · 表格 {table.index}"
                )
                self.sheet_bar.addTab(f"P{table.page}-T{table.index}")
        self.sheet_bar.setVisible(bool(self._preview_tables))
        if self._preview_tables:
            self.preview_table.setCurrentIndex(0)
            self.sheet_bar.setCurrentIndex(0)
        self.preview_table.blockSignals(False)
        self.sheet_bar.blockSignals(False)
        if self._preview_tables:
            self.show_preview(0)
        else:
            self.show_preview(-1)

    def show_preview(self, table_index: int) -> None:
        document_id = self.preview_document.currentData()
        if (
            not document_id
            or table_index < 0
            or table_index >= len(self._preview_tables)
        ):
            self.preview_grid.clear()
            self.preview_grid.setRowCount(0)
            self.preview_grid.setColumnCount(0)
            self.preview_hint.setText("暂无数据")
            return
        self.preview_table.blockSignals(True)
        self.preview_table.setCurrentIndex(table_index)
        self.preview_table.blockSignals(False)
        self.sheet_bar.blockSignals(True)
        self.sheet_bar.setCurrentIndex(table_index)
        self.sheet_bar.blockSignals(False)
        table = self._preview_tables[table_index]
        columns = max((len(row) for row in table.rows), default=0)
        self.preview_grid.clear()
        self.preview_grid.setRowCount(len(table.rows))
        self.preview_grid.setColumnCount(columns)
        self.preview_grid.setHorizontalHeaderLabels(
            [f"列 {column + 1}" for column in range(columns)]
        )
        for row_index, row in enumerate(table.rows):
            for column_index, value in enumerate(row):
                text = value or ""
                item = QTableWidgetItem(text)
                if text:
                    item.setToolTip(text)
                item.setFlags(item.flags() & ~Qt.ItemFlag.ItemIsEditable)
                self.preview_grid.setItem(row_index, column_index, item)
        metrics = QFontMetrics(self.preview_grid.font())
        for column in range(columns):
            content_width = max(
                (
                    metrics.horizontalAdvance(line)
                    for row in range(min(len(table.rows), 100))
                    if self.preview_grid.item(row, column)
                    for line in (
                        self.preview_grid.item(row, column).text().splitlines()
                        or [""]
                    )
                ),
                default=0,
            )
            self.preview_grid.setColumnWidth(
                column, min(max(content_width + 32, 120), 480)
            )
        self.preview_grid.resizeRowsToContents()
        line_height = metrics.height()
        default_row_height = self.preview_grid.verticalHeader().defaultSectionSize()
        for row_index, row in enumerate(table.rows):
            visible_lines = max(
                (len((value or "").splitlines()) or 1 for value in row),
                default=1,
            )
            self.preview_grid.setRowHeight(
                row_index, max(default_row_height, line_height * visible_lines + 12)
            )
        document = next(
            (item for item in self.repository.list_documents(self.project) if item.id == document_id),
            None,
        )
        self.preview_hint.setText(
            f"{document.name if document else ''}  ·  {table.engine} / {table.strategy}  ·  "
            f"第 {table.page} 页 / 表格 {table.index}  ·  "
            f"{len(table.rows)} 行 × {columns} 列"
        )

    def add_pdfs(self) -> None:
        paths, _ = QFileDialog.getOpenFileNames(
            self, "选择 PDF 文件", "", "PDF 文件 (*.pdf)"
        )
        if not paths:
            return
        try:
            added, duplicates = self.repository.add_pdfs(self.project, paths)
            self.refresh()
            self.progress_label.setText(f"已添加 {len(added)} 个 PDF 到「{self.project.name}」。")
            if duplicates:
                show_message(
                    self,
                    QMessageBox.Icon.Information,
                    "跳过重复文件",
                    "以下文件与本项目中已有文件内容相同，已跳过：\n"
                    + "\n".join(duplicates[:12]),
                )
        except (OSError, ValueError) as error:
            show_message(self, QMessageBox.Icon.Critical, "添加失败", str(error))

    def remove_document(self, document_id: str) -> None:
        document = next(
            (
                item
                for item in self.repository.list_documents(self.project)
                if item.id == document_id
            ),
            None,
        )
        if document is None:
            return
        confirmed = confirm_action(
            self,
            "移除 PDF",
            f"将从「{self.project.name}」中移除“{document.name}”及其提取结果。原始文件不会受影响。",
        )
        if not confirmed:
            return
        try:
            self.repository.remove_documents(self.project, {document_id})
            self.refresh()
        except (OSError, ValueError) as error:
            show_message(self, QMessageBox.Icon.Critical, "移除失败", str(error))

    def extract_pdfs(self) -> None:
        documents = [
            document
            for document in self.repository.list_documents(self.project)
            if document.status != "已完成"
        ]
        if not documents:
            return
        self._start_extraction(documents)

    def extract_document(self, document_id: str) -> None:
        document = next(
            (
                item
                for item in self.repository.list_documents(self.project)
                if item.id == document_id
            ),
            None,
        )
        if document is None:
            return
        self._start_extraction([document])

    def _start_extraction(self, documents: list[Document]) -> None:
        if self._is_extracting or not documents:
            return
        self._queued = len(documents)
        self._completed = 0
        self._run_failed = 0
        self._is_extracting = True
        self.progress.setRange(0, 100)
        self.progress.setValue(0)
        self.extract_button.setEnabled(False)
        self.add_button.setEnabled(False)
        self.back_button.setEnabled(False)
        self.engine_combo.setEnabled(False)
        self.file_table.setEnabled(False)
        self.progress_label.setText(f"正在排队提取 {len(documents)} 个 PDF…")
        pool = QThreadPool.globalInstance()
        pool.setMaxThreadCount(min(3, max(1, pool.maxThreadCount())))
        engine = self.engine_combo.currentData()
        strategy = "lines" if engine == "pdfplumber" else "lattice"
        for document in documents:
            worker = PdfExtractionWorker(
                document.id,
                str(self.repository.document_path(self.project, document)),
                engine=engine,
                strategy=strategy,
            )
            self._workers[document.id] = worker
            worker.signals.progress.connect(self.update_progress)
            worker.signals.succeeded.connect(self.extraction_succeeded)
            worker.signals.failed.connect(self.extraction_failed)
            pool.start(worker)

    def update_progress(self, document_id: str, current: int, total: int) -> None:
        document = next(
            (item for item in self.repository.list_documents(self.project) if item.id == document_id),
            None,
        )
        self.progress_label.setText(
            f"正在提取 {document.name if document else 'PDF'} · 第 {current}/{total} 页"
        )
        self.progress.setRange(0, total)
        self.progress.setValue(current)

    def extraction_succeeded(
        self, document_id: str, page_count: int, tables: object, engine: str
    ) -> None:
        try:
            self.repository.save_extraction(
                self.project, document_id, page_count, tables, engine
            )
        except (OSError, ValueError) as error:
            self.extraction_failed(document_id, f"保存提取结果失败：{error}")
            return
        self._finish_one(document_id, None)

    def extraction_failed(self, document_id: str, message: str) -> None:
        try:
            self.repository.save_error(self.project, document_id, message)
        except (OSError, ValueError):
            pass
        self._run_failed += 1
        self._finish_one(document_id, message)

    def _finish_one(self, document_id: str, error: str | None) -> None:
        self._workers.pop(document_id, None)
        self._completed += 1
        is_batch_finished = self._completed >= self._queued
        if is_batch_finished:
            self._is_extracting = False
        self.refresh()
        if is_batch_finished:
            self.extract_button.setEnabled(True)
            self.add_button.setEnabled(True)
            self.back_button.setEnabled(True)
            self.engine_combo.setEnabled(True)
            self.file_table.setEnabled(True)
            self.progress_label.setText(
                f"提取完成 · {self._queued - self._run_failed} 个完成"
                + (f" · {self._run_failed} 个失败，可重试" if self._run_failed else "")
            )
            self.progress.setRange(0, 100)
            self.progress.setValue(100)
            if error:
                show_message(
                    self,
                    QMessageBox.Icon.Warning,
                    "部分 PDF 提取失败",
                    "单个文件失败不会影响其他文件。请查看文件列表中的错误信息。",
                )
        else:
            self.progress_label.setText(f"已处理 {self._completed}/{self._queued} 个文件…")

    def export_excel(self) -> None:
        documents = [
            item for item in self.repository.list_documents(self.project) if item.status == "已完成"
        ]
        tables_by_document = [
            (item.name, self.repository.load_extraction(self.project, item.id)[1])
            for item in documents
        ]
        default_path = (
            Path(self.project.path)
            / "exports"
            / f"{self.project.name}_提取结果.xlsx"
        )
        destination, _ = QFileDialog.getSaveFileName(
            self,
            "导出 Excel",
            str(default_path),
            "Excel 工作簿 (*.xlsx)",
        )
        if not destination:
            return
        if not destination.lower().endswith(".xlsx"):
            destination += ".xlsx"
        try:
            result = export_tables_to_excel(destination, tables_by_document)
            self.progress_label.setText(f"Excel 已导出：{result}")
            show_message(
                self,
                QMessageBox.Icon.Information,
                "导出成功",
                f"已保存至：\n{result}",
            )
        except (OSError, ValueError) as error:
            show_message(self, QMessageBox.Icon.Critical, "导出失败", str(error))


class MainWindow(QMainWindow):
    def __init__(self):
        super().__init__()
        self.setWindowTitle("YF专属工具")
        self.resize(1240, 800)
        self.preferences = QSettings()
        self.data_root: Path | None = None
        self.repository: ProjectRepository | None = None
        configured_root = self.preferences.value("data_root", "")
        if configured_root:
            try:
                self.data_root = ProjectRepository.validate_data_root(configured_root)
                self.repository = ProjectRepository(self.data_root / "projects")
            except (OSError, ValueError):
                self.preferences.remove("data_root")
                self.preferences.sync()
        self.stack = QStackedWidget()
        self.setCentralWidget(self.stack)
        self._settings_return_widget: QWidget | None = None
        self.hub = ProjectHub(self.repository, self.open_project, self.open_settings)
        self.stack.addWidget(self.hub)
        self.settings_page = SettingsPage(
            self.data_root, self.choose_data_root, self.return_from_settings
        )
        self.stack.addWidget(self.settings_page)
        self.workspace: Workspace | None = None
        self.stack.setCurrentWidget(self.hub)

    def choose_data_root(self) -> None:
        start_directory = str(self.data_root or Path.home())
        selected = QFileDialog.getExistingDirectory(
            self, "选择存储位置", start_directory
        )
        if not selected:
            return
        try:
            base_directory = ProjectRepository.validate_data_root(selected)
            root = (
                base_directory
                if base_directory.name.casefold() == "pdfdatastudio"
                else base_directory / "PDFDataStudio"
            )
            root.mkdir(parents=True, exist_ok=True)
        except (OSError, ValueError) as error:
            show_message(self, QMessageBox.Icon.Warning, "目录不可用", str(error))
            return
        self.set_data_root(root)

    def set_data_root(self, path: str | Path) -> None:
        if self.workspace and self.workspace._is_extracting:
            show_message(
                self,
                QMessageBox.Icon.Warning,
                "无法切换目录",
                "请等待 PDF 提取完成后再切换根目录。",
            )
            return
        try:
            root = ProjectRepository.validate_data_root(path)
            if self.data_root and root != self.data_root:
                confirmed = confirm_action(
                    self,
                    "切换根目录",
                    "切换后不会移动原目录中的项目数据。",
                    confirm_text="切换",
                )
                if not confirmed:
                    return
            repository = ProjectRepository(root / "projects")
        except (OSError, ValueError) as error:
            show_message(self, QMessageBox.Icon.Warning, "目录不可用", str(error))
            return

        self.preferences.setValue("data_root", str(root))
        self.preferences.sync()
        self.data_root = root
        self.repository = repository
        self.hub.set_repository(repository)
        self.settings_page.set_data_root(root)

        if self.workspace:
            self.stack.removeWidget(self.workspace)
            self.workspace.deleteLater()
            self.workspace = None
        self._settings_return_widget = self.hub
        self.stack.setCurrentWidget(self.hub)

    def open_settings(self) -> None:
        current = self.stack.currentWidget()
        if current is not self.settings_page:
            self._settings_return_widget = current
        self.settings_page.refresh()
        self.stack.setCurrentWidget(self.settings_page)

    def return_from_settings(self) -> None:
        target = self._settings_return_widget
        if target is not None and self.stack.indexOf(target) >= 0:
            self.stack.setCurrentWidget(target)
        else:
            self.show_hub()

    def open_project(self, project: Project) -> None:
        if self.repository is None:
            self.open_settings()
            return
        if self.workspace:
            self.stack.removeWidget(self.workspace)
            self.workspace.deleteLater()
        self.workspace = Workspace(
            self.repository, project, self.show_hub, self.open_settings
        )
        self.stack.addWidget(self.workspace)
        self.stack.setCurrentWidget(self.workspace)

    def show_hub(self) -> None:
        self.hub.refresh()
        self.stack.setCurrentWidget(self.hub)

    def closeEvent(self, event) -> None:
        if self.workspace and self.workspace._is_extracting:
            should_wait = confirm_action(
                self,
                "退出程序",
                "PDF 提取仍在进行。等待提取完成后退出吗？",
                confirm_text="等待并退出",
            )
            if not should_wait:
                event.ignore()
                return
            self.workspace.progress_label.setText("等待提取完成后退出…")
            self.repaint()
            QApplication.processEvents()
            QThreadPool.globalInstance().waitForDone()
            QApplication.processEvents()
        event.accept()


def run_app() -> int:
    app = QApplication.instance() or QApplication([])
    app.setApplicationName("PDFDataStudio")
    app.setOrganizationName("PDFDataStudio")
    app.setStyle("Fusion")
    app.setStyleSheet(STYLE)
    font = QFont("Segoe UI", 10)
    app.setFont(font)
    window = MainWindow()
    window.show()
    return app.exec()
