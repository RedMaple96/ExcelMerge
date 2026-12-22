"""主窗口模块 — MainWindow(QMainWindow)。

应用外壳：菜单栏 / 工具栏 / 状态栏 / 左右并排双表格视图。
负责文件加载、Sheet 切换、比较触发与同步滚动；差异可视化（Task 6）、
合并交互（Task 8）、保存备份（Task 9）等在此预留方法桩。
对应需求：FR-03（主窗口框架与双表格视图）。
"""

from __future__ import annotations

import math
import os
import shutil
from datetime import datetime
from typing import List, Optional, Sequence, Tuple

from PySide6.QtCore import QSettings, QSize, Qt
from PySide6.QtGui import (
    QAction,
    QBrush,
    QColor,
    QCursor,
    QGuiApplication,
    QKeySequence,
    QShortcut,
    QTextDocument,
    QTextOption,
)
from PySide6.QtWidgets import (
    QApplication,
    QComboBox,
    QDialog,
    QFileDialog,
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QMainWindow,
    QMenu,
    QMessageBox,
    QProgressBar,
    QSizePolicy,
    QStyle,
    QTableWidgetItem,
    QTableWidget,
    QToolBar,
    QVBoxLayout,
    QWidget,
)
from openpyxl.utils import get_column_letter

from src import __version__ as APP_VERSION
from src.core.chardiff import char_diff_ranges
from src.core.comparator import ColPair, DiffResult, ExcelComparator, RowPair
from src.core.excel_loader import ExcelLoader, SheetData
from src.core.merger import ExcelMerger
from src.gui.bottom_bar import BottomBar
from src.gui.column_settings_dialog import ColumnSettingsDialog
from src.gui.diff_birds_eye import DiffBirdsEyeView
from src.gui.diff_col_birds_eye import DiffColBirdsEyeView
from src.gui.diff_highlight_delegate import (
    CELL_WRAP_ROLE,
    HIGHLIGHT_RANGES_ROLE,
    DiffHighlightDelegate,
    escape_segment,
)
from src.gui.diff_table import DiffTableView
from src.gui.themes import is_dark_mode
from src.gui.workers import (
    CompareWorker,
    LoadWorkbookWorker,
    ReloadWorkbookWorker,
    SaveWorker,
    SheetDiffSummaryWorker,
)


class MainWindow(QMainWindow):
    """应用程序主窗口。"""

    # ------------------------------------------------------------------ #
    # 生命周期
    # ------------------------------------------------------------------ #
    def __init__(self) -> None:
        super().__init__()
        self.setWindowTitle("ExcelMerge — 无标题")
        self.resize(1600, 950)

        # ---- 共享状态 ----
        self.left_path: Optional[str] = None
        self.right_path: Optional[str] = None
        self.left_wb = None
        self.right_wb = None
        # data_only=True 副本，用于提取公式单元格的缓存计算值（检测公式相同但计算值不同）
        self.left_wb_cached = None
        self.right_wb_cached = None
        self.left_sheet_data: Optional[SheetData] = None
        self.right_sheet_data: Optional[SheetData] = None
        self.left_sheet_name: str = ""
        self.right_sheet_name: str = ""
        self.diff_result: Optional[DiffResult] = None
        self.key_cols: List[int] = []
        self.ignore_cols: List[int] = []
        self.show_row_numbers: bool = True
        self._sync_scroll_blocked: bool = False  # 同步滚动防递归守卫
        self._current_diff_pos: int = -1  # 差异导航游标（指向 diff_row_indices）
        self._current_col_diff_pos: int = -1  # 仅列结构差异时的列导航游标
        self._pending_status: str = ""  # 比较结束后要显示的状态（如 Sheet 差异定位结果）
        self._compare_worker: Optional[CompareWorker] = None  # 比较后台线程
        self._sheet_summary_worker: Optional[SheetDiffSummaryWorker] = None  # 全sheet差异预计算线程
        self._load_worker: Optional[LoadWorkbookWorker] = None  # 打开文件后台加载线程
        self._pending_load: Optional[tuple] = None  # 加载在途时排队的 (side, path) 请求
        self._reload_worker: Optional[ReloadWorkbookWorker] = None  # 保存后后台重载线程
        self._save_worker: Optional[SaveWorker] = None  # 手动保存后台线程
        # 所有启动过的后台线程的强引用集合：新任务可替换单项指针，但退出前
        # 必须等待包括被替换的旧任务在内的全部线程结束（否则 QThread 被销毁报错）。
        self._active_workers: set = set()
        self._merge_target: Optional[str] = None  # 外部合并工具模式下，须写回的真实工作区文件路径
        self._merge_target_side: Optional[str] = None  # 合并输出绑定的当前侧（交换后跟随）
        self._merge_input_paths: set = set()  # 外部合并会话的两个输入文件
        # 用户偏好：保存前是否自动备份原文件（可用菜单开关变更，持久化）
        self.settings = QSettings("ExcelMerge", "ExcelMerge")
        self._backup_enabled: bool = self.settings.value(
            "backup_before_save", False, type=bool
        )
        # 按侧别(left/right)跟踪脏状态与备份状态
        self._dirty = {"left": False, "right": False}  # 是否有未保存的修改
        self._backup_done = {"left": True, "right": True}  # 当前脏状态是否已备份
        # 右键菜单上下文（由 on_context_menu 填充，_ctx_* 回调读取）
        self._ctx_table: Optional[QTableWidget] = None
        self._ctx_aligned_idx: int = -1  # 对齐行索引（aligned_rows 下标）
        self._ctx_row: int = -1  # 视觉行
        self._ctx_col: int = -1  # 视觉列
        # 双击自适应状态：(row, col) -> 展开前尺寸，用于再次双击恢复
        self._fit_cells: dict = {}
        # SheetData 提取缓存：{(side, name): (gen, SheetData)}。
        # 重复切换同一 Sheet 时免重新提取（提取是 O(rows*cols) 的重操作）。
        # gen 为每侧代际计数：任何修改/重载/换文件都会递增使该侧缓存整体失效，
        # 确保缓存永远与当前 workbook 状态一致（不会返回过期数据）。
        self._sheet_data_cache: dict = {}
        self._sheet_cache_gen: dict = {"left": 0, "right": 0}
        # 差异渲染增量复位跟踪：上次渲染中设置过背景/高亮/隐藏的单元格与行。
        # 重渲染时只复位这些位置，避免全表扫描（大表切换过滤器提速）。
        self._painted_cells: dict = {}   # QTableWidget -> set[(row, col)]
        self._hidden_rows: dict = {}    # QTableWidget -> set[row]

        # ---- 底部导航栏相关状态 ----
        self._sheet_diff_summary: dict = {}  # sheet_name -> has_diff (bool)

        # ---- 构建界面 ----
        self._init_ui()
        self._init_menubar()
        self._init_toolbar()
        self._init_statusbar()
        self._init_connections()
        self._init_shortcuts()
        self._init_theme_listener()

    # ------------------------------------------------------------------ #
    # 中央界面（左右双面板）
    # ------------------------------------------------------------------ #
    def _init_ui(self) -> None:
        """构建中央控件：左右两个面板 + 底部导航栏。"""
        central = QWidget(self)
        self.setCentralWidget(central)
        central.setAcceptDrops(True)  # 启用窗口级拖拽接收

        outer = QVBoxLayout(central)
        outer.setContentsMargins(2, 2, 2, 0)
        outer.setSpacing(0)

        # ---- 上方：左右双面板 ----
        panels = QHBoxLayout()
        panels.setContentsMargins(0, 0, 0, 0)
        panels.setSpacing(2)

        # 左侧面板
        (
            self.left_file_label,
            self.left_sheet_combo,
            self.left_table,
        ) = self._make_panel(panels, "左侧")

        # 右侧面板
        (
            self.right_file_label,
            self.right_sheet_combo,
            self.right_table,
        ) = self._make_panel(panels, "右侧")

        # 最左侧：全局差异缩略图导航条（极窄纵列，红色刻度标记差异行）
        self.diff_birds_eye = DiffBirdsEyeView(self.left_table)
        panels.insertWidget(0, self.diff_birds_eye)

        outer.addLayout(panels, 1)

        # ---- 下方：列方向差异缩略图导航条（极窄横条，标记差异列）----
        self.diff_col_birds_eye = DiffColBirdsEyeView(self.left_table)
        outer.addWidget(self.diff_col_birds_eye)

        # ---- 下方：底部导航栏 ----
        self.bottom_bar = BottomBar(self)
        outer.addWidget(self.bottom_bar)

        self._configure_table(self.left_table)
        self._configure_table(self.right_table)

    def _make_panel(self, parent_layout: QHBoxLayout, title: str):
        """创建单个面板，返回 (file_label, sheet_combo, table)。"""
        panel = QWidget()
        layout = QVBoxLayout(panel)
        layout.setContentsMargins(1, 1, 1, 1)
        layout.setSpacing(2)

        # 标题区：文件信息 + Sheet 下拉
        header = QFrame()
        header.setFrameShape(QFrame.StyledPanel)
        header_layout = QVBoxLayout(header)
        header_layout.setContentsMargins(3, 2, 3, 2)
        header_layout.setSpacing(1)

        file_label = QLabel("未加载")
        file_label.setStyleSheet("font-weight: 600;")
        sheet_combo = QComboBox()
        sheet_combo.setToolTip(f"{title} Sheet 选择")
        header_layout.addWidget(file_label)
        header_layout.addWidget(sheet_combo)
        layout.addWidget(header)

        # 表格
        table = DiffTableView()
        layout.addWidget(table, 1)

        parent_layout.addWidget(panel, 1)
        return file_label, sheet_combo, table

    def _configure_table(self, table: QTableWidget) -> None:
        """配置 QTableWidget 的通用属性。"""
        # ExtendedSelection + SelectItems：支持 Ctrl/Shift 多选单元格，便于批量复制
        table.setSelectionMode(QTableWidget.ExtendedSelection)
        table.setSelectionBehavior(QTableWidget.SelectItems)
        # 单元格内字符级差异高亮（只高亮差异片段）
        table.setItemDelegate(DiffHighlightDelegate(table))
        table.setAlternatingRowColors(False)
        table.setEditTriggers(QTableWidget.NoEditTriggers)
        # 行号：使用 verticalHeader，可由 show_row_numbers 切换显隐
        table.verticalHeader().setVisible(self.show_row_numbers)
        table.verticalHeader().setDefaultAlignment(Qt.AlignCenter)
        # 紧凑行高：单行文字高度 + 少量上下留白，避免默认行距过高
        doc = QTextDocument()
        doc.setDefaultFont(table.font())
        doc.setDocumentMargin(0)
        doc.setPlainText("A")
        compact_row_height = int(math.ceil(doc.size().height())) + 4
        table.verticalHeader().setDefaultSectionSize(compact_row_height)
        hheader = table.horizontalHeader()
        hheader.setStretchLastSection(True)
        table.setHorizontalScrollMode(QTableWidget.ScrollPerPixel)
        table.setVerticalScrollMode(QTableWidget.ScrollPerPixel)
        # 拖拽接收：实际 drop 处理由 Task 7 完成，此处先开启标志
        table.setAcceptDrops(True)
        table.setDragEnabled(False)

    # ------------------------------------------------------------------ #
    # 菜单栏
    # ------------------------------------------------------------------ #
    def _init_menubar(self) -> None:
        """构建 5 个菜单：会话/编辑/视图/工具/帮助。"""
        menubar = self.menuBar()

        # ---- 会话(S) ----
        m_session = menubar.addMenu("会话(&S)")

        self.action_open_left = QAction("打开左", self)
        self.action_open_left.setShortcut(QKeySequence("Ctrl+L"))
        self.action_open_left.triggered.connect(self._on_open_left)
        m_session.addAction(self.action_open_left)

        self.action_open_right = QAction("打开右", self)
        self.action_open_right.setShortcut(QKeySequence("Ctrl+R"))
        self.action_open_right.triggered.connect(self._on_open_right)
        m_session.addAction(self.action_open_right)

        m_session.addSeparator()

        self.action_save = QAction("保存", self)
        self.action_save.setShortcut(QKeySequence.Save)
        self.action_save.triggered.connect(self.save)
        m_session.addAction(self.action_save)

        self.action_save_as = QAction("另存为", self)
        self.action_save_as.setShortcut(QKeySequence("Ctrl+Shift+S"))
        self.action_save_as.triggered.connect(self.save_as)
        m_session.addAction(self.action_save_as)

        self.action_auto_backup = QAction("保存前自动备份", self)
        self.action_auto_backup.setCheckable(True)
        self.action_auto_backup.setChecked(self._backup_enabled)
        self.action_auto_backup.setToolTip(
            "开启后，存在未保存修改时，保存前会先创建一份"
            "<文件名>_backup_<时间戳>.xlsx 备份；\n关闭后保存不再生成备份文件。"
        )
        self.action_auto_backup.toggled.connect(self._on_toggle_auto_backup)
        m_session.addAction(self.action_auto_backup)

        m_session.addSeparator()

        self.action_swap = QAction("交换左右", self)
        self.action_swap.setShortcut(QKeySequence("Ctrl+Shift+X"))
        self.action_swap.triggered.connect(self.swap_sides)
        m_session.addAction(self.action_swap)

        self.action_reload = QAction("重载文件", self)
        self.action_reload.triggered.connect(self.reload_files)
        m_session.addAction(self.action_reload)

        self.action_recompare = QAction("重新比较", self)
        self.action_recompare.setShortcut(QKeySequence("F5"))
        self.action_recompare.triggered.connect(self.recompare)
        m_session.addAction(self.action_recompare)

        # ---- 编辑(E) ----
        m_edit = menubar.addMenu("编辑(&E)")

        self.action_copy_cell = QAction("复制单元格", self)
        self.action_copy_cell.setShortcut(QKeySequence.Copy)
        self.action_copy_cell.triggered.connect(self.copy_cell)
        m_edit.addAction(self.action_copy_cell)

        m_edit.addSeparator()

        self.action_replace_file_right_from_left = QAction("文件级替换：左侧覆盖右侧", self)
        self.action_replace_file_right_from_left.triggered.connect(
            lambda: self._replace_whole_file("left")
        )
        m_edit.addAction(self.action_replace_file_right_from_left)

        self.action_replace_file_left_from_right = QAction("文件级替换：右侧覆盖左侧", self)
        self.action_replace_file_left_from_right.triggered.connect(
            lambda: self._replace_whole_file("right")
        )
        m_edit.addAction(self.action_replace_file_left_from_right)

        # ---- 视图(V) ----
        m_view = menubar.addMenu("视图(&V)")

        self.action_show_row_numbers = QAction("行号", self)
        self.action_show_row_numbers.setCheckable(True)
        self.action_show_row_numbers.setChecked(self.show_row_numbers)
        self.action_show_row_numbers.toggled.connect(self._on_toggle_row_numbers)
        m_view.addAction(self.action_show_row_numbers)

        self.action_column_settings = QAction("列设置", self)
        self.action_column_settings.triggered.connect(self.open_column_settings)
        m_view.addAction(self.action_column_settings)

        self.action_show_birds_eye = QAction("差异缩略图", self)
        self.action_show_birds_eye.setCheckable(True)
        self.action_show_birds_eye.setChecked(True)
        self.action_show_birds_eye.toggled.connect(self._on_toggle_birds_eye)
        m_view.addAction(self.action_show_birds_eye)

        self.action_show_col_birds_eye = QAction("列差异缩略图", self)
        self.action_show_col_birds_eye.setCheckable(True)
        self.action_show_col_birds_eye.setChecked(True)
        self.action_show_col_birds_eye.toggled.connect(self._on_toggle_col_birds_eye)
        m_view.addAction(self.action_show_col_birds_eye)

        m_view.addSeparator()

        self.action_show_diff = QAction("显示差异", self)
        self.action_show_diff.setCheckable(True)
        self.action_show_diff.setChecked(True)
        self.action_show_diff.toggled.connect(self._on_view_filter_changed)
        m_view.addAction(self.action_show_diff)

        self.action_show_same = QAction("显示相同", self)
        self.action_show_same.setCheckable(True)
        self.action_show_same.setChecked(True)
        self.action_show_same.toggled.connect(self._on_view_filter_changed)
        m_view.addAction(self.action_show_same)

        # ---- 帮助(H) ----
        m_help = menubar.addMenu("帮助(&H)")

        self.action_about = QAction("关于", self)
        self.action_about.triggered.connect(self.about)
        m_help.addAction(self.action_about)

        self.action_license = QAction("许可证状态", self)
        self.action_license.triggered.connect(self.show_license_status)
        m_help.addAction(self.action_license)

        self.action_shortcuts = QAction("快捷键列表", self)
        self.action_shortcuts.triggered.connect(self.show_shortcuts)
        m_help.addAction(self.action_shortcuts)

    # ------------------------------------------------------------------ #
    # 工具栏
    # ------------------------------------------------------------------ #
    def _init_toolbar(self) -> None:
        """构建水平工具栏：打开左/打开右/保存/交换/上一个差异/下一个差异/统计/列设置/合并。"""
        self.toolbar = QToolBar("主工具栏", self)
        self.toolbar.setMovable(False)
        self.toolbar.setToolButtonStyle(Qt.ToolButtonTextBesideIcon)
        self.toolbar.setIconSize(QSize(16, 16))
        self.addToolBar(self.toolbar)

        style = self.style()
        icon = lambda sp: style.standardIcon(sp)  # noqa: E731

        self.tb_open_left = self.toolbar.addAction(
            icon(QStyle.SP_DirOpenIcon), "打开左", self._on_open_left
        )
        self.tb_open_right = self.toolbar.addAction(
            icon(QStyle.SP_DirOpenIcon), "打开右", self._on_open_right
        )
        self.tb_save = self.toolbar.addAction(
            icon(QStyle.SP_DialogSaveButton), "保存", self.save
        )
        self.toolbar.addSeparator()
        self.tb_swap = self.toolbar.addAction(
            icon(QStyle.SP_BrowserReload), "交换", self.swap_sides
        )
        self.tb_prev_diff = self.toolbar.addAction(
            icon(QStyle.SP_ArrowUp), "上一个差异", self.prev_diff
        )
        self.tb_next_diff = self.toolbar.addAction(
            icon(QStyle.SP_ArrowDown), "下一个差异", self.next_diff
        )
        # Sheet 级差异定位：左右箭头图标与行级差异（上下箭头）区分
        self.tb_prev_sheet_diff = self.toolbar.addAction(
            icon(QStyle.SP_ArrowBack), "上一个表差异", self.prev_sheet_diff
        )
        self.tb_prev_sheet_diff.setToolTip("跳到上一个有差异的 Sheet（Ctrl+PgUp，循环）")
        self.tb_next_sheet_diff = self.toolbar.addAction(
            icon(QStyle.SP_ArrowForward), "下一个表差异", self.next_sheet_diff
        )
        self.tb_next_sheet_diff.setToolTip("跳到下一个有差异的 Sheet（Ctrl+PgDown，循环）")
        self.toolbar.addSeparator()
        self.tb_statistics = self.toolbar.addAction(
            icon(QStyle.SP_FileDialogListView), "统计", self.show_statistics
        )
        self.tb_column_settings = self.toolbar.addAction(
            icon(QStyle.SP_FileDialogDetailedView), "列设置", self.open_column_settings
        )
        self.tb_merge = self.toolbar.addAction(
            icon(QStyle.SP_DialogApplyButton), "合并", self.merge
        )

        # ---- 过滤器：全部 / 差异 / 相同（核心切换） ----
        self.toolbar.addSeparator()
        filter_label = QLabel("过滤器:")
        self.toolbar.addWidget(filter_label)
        self.filter_combo = QComboBox(self)
        self.filter_combo.addItem("全部")
        self.filter_combo.addItem("差异")
        self.filter_combo.addItem("相同")
        self.filter_combo.setToolTip(
            "全部：显示所有行\n"
            "差异：只显示有差异的行（隐藏完全相同的行）\n"
            "相同：只显示完全相同的行"
        )
        # 显式设置最小宽度，避免 QToolBar 压缩导致文字截断
        # 中文字符约 13-14px/字，"全部"2字 + 下拉箭头 + 边距，给足 90px
        self.filter_combo.setMinimumWidth(90)
        self.filter_combo.setSizePolicy(
            QSizePolicy.Minimum, QSizePolicy.Fixed
        )
        # 弹出下拉列表宽度与组合框一致
        self.filter_combo.view().setMinimumWidth(90)
        self.filter_combo.setCurrentIndex(0)
        self.filter_combo.currentIndexChanged.connect(
            self._on_filter_preset_changed
        )
        self.toolbar.addWidget(self.filter_combo)

    # ------------------------------------------------------------------ #
    # 状态栏
    # ------------------------------------------------------------------ #
    def _init_statusbar(self) -> None:
        """构建状态栏：就绪标签 + 行信息 + 差异数 + 进度条。"""
        bar = self.statusBar()

        self.status_label = QLabel("就绪")
        bar.addWidget(self.status_label, 1)

        self.row_label = QLabel("左: 0 行 | 右: 0 行")
        bar.addPermanentWidget(self.row_label)

        self.diff_label = QLabel("差异: 0")
        bar.addPermanentWidget(self.diff_label)

        # 比较进度条（默认隐藏，比较期间显示）
        self.progress_bar = QProgressBar()
        self.progress_bar.setMaximumWidth(200)
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.hide()
        bar.addPermanentWidget(self.progress_bar)

    # ------------------------------------------------------------------ #
    # 信号连接
    # ------------------------------------------------------------------ #
    def _init_connections(self) -> None:
        """连接 Sheet 下拉、同步滚动、右键菜单、底部导航栏与单元格追踪。"""
        self.left_sheet_combo.currentIndexChanged.connect(
            lambda _: self._on_sheet_changed("left")
        )
        self.right_sheet_combo.currentIndexChanged.connect(
            lambda _: self._on_sheet_changed("right")
        )

        # 同步滚动（双向，带防递归守卫）
        self.left_table.verticalScrollBar().valueChanged.connect(
            lambda v: self._sync_scroll(self.left_table, self.right_table, "v", v)
        )
        self.right_table.verticalScrollBar().valueChanged.connect(
            lambda v: self._sync_scroll(self.right_table, self.left_table, "v", v)
        )
        self.left_table.horizontalScrollBar().valueChanged.connect(
            lambda v: self._sync_scroll(self.left_table, self.right_table, "h", v)
        )
        self.right_table.horizontalScrollBar().valueChanged.connect(
            lambda v: self._sync_scroll(self.right_table, self.left_table, "h", v)
        )

        # 右键上下文菜单
        for table in (self.left_table, self.right_table):
            table.setContextMenuPolicy(Qt.CustomContextMenu)
            table.customContextMenuRequested.connect(self.on_context_menu)

        # 单元格坐标追踪
        self.left_table.currentItemChanged.connect(
            lambda cur, prev: self._on_current_cell_changed(self.left_table, cur)
        )
        self.right_table.currentItemChanged.connect(
            lambda cur, prev: self._on_current_cell_changed(self.right_table, cur)
        )

        # 双击未完全显示的单元格：自动调整列宽/行高，完整显示内容
        self.left_table.cellDoubleClicked.connect(self._on_cell_double_clicked)
        self.right_table.cellDoubleClicked.connect(self._on_cell_double_clicked)

        # 底部导航栏信号
        self.bottom_bar.sheet_activated.connect(self._on_tab_sheet_activated)
        self.bottom_bar.sheet_renamed.connect(self._on_tab_sheet_renamed)
        self.bottom_bar.sheet_close_requested.connect(self._on_tab_sheet_closed)

    def _init_shortcuts(self) -> None:
        """注册无菜单项的额外快捷键（Task 11）。"""
        # Cmd/Ctrl+O 智能打开
        QShortcut(QKeySequence("Ctrl+O"), self, activated=self._smart_open)
        # Cmd/Ctrl+Down 下一个差异 / Cmd/Ctrl+Up 上一个差异
        QShortcut(QKeySequence("Ctrl+Down"), self, activated=self.next_diff)
        QShortcut(QKeySequence("Ctrl+Up"), self, activated=self.prev_diff)
        # Cmd/Ctrl+PgDown 下一个表差异 / Cmd/Ctrl+PgUp 上一个表差异
        # 注意：QKeySequence 只认 "PgUp"/"PgDown" 拼写，"PageUp" 会解析成未知键
        QShortcut(QKeySequence("Ctrl+PgDown"), self, activated=self.next_sheet_diff)
        QShortcut(QKeySequence("Ctrl+PgUp"), self, activated=self.prev_sheet_diff)

    def _init_theme_listener(self) -> None:
        """监听系统外观变化（PySide6 6.5+），自动切换主题。"""
        sh = QGuiApplication.styleHints()
        if sh is not None and hasattr(sh, "colorSchemeChanged"):
            try:
                sh.colorSchemeChanged.connect(self._on_color_scheme_changed)
            except Exception:  # noqa: BLE001
                pass

    def _on_color_scheme_changed(self) -> None:
        """系统外观变化时重新应用主题并重渲染差异。"""
        app = QApplication.instance()
        if app is not None:
            from src.gui.themes import apply_theme

            apply_theme(app)
        self._render_diffs()

    # ------------------------------------------------------------------ #
    # 文件加载（完整实现）
    # ------------------------------------------------------------------ #
    def open_left(self) -> None:
        """打开左侧文件：弹出原生文件选择对话框，加载后若两侧齐全则比较。"""
        path, _ = QFileDialog.getOpenFileName(
            self, "选择左侧 Excel 文件", "", "Excel Files (*.xlsx)"
        )
        if not path:
            return
        self.load_file("left", path)
        if self.left_path and self.right_path:
            self._run_compare()

    def open_right(self) -> None:
        """打开右侧文件：弹出原生文件选择对话框，加载后若两侧齐全则比较。"""
        path, _ = QFileDialog.getOpenFileName(
            self, "选择右侧 Excel 文件", "", "Excel Files (*.xlsx)"
        )
        if not path:
            return
        self.load_file("right", path)
        if self.left_path and self.right_path:
            self._run_compare()

    def _smart_open(self) -> None:
        """智能打开：优先打开空侧（左优先），两侧均已加载时打开左侧。"""
        if self.left_path is None:
            self.open_left()
        elif self.right_path is None:
            self.open_right()
        else:
            self.open_left()

    def _on_open_left(self) -> None:
        self.open_left()

    def _on_open_right(self) -> None:
        self.open_right()

    @staticmethod
    def _find_xlsx_files(dir_path: str) -> dict:
        """递归统计目录下所有 .xlsx 文件，返回 {相对路径: 绝对路径}。"""
        result = {}
        for root, _dirs, files in os.walk(dir_path):
            for name in files:
                if name.startswith("~$") or name.startswith("."):
                    continue
                if name.lower().endswith(".xlsx"):
                    full = os.path.join(root, name)
                    rel = os.path.relpath(full, dir_path)
                    result[rel] = full
        return result

    def load_merge_files(self, left: str, right: str, merged: str) -> None:
        """外部合并工具模式：加载左右两个待合并输入，保存左侧时写回 merged。

        merged 是 SourceTree External Merge 传入的 $MERGED（真实工作区文件）。
        左=$LOCAL（我方）、右=$REMOTE（对方），用户在界面上把右侧差异合并到
        左侧后保存，结果写回真实工作区文件。
        """
        self._merge_target = os.path.realpath(merged)
        self._merge_target_side = "left"
        try:
            self._merge_target_stamp = self._file_stamp(self._merge_target)
            self._merge_target_was_missing = not os.path.exists(self._merge_target)
        except Exception:  # noqa: BLE001
            self._merge_target_stamp = None
            self._merge_target_was_missing = False
        self._merge_input_paths = {
            os.path.realpath(left), os.path.realpath(right)
        }
        self.load_file("left", left)
        self.load_file("right", right)

    def load_diff_dirs(self, left_dir: str, right_dir: str) -> None:
        """加载 git difftool --dir-diff --symlinks 传入的左右目录。

        在两个目录树中找到同名 .xlsx 文件对；唯一时直接加载，多个时让用户
        选择。右侧目录中的工作区文件通常是符号链接，加载前用 realpath 归一
        化到真实文件路径，从而保存能写回本地分支文件。
        """
        left_files = self._find_xlsx_files(left_dir)
        right_files = self._find_xlsx_files(right_dir)
        common = sorted(set(left_files) & set(right_files))
        if not common:
            QMessageBox.warning(
                self, "无可比对文件",
                "左右目录中未找到同名 .xlsx 文件。\n\n"
                f"左目录: {left_dir}\n右目录: {right_dir}",
            )
            return
        if len(common) == 1:
            rel = common[0]
        else:
            choice, ok = QInputDialog.getItem(
                self, "选择文件", "选择要比对的 .xlsx 文件", common, 0, False
            )
            if not ok:
                return
            rel = choice
        # realpath：解析 symlink，把右侧工作区文件指向真实路径，保证保存生效
        left_path = os.path.realpath(left_files[rel])
        right_path = os.path.realpath(right_files[rel])
        self.load_file("left", left_path)
        self.load_file("right", right_path)

    def load_file(self, side: str, path: str) -> None:
        """加载指定侧文件：校验格式 -> 后台加载工作簿 -> 填充 Sheet 下拉 -> 切换 Sheet。

        side: "left" 或 "right"。
        工作簿解析（含 data_only 缓存副本）在后台线程执行，避免大文件
        打开时 UI 冻结；加载期间禁用主窗口，交互语义与同步加载一致，
        完成后在主线程回调中继续原流程，功能结果不变。
        """
        if not os.path.exists(path):
            QMessageBox.warning(
                self, "文件不存在",
                f"找不到文件:\n{path}",
            )
            return

        # 覆盖已有侧前检查未保存修改，避免静默丢失用户已完成的合并
        existing_path = self.left_path if side == "left" else self.right_path
        if existing_path and self._dirty[side]:
            if not self._check_unsaved_before_switch((side,)):
                return

        # 防重入：已有加载在途时排队，前一个完成后自动加载（不丢弃请求，
        # 否则命令行双文件启动时第二个文件永远不会加载）
        if self._load_worker is not None and self._load_worker.isRunning():
            self._pending_load = (side, path)
            self.update_status("正在加载文件，请稍候...")
            return

        self.update_status(f"正在加载 {os.path.basename(path)} ...")
        self.setEnabled(False)  # 加载期间禁止操作，等价于同步阻塞的交互语义

        self._load_worker = LoadWorkbookWorker(path)
        self._load_worker.loaded.connect(
            lambda wb, wb_cached, s=side, p=path: self._on_workbook_loaded(s, p, wb, wb_cached)
        )
        self._load_worker.failed.connect(
            lambda err, p=path: self._on_workbook_load_failed(p, err)
        )
        self._track_worker(self._load_worker)
        self._load_worker.start()

    def _finish_load_worker(self) -> None:
        """加载/失败回调收尾：清理线程引用，执行排队的加载或恢复窗口可用。"""
        self._load_worker = None
        pending = self._pending_load
        if pending is not None:
            self._pending_load = None
            self.load_file(*pending)   # 内部会再次禁用窗口，链式完成排队请求
            return
        self.setEnabled(True)

    def _track_worker(self, worker) -> None:
        """登记活动后台线程；线程 finished 后由槽按 sender 移除引用。

        不能把 worker 捕获进 lambda（worker → 信号槽 → worker 形成引用环，
        Qt 信号连接会让已完成的摘要线程长期保留两份 WorkBook）。
        """
        self._active_workers.add(worker)
        worker.finished.connect(self._on_tracked_worker_finished)

    def _on_tracked_worker_finished(self) -> None:
        worker = self.sender()
        self._active_workers.discard(worker)

    def _on_workbook_load_failed(self, path: str, err: str) -> None:
        """后台加载失败：与同步路径相同的错误弹窗与提示。"""
        self._finish_load_worker()
        QMessageBox.critical(self, "加载失败", f"无法加载文件:\n{path}\n\n{err}")

    def _on_workbook_loaded(self, side: str, path: str, wb, wb_cached) -> None:
        """后台加载成功：继续同步路径的后续流程（与原逻辑一致）。"""
        self._finish_load_worker()
        sheet_names = ExcelLoader.get_sheet_names(wb)
        if not sheet_names:
            QMessageBox.warning(self, "空工作簿", f"文件中没有工作表:\n{path}")
            return

        if side == "left":
            self.left_path = path
            self.left_wb = wb
            self.left_wb_cached = wb_cached
            combo = self.left_sheet_combo
        else:
            self.right_path = path
            self.right_wb = wb
            self.right_wb_cached = wb_cached
            combo = self.right_sheet_combo
        # 记录加载时的磁盘指纹，保存前用于发现外部修改
        try:
            if not hasattr(self, "_loaded_stamps"):
                self._loaded_stamps = {}
            if not hasattr(self, "_loaded_stamp_paths"):
                self._loaded_stamp_paths = {}
            self._loaded_stamps[side] = self._file_stamp(path)
            self._loaded_stamp_paths[side] = os.path.realpath(path)
        except Exception:  # noqa: BLE001
            pass
        # 换了新 workbook 对象，旧提取缓存全部失效
        self._invalidate_sheet_cache(side)

        # 填充下拉（屏蔽信号避免重复触发）
        combo.blockSignals(True)
        combo.clear()
        for name in sheet_names:
            combo.addItem(name)
        if sheet_names:
            combo.setCurrentIndex(0)
        combo.blockSignals(False)

        self._update_file_label(side)

        if self.left_wb is not None and self.right_wb is not None:
            # 打开/替换文件：两侧对齐到同一 Sheet 后统一刷新视图
            self._align_sheets_after_load(side)
            self._refresh_bottom_bar_sheets()
            self._reload_pair_view()
        else:
            # 仅一侧就绪：先按该侧第一个 Sheet 显示
            self._on_sheet_changed(side)

        self.update_status(f"已加载 {side} 侧: {os.path.basename(path)}")
        # 只有替换“待写回 $MERGED 的那一侧工作簿”才解除输出绑定：
        # 仅替换另一侧参考文件时，先前仍待保存的合并结果继续指向 $MERGED，
        # 不能被悄悄改写成覆盖左输入（$LOCAL）。取消换文件不会走到这里。
        if (
            self._merge_target is not None
            and side == self._merge_target_side
            and os.path.realpath(path) not in self._merge_input_paths
        ):
            self._merge_target = None
            self._merge_target_side = None
            self._merge_input_paths = set()

    def _update_file_label(self, side: str) -> None:
        """根据当前路径刷新标题区的文件名/大小/修改时间。"""
        path = self.left_path if side == "left" else self.right_path
        label = self.left_file_label if side == "left" else self.right_file_label
        if not path:
            label.setText("未加载")
            return
        try:
            size = os.path.getsize(path)
            mtime = os.path.getmtime(path)
            mtime_str = datetime.fromtimestamp(mtime).strftime("%Y-%m-%d %H:%M:%S")
            label.setText(
                f"{os.path.basename(path)}  |  {self._format_size(size)}  |  {mtime_str}"
            )
        except OSError:
            label.setText(os.path.basename(path))

    @staticmethod
    def _format_size(n: float) -> str:
        """将字节数格式化为易读字符串。"""
        for unit in ("B", "KB", "MB", "GB"):
            if n < 1024:
                return f"{n:.1f} {unit}"
            n /= 1024
        return f"{n:.1f} TB"

    def reload_files(self) -> None:
        """重载左右两侧已打开的文件。"""
        if not self._check_unsaved_before_switch():
            return
        if self.left_path:
            self.load_file("left", self.left_path)
        if self.right_path:
            self.load_file("right", self.right_path)
        self.update_status("已重载文件")

    def recompare(self) -> None:
        """使用当前 key_cols/ignore_cols 重新比较。"""
        self._run_compare()
        self.update_status("已重新比较")

    # ------------------------------------------------------------------ #
    # 拖拽支持（Task 7）
    # ------------------------------------------------------------------ #
    def dragEnterEvent(self, event) -> None:  # noqa: N802
        """拖入事件：仅接受含 .xlsx 文件的拖拽。"""
        if event.mimeData().hasUrls():
            for url in event.mimeData().urls():
                if url.toLocalFile().lower().endswith(".xlsx"):
                    event.acceptProposedAction()
                    return
        event.ignore()

    def dropEvent(self, event) -> None:  # noqa: N802
        """拖放事件：根据落点位置决定加载到左侧或右侧。

        - 拖到左表上方 -> 左侧；拖到右表上方 -> 右侧；
        - 单文件且无法判定落点时：左空加载左，否则右空加载右；
        - 双文件：第一个进左，第二个进右。
        """
        paths = [
            url.toLocalFile()
            for url in event.mimeData().urls()
            if url.toLocalFile().lower().endswith(".xlsx")
        ]
        if not paths:
            event.ignore()
            return
        event.acceptProposedAction()

        if len(paths) >= 2:
            self.load_file("left", paths[0])
            self.load_file("right", paths[1])
        else:
            path = paths[0]
            # underMouse() 在拖放过程中不会更新，改用全局光标位置判断落点
            cursor_pos = QCursor.pos()
            if self.left_table.rect().contains(
                self.left_table.mapFromGlobal(cursor_pos)
            ):
                side = "left"
            elif self.right_table.rect().contains(
                self.right_table.mapFromGlobal(cursor_pos)
            ):
                side = "right"
            elif self.left_path is None:
                side = "left"
            elif self.right_path is None:
                side = "right"
            else:
                side = "left"
            self.load_file(side, path)

        if self.left_path and self.right_path:
            self._run_compare()

    # ------------------------------------------------------------------ #
    # Sheet 切换 / 表格渲染 / 比较
    # ------------------------------------------------------------------ #
    def _check_unsaved_before_switch(
        self, sides: Optional[Sequence[str]] = None
    ) -> bool:
        """切换 Sheet 前检查是否有未保存的修改。

        sides: 本次切换会影响的侧，默认两侧。只切换单侧下拉时只检查该侧——
        对侧 Sheet 并不会被换掉，不应因对侧存在未保存修改而打断，更不应让
        “不保存”把对侧的改动从内存里重载丢弃。

        - 任一相关侧脏时弹询问框：保存 / 不保存 / 取消
        - 保存：保存所有脏侧后从磁盘重载，确保数据一致
        - 不保存：从磁盘重载丢弃内存中的修改
        - 取消：返回 False，调用方应中止切换并恢复原选中项
        """
        target_sides = tuple(sides) if sides else ("left", "right")
        dirty_sides = [s for s in target_sides if self._dirty[s]]
        if not dirty_sides:
            return True
        btn = QMessageBox.question(
            self, "未保存的修改",
            "当前 Sheet 有未保存的修改，是否保存？",
            QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel,
            QMessageBox.Save,
        )
        if btn == QMessageBox.Cancel:
            return False
        if btn == QMessageBox.Save:
            for s in dirty_sides:
                ok, _msg = self._save_side(s, quiet=True)
                if not ok:
                    # 保存失败时中止切换：保留原文件、原窗口状态与未保存修改
                    return False
        elif btn == QMessageBox.Discard:
            # 丢弃修改：从磁盘重载，恢复到上次保存的状态
            for s in dirty_sides:
                if not self._reload_workbook(s):
                    # 重载失败：原内存修改仍在，必须中止切换，不能把被
                    # “丢弃”的旧数据带入后续保存
                    return False
        return True

    def _reload_workbook(self, side: str) -> bool:
        """从磁盘重新加载指定侧工作簿（用于保存后或丢弃修改后恢复最新数据）。

        重载成功后统一走 _apply_reloaded_workbook 完成状态更新与刷新；
        失败时返回 False（调用方必须中止切换，保留原内存状态）。
        """
        path = self.left_path if side == "left" else self.right_path
        if not path:
            return False
        try:
            wb = ExcelLoader.load_workbook(path)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(self, "重载失败", f"重新加载文件失败:\n{path}\n\n{exc}")
            return False
        wb_cached = None
        try:
            if ExcelLoader.has_formula_cells(wb):
                wb_cached = ExcelLoader.load_workbook_cached(path)
        except Exception:  # noqa: BLE001
            wb_cached = None

        self._apply_reloaded_workbook(side, wb, wb_cached)
        return True

    def _apply_reloaded_workbook(self, side: str, wb, wb_cached) -> None:
        """重载成功后的统一收尾（同步 / 后台路径共用）。

        关键点：重载会生成新的 Workbook 对象；必须按当前 Sheet 名重新提取
        SheetData，让 `*_sheet_data.worksheet` 指向新工作簿中的工作表，
        否则后续编辑会写进旧工作簿对象，而保存读的是新对象 → 修改丢失。
        """
        if side == "left":
            self.left_wb = wb
            self.left_wb_cached = wb_cached
        else:
            self.right_wb = wb
            self.right_wb_cached = wb_cached

        sheet_names = ExcelLoader.get_sheet_names(wb)
        combo = self.left_sheet_combo if side == "left" else self.right_sheet_combo
        cur_name = self.left_sheet_name if side == "left" else self.right_sheet_name
        if not cur_name:
            cur_name = combo.currentText()

        # 刷新下拉（保留当前选中，若新工作簿中仍有该 sheet）
        combo.blockSignals(True)
        combo.clear()
        for name in sheet_names:
            combo.addItem(name)
        idx = combo.findText(cur_name)
        if idx >= 0:
            combo.setCurrentIndex(idx)
        elif sheet_names:
            combo.setCurrentIndex(0)
        combo.blockSignals(False)

        self._dirty[side] = False
        self._backup_done[side] = True
        self._invalidate_sheet_cache(side)

        new_name = combo.currentText()
        if new_name:
            self._load_sheet_data(side, new_name)
        # 新 SheetData 已提取：重绘表格并重新比较，确保后续编辑基于新对象。
        self._reload_pair_view()

    def _on_sheet_changed(self, side: str) -> None:
        """下拉切换 Sheet：只切换该侧，不影响对侧（两侧可停在不同 Sheet）。

        对侧只有两种时机被对齐到同一 Sheet：打开/替换文件，以及点击底部
        标签栏（见 _align_sheets_after_load 与 _switch_to_sheet）。
        """
        combo = self.left_sheet_combo if side == "left" else self.right_sheet_combo
        # 保存/丢弃的收尾会重载并按下拉“当前值”恢复旧表，必须先把用户请求的
        # 目标表名记下来，确认完成后仍切到请求的表（取消/失败才回退）。
        requested_name = combo.currentText()
        if not self._check_unsaved_before_switch((side,)):
            # 用户取消：恢复下拉到当前 sheet
            cur = self.left_sheet_name if side == "left" else self.right_sheet_name
            idx = combo.findText(cur)
            if idx >= 0:
                combo.blockSignals(True)
                combo.setCurrentIndex(idx)
                combo.blockSignals(False)
            return
        if combo.count() == 0:
            return
        name = requested_name
        idx = combo.findText(name)
        if idx >= 0 and combo.currentText() != name:
            combo.blockSignals(True)
            combo.setCurrentIndex(idx)
            combo.blockSignals(False)
        if not name:
            name = combo.currentText()
        if not name:
            return
        if not self._load_sheet_data(side, name):
            return

        self._reload_pair_view()

        # 底部导航栏激活标签反映最近一次切换（可能来自任一侧）
        self.bottom_bar.set_active(name)

    def _invalidate_sheet_cache(self, side: str) -> None:
        """使指定侧的 SheetData 提取缓存失效（数据被修改/重载/替换时调用）。

        除递增代际外还要真正丢弃旧缓存条目：SheetData 通过 Worksheet 反向
        持有整个 Workbook，只加代数不清引用会让每次重载的旧工作簿永久驻留。
        """
        self._sheet_cache_gen[side] = self._sheet_cache_gen.get(side, 0) + 1
        for key in [k for k in self._sheet_data_cache if k[0] == side]:
            self._sheet_data_cache.pop(key, None)

    def _load_sheet_data(self, side: str, name: str) -> bool:
        """加载指定侧指定 Sheet 的数据到内存。

        返回 True 表示成功；失败时弹警告并返回 False。
        """
        wb = self.left_wb if side == "left" else self.right_wb
        wb_cached = self.left_wb_cached if side == "left" else self.right_wb_cached
        if wb is None:
            return False
        # 命中缓存（代际一致）时免重新提取，行为与现场提取完全一致
        cached_entry = self._sheet_data_cache.get((side, name))
        if (
            cached_entry is not None
            and cached_entry[0] == self._sheet_cache_gen.get(side, 0)
            and cached_entry[1].worksheet is ExcelLoader.get_worksheet(wb, name)
        ):
            sheet_data = cached_entry[1]
        else:
            try:
                ws = ExcelLoader.get_worksheet(wb, name)
                cached_ws = (
                    ExcelLoader.get_worksheet(wb_cached, name)
                    if wb_cached is not None and name in wb_cached.sheetnames
                    else None
                )
                sheet_data = ExcelLoader.extract_sheet_data(ws, cached_ws)
                self._sheet_data_cache[(side, name)] = (
                    self._sheet_cache_gen.get(side, 0), sheet_data,
                )
            except Exception as exc:  # noqa: BLE001
                QMessageBox.warning(self, "Sheet 读取失败", f"无法读取工作表 {name}:\n{exc}")
                return False

        if side == "left":
            self.left_sheet_data = sheet_data
            self.left_sheet_name = name
        else:
            self.right_sheet_data = sheet_data
            self.right_sheet_name = name
        return True

    def _select_sheet_by_name(self, side: str, name: str) -> bool:
        """按名称选择指定侧 Sheet；该侧不存在时清空旧数据避免错位比较。"""
        wb = self.left_wb if side == "left" else self.right_wb
        combo = self.left_sheet_combo if side == "left" else self.right_sheet_combo

        if wb is not None and name in ExcelLoader.get_sheet_names(wb):
            combo.blockSignals(True)
            index = combo.findText(name)
            if index >= 0:
                combo.setCurrentIndex(index)
            combo.blockSignals(False)
            return self._load_sheet_data(side, name)

        combo.blockSignals(True)
        combo.setCurrentIndex(-1)
        combo.blockSignals(False)
        if side == "left":
            self.left_sheet_data = None
            self.left_sheet_name = name
        else:
            self.right_sheet_data = None
            self.right_sheet_name = name
        return True

    def _align_sheets_after_load(self, side: str) -> None:
        """打开/替换一侧文件后，把两侧对齐到同一个 Sheet。

        只有打开文件与点击底部标签栏会同步两侧；手动切换单侧下拉不再影响
        对侧，因此对齐逻辑必须在这里显式执行。

        锚点优先取新加载侧的第一个 Sheet（与历史行为一致）；对侧没有该
        Sheet 时退回两侧共有的第一个 Sheet；两侧没有同名 Sheet 时保持原
        行为，对侧下拉置空并按 Sheet 缺失比较。
        """
        if self.left_wb is None or self.right_wb is None:
            return
        left_names = ExcelLoader.get_sheet_names(self.left_wb)
        right_names = ExcelLoader.get_sheet_names(self.right_wb)
        loaded_names = left_names if side == "left" else right_names
        if not loaded_names:
            return

        anchor = loaded_names[0]
        right_name_set = set(right_names)
        other_names = right_name_set if side == "left" else set(left_names)
        if anchor not in other_names:
            common = [n for n in left_names if n in right_name_set]
            if common:
                anchor = common[0]

        self.left_sheet_combo.blockSignals(True)
        self.right_sheet_combo.blockSignals(True)
        try:
            self._select_sheet_by_name("left", anchor)
            self._select_sheet_by_name("right", anchor)
        finally:
            self.left_sheet_combo.blockSignals(False)
            self.right_sheet_combo.blockSignals(False)

        self.bottom_bar.set_active(anchor)

    def _reload_pair_view(self) -> None:
        """按当前两侧 Sheet 选择重绘表格并重新比较（不改变 Sheet 选择）。

        切换 Sheet 时清除旧的差异结果，避免按过期的对齐行渲染。
        """
        self.diff_result = None
        self._update_birds_eye()
        self._refresh_tables()
        self._run_compare()

    def _switch_to_sheet(self, name: str) -> bool:
        """从底部标签栏切换两侧到同一 Sheet（屏蔽下拉信号避免重复比较）。

        返回 False 表示用户取消了未保存确认，两侧选择保持不变。
        """
        if not self._check_unsaved_before_switch():
            # 用户取消：恢复底部激活标签到切换前的 Sheet
            self.bottom_bar.set_active(self.bottom_bar.get_active())
            return False
        self.left_sheet_combo.blockSignals(True)
        self.right_sheet_combo.blockSignals(True)
        try:
            self._select_sheet_by_name("left", name)
            self._select_sheet_by_name("right", name)
        finally:
            self.left_sheet_combo.blockSignals(False)
            self.right_sheet_combo.blockSignals(False)

        self._reload_pair_view()
        self.bottom_bar.set_active(name)
        return True

    def _refresh_tables(self) -> None:
        """刷新左右表格内容。

        - 若 diff_result 可用且两侧数据齐全：按对齐行+对齐列渲染（两侧行数/列数一致）
        - 否则：按原始行渲染，行数取 max(左, 右) 保证视觉对齐
        """
        left = self.left_sheet_data
        right = self.right_sheet_data

        if self.diff_result and left and right:
            aligned_cols = self.diff_result.aligned_cols
            left_indices = [p.left_row for p in self.diff_result.aligned_rows]
            right_indices = [p.right_row for p in self.diff_result.aligned_rows]
        else:
            n_left = len(left.values) if left else 0
            n_right = len(right.values) if right else 0
            n = max(n_left, n_right)
            max_col = max(left.max_col if left else 0, right.max_col if right else 0)
            # 无比较结果时，构建简单的 1:1 列对齐
            aligned_cols = [
                ColPair(left_col=c, right_col=c, status="same", label="")
                for c in range(max_col)
            ]
            left_indices = [i if i < n_left else None for i in range(n)]
            right_indices = [i if i < n_right else None for i in range(n)]

        self._populate_table(
            self.left_table, left, left_indices, aligned_cols, "left",
            right, right_indices,
        )
        self._populate_table(
            self.right_table, right, right_indices, aligned_cols, "right",
            left, left_indices,
        )

    def _populate_table(
        self,
        table: QTableWidget,
        sheet_data: Optional[SheetData],
        row_indices: List[Optional[int]],
        aligned_cols: List[ColPair],
        side: str,
        other_sheet_data: Optional[SheetData] = None,
        other_row_indices: Optional[List[Optional[int]]] = None,
    ) -> None:
        """按给定的源行索引列表和对齐列填充表格。

        - row_indices 中 None 表示该显示行为虚拟空行（对应侧无此行）。
        - aligned_cols 描述列对齐：same 列两侧都有值；left_only 列右侧为虚拟空列；
          right_only 列左侧为虚拟空列。
        - 虚拟空行/空列置空文本并标记 __virtual__（Model/View 直接写模型），
          以便后续 _render_diffs 可对其着色。
        - 单元格默认显示文本值（缓存计算值）；当两侧文本值一致但公式不同时
          显示公式，以便直观呈现"同值异式"差异。无缓存数据时退化为显示公式。
        """
        table.setUpdatesEnabled(False)
        table.blockSignals(True)
        table.beginPopulate()
        try:
            # 表格重建后，之前的双击自适应状态与涂色跟踪随之失效
            self._fit_cells.clear()
            self._painted_cells.pop(table, None)
            self._hidden_rows.pop(table, None)
            table.setRowCount(0)
            n_cols = len(aligned_cols)
            table.setColumnCount(n_cols)

            # 列头：使用对齐后的列名
            labels = [cp.label if cp.label else "" for cp in aligned_cols]
            table.setHorizontalHeaderLabels(labels)

            table.setRowCount(len(row_indices))
            table.setVerticalHeaderLabels(
                [str(i + 1) for i in range(len(row_indices))]
            )

            for r, src_idx in enumerate(row_indices):
                for c, cp in enumerate(aligned_cols):
                    # 判断该单元格是否为虚拟空列
                    if side == "left":
                        col_idx = cp.left_col
                    else:
                        col_idx = cp.right_col

                    if col_idx is None:
                        # 虚拟空列：该侧无此列（Model/View：直接写文本+虚拟标记）
                        table.setCellText(r, c, "", virtual=True)
                        continue

                    # 虚拟空行 或 有数据
                    if src_idx is not None and sheet_data is not None:
                        formula, cached = self._get_formula_and_cached(
                            sheet_data, src_idx, col_idx
                        )
                        # 无缓存数据：退化为公式
                        if sheet_data.cached_values is None:
                            text = formula
                        elif not formula and not cached:
                            # 本侧为空：无论对侧如何，显示文本均为 ""，
                            # 跳过对侧取值（结果与原逻辑完全一致）
                            table.setCellText(r, c, "")
                            continue
                        else:
                            # 默认显示文本值；same 列且两侧文本值一致、
                            # 公式不同时显示公式
                            text = cached
                            if formula and not cached:
                                # 公式没有缓存结果（如程序生成、尚未被 Excel
                                # 打开保存过）：显示公式本身而不是空白
                                text = formula
                            if (
                                cp.status == "same"
                                and other_sheet_data is not None
                                and other_row_indices is not None
                            ):
                                other_src_idx = (
                                    other_row_indices[r]
                                    if r < len(other_row_indices)
                                    else None
                                )
                                other_col_idx = (
                                    cp.right_col if side == "left" else cp.left_col
                                )
                                other_formula, other_cached = (
                                    self._get_formula_and_cached(
                                        other_sheet_data, other_src_idx, other_col_idx
                                    )
                                )
                                if (
                                    other_sheet_data.cached_values is not None
                                    and cached == other_cached
                                    and formula != other_formula
                                ):
                                    text = formula
                        table.setCellText(r, c, text)
                    else:
                        # 虚拟空行
                        table.setCellText(r, c, "", virtual=True)

            table.verticalHeader().setVisible(self.show_row_numbers)
        finally:
            table.endPopulate()
            table.blockSignals(False)
            table.setUpdatesEnabled(True)

    @staticmethod
    def _get_formula_and_cached(
        sheet_data: Optional[SheetData],
        src_idx: Optional[int],
        col_idx: Optional[int],
    ) -> Tuple[str, str]:
        """返回指定单元格的 (公式文本, 缓存文本值)。

        公式取自 data_only=False 的 values；缓存文本值取自 data_only=True 的
        cached_values（无缓存数据时 cached 返回 ""）。越界或缺数据时返回 ("", "")。
        """
        if src_idx is None or sheet_data is None or col_idx is None:
            return "", ""
        values_row = (
            sheet_data.values[src_idx]
            if src_idx < len(sheet_data.values)
            else []
        )
        formula = values_row[col_idx] if col_idx < len(values_row) else ""
        cached = ""
        if sheet_data.cached_values is not None:
            cached_row = (
                sheet_data.cached_values[src_idx]
                if src_idx < len(sheet_data.cached_values)
                else []
            )
            cached = cached_row[col_idx] if col_idx < len(cached_row) else ""
        return formula, cached

    def _run_compare(self) -> None:
        """两侧数据齐全时启动后台比较线程，避免阻塞 UI。

        比较完成后由 worker 信号驱动 _on_diff_ready / _on_compare_finished
        更新表格与状态。若已有比较在跑则跳过本次请求。
        """
        if self.left_sheet_data is None and self.right_sheet_data is None:
            self.diff_result = None
            self._current_diff_pos = -1
            self._current_col_diff_pos = -1
            self._update_stat_labels()
            self._render_diffs()
            self._flush_pending_status()
            return

        if self.left_sheet_data is None or self.right_sheet_data is None:
            if self._compare_worker is not None:
                self._compare_worker = None
                self._set_compare_actions_enabled(True)
                self.progress_bar.hide()
            self.diff_result = self._build_missing_sheet_diff()
            self._current_diff_pos = -1
            self._current_col_diff_pos = -1
            self._refresh_tables()
            self._update_stat_labels()
            self._render_diffs()
            self._update_current_sheet_diff_status(self.diff_result)
            self._flush_pending_status()
            return

        # 若旧比较仍在运行，则让新请求并发启动；旧结果会通过 sender 校验丢弃。
        # 新请求一开始就作废旧结果：比较失败时不能用旧映射继续写入。
        self.diff_result = None
        self._set_compare_actions_enabled(False)
        self.update_status("比较中...")
        self.progress_bar.setRange(0, 100)
        self.progress_bar.setValue(0)
        self.progress_bar.show()

        self._compare_worker = CompareWorker(
            self.left_sheet_data,
            self.right_sheet_data,
            self.key_cols,
            self.ignore_cols,
        )
        self._compare_worker.diff_ready.connect(self._on_diff_ready)
        self._compare_worker.progress.connect(self._on_compare_progress)
        self._compare_worker.finished_ok.connect(self._on_compare_finished)
        # 线程结束后清理对象
        self._compare_worker.finished.connect(self._compare_worker.deleteLater)
        self._track_worker(self._compare_worker)
        self._compare_worker.start()

    def _build_missing_sheet_diff(self) -> DiffResult:
        """构建单侧 Sheet 缺失时的整表差异结果。"""
        present_left = self.left_sheet_data is not None
        sheet_data = self.left_sheet_data if present_left else self.right_sheet_data
        row_status = "left_only" if present_left else "right_only"
        other_status = "right_only" if present_left else "left_only"

        aligned_rows = [
            RowPair(
                left_row=index if present_left else None,
                right_row=None if present_left else index,
                status=row_status,
                diff_cells=[],
            )
            for index in range(len(sheet_data.values))
        ]
        aligned_cols = [
            ColPair(
                left_col=index if present_left else None,
                right_col=None if present_left else index,
                status=row_status,
                label=label,
            )
            for index, label in enumerate(sheet_data.header_labels)
        ]
        stats = {
            "same": 0,
            "different": 0,
            row_status: len(aligned_rows),
            other_status: 0,
        }
        return DiffResult(
            aligned_rows=aligned_rows,
            aligned_cols=aligned_cols,
            diff_row_indices=list(range(len(aligned_rows))),
            diff_cell_set=set(),
            stats=stats,
            max_col=len(aligned_cols),
            sheet_missing=True,
        )

    def _set_compare_actions_enabled(self, enabled: bool) -> None:
        """比较期间禁用/恢复会触发比较的相关动作，避免重入。"""
        for act in (
            self.action_recompare,
            self.action_swap,
            self.action_reload,
            self.action_column_settings,
        ):
            if act is not None:
                act.setEnabled(enabled)

    def _on_diff_ready(self, result: DiffResult) -> None:
        """比较结果就绪：保存结果、重置游标、刷新表格与差异渲染。"""
        if self.sender() is not self._compare_worker:
            return
        self.diff_result = result
        self._current_diff_pos = -1
        self._current_col_diff_pos = -1
        # 重新渲染为对齐行布局，再叠加差异标识
        self._refresh_tables()
        self._update_stat_labels()
        self._render_diffs()
        # 更新当前 Sheet 的差异红点状态
        self._update_current_sheet_diff_status(result)

    def _on_compare_progress(self, cur: int, total: int) -> None:
        """更新状态栏进度条。"""
        if self.sender() is not self._compare_worker:
            return
        if total <= 0:
            self.progress_bar.setValue(100)
            return
        self.progress_bar.setValue(int(cur / total * 100))

    def _on_compare_finished(self) -> None:
        """比较结束：恢复动作可用、隐藏进度条、更新状态。"""
        if self.sender() is not self._compare_worker:
            return
        self._set_compare_actions_enabled(True)
        self.progress_bar.hide()
        self._compare_worker = None
        self._flush_pending_status("就绪")

    def _diff_colors(self) -> dict:
        """根据当前主题返回差异配色字典。

        配色方案（参考 Beyond Compare）：
        - diff_cell: 差异单元格的深红底色（单元格级标识）
        - diff_cell_bg: 差异单元格的浅色整格背景（内容截断时也能看出差异）
        - left_only_row: 仅左侧有的行的蓝色底色（左侧独占）
        - left_only_gap: 仅左侧有的行对应的右侧虚拟空行底色（浅蓝灰）
        - right_only_row: 仅右侧有的行的绿色底色（右侧独占）
        - right_only_gap: 仅右侧有的行对应的左侧虚拟空行底色（浅绿灰）
        - left_only_col: 仅左侧有的列的蓝色底色（列级，用于独占列本身）
        - right_only_col: 仅右侧有的列的绿色底色（列级，用于独占列本身）
        - col_gap: 虚拟空列底色（独占列的对侧），中性灰
        """
        dark = is_dark_mode()
        if dark:
            return {
                "diff_cell": QColor("#B22222"),
                "diff_cell_bg": QColor("#4A2A2A"),
                "left_only_row": QColor("#1A2A4A"),
                "left_only_gap": QColor("#1E2A38"),
                "right_only_row": QColor("#1A3A2A"),
                "right_only_gap": QColor("#1E2E28"),
                "left_only_col": QColor("#0C447C"),
                "right_only_col": QColor("#085041"),
                "col_gap": QColor("#252525"),
            }
        return {
            "diff_cell": QColor("#FF6B6B"),
            "diff_cell_bg": QColor("#FFE0E0"),
            "left_only_row": QColor("#D6E4FF"),
            "left_only_gap": QColor("#EEF3FB"),
            "right_only_row": QColor("#D4F0E0"),
            "right_only_gap": QColor("#EDF7F1"),
            "left_only_col": QColor("#85B7EB"),
            "right_only_col": QColor("#5DCAA5"),
            "col_gap": QColor("#F0F0F0"),
        }

    def _render_diffs(self) -> None:
        """差异可视化 - 根据 aligned_rows 和 aligned_cols 为两侧表格着色。

        配色策略（颜色鲜明，便于区分）：
        - different 行：差异单元格只对字符级差异片段高亮，其余字符保持原色
        - left_only 行：左侧蓝色（独占），右侧浅蓝灰（虚拟空行）
        - right_only 行：右侧绿色（独占），左侧浅绿灰（虚拟空行）
        - left_only 列：左侧蓝色（独占），右侧浅灰（虚拟空列）
        - right_only 列：右侧绿色（独占），左侧浅灰（虚拟空列）
        """
        colors = self._diff_colors()
        transparent = QBrush(Qt.transparent)
        n_rows = self.left_table.rowCount()

        # 批量着色期间禁用重绘，避免逐格 setBackground 触发反复 repaint
        self.left_table.setUpdatesEnabled(False)
        self.right_table.setUpdatesEnabled(False)
        try:
            # 1. 复位背景与行隐藏（增量：只复位上次渲染实际涂过/隐藏过的位置，
            #    与旧版全量复位后的状态完全一致——未记录的单元格从未被修改过）
            for table in (self.left_table, self.right_table):
                for r in self._hidden_rows.pop(table, set()):
                    if r < table.rowCount():
                        table.setRowHidden(r, False)
                painted = self._painted_cells.pop(table, set())
                for r, c in painted:
                    item = table.item(r, c)
                    if item is not None:
                        item.setBackground(transparent)
                        item.setData(HIGHLIGHT_RANGES_ROLE, None)

            # 2. 无比较结果时直接返回
            if not self.diff_result:
                return

            aligned = self.diff_result.aligned_rows
            aligned_cols = self.diff_result.aligned_cols
            # 视图过滤开关（仅左/仅右行始终显示，不受开关控制）
            show_diff = self.action_show_diff.isChecked()
            show_same = self.action_show_same.isChecked()
            # 独占列本身就是差异：此时所有行都受列结构差异影响，
            # “仅差异”视图不能把所有 same 行隐藏掉（会变成空白表）
            has_col_diff = any(cp.status != "same" for cp in aligned_cols)

            # 3. 列级着色：独占列本身 + 虚拟空列
            for c, cp in enumerate(aligned_cols):
                if cp.status == "left_only":
                    # 左侧独占列：左侧蓝色，右侧虚拟空列灰色
                    self._paint_col(self.left_table, c, colors["left_only_col"])
                    self._paint_col(self.right_table, c, colors["col_gap"])
                elif cp.status == "right_only":
                    # 右侧独占列：右侧绿色，左侧虚拟空列灰色
                    self._paint_col(self.right_table, c, colors["right_only_col"])
                    self._paint_col(self.left_table, c, colors["col_gap"])

            # 4. 逐行着色 / 过滤（行级着色覆盖列级，但保留虚拟空侧）
            for i in range(min(n_rows, len(aligned))):
                pair = aligned[i]
                status = pair.status

                # 行可见性过滤
                if status == "different" and not show_diff:
                    self._hide_row_pair(i)
                    continue
                if status == "same" and not show_same and not has_col_diff:
                    self._hide_row_pair(i)
                    continue

                # 行级着色
                if status == "different":
                    # 单元格内字符级高亮：只高亮差异片段，保持其它字符原色
                    for c in pair.diff_cells:
                        self._apply_char_highlight(i, c)
                elif status == "left_only":
                    # 左侧蓝色（独占行），右侧浅蓝灰（虚拟空行）
                    self._paint_row(self.left_table, i, colors["left_only_row"])
                    self._paint_row(self.right_table, i, colors["left_only_gap"])
                elif status == "right_only":
                    # 右侧绿色（独占行），左侧浅绿灰（虚拟空行）
                    self._paint_row(self.right_table, i, colors["right_only_row"])
                    self._paint_row(self.left_table, i, colors["right_only_gap"])
                # same: 不着色（列级着色保留）
        finally:
            self.left_table.setUpdatesEnabled(True)
            self.right_table.setUpdatesEnabled(True)

        # 同步全局差异缩略图标记
        self._update_birds_eye()

    def _apply_char_highlight(self, row: int, col: int) -> None:
        """为左右同一对齐位置的差异单元格计算并写入字符级高亮区间。

        文本完全相同时（如缓存值缺失导致的罕见边界）退化为整格高亮，
        确保差异始终可见。
        """
        left_item = self.left_table.item(row, col)
        right_item = self.right_table.item(row, col)
        if left_item is None or right_item is None:
            return

        left_text = left_item.text()
        right_text = right_item.text()
        left_ranges, right_ranges = char_diff_ranges(left_text, right_text)
        if left_ranges or right_ranges:
            # 整格先铺一层浅色背景：即使差异片段被列宽/行高截断，
            # 用户也能一眼看出该单元格有差异；差异片段再用深色叠加。
            cell_bg = self._diff_colors()["diff_cell_bg"]
            left_item.setBackground(QBrush(cell_bg))
            right_item.setBackground(QBrush(cell_bg))
            left_item.setData(HIGHLIGHT_RANGES_ROLE, left_ranges or None)
            right_item.setData(HIGHLIGHT_RANGES_ROLE, right_ranges or None)
            self._record_painted(self.left_table, row, col)
            self._record_painted(self.right_table, row, col)
        else:
            color = self._diff_colors()["diff_cell"]
            self._paint_cell(self.left_table, row, col, color)
            self._paint_cell(self.right_table, row, col, color)

    def _update_birds_eye(self) -> None:
        """根据当前 diff_result 刷新全局差异缩略图的差异行/列标记。"""
        if self.diff_result:
            # 行方向
            row_types = [
                self.diff_result.aligned_rows[i].status
                for i in self.diff_result.diff_row_indices
            ]
            self.diff_birds_eye.set_diff_rows(
                self.diff_result.diff_row_indices, row_types
            )
            # 列方向：收集所有差异列
            # - left_only/right_only：整列独占（结构性差异），蓝/绿
            # - same 列中存在单元格值差异：从 diff_cell_set 提取，红
            diff_col_set: set = set()
            col_type_map: dict = {}
            for i, cp in enumerate(self.diff_result.aligned_cols):
                if cp.status in ("left_only", "right_only"):
                    diff_col_set.add(i)
                    col_type_map[i] = cp.status
            for _r, c in self.diff_result.diff_cell_set:
                if c not in col_type_map:
                    diff_col_set.add(c)
                    col_type_map[c] = "different"
            diff_col_indices = sorted(diff_col_set)
            col_types = [col_type_map[i] for i in diff_col_indices]
            self.diff_col_birds_eye.set_diff_cols(diff_col_indices, col_types)
        else:
            self.diff_birds_eye.clear()
            self.diff_col_birds_eye.clear()

    def _hide_row_pair(self, row: int) -> None:
        """同时隐藏两侧表格的指定行。"""
        self.left_table.setRowHidden(row, True)
        self.right_table.setRowHidden(row, True)
        self._hidden_rows.setdefault(self.left_table, set()).add(row)
        self._hidden_rows.setdefault(self.right_table, set()).add(row)

    def _record_painted(self, table: QTableWidget, row: int, col: int) -> None:
        """记录破涂色/高亮的单元格，供下次渲染增量复位。"""
        self._painted_cells.setdefault(table, set()).add((row, col))

    def _paint_row(self, table: QTableWidget, row: int, color: QColor) -> None:
        """为指定行的所有单元格设置背景色。"""
        brush = QBrush(color)
        for c in range(table.columnCount()):
            item = table.item(row, c)
            if item is not None:
                item.setBackground(brush)
                self._record_painted(table, row, c)

    def _paint_col(self, table: QTableWidget, col: int, color: QColor) -> None:
        """为指定列的所有单元格设置背景色（用于虚拟空列）。"""
        brush = QBrush(color)
        for r in range(table.rowCount()):
            item = table.item(r, col)
            if item is not None:
                item.setBackground(brush)
                self._record_painted(table, r, col)

    def _paint_cell(
        self, table: QTableWidget, row: int, col: int, color: QColor
    ) -> None:
        """为指定单元格设置背景色。"""
        item = table.item(row, col)
        if item is not None:
            item.setBackground(QBrush(color))
            self._record_painted(table, row, col)

    def _update_stat_labels(self) -> None:
        """更新状态栏的行/差异数，按类型分别显示。"""
        if self.diff_result and self.diff_result.sheet_missing:
            self.diff_label.setText("差异: 1 (Sheet缺失)")
        elif self.diff_result:
            s = self.diff_result.stats
            text = (
                f"差异: {s['different'] + s['left_only'] + s['right_only']}"
                f" (红:{s['different']} 蓝:{s['left_only']} 绿:{s['right_only']})"
            )
            col_diff = sum(
                1 for cp in self.diff_result.aligned_cols
                if cp.status in ("left_only", "right_only")
            )
            if col_diff:
                text += f" | 列差异: {col_diff}"
            self.diff_label.setText(text)
        else:
            self.diff_label.setText("差异: 0")

        n_left = len(self.left_sheet_data.values) if self.left_sheet_data else 0
        n_right = len(self.right_sheet_data.values) if self.right_sheet_data else 0
        self.row_label.setText(f"左: {n_left} 行 | 右: {n_right} 行")

    # ------------------------------------------------------------------ #
    # 保存与备份（Task 9 实装）
    # ------------------------------------------------------------------ #
    def _on_toggle_auto_backup(self, enabled: bool) -> None:
        """切换“保存前自动备份”开关，并持久化用户选择。"""
        self._backup_enabled = enabled
        self.settings.setValue("backup_before_save", enabled)
        if enabled:
            self.update_status("已开启：保存前自动备份")
        else:
            self.update_status("已关闭：保存前自动备份")

    def save(self) -> None:
        """保存工作簿到原路径。

        弹出选择对话框让用户选择保存左侧 / 右侧 / 全部。
        对所选侧别：无未保存修改时仅提示不保存；有修改时执行
        备份 -> 保存 -> 完整性校验 -> 复位脏标记。
        """
        # 两侧均无可保存的工作簿
        if not (self.left_wb or self.right_wb):
            QMessageBox.warning(self, "无可保存", "无可保存的文件")
            return

        # 默认定位在“保存全部”，避免复制到对侧后按回车只保存了单侧
        items = ["保存全部", "保存左侧", "保存右侧"]
        choice, ok = QInputDialog.getItem(
            self, "保存", "选择保存范围", items, 0, False
        )
        if not ok:
            return

        if choice == "保存左侧":
            self._save_side_async("left")
        elif choice == "保存右侧":
            self._save_side_async("right")
        else:  # 保存全部
            _left_ok, left_msg = self._save_side("left", quiet=True)
            _right_ok, right_msg = self._save_side("right", quiet=True)
            # 汇总两侧结果
            self.update_status(f"左侧: {left_msg}；右侧: {right_msg}")

    def _save_side_async(self, side: str) -> None:
        """手动保存（菜单触发）：保存+校验+重载全部后台执行。

        与同步 _save_side(quiet=False) 的用户可见行为一致：前置检查提示、
        备份、失败弹窗、成功后状态栏提示均保持相同文案与顺序；仅将重 IO
        移出 UI 线程，保存期间禁用窗口防竞态。
        """
        wb = self.left_wb if side == "left" else self.right_wb
        wb_cached = self.left_wb_cached if side == "left" else self.right_wb_cached
        path = self._save_target_path(side)
        side_label = "左侧" if side == "left" else "右侧"

        if not (wb and path):
            QMessageBox.warning(self, "无可保存", f"{side_label}无可保存的文件")
            return
        if not self._dirty[side]:
            self.update_status(f"{side_label}无未保存更改")
            return
        conflict = self._shared_save_target_message(side)
        if conflict:
            QMessageBox.warning(self, "保存冲突", conflict)
            self.update_status(conflict)
            return
        if self._save_worker is not None and self._save_worker.isRunning():
            self.update_status("正在保存，请稍候...")
            return

        if self._external_change_message(side, path):
            msg = f"{side_label}保存取消：文件已在外部修改"
            self.update_status(msg)
            return

        # 备份（文件拷贝较快，保持同步；失败仅警告不阻断，与同步版一致）
        self._backup_if_needed(side)
        self.update_status(f"正在保存 {os.path.basename(path)} ...")
        self.setEnabled(False)

        self._save_worker = SaveWorker(wb, path, wb_cached)

        def _on_saved(s=side, p=path, label=side_label):
            self._save_worker = None
            # 外部合并工具模式：已写回 $MERGED，更新该侧路径指向真实文件
            if self._merge_target and s == self._merge_target_side:
                if s == "left":
                    self.left_path = self._merge_target
                else:
                    self.right_path = self._merge_target
            # 保存+校验成功：复位脏标记，后台重载内存（期间继续禁用窗口）
            self._dirty[s] = False
            self._backup_done[s] = True
            try:
                self._loaded_stamps[s] = self._file_stamp(p)
                self._loaded_stamp_paths[s] = os.path.realpath(p)
            except Exception:  # noqa: BLE001
                pass
            self._invalidate_sheet_cache(s)
            self._reload_workbook_async(s)
            self.update_status(f"{label}已保存")

        def _on_failed(err, s=side, p=path, label=side_label):
            self._save_worker = None
            self.setEnabled(True)
            # 与同步版失败提示一致：区分保存失败与校验失败
            if err.startswith("完整性校验失败"):
                QMessageBox.warning(
                    self, "完整性校验", f"保存文件可能损坏: {err.split(': ', 1)[-1]}"
                )
                self.update_status(f"{label}完整性校验失败")
            else:
                QMessageBox.critical(
                    self, "保存失败", f"保存文件失败:\n{p}\n\n{err}"
                )
                self.update_status(f"{label}保存失败: {err}")

        self._save_worker.saved.connect(_on_saved)
        self._save_worker.failed.connect(_on_failed)
        self._track_worker(self._save_worker)
        self._save_worker.start()

    @staticmethod
    def _file_stamp(path: str):
        try:
            st = os.stat(path)
            return (st.st_mtime_ns, st.st_size)
        except OSError:
            return None

    def _external_change_message(self, side: str, path: str) -> bool:
        """磁盘文件与加载时指纹不同则询问，用户未确认返回 True（应中止保存）。"""
        _real = os.path.realpath(path)
        _merge_tgt = getattr(self, "_merge_target", None)
        old = getattr(self, "_loaded_stamps", {}).get(side)
        loaded_path = getattr(self, "_loaded_stamp_paths", {}).get(side)
        if _merge_tgt is not None and _real == _merge_tgt:
            # $MERGED 是首次写回目标：加载时也要记录它的初始指纹
            if loaded_path == _real:
                _old = old
            else:
                _old = getattr(self, "_merge_target_stamp", None)
            cur = self._file_stamp(path)
            _was_missing = getattr(self, "_merge_target_was_missing", False)
            if _old is None and _was_missing:
                # 初始不存在、现在出现了：也是外部修改，必须确认
                if cur is None:
                    return False
            elif _old is None or cur is None or _old == cur:
                return False
            btn = QMessageBox.question(
                self, "文件已在外部修改",
                "写入目标文件在打开后已被其他程序修改。继续保存会覆盖外部修改。\n是否仍要覆盖保存？",
                QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
            )
            return btn != QMessageBox.Yes
        # 仅在本次确实加载过该文件（同一真实路径）时比较；外部合并模式
        # 的保存目标 $MERGED 不是加载来源，不能拿加载文件的指纹误报。
        if not loaded_path or _real != loaded_path:
            return False
        cur = self._file_stamp(path)
        if old is None or cur is None or old == cur:
            return False
        btn = QMessageBox.question(
            self, "文件已在外部修改",
            "文件在打开后已被其他程序修改。继续保存会覆盖外部修改。\n是否仍要覆盖保存？",
            QMessageBox.Yes | QMessageBox.No, QMessageBox.No,
        )
        return btn != QMessageBox.Yes

    def _save_target_path(self, side: str) -> Optional[str]:
        """返回该侧本次保存实际写入的路径。

        - 普通模式：realpath 解析符号链接（dir-diff --symlinks 模式右侧指向
          真实工作区文件），避免 os.replace 替换符号链接本身。
        - 外部合并工具模式：目标侧写回 $MERGED（真实工作区文件），交换左右后
          目标侧随原先绑定的一侧移动（`_merge_target_side`）。
        """
        raw_path = self.left_path if side == "left" else self.right_path
        if not raw_path:
            return None
        if self._merge_target and side == self._merge_target_side:
            return self._merge_target
        return os.path.realpath(raw_path)

    def _shared_save_target_message(self, side: str) -> Optional[str]:
        """两侧最终写入同一文件（含符号链接、外部输出与输入重合）时返回提示。

        两个独立 Workbook 依次覆盖同一文件时，后写的会覆盖前写的修改。
        写入前先检测并阻止，保留两侧未保存状态（可另存）。
        """
        other = "right" if side == "left" else "left"
        other_wb = self.right_wb if other == "right" else self.left_wb
        if other_wb is None:
            return None
        mine = self._save_target_path(side)
        theirs = self._save_target_path(other)
        if not mine or not theirs:
            return None
        try:
            same = os.path.samefile(mine, theirs)
        except OSError:
            same = os.path.realpath(mine) == os.path.realpath(theirs)
        if not same:
            return None
        return (
            "左右两侧指向同一个文件（或同一文件的符号链接）："
            "两份工作簿会互相覆盖对方的修改。请先另存其中一侧，再保存。"
        )

    def _save_side(self, side: str, quiet: bool = False) -> Tuple[bool, str]:
        """保存指定侧工作簿到原路径。

        - side: "left" 或 "right"
        - 无未保存修改（_dirty[side] 为 False）时仅提示不保存，返回提示文本
        - 有修改时：备份 -> 保存 -> 完整性校验 -> 复位脏标记
        - quiet=True 时不弹独立提示框，仅返回结果文本（用于"保存全部"汇总）
        - 返回值：(是否成功, 操作结果描述文本)。调用方（换文件/关闭窗口）必须
          检查成功标志，失败时不得继续会丢失内存修改的操作。
        """
        wb = self.left_wb if side == "left" else self.right_wb
        wb_cached = self.left_wb_cached if side == "left" else self.right_wb_cached
        path = self._save_target_path(side)
        side_label = "左侧" if side == "left" else "右侧"

        if not (wb and path):
            msg = f"{side_label}无可保存的文件"
            if not quiet:
                QMessageBox.warning(self, "无可保存", msg)
            return False, msg

        # 无变化时不保存仅提示
        if not self._dirty[side]:
            msg = f"{side_label}无未保存更改"
            if not quiet:
                self.update_status(msg)
            return True, msg

        conflict = self._shared_save_target_message(side)
        if conflict:
            QMessageBox.warning(self, "保存冲突", conflict)
            return False, conflict

        if self._external_change_message(side, path):
            msg = f"{side_label}保存取消：文件已在外部修改"
            if not quiet:
                self.update_status(msg)
            return False, msg

        # FR-05-03：保存前自动备份原文件（仅当有未保存修改且尚未备份时）
        self._backup_if_needed(side)
        try:
            ExcelLoader.save_workbook(wb, path, cached_wb=wb_cached)
        except Exception as exc:  # noqa: BLE001
            msg = f"{side_label}保存失败: {exc}"
            # 即使调用方是 quiet（保存全部 / 换文件确认），失败也必须让用户看到
            QMessageBox.critical(self, "保存失败", f"保存文件失败:\n{path}\n\n{exc}")
            return False, msg

        # FR-05 可靠性：保存后完整性校验
        if not self._verify_integrity(path):
            return False, f"{side_label}完整性校验失败"
        try:
            self._loaded_stamps[side] = self._file_stamp(path)
            self._loaded_stamp_paths[side] = os.path.realpath(path)
        except Exception:  # noqa: BLE001
            pass

        # 外部合并工具模式：已写回 $MERGED，更新该侧路径指向真实文件，
        # 使后续重载/显示/再保存都基于真实工作区文件
        if self._merge_target and side == self._merge_target_side:
            if side == "left":
                self.left_path = self._merge_target
            else:
                self.right_path = self._merge_target

        # 保存成功后从磁盘重载 wb 和 wb_cached，确保内存与磁盘一致
        # 这样后续切换 sheet 时，即使 _dirty 为 False 不再重载，数据也是最新的
        if quiet:
            # quiet 路径（切换前的保存确认）：调用方紧接着就用新 wb，必须同步重载
            if not self._reload_workbook(side):
                return False, f"{side_label}已保存，但重新加载失败"
        else:
            # 手动保存路径：后台重载，期间禁用窗口防竞态，结果与同步一致且 UI 不冻结
            self._reload_workbook_async(side)

        msg = f"{side_label}已保存"
        if not quiet:
            self.update_status(msg)
        return True, msg

    def _reload_workbook_async(self, side: str) -> None:
        """保存后后台重载工作簿：功能结果与同步 _reload_workbook 一致。"""
        if self._reload_worker is not None and self._reload_worker.isRunning():
            # 已有重载在途：直接同步重载兑底（极端场景，保证结果正确）
            self._reload_workbook(side)
            self.setEnabled(True)
            return
        path = self.left_path if side == "left" else self.right_path
        self.setEnabled(False)
        self._reload_worker = ReloadWorkbookWorker(path)

        def _on_reloaded(wb, wb_cached, s=side):
            self._reload_worker = None
            self.setEnabled(True)
            # 与同步重载共用收尾：换 wb → 重新绑定当前 SheetData → 刷新比较
            self._apply_reloaded_workbook(s, wb, wb_cached)

        def _on_reload_failed(_err):
            self._reload_worker = None
            self.setEnabled(True)
            # 同步路径下重载失败仅弹警告；异步路径保持一致的提示行为
            QMessageBox.warning(self, "重载失败", f"重新加载文件失败:\n{path}")

        self._reload_worker.reloaded.connect(_on_reloaded)
        self._reload_worker.failed.connect(_on_reload_failed)
        self._track_worker(self._reload_worker)
        self._reload_worker.start()

    def save_as(self) -> None:
        """另存左侧工作簿到用户指定路径，不改变 left_path。

        另存前若左侧存在未保存修改，先备份原始文件（FR-05-02：不破坏原文件）。
        另存不会复位左侧脏标记（原文件仍未保存到原路径）。
        """
        if not self.left_wb:
            QMessageBox.warning(self, "无可保存", "左侧无可保存的文件")
            return
        path, _ = QFileDialog.getSaveFileName(
            self, "另存为", "", "Excel Files (*.xlsx)"
        )
        if not path:
            return
        # 确保 .xlsx 后缀
        if not path.lower().endswith(".xlsx"):
            path += ".xlsx"
        # 不得另存到对侧仍打开的真实路径：否则会静默覆盖对侧磁盘文件
        if self.right_wb is not None:
            _right_target = self._save_target_path("right")
            if _right_target:
                try:
                    _same_peer = os.path.samefile(path, _right_target)
                except OSError:
                    _same_peer = os.path.realpath(path) == os.path.realpath(_right_target)
                if _same_peer:
                    self.update_status("另存目标与右侧打开文件相同，已取消；请另选路径")
                    return
        # 左侧有未保存修改时先备份原始文件
        self._backup_if_needed("left")
        try:
            ExcelLoader.save_workbook(self.left_wb, path, cached_wb=self.left_wb_cached)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(
                self, "另存失败", f"另存文件失败:\n{path}\n\n{exc}"
            )
            return
        if not self._verify_integrity(path):
            return
        # 注意：不修改 self.left_path，原始文件路径保持不变
        # 注意：不复位左侧脏标记（原文件仍未保存到原路径）
        self.update_status(f"已另存为 {path}")

    def _backup_if_needed(self, side: str) -> None:
        """保存前自动备份指定侧原文件（FR-05-03）。

        - side 为 "left" 或 "right"
        - 该侧 path 为空则跳过；
        - 已备份过当前脏状态（_backup_done[side]=True）则跳过；
        - 备份命名 ``<stem>_backup_<YYYYMMDD_HHMMSS><ext>``，与原文件同目录；
        - 失败仅警告，不阻断保存流程。
        """
        path = self._save_target_path(side)
        if not path:
            return
        if not self._backup_enabled:
            # 用户已关闭“保存前自动备份”开关，跳过备份
            return
        if self._backup_done[side]:
            return
        try:
            dir_name, name = os.path.split(path)
            stem, ext = os.path.splitext(name)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = os.path.join(
                dir_name, f"{stem}_backup_{timestamp}{ext}"
            )
            _seq = 1
            while os.path.exists(backup_path):
                backup_path = os.path.join(
                    dir_name, f"{stem}_backup_{timestamp}_{_seq}{ext}"
                )
                _seq += 1
            shutil.copy2(path, backup_path)
            self._backup_done[side] = True
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(
                self, "备份失败",
                f"创建备份失败，保存将继续:\n{exc}",
            )

    def _verify_integrity(self, path: str) -> bool:
        """保存后完整性校验：重新加载文件确认未损坏（FR-05 可靠性）。

        成功返回 True；失败弹警告并返回 False。
        """
        try:
            ExcelLoader.load_workbook(path)
            return True
        except Exception as exc:  # noqa: BLE001
            QMessageBox.warning(
                self, "完整性校验",
                f"保存文件可能损坏: {exc}",
            )
            return False

    def _backup_before_merge(self, side: str) -> None:
        """合并前备份指定侧文件。

        side 为 "left" 或 "right"。备份文件与原文件同目录，
        命名形如 ``<stem>_backup_<YYYYMMDD_HHMMSS><ext>``。
        失败时仅警告，不中断合并流程。
        """
        path = self.left_path if side == "left" else self.right_path
        if not path:
            return
        try:
            dir_name, name = os.path.split(path)
            stem, ext = os.path.splitext(name)
            timestamp = datetime.now().strftime("%Y%m%d_%H%M%S")
            backup_path = os.path.join(
                dir_name, f"{stem}_backup_{timestamp}{ext}"
            )
            _seq = 1
            while os.path.exists(backup_path):
                backup_path = os.path.join(
                    dir_name, f"{stem}_backup_{timestamp}_{_seq}{ext}"
                )
                _seq += 1
            shutil.copy2(path, backup_path)
            self._backup_done[side] = True
            self.update_status(f"已创建备份 {backup_path}")
        except Exception as exc:  # noqa: BLE001
            # 备份失败不阻断合并，仅提示
            QMessageBox.warning(
                self, "备份失败",
                f"创建备份失败，合并将继续:\n{exc}",
            )

    # ------------------------------------------------------------------ #
    # 交换左右
    # ------------------------------------------------------------------ #
    def swap_sides(self) -> None:
        """交换左右两侧的路径/工作簿/数据/Sheet 名称与下拉。"""
        (
            self.left_path,
            self.right_path,
        ) = self.right_path, self.left_path
        self.left_wb, self.right_wb = self.right_wb, self.left_wb
        self.left_wb_cached, self.right_wb_cached = (
            self.right_wb_cached, self.left_wb_cached
        )
        (
            self.left_sheet_data,
            self.right_sheet_data,
        ) = self.right_sheet_data, self.left_sheet_data
        (
            self.left_sheet_name,
            self.right_sheet_name,
        ) = self.right_sheet_name, self.left_sheet_name
        # 脏状态与备份状态跟随文件交换，而不是跟随左右位置
        self._dirty["left"], self._dirty["right"] = (
            self._dirty["right"],
            self._dirty["left"],
        )
        # 两侧文件交换后，缓存键的侧别含义已变化，整体失效两侧
        self._invalidate_sheet_cache("left")
        self._invalidate_sheet_cache("right")
        self._backup_done["left"], self._backup_done["right"] = (
            self._backup_done["right"],
            self._backup_done["left"],
        )
        # 外部修改指纹也随文件身份交换
        if hasattr(self, "_loaded_stamps"):
            self._loaded_stamps["left"], self._loaded_stamps["right"] = (
                self._loaded_stamps.get("right"), self._loaded_stamps.get("left")
            )
        if hasattr(self, "_loaded_stamp_paths"):
            self._loaded_stamp_paths["left"], self._loaded_stamp_paths["right"] = (
                self._loaded_stamp_paths.get("right"), self._loaded_stamp_paths.get("left")
            )
        # 外部合并写回目标绑定的是“目标工作簿”而非固定左侧：交换后跟随翻面
        if self._merge_target is not None and self._merge_target_side is not None:
            self._merge_target_side = (
                "right" if self._merge_target_side == "left" else "left"
            )

        self._swap_combos()
        self._update_file_label("left")
        self._update_file_label("right")

        # 交换后差异摘要不变（只是左右对调），刷新红点
        if self.left_wb and self.right_wb:
            diff_set = {n for n, has in self._sheet_diff_summary.items() if has}
            self.bottom_bar.update_diff_status(diff_set)
            # 激活标签不随左右对调跳变（两侧可能停在不同 Sheet 上）
            current = (
                self.bottom_bar.get_active()
                or self.left_sheet_name
                or self.right_sheet_name
            )
            if current:
                self.bottom_bar.set_active(current)

        self._refresh_tables()
        self._run_compare()
        self.update_status("已交换左右两侧")

    def _swap_combos(self) -> None:
        """交换左右 Sheet 下拉项目，并按当前 Sheet 名称恢复选择。"""
        for side in ("left", "right"):
            wb = self.left_wb if side == "left" else self.right_wb
            combo = self.left_sheet_combo if side == "left" else self.right_sheet_combo
            current_name = (
                self.left_sheet_name if side == "left" else self.right_sheet_name
            )
            combo.blockSignals(True)
            combo.clear()
            if wb is not None:
                combo.addItems(ExcelLoader.get_sheet_names(wb))
                index = combo.findText(current_name)
                combo.setCurrentIndex(index)
            combo.blockSignals(False)


    # ------------------------------------------------------------------ #
    # 差异导航（Task 6 实装）
    # ------------------------------------------------------------------ #
    def next_diff(self) -> None:
        """跳转到下一个差异行（循环），并在两侧表格同步选中与滚动。"""
        indices = self.diff_result.diff_row_indices if self.diff_result else []
        if not indices:
            if self.diff_result is not None and self.diff_result.has_differences():
                self._goto_column_only_diff(1)
                return
            self.update_status("无差异")
            return
        self._current_diff_pos = (self._current_diff_pos + 1) % len(indices)
        self._goto_diff(indices[self._current_diff_pos], len(indices))

    def prev_diff(self) -> None:
        """跳转到上一个差异行（循环），并在两侧表格同步选中与滚动。"""
        indices = self.diff_result.diff_row_indices if self.diff_result else []
        if not indices:
            if self.diff_result is not None and self.diff_result.has_differences():
                self._goto_column_only_diff(-1)
                return
            self.update_status("无差异")
            return
        if self._current_diff_pos <= 0:
            self._current_diff_pos = len(indices) - 1
        else:
            self._current_diff_pos -= 1
        self._goto_diff(indices[self._current_diff_pos], len(indices))

    def _goto_column_only_diff(self, step: int = 1) -> bool:
        """当前只有列结构差异时，按步长在独占列表头之间循环定位。"""
        if self.diff_result is None:
            return False
        cols = [
            i for i, cp in enumerate(self.diff_result.aligned_cols)
            if cp.status != "same"
        ]
        if not cols:
            return False
        if step < 0 and self._current_col_diff_pos < 0:
            self._current_col_diff_pos = len(cols) - 1
        else:
            self._current_col_diff_pos = (
                self._current_col_diff_pos + step
            ) % len(cols)
        col = cols[self._current_col_diff_pos]
        cp = self.diff_result.aligned_cols[col]
        for table in (self.left_table, self.right_table):
            if col < table.columnCount() and table.rowCount() > 0:
                table.setCurrentCell(0, col)
                item = table.item(0, col)
                if item is not None:
                    table.scrollToItem(item)
        kind = "左增" if cp.status == "left_only" else "右增"
        self.update_status(
            f"列差异 {self._current_col_diff_pos + 1}/{len(cols)}: "
            f"{kind} {cp.label or '（无标题）'}"
        )
        return True

    def _goto_diff(self, target_row: int, total: int) -> None:
        """选中并滚动两侧表格至该差异行的差异单元格，更新状态栏。"""
        target_col = self._diff_target_col(target_row)
        for table in (self.left_table, self.right_table):
            if not (0 <= target_row < table.rowCount()):
                continue
            if table.columnCount() == 0:
                continue
            col = min(target_col, table.columnCount() - 1)
            table.setCurrentCell(target_row, col)
            item = table.item(target_row, col)
            if item is not None:
                table.scrollToItem(item)
        pos = self._current_diff_pos + 1
        self.update_status(f"差异 {pos}/{total}")

    def _diff_target_col(self, aligned_row: int) -> int:
        """返回该差异行应定位到的列：优先该行第一个真正有差异的单元格。

        - different 行：取 diff_cells 中最靠左的差异列（该对齐列两侧都有实际
          列），落在这一列才是"具体的差异单元格"，而不是行首单元格；
        - left_only/right_only 行（含整表缺失）：整行都是差异、没有单点差异，
          取该侧第一个非虚拟列，避免定位到对侧的虚拟空列上。
        """
        if self.diff_result is None:
            return 0
        rows = self.diff_result.aligned_rows
        if not (0 <= aligned_row < len(rows)):
            return 0
        pair = rows[aligned_row]
        if pair.diff_cells:
            return min(pair.diff_cells)
        if pair.status == "left_only":
            owner = "left"
        elif pair.status == "right_only":
            owner = "right"
        else:
            return 0
        for c, cp in enumerate(self.diff_result.aligned_cols):
            col_idx = cp.left_col if owner == "left" else cp.right_col
            if col_idx is not None:
                return c
        return 0

    def next_sheet_diff(self) -> None:
        """定位到下一个有差异的 Sheet（按底部标签顺序循环，两侧同步切换）。"""
        self._goto_sheet_diff(1)

    def prev_sheet_diff(self) -> None:
        """定位到上一个有差异的 Sheet（按底部标签顺序循环，两侧同步切换）。"""
        self._goto_sheet_diff(-1)

    def _goto_sheet_diff(self, step: int) -> None:
        """在底部标签顺序上定位到相邻的有差异 Sheet，并切换两侧。

        “有差异”以逐 Sheet 红点结果（_sheet_diff_summary）为准：同名 Sheet
        内容不同、或仅一侧存在的 Sheet 都算。当前 Sheet 自身有差异时从它的
        下一项开始找，因此连点可以逐个走遍全部差异 Sheet。
        """
        order = self.bottom_bar.get_sheet_names()
        diff_names = [n for n in order if self._sheet_diff_summary.get(n)]
        if not diff_names:
            # 逐 Sheet 差异仍在后台预计算时不能断言“无差异”
            if self._summary_running():
                self.update_status("Sheet 差异计算中，请稍候...")
            else:
                self.update_status("无差异 Sheet")
            return

        current = (
            self.bottom_bar.get_active()
            or self.left_sheet_name
            or self.right_sheet_name
        )
        if current in order:
            start = order.index(current)
            candidates = [
                (start + step * k) % len(order) for k in range(1, len(order) + 1)
            ]
        else:
            # 当前 Sheet 未知：向后从第一个表开始，向前从最后一个表开始
            candidates = (
                list(range(len(order)))
                if step > 0
                else list(range(len(order) - 1, -1, -1))
            )

        target = next(
            order[i] for i in candidates if self._sheet_diff_summary.get(order[i])
        )
        pos = diff_names.index(target) + 1
        # 切换会触发比较，状态栏随即被“比较中...”占据；这里挂起文案，
        # 由比较结束（或缺失表同步分支）时显示，避免被覆盖
        self._pending_status = f"Sheet 差异 {pos}/{len(diff_names)}: {target}"
        if not self._switch_to_sheet(target):
            self._pending_status = ""  # 用户取消切换：丢弃待显示文案

    def _flush_pending_status(self, fallback: str = "") -> None:
        """显示挂起的状态文案（如「Sheet 差异 3/7」），无挂起时用 fallback。"""
        text, self._pending_status = self._pending_status, ""
        if text or fallback:
            self.update_status(text or fallback)

    def _summary_running(self) -> bool:
        """逐 Sheet 差异预计算是否仍在进行。"""
        worker = self._sheet_summary_worker
        return worker is not None and worker.isRunning()

    def show_statistics(self) -> None:
        """弹窗展示当前比较统计。"""
        if not self.diff_result:
            QMessageBox.information(self, "统计", "尚未进行比较，无统计数据。")
            return
        s = self.diff_result.stats
        total = len(self.diff_result.aligned_rows)
        info = (
            f"对齐行总数: {total}\n"
            f"相同: {s['same']}\n"
            f"不同: {s['different']}\n"
            f"仅左: {s['left_only']}\n"
            f"仅右: {s['right_only']}\n"
            f"差异单元格: {len(self.diff_result.diff_cell_set)}"
        )
        QMessageBox.information(self, "差异统计", info)

    # ------------------------------------------------------------------ #
    # 列设置 / 合并 / 上下文菜单（Task 8 实装）
    # ------------------------------------------------------------------ #
    def open_column_settings(self) -> None:
        """打开列设置对话框，配置 Key 列与忽略列后触发重新比较。

        选项按“同一字段映射”生成：先按左侧原始列序显示字段（两侧同名列合并），
        再把右侧独有字段追加在后。用户点击的选项索引最终翻译为对齐列索引再交给
        比较器，保证设置框、比较和之后的合并使用同一份坐标。
        """
        if not self.left_sheet_data and not self.right_sheet_data:
            QMessageBox.warning(self, "列设置", "请先加载文件")
            return
        aligned = getattr(getattr(self, "diff_result", None), "aligned_cols", None) or []
        if aligned:
            def _label_for(_cp):
                _col = _cp.left_col if _cp.left_col is not None else _cp.right_col
                _side = self.left_sheet_data if _cp.left_col is not None else self.right_sheet_data
                _txt = ""
                try:
                    _txt = str(_side.values[0][_col]) if _side and _col is not None else ""
                except Exception:
                    _txt = ""
                return _txt or (getattr(_cp, "label", "") or f"列{(_col or 0) + 1}")

            # 左侧已有字段按原始列序在前，右独有字段排后
            _disp_to_aligned = [
                _i for _i, _cp in enumerate(aligned) if _cp.left_col is not None
            ]
            _disp_to_aligned.sort(key=lambda _i: aligned[_i].left_col)
            _disp_to_aligned += [
                _i for _i, _cp in enumerate(aligned) if _cp.left_col is None
            ]
            labels = [_label_for(aligned[_i]) for _i in _disp_to_aligned]
            _aligned_to_disp = {a: d for d, a in enumerate(_disp_to_aligned)}
            _cur_keys = [_aligned_to_disp[a] for a in self.key_cols if a in _aligned_to_disp]
            _cur_ign = [_aligned_to_disp[a] for a in self.ignore_cols if a in _aligned_to_disp]
        else:
            left_labels = (
                self.left_sheet_data.header_labels if self.left_sheet_data else []
            )
            right_labels = (
                self.right_sheet_data.header_labels if self.right_sheet_data else []
            )
            labels = left_labels if len(left_labels) >= len(right_labels) else right_labels
            _disp_to_aligned = list(range(len(labels)))
            _cur_keys = list(self.key_cols)
            _cur_ign = list(self.ignore_cols)

        dlg = ColumnSettingsDialog(labels, _cur_keys, _cur_ign, self)
        if dlg.exec() == QDialog.Accepted:
            # 对话框给的是“显示顺序”的索引；翻译成比较器的 aligned_col 索引
            self.key_cols = [
                _disp_to_aligned[i] for i in dlg.get_key_cols()
                if 0 <= i < len(_disp_to_aligned)
            ]
            self.ignore_cols = [
                _disp_to_aligned[i] for i in dlg.get_ignore_cols()
                if 0 <= i < len(_disp_to_aligned)
            ]
            self.update_status(
                f"Key 列: {self.key_cols} | 忽略列: {self.ignore_cols}"
            )
            self._run_compare()
            # 比较配置变了（忽略列/关键列）：所有 Sheet 的红点都要按新配置重算
            self._refresh_bottom_bar_sheets()

    def merge(self) -> None:
        """弹出合并策略选择菜单。"""
        if not self.diff_result:
            self.update_status("无差异结果，无法合并")
            return
        menu = QMenu(self)
        menu.addAction("右覆盖（以右侧为准）", self.merge_right_wins)
        menu.addAction("左覆盖（以左侧为准）", self.merge_left_wins)
        menu.addAction("追加差异行", self.merge_append)
        menu.addAction("手动合并", self.merge_manual)
        menu.exec(QCursor.pos())

    def merge_right_wins(self) -> None:
        """右覆盖：以右侧为准，将右侧差异覆盖到左侧。"""
        if not self.diff_result:
            self.update_status("无差异结果，无法合并")
            return
        if not (self.left_sheet_data and self.right_sheet_data):
            self.update_status("当前 Sheet 仅一侧存在，无法合并")
            return
        btn = QMessageBox.question(
            self, "右覆盖", "将以右侧为准覆盖左侧差异，继续？"
        )
        if btn != QMessageBox.Yes:
            return
        _title = self.left_sheet_data.worksheet.title
        try:
            _snapshot = ExcelMerger.clone_workbook(self.left_wb)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "合并失败", f"无法创建回滚快照，已取消合并：\n{exc}")
            return
        try:
            ExcelMerger.merge_right_to_left(
                self.diff_result, self.left_sheet_data, self.right_sheet_data
            )
        except Exception as exc:  # noqa: BLE001
            if _snapshot is not None:
                self.left_wb = _snapshot
                self.left_wb_cached = None
                if _title in _snapshot.sheetnames:
                    self.left_sheet_data = ExcelLoader.extract_sheet_data(
                        _snapshot[_title]
                    )
            QMessageBox.critical(self, "合并失败", f"右覆盖合并失败:\n{exc}")
            return
        self._post_merge("left")
        self.update_status("已合并（右覆盖）— 请保存")

    def merge_left_wins(self) -> None:
        """左覆盖：以左侧为准，将左侧差异覆盖到右侧。"""
        if not self.diff_result:
            self.update_status("无差异结果，无法合并")
            return
        if not (self.left_sheet_data and self.right_sheet_data):
            self.update_status("当前 Sheet 仅一侧存在，无法合并")
            return
        btn = QMessageBox.question(
            self, "左覆盖", "将以左侧为准覆盖右侧差异，继续？"
        )
        if btn != QMessageBox.Yes:
            return
        _title = self.right_sheet_data.worksheet.title
        try:
            _snapshot = ExcelMerger.clone_workbook(self.right_wb)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "合并失败", f"无法创建回滚快照，已取消合并：\n{exc}")
            return
        try:
            ExcelMerger.merge_left_to_right(
                self.diff_result, self.left_sheet_data, self.right_sheet_data
            )
        except Exception as exc:  # noqa: BLE001
            if _snapshot is not None:
                self.right_wb = _snapshot
                self.right_wb_cached = None
                if _title in _snapshot.sheetnames:
                    self.right_sheet_data = ExcelLoader.extract_sheet_data(
                        _snapshot[_title]
                    )
            QMessageBox.critical(self, "合并失败", f"左覆盖合并失败:\n{exc}")
            return
        self._post_merge("right")
        self.update_status("已合并（左覆盖）— 请保存")

    def merge_append(self) -> None:
        """追加差异行：仅把右侧独占行追加到左侧末尾。"""
        if not self.diff_result:
            self.update_status("无差异结果，无法合并")
            return
        if not (self.left_sheet_data and self.right_sheet_data):
            self.update_status("当前 Sheet 仅一侧存在，无法合并")
            return
        btn = QMessageBox.question(
            self, "追加差异行", "将把右侧独占行追加到左侧末尾，继续？"
        )
        if btn != QMessageBox.Yes:
            return
        _title = self.left_sheet_data.worksheet.title
        try:
            _snapshot = ExcelMerger.clone_workbook(self.left_wb)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "合并失败", f"无法创建回滚快照，已取消合并：\n{exc}")
            return
        try:
            ExcelMerger.append_rows(
                self.diff_result,
                self.left_sheet_data,
                self.right_sheet_data,
                self.key_cols,
            )
        except Exception as exc:  # noqa: BLE001
            if _snapshot is not None:
                self.left_wb = _snapshot
                self.left_wb_cached = None
                if _title in _snapshot.sheetnames:
                    self.left_sheet_data = ExcelLoader.extract_sheet_data(
                        _snapshot[_title]
                    )
            QMessageBox.critical(self, "合并失败", f"追加差异行失败:\n{exc}")
            return
        self._post_merge("left")
        self.update_status("已合并（追加差异行）— 请保存")

    def merge_manual(self) -> None:
        """手动合并：提示用户通过右键菜单逐项合并。"""
        self.update_status("请使用右键菜单逐项合并")

    def _post_merge(self, side: str) -> None:
        """合并后处理：重新提取数据 -> 刷新表格 -> 重新比较 -> 标记未保存。

        side 为合并写入的目标侧（"left" 或 "right"）。由于合并器就地修改了
        worksheet 对象，需重新提取 SheetData 以反映最新值。
        """
        if side == "left" and self.left_sheet_data is not None:
            self.left_sheet_data = ExcelLoader.extract_sheet_data(
                self.left_sheet_data.worksheet
            )
        elif side == "right" and self.right_sheet_data is not None:
            self.right_sheet_data = ExcelLoader.extract_sheet_data(
                self.right_sheet_data.worksheet
            )
        # 清除旧差异结果，避免按过期对齐渲染
        self.diff_result = None
        self._update_birds_eye()
        self._refresh_tables()
        self._run_compare()
        self._dirty[side] = True
        self._backup_done[side] = False
        self._invalidate_sheet_cache(side)
        # 跨表比较时（左右停在不同 Sheet），本次比较结果对应的是两张不同的表，
        # 不能用来更新任何一张同名表的红点。写入后要按“同名成对”重算摘要。
        if (
            self.left_sheet_name
            and self.right_sheet_name
            and self.left_sheet_name != self.right_sheet_name
        ):
            self._refresh_bottom_bar_sheets()
        # 合并后只重置当前sheet的差异状态，不重新计算所有sheet（避免阻塞UI）
        # 当前sheet的差异状态会在_compare完成后由_update_current_sheet_diff_status更新

    def _refresh_side_sheet_combo(self, side: str, selected: Optional[str]) -> None:
        """结构变化后重建指定侧 Sheet 下拉并屏蔽比较信号。"""
        wb = self.left_wb if side == "left" else self.right_wb
        combo = self.left_sheet_combo if side == "left" else self.right_sheet_combo
        names = ExcelLoader.get_sheet_names(wb) if wb is not None else []
        combo.blockSignals(True)
        combo.clear()
        combo.addItems(names)
        index = combo.findText(selected) if selected else -1
        if index >= 0:
            combo.setCurrentIndex(index)
        else:
            combo.setCurrentIndex(-1)
        combo.blockSignals(False)

    def _refresh_after_sheet_structure_change(self) -> None:
        """整表新增/删除后同步底部标签、表格视图与差异结果。"""
        self.diff_result = None
        self._current_diff_pos = -1
        self._current_col_diff_pos = -1
        self._update_birds_eye()
        self._refresh_bottom_bar_sheets()
        self._refresh_tables()
        self._run_compare()

    def _mark_side_dirty(self, side: str) -> None:
        self._dirty[side] = True
        self._backup_done[side] = False
        self._invalidate_sheet_cache(side)

    def _copy_whole_sheet(self, source_side: str) -> None:
        """把仅一侧存在的当前 Sheet 整表复制并新增到对侧。"""
        source = self.left_sheet_data if source_side == "left" else self.right_sheet_data
        target_side = "right" if source_side == "left" else "left"
        target_wb = self.left_wb if target_side == "left" else self.right_wb
        if source is None or target_wb is None:
            self.update_status("当前不是单侧缺失 Sheet，无法整表复制")
            return
        if source.worksheet.title in target_wb.sheetnames:
            QMessageBox.warning(self, "整表复制失败", "对侧已存在同名工作表")
            return

        try:
            target_ws = ExcelMerger.copy_sheet_to_workbook(source, target_wb)
            target_data = ExcelLoader.extract_sheet_data(target_ws)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "整表复制失败", f"复制整表失败:\n{exc}")
            return

        if target_side == "left":
            self.left_sheet_data = target_data
            self.left_sheet_name = target_data.worksheet.title
        else:
            self.right_sheet_data = target_data
            self.right_sheet_name = target_data.worksheet.title
        self._refresh_side_sheet_combo(target_side, source.worksheet.title)
        self._mark_side_dirty(target_side)
        self._refresh_after_sheet_structure_change()
        self.update_status(f"已整表复制到{'左' if target_side == 'left' else '右'}侧 - 请保存")

    def _replace_whole_sheet(self, source_side: str) -> None:
        """把源侧当前 Sheet 完整内容覆盖到对侧同名工作表（保留对侧原位置）。"""
        source = self.left_sheet_data if source_side == "left" else self.right_sheet_data
        target_side = "right" if source_side == "left" else "left"
        target_wb = self.left_wb if target_side == "left" else self.right_wb
        if source is None or target_wb is None:
            self.update_status("请先在两侧加载同名工作表")
            return
        title = source.worksheet.title
        if title not in target_wb.sheetnames:
            QMessageBox.warning(self, "整表覆盖失败", f"对侧不存在同名工作表「{title}」，请使用整表复制（新增）")
            return

        button = QMessageBox.question(
            self,
            "整表覆盖",
            f"确定用{'左' if source_side == 'left' else '右'}侧「{title}」的完整内容\n"
            f"覆盖{'右' if target_side == 'right' else '左'}侧同名工作表？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if button != QMessageBox.Yes:
            return

        try:
            target_ws = ExcelMerger.replace_sheet_in_workbook(source, target_wb)
            target_data = ExcelLoader.extract_sheet_data(target_ws)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "整表覆盖失败", f"覆盖整表失败:\n{exc}")
            return

        if target_side == "left":
            self.left_sheet_data = target_data
            self.left_sheet_name = title
        else:
            self.right_sheet_data = target_data
            self.right_sheet_name = title
        self._refresh_side_sheet_combo(target_side, title)
        self._mark_side_dirty(target_side)
        self._refresh_after_sheet_structure_change()
        self.update_status(f"已用{'左' if source_side == 'left' else '右'}侧内容覆盖{'右' if target_side == 'right' else '左'}侧「{title}」 - 请保存")

    def _replace_whole_file(self, source_side: str) -> None:
        """文件级替换：用源侧工作簿全部内容覆盖对侧工作簿（对侧路径不变）。"""
        source_wb = self.left_wb if source_side == "left" else self.right_wb
        target_side = "right" if source_side == "left" else "left"
        target_wb = self.left_wb if target_side == "left" else self.right_wb
        if source_wb is None or target_wb is None:
            self.update_status("请先在两侧加载文件")
            return
        if source_wb is target_wb:
            self.update_status("两侧为同一工作簿，无需替换")
            return

        source_label = "左" if source_side == "left" else "右"
        target_label = "右" if target_side == "right" else "左"
        target_path = self.left_path if target_side == "left" else self.right_path
        path_hint = f"（{target_path}）" if target_path else ""
        button = QMessageBox.question(
            self,
            "文件级替换",
            f"确定用{source_label}侧文件的全部内容（含所有工作表与顺序）\n"
            f"完整替换{target_label}侧文件{path_hint}？\n\n"
            f"替换后{target_label}侧原有全部内容将丢失，保存后写回{target_label}侧路径。",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if button != QMessageBox.Yes:
            return

        try:
            new_wb = ExcelMerger.clone_workbook(source_wb)
        except Exception as exc:  # noqa: BLE001
            QMessageBox.critical(self, "文件级替换失败", f"替换工作簿失败:\n{exc}")
            return

        # 记录替换前当前 sheet 名，替换后优先回到该 sheet
        current_name = self.left_sheet_name or self.right_sheet_name
        if target_side == "left":
            self.left_wb = new_wb
            # 公式缓存必须来自被复制的源工作簿，不能沿用目标侧旧缓存
            self.left_wb_cached = self.right_wb_cached
        else:
            self.right_wb = new_wb
            self.right_wb_cached = self.left_wb_cached
        names = ExcelLoader.get_sheet_names(new_wb)
        fallback = current_name if current_name in names else (names[0] if names else None)
        self._refresh_side_sheet_combo(target_side, fallback)
        if fallback:
            self._select_sheet_by_name(target_side, fallback)
        self._mark_side_dirty(target_side)
        self._refresh_after_sheet_structure_change()
        self.update_status(f"已用{source_label}侧全部内容替换{target_label}侧 - 请保存")

    def _delete_whole_sheet(self, side: str) -> None:
        """删除当前仅一侧存在的 Sheet，使两侧结构一致。"""
        wb = self.left_wb if side == "left" else self.right_wb
        name = self.left_sheet_name if side == "left" else self.right_sheet_name
        if wb is None or not name or name not in wb.sheetnames:
            self.update_status("当前不是单侧缺失 Sheet，无法删除整表")
            return
        if len(wb.sheetnames) <= 1:
            QMessageBox.warning(self, "整表删除失败", "工作簿至少需要保留一个工作表")
            return

        old_index = wb.sheetnames.index(name)
        worksheet = wb[name]
        # 被其他工作表公式/定义名称/数据验证引用的明细页不能悄悄删掉
        # 产生 #REF!/残留旧缓存：用 tokenizer 精确识别（不误伤 OldData! 或字符串）。
        import re as _re

        def _refs_sheet(_formula, _target):
            if not isinstance(_formula, str):
                return False
            import re as _re
            from openpyxl.formula.tokenizer import Tokenizer as _Tokenizer

            # 先去掉双引号字符串常量（其中出现 Data!A1 不是引用）
            _clean = _re.sub(r'"(?:[^"]|"")*"', "", _formula)
            _esc = _re.escape(_target)
            _q = _re.escape(_target.replace("'", "''"))
            # 三维引用：Data:End!A1 / End:Data!A1（起始或结束页都算依赖）
            _left = _re.compile(
                r"(?i)(?<!\w)(?:'" + _q + "'|" + _esc + r")\s*:[^!(),]+!"
            )
            _right = _re.compile(
                r"(?i):\s*(?:'" + _q + "'|" + _esc + r")\s*!"
            )
            if _left.search(_clean) or _right.search(_clean):
                return True
            _txt = _formula if _formula.startswith("=") else "=" + _formula
            try:
                _tok = _Tokenizer(_txt)
            except Exception:  # noqa: BLE001
                # 解析失败（如溢出引用 Data!A1#）：按 Unicode 词边界兜底
                _pat = _re.compile(
                    r"(?i)(?<!\w)(?:'" + _q + "'|" + _esc + r")!"
                )
                return bool(_pat.search(_clean))
            for _t in _tok.items:
                if (_t.type == "OPERAND" and _t.subtype == "RANGE"
                        and "!" in _t.value):
                    for _seg in _t.value.split(":"):
                        if "!" not in _seg:
                            continue
                        _prefix = _seg.rsplit("!", 1)[0].strip()
                        if _prefix.startswith("'") and _prefix.endswith("'"):
                            _prefix = _prefix[1:-1].replace("''", "'")
                        if _prefix.casefold() == _target.casefold():
                            return True
            return False

        referrers = []
        for _ws in wb.worksheets:
            if _ws is worksheet:
                continue
            for _r, _c, _cell in ExcelLoader._iter_cells(_ws):
                if ExcelLoader._is_formula_cell(_cell):
                    _text = ExcelMerger._formula_text(_cell)
                    if _text and _refs_sheet(_text, name):
                        referrers.append(_ws.title)
                        break
            # 条件格式/图表也可能引用被删工作表
            try:
                for _cf in _ws.conditional_formatting:
                    for _rule in _cf.rules:
                        for _f in (getattr(_rule, "formula", None) or []):
                            if _refs_sheet(_f, name):
                                referrers.append(_ws.title + " 条件格式")
                                break
            except Exception:  # noqa: BLE001
                pass
            try:
                _cseen = set()
                def _chart_refs(_o):
                    if id(_o) in _cseen:
                        return False
                    if isinstance(_o, str):
                        return _refs_sheet(_o, name)
                    if isinstance(_o, (list, tuple)):
                        return any(_chart_refs(_x) for _x in _o)
                    if hasattr(_o, "__dict__"):
                        _cseen.add(id(_o))
                        return any(_chart_refs(_v) for _v in vars(_o).values())
                    return False
                if any(_chart_refs(_ch) for _ch in getattr(_ws, "_charts", [])):
                    referrers.append(_ws.title + " 图表")
            except Exception:  # noqa: BLE001
                pass
        for _dn in list(wb.defined_names.values()):
            if _refs_sheet(getattr(_dn, "attr_text", ""), name):
                referrers.append("定义名称 " + str(getattr(_dn, "name", "")))
        for _ws in wb.worksheets:
            if _ws is worksheet:
                continue  # 随本页一起删除的局部名称/验证不算外部依赖
            for _dn in list(getattr(_ws, "defined_names", {}).values()):
                if _refs_sheet(getattr(_dn, "attr_text", ""), name):
                    referrers.append("定义名称 " + str(getattr(_dn, "name", "")))
            for _dv in getattr(getattr(_ws, "data_validations", None), "dataValidation", []):
                for _attr in ("formula1", "formula2"):
                    if _refs_sheet(getattr(_dv, _attr, ""), name):
                        referrers.append(f"{_ws.title} 数据验证")
        if referrers:
            QMessageBox.warning(
                self, "无法删除工作表",
                f"工作表「{name}」被以下公式/名称/数据验证引用：{', '.join(dict.fromkeys(referrers))}，"
                "请先修改或移除引用后再删除。"
            )
            return
        wb.remove(worksheet)
        # 删表后原表公式引用失效/缓存结果过期：作废全部缓存并要求重算
        ExcelLoader.invalidate_cached_values(wb)

        if side == "left":
            self.left_sheet_data = None
        else:
            self.right_sheet_data = None
        self._refresh_side_sheet_combo(side, None)
        remaining_names = ExcelLoader.get_sheet_names(wb)
        fallback_name = remaining_names[max(old_index - 1, 0)]
        self._select_sheet_by_name("left", fallback_name)
        self._select_sheet_by_name("right", fallback_name)
        self._mark_side_dirty(side)
        self._refresh_after_sheet_structure_change()
        side_label = "左" if side == "left" else "右"
        self.update_status(f"已删除{side_label}侧整表: {name} - 请保存")

    def on_context_menu(self, pos) -> None:
        """表格右键菜单：根据触发表格决定“复制到对侧”的文案与方向。

        记录上下文（_ctx_table/_ctx_row/_ctx_col）供 _ctx_* 回调读取。
        """
        table = self.sender()
        if table is None:
            return
        self._ctx_table = table
        self._ctx_row = table.currentRow()
        self._ctx_col = table.currentColumn()

        is_left = table is self.left_table
        other_label = "右侧" if is_left else "左侧"
        menu = QMenu(self)
        missing_side = self.diff_result is not None and self.diff_result.sheet_missing
        if missing_side:
            source_side = "left" if self.left_sheet_data is not None else "right"
            source_label = "左" if source_side == "left" else "右"
            current_label = "左" if is_left else "右"
            if source_label == current_label:
                menu.addAction(
                    f"复制当前整表到{other_label}（新增）",
                    self._ctx_copy_whole_sheet,
                )
                menu.addAction(
                    f"删除当前整表（{source_label}侧）",
                    self._ctx_delete_whole_sheet,
                )
            else:
                menu.addAction(f"从{source_label}侧复制整表（新增）", self._ctx_copy_whole_sheet)
                menu.addAction(f"删除{source_label}侧整表", self._ctx_delete_whole_sheet)
            menu.addSeparator()
        menu.addAction(f"复制当前整表到{other_label}（覆盖）", self._ctx_replace_whole_sheet)
        menu.addAction(f"复制行到{other_label}（含插入/删除）", self._ctx_copy_row)
        menu.addAction(f"复制列到{other_label}（含插入/删除）", self._ctx_copy_column)
        menu.addAction(f"复制单元格到{other_label}", self._ctx_copy_single_cell)
        menu.addSeparator()
        menu.addAction("复制单元格值", self._ctx_copy_cell)
        menu.addSeparator()
        menu.addAction("交换左右", self.swap_sides)
        global_pos = table.viewport().mapToGlobal(pos)
        menu.exec(global_pos)

    def _ctx_replace_whole_sheet(self) -> None:
        """右键：以触发表所在侧为源，整表覆盖对侧同名工作表。"""
        source_side = "left" if self._ctx_table is self.left_table else "right"
        self._replace_whole_sheet(source_side)

    def _ctx_copy_whole_sheet(self) -> None:
        source_side = "left" if self.left_sheet_data is not None else "right"
        self._copy_whole_sheet(source_side)

    def _ctx_delete_whole_sheet(self) -> None:
        source_side = "left" if self.left_sheet_data is not None else "right"
        side_label = "左" if source_side == "left" else "右"
        name = self.left_sheet_name if source_side == "left" else self.right_sheet_name
        button = QMessageBox.question(
            self,
            "删除整表",
            f"确定删除{side_label}侧工作表「{name}」？",
            QMessageBox.Yes | QMessageBox.No,
            QMessageBox.No,
        )
        if button == QMessageBox.Yes:
            self._delete_whole_sheet(source_side)

    def _resolve_pair_for_row(self, row: int, quiet: bool = False):
        """根据 _ctx_table 与指定行解析对齐行，返回 (source, src_idx, target, tgt_idx, side, mode)。

        - mode="overwrite": target 行已存在，覆盖复制（双侧均有该行）。
        - mode="insert": target 需在该位置插入新行后复制（用于 left_only/right_only 行，
          即在多的一侧右键，对侧对应位置是虚拟空行的情况）。tgt_idx 为 target 中 0-based 插入位置。
        - mode="delete": 当前侧是虚拟空行（少的一侧），需删除对侧多出的行。
          tgt_idx 为对侧 0-based 行索引。
        - 无法操作（无差异结果、行越界）时返回 None。
        quiet=True 时不更新状态栏（用于批量场景静默跳过）。
        """
        if not self.diff_result or row < 0:
            if not quiet:
                self.update_status("无有效行可操作")
            return None
        if row >= len(self.diff_result.aligned_rows):
            if not quiet:
                self.update_status("行索引越界")
            return None
        pair = self.diff_result.aligned_rows[row]
        aligned = self.diff_result.aligned_rows
        is_left = self._ctx_table is self.left_table

        if is_left:
            # 从左侧操作
            if pair.left_row is None:
                # 左侧是虚拟空行（right_only 行），右侧多出 -> 删除右侧对应行
                return (
                    None, None,
                    self.right_sheet_data, pair.right_row,
                    "right", "delete",
                )
            if pair.right_row is not None:
                # 双侧都有该行 -> 覆盖
                return (
                    self.left_sheet_data,
                    pair.left_row,
                    self.right_sheet_data,
                    pair.right_row,
                    "right",
                    "overwrite",
                )
            # left_only 行：右侧对应位置是虚拟空行 -> 插入到右侧
            insert_idx = sum(1 for p in aligned[:row] if p.right_row is not None)
            return (
                self.left_sheet_data,
                pair.left_row,
                self.right_sheet_data,
                insert_idx,
                "right",
                "insert",
            )
        else:
            # 从右侧操作
            if pair.right_row is None:
                # 右侧是虚拟空行（left_only 行），左侧多出 -> 删除左侧对应行
                return (
                    None, None,
                    self.left_sheet_data, pair.left_row,
                    "left", "delete",
                )
            if pair.left_row is not None:
                return (
                    self.right_sheet_data,
                    pair.right_row,
                    self.left_sheet_data,
                    pair.left_row,
                    "left",
                    "overwrite",
                )
            # right_only 行：左侧对应位置是虚拟空行 -> 插入到左侧
            insert_idx = sum(1 for p in aligned[:row] if p.left_row is not None)
            return (
                self.right_sheet_data,
                pair.right_row,
                self.left_sheet_data,
                insert_idx,
                "left",
                "insert",
            )

    def _ctx_resolve_pair(self):
        """根据 _ctx_table/_ctx_row 解析当前对齐行（单行场景保留的旧接口）。"""
        return self._resolve_pair_for_row(self._ctx_row)

    @staticmethod
    def _value_state_signature(sheet_data):
        """复制失败后判断是否真的写了东西：值和类型都要比较。"""
        if sheet_data is None:
            return None
        return (
            tuple(tuple(row) for row in sheet_data.values),
            tuple(tuple(row) for row in (sheet_data.value_types or [])),
        )

    def _ctx_copy_row(self) -> None:
        """右键：把选中行整行（值与样式）复制到对侧对应行（支持多选）。

        - 覆盖模式（双侧都有该行）：直接复制到对侧已存在行。
        - 插入模式（left_only/right_only 行）：在对侧对应位置插入新行后复制，
          多个插入按从后往前执行以避免位置偏移。
        - 列映射：按 aligned_cols 的 same 列映射复制，避免列结构不同时错位。
        """
        if self._ctx_table is None:
            return
        if not self.diff_result:
            self.update_status("无差异结果，无法复制")
            return

        # 收集选中行（去重 + 排序），无选中时退化为当前行
        rows = {it.row() for it in self._ctx_table.selectedItems()}
        if not rows and self._ctx_row >= 0:
            rows = {self._ctx_row}
        if not rows:
            self.update_status("无有效行可复制")
            return

        # 先解析所有可复制行（_post_merge 会清空 diff_result，必须提前收集）
        tasks = []
        skipped = 0
        for row in sorted(rows):
            resolved = self._resolve_pair_for_row(row, quiet=True)
            if resolved is None:
                skipped += 1
                continue
            tasks.append(resolved)

        if not tasks:
            self.update_status("选中行无有效数据可复制")
            return

        side = tasks[0][4]
        _before_values = self._value_state_signature(
            self.left_sheet_data if side == "left" else self.right_sheet_data
        )
        _before_dirty = self._dirty.get(side, False)
        is_left = self._ctx_table is self.left_table
        # 构建列映射：same 列的 (src_col, tgt_col)，按对齐顺序
        aligned_cols = self.diff_result.aligned_cols
        col_mapping: List[Tuple[int, int]] = []
        for cp in aligned_cols:
            if cp.status == "same":
                if is_left:
                    col_mapping.append((cp.left_col, cp.right_col))
                else:
                    col_mapping.append((cp.right_col, cp.left_col))

        overwrite_tasks = [t for t in tasks if t[5] == "overwrite"]
        insert_tasks = [t for t in tasks if t[5] == "insert"]
        delete_tasks = [t for t in tasks if t[5] == "delete"]
        _copy_col_dict = dict(col_mapping)
        _copy_row_map = {}
        for _p in self.diff_result.aligned_rows:
            if _p.left_row is not None and _p.right_row is not None:
                if is_left:
                    _copy_row_map[_p.left_row] = _p.right_row
                else:
                    _copy_row_map[_p.right_row] = _p.left_row

        # 所有插入/删除完成后的最终目标行索引（对齐序即最终目标序）
        _final_src_row_map = {}
        for _i, _p in enumerate(self.diff_result.aligned_rows):
            _sr = _p.left_row if is_left else _p.right_row
            if _sr is not None:
                _final_src_row_map[_sr] = _i
        _pending_new_formula_ids = set()

        failures = 0
        successes = 0
        last_exc: Optional[Exception] = None

        # 先执行覆盖（不改变行数，位置稳定）
        for source, src_idx, target, tgt_idx, _side, _mode in overwrite_tasks:
            try:
                ExcelMerger.copy_row_to_other(
                    source, src_idx, target, tgt_idx, 0, col_mapping
                )
                # 整行复制也必须按目标列序/行序改写公式（与单格入口一致）
                for _sc, _tc in col_mapping:
                    _scell = source.worksheet.cell(row=src_idx + 1, column=_sc + 1)
                    if not ExcelLoader._is_formula_cell(_scell):
                        continue
                    _stext = ExcelMerger._formula_text(_scell)
                    if not _stext:
                        continue
                    _nt = ExcelMerger._translate_formula_references(
                        _stext, _copy_col_dict, _copy_row_map
                    )
                    if _nt != _stext:
                        target.worksheet.cell(
                            row=tgt_idx + 1, column=_tc + 1
                        ).value = _nt
                successes += 1
            except Exception as exc:  # noqa: BLE001
                failures += 1
                last_exc = exc

        # 插入与删除必须在同一坐标空间里从后往前执行。之前先插一行再按旧行号
        # 删另一行会把正常行删掉。排序键：
        #   (目标位置, 同位置先删后插, 同位置插入的源行号从大到小)
        # 同一插入点先插源号大的行，后续小的插在它前面 → 最终保持源表顺序。
        ops = [
            (t[3], 0, t[1], "insert", t) for t in insert_tasks
        ] + [(t[3], 1, -1, "delete", t) for t in delete_tasks]
        ops.sort(key=lambda item: (item[0], item[1], item[2]), reverse=True)
        for _pos, _tie, _src, kind, task in ops:
            source, src_idx, target, tgt_idx, _side, _mode = task
            try:
                if kind == "insert":
                    _shift = {
                        _i: (_i if _i < tgt_idx else _i + 1)
                        for _i in range(target.worksheet.max_row + 3)
                    }
                    _old_formula_ids = {
                        id(_c) for _rr, _cc, _c in ExcelLoader._iter_cells(target.worksheet)
                        if ExcelLoader._is_formula_cell(_c)
                    }
                    ExcelMerger.insert_row_to_other(
                        source, src_idx, target, tgt_idx, 0, col_mapping
                    )
                    # 只有成功插入后才移动旧公式（失败注入时不能提前改引号）
                    from openpyxl.worksheet.formula import ArrayFormula
                    for _rr, _cc, _cell in ExcelLoader._iter_cells(target.worksheet):
                        if id(_cell) not in _old_formula_ids or not ExcelLoader._is_formula_cell(_cell):
                            continue
                        if id(_cell) in _pending_new_formula_ids:
                            continue
                        _tt = ExcelMerger._formula_text(_cell)
                        if _tt:
                            _nn = ExcelMerger._translate_formula_references(_tt, None, _shift)
                            _nn = ExcelMerger._translate_sheet_formula_references(
                                _nn, target.worksheet.title, None, _shift
                            )
                            _val = _cell.value
                            if isinstance(_val, ArrayFormula):
                                _nref = ExcelMerger._translate_formula_references(
                                    "=" + str(_val.ref).lstrip("="), None, _shift
                                )[1:]
                                if _nn != _tt or _nref != _val.ref:
                                    _cell.value = ArrayFormula(ref=_nref, text=_nn)
                            elif _nn != _tt:
                                _cell.value = _nn
                    _ins_map = dict(_final_src_row_map)
                    for _sc, _tc in col_mapping:
                        _scell = source.worksheet.cell(row=src_idx + 1, column=_sc + 1)
                        if not ExcelLoader._is_formula_cell(_scell):
                            continue
                        _stext = ExcelMerger._formula_text(_scell)
                        if _stext:
                            _tcell = target.worksheet.cell(
                                row=tgt_idx + 1, column=_tc + 1
                            )
                            _pending_new_formula_ids.add(id(_tcell))
                            _nt = ExcelMerger._translate_formula_references(
                                _stext, _copy_col_dict, _ins_map
                            )
                            _nt = ExcelMerger._translate_sheet_formula_references(
                                _nt, target.worksheet.title, _copy_col_dict, _ins_map
                            )
                            if _nt != _stext:
                                _tcell.value = _nt
                    # 手动插行也要同步其他表的跨表引用（如 =Details!B3）
                    _wb = target.worksheet.parent
                    if _wb is not None:
                        for _ws in _wb.worksheets:
                            if _ws is target.worksheet:
                                continue
                            for _rr, _cc, _oc in ExcelLoader._iter_cells(_ws):
                                if not ExcelLoader._is_formula_cell(_oc):
                                    continue
                                _ot = ExcelMerger._formula_text(_oc)
                                if not _ot or "!" not in _ot:
                                    continue
                                _on = ExcelMerger._translate_sheet_formula_references(
                                    _ot, target.worksheet.title, row_map=_shift
                                )
                                if _on != _ot:
                                    _val = _oc.value
                                    if type(_val).__name__ == "ArrayFormula":
                                        _oc.value = type(_val)(ref=_val.ref, text=_on)
                                    else:
                                        _oc.value = _on
                        ExcelMerger._translate_workbook_dependencies(
                            _wb, target.worksheet.title, row_map=_shift
                        )
                else:
                    ExcelMerger.delete_row(target, tgt_idx)
            except Exception as exc:  # noqa: BLE001
                failures += 1
                last_exc = exc
            else:
                successes += 1

        if failures:
            # 异常可能在写完值、复制样式时才抛出（外层 success 计数还没加），
            # 因此失败后也要从工作表重新提取并刷新，如实反映已发生的改动；
            # 若逐值比较确认什么都没变，则恢复原 dirty 状态。
            self._post_merge(side)
            _after = self._value_state_signature(
                self.left_sheet_data if side == "left" else self.right_sheet_data
            )
            if _after == _before_values:
                self._dirty[side] = _before_dirty
            QMessageBox.critical(
                self, "复制失败", f"复制行失败 ({failures}/{len(tasks)}):\n{last_exc}"
            )
            return

        self._post_merge(side)
        msg = f"已复制 {len(tasks)} 行到对侧"
        if insert_tasks:
            msg += f"（其中 {len(insert_tasks)} 行为新增插入）"
        if delete_tasks:
            msg += f"（其中 {len(delete_tasks)} 行为删除对侧多出行）"
        if skipped:
            msg += f"（跳过 {skipped} 行无数据）"
        self.update_status(msg)

    def _resolve_pair_for_col(self, col: int, quiet: bool = False):
        """根据 _ctx_table 与指定列(aligned_col 索引)解析对齐列。

        返回 (source, src_col, target, tgt_col, side, mode)：
        - mode="overwrite": target 列已存在，覆盖复制（same 列）。
        - mode="insert": target 需在该位置插入新列后复制（left_only/right_only 列，
          即对侧对应位置是虚拟空列）。tgt_col 为 target 中 0-based 插入位置。
        - mode="delete": 当前侧是虚拟空列（少的一侧），需删除对侧多出的列。
          tgt_col 为对侧 0-based 列索引。
        - 无法操作时返回 None。
        """
        if not self.diff_result or col < 0:
            if not quiet:
                self.update_status("无有效列可操作")
            return None
        aligned_cols = self.diff_result.aligned_cols
        if col >= len(aligned_cols):
            if not quiet:
                self.update_status("列索引越界")
            return None
        cp = aligned_cols[col]
        is_left = self._ctx_table is self.left_table

        if is_left:
            # 从左侧操作
            if cp.left_col is None:
                # 左侧是虚拟空列（right_only 列），右侧多出 -> 删除右侧对应列
                return (
                    None, None,
                    self.right_sheet_data, cp.right_col,
                    "right", "delete",
                )
            if cp.right_col is not None:
                # same 列 -> 覆盖
                return (
                    self.left_sheet_data, cp.left_col,
                    self.right_sheet_data, cp.right_col,
                    "right", "overwrite",
                )
            # left_only 列：右侧对应位置是虚拟空列 -> 插入到右侧
            insert_idx = sum(
                1 for c in aligned_cols[:col] if c.right_col is not None
            )
            return (
                self.left_sheet_data, cp.left_col,
                self.right_sheet_data, insert_idx,
                "right", "insert",
            )
        else:
            # 从右侧操作
            if cp.right_col is None:
                # 右侧是虚拟空列（left_only 列），左侧多出 -> 删除左侧对应列
                return (
                    None, None,
                    self.left_sheet_data, cp.left_col,
                    "left", "delete",
                )
            if cp.left_col is not None:
                return (
                    self.right_sheet_data, cp.right_col,
                    self.left_sheet_data, cp.left_col,
                    "left", "overwrite",
                )
            # right_only 列：左侧对应位置是虚拟空列 -> 插入到左侧
            insert_idx = sum(
                1 for c in aligned_cols[:col] if c.left_col is not None
            )
            return (
                self.right_sheet_data, cp.right_col,
                self.left_sheet_data, insert_idx,
                "left", "insert",
            )

    def _ctx_copy_column(self) -> None:
        """右键：把选中列整列（值与样式）复制到对侧对应列（支持多选）。

        - 覆盖模式（same 列）：直接复制到对侧已存在列。
        - 插入模式（left_only/right_only 列）：在对侧对应位置插入新列后复制，
          多个插入按从后往前执行以避免位置偏移。
        - 行映射：按 aligned_rows 的 same 行映射复制，避免行结构不同时错位。
        """
        if self._ctx_table is None:
            return
        if not self.diff_result:
            self.update_status("无差异结果，无法复制")
            return

        # 收集选中列（去重 + 排序），无选中时退化为当前列
        cols = {it.column() for it in self._ctx_table.selectedItems()}
        if not cols and self._ctx_col >= 0:
            cols = {self._ctx_col}
        if not cols:
            self.update_status("无有效列可复制")
            return

        # 先解析所有可复制列（_post_merge 会清空 diff_result，必须提前收集）
        tasks = []
        skipped = 0
        for col in sorted(cols):
            resolved = self._resolve_pair_for_col(col, quiet=True)
            if resolved is None:
                skipped += 1
                continue
            tasks.append(resolved)

        if not tasks:
            self.update_status("选中列无有效数据可复制")
            return

        side = tasks[0][4]
        _before_values = self._value_state_signature(
            self.left_sheet_data if side == "left" else self.right_sheet_data
        )
        _before_dirty = self._dirty.get(side, False)
        is_left = self._ctx_table is self.left_table
        # 构建行映射：双侧都有数据的行（same + different）的 (src_row, tgt_row)，
        # 按对齐顺序。different 行两侧都有该行，列值应当被复制，否则差异行
        # 的单元格不会被更新，导致复制后差异仍在。
        aligned_rows = self.diff_result.aligned_rows
        row_mapping: List[Tuple[int, int]] = []
        for pair in aligned_rows:
            if pair.status in ("same", "different"):
                if is_left:
                    row_mapping.append((pair.left_row, pair.right_row))
                else:
                    row_mapping.append((pair.right_row, pair.left_row))

        overwrite_tasks = [t for t in tasks if t[5] == "overwrite"]
        insert_tasks = [t for t in tasks if t[5] == "insert"]
        delete_tasks = [t for t in tasks if t[5] == "delete"]
        _copy_col_map = {}
        for _cp in self.diff_result.aligned_cols:
            if _cp.status == "same":
                if is_left and _cp.left_col is not None and _cp.right_col is not None:
                    _copy_col_map[_cp.left_col] = _cp.right_col
                elif not is_left and _cp.left_col is not None and _cp.right_col is not None:
                    _copy_col_map[_cp.right_col] = _cp.left_col
        _copy_row_dict = dict(row_mapping)

        failures = 0
        successes = 0
        last_exc: Optional[Exception] = None

        # 先执行覆盖（不改变列数，位置稳定）
        for source, src_col, target, tgt_col, _side, _mode in overwrite_tasks:
            try:
                ExcelMerger.copy_column_to_other(
                    source, src_col, target, tgt_col, 0, row_mapping
                )
                # 整列复制也按目标列序改写公式（重排后不能自引用）
                for _sr, _tr in row_mapping:
                    _scell = source.worksheet.cell(row=_sr + 1, column=src_col + 1)
                    if not ExcelLoader._is_formula_cell(_scell):
                        continue
                    _stext = ExcelMerger._formula_text(_scell)
                    if not _stext:
                        continue
                    _nt = ExcelMerger._translate_formula_references(
                        _stext, _copy_col_map, _copy_row_dict
                    )
                    if _nt != _stext:
                        target.worksheet.cell(
                            row=_tr + 1, column=tgt_col + 1
                        ).value = _nt
                successes += 1
            except Exception as exc:  # noqa: BLE001
                failures += 1
                last_exc = exc

        # 列操作同理：插入 / 删除混选时统一从后往前，同一位置先删后插。
        ops = [
            (t[3], 0, t[1], "insert", t) for t in insert_tasks
        ] + [(t[3], 1, -1, "delete", t) for t in delete_tasks]
        ops.sort(key=lambda item: (item[0], item[1], item[2]), reverse=True)
        _live_col_map = dict(_copy_col_map)
        _pending_new_formula_texts = {}
        for _pos, _tie, _src, kind, task in ops:
            source, src_col, target, tgt_col, _side, _mode = task
            try:
                if kind == "insert":
                    _shift_col = {
                        _i: (_i if _i < tgt_col else _i + 1)
                        for _i in range(target.worksheet.max_column + 3)
                    }
                    _old_formula_ids = {
                        id(_c) for _rr, _cc, _c in ExcelLoader._iter_cells(target.worksheet)
                        if ExcelLoader._is_formula_cell(_c)
                    }
                    ExcelMerger.insert_column_to_other(
                        source, src_col, target, tgt_col, 0, row_mapping
                    )
                    # 插入列使原列右移：旧公式中的列引用也 +1（与 Excel 一致）
                    from openpyxl.worksheet.formula import ArrayFormula
                    for _rr, _cc, _cell in ExcelLoader._iter_cells(target.worksheet):
                        if id(_cell) not in _old_formula_ids or not ExcelLoader._is_formula_cell(_cell):
                            continue
                        if id(_cell) in _pending_new_formula_texts:
                            continue
                        _tt = ExcelMerger._formula_text(_cell)
                        if _tt:
                            _nn = ExcelMerger._translate_formula_references(_tt, _shift_col, None)
                            _nn = ExcelMerger._translate_sheet_formula_references(
                                _nn, target.worksheet.title, _shift_col, None
                            )
                            _val = _cell.value
                            if isinstance(_val, ArrayFormula):
                                _nref = ExcelMerger._translate_formula_references(
                                    "=" + str(_val.ref).lstrip("="), _shift_col, None
                                )[1:]
                                if _nn != _tt or _nref != _val.ref:
                                    _cell.value = ArrayFormula(ref=_nref, text=_nn)
                            elif _nn != _tt:
                                _cell.value = _nn
                    # 新插入列里从源复制的公式：按源行→目标行的真实映射翻译
                    _live_col_map = {
                        _s: _shift_col.get(_t, _t)
                        for _s, _t in _live_col_map.items()
                    }
                    _live_col_map[src_col] = tgt_col
                    for _sr, _tr in row_mapping:
                        _scell = source.worksheet.cell(row=_sr + 1, column=src_col + 1)
                        if not ExcelLoader._is_formula_cell(_scell):
                            continue
                        _stext = ExcelMerger._formula_text(_scell)
                        if not _stext:
                            continue
                        _tcell = target.worksheet.cell(
                            row=_tr + 1, column=tgt_col + 1
                        )
                        _pending_new_formula_texts[id(_tcell)] = _stext
                    # 手动插列同步其他工作表的跨表引用
                    _wb = target.worksheet.parent
                    if _wb is not None:
                        for _ws in _wb.worksheets:
                            if _ws is target.worksheet:
                                continue
                            for _rr, _cc, _oc in ExcelLoader._iter_cells(_ws):
                                if not ExcelLoader._is_formula_cell(_oc):
                                    continue
                                _ot = ExcelMerger._formula_text(_oc)
                                if not _ot or "!" not in _ot:
                                    continue
                                _on = ExcelMerger._translate_sheet_formula_references(
                                    _ot, target.worksheet.title, _shift_col, None
                                )
                                if _on != _ot:
                                    _val0 = _oc.value
                                    if isinstance(_val0, ArrayFormula):
                                        _oc.value = ArrayFormula(ref=_val0.ref, text=_on)
                                    else:
                                        _oc.value = _on
                        ExcelMerger._translate_workbook_dependencies(
                            _wb, target.worksheet.title, col_map=_shift_col
                        )
                else:
                    ExcelMerger.delete_column(target, tgt_col)
                    _live_col_map = {
                        _ss: (_tt if _tt < tgt_col else _tt - 1)
                        for _ss, _tt in _live_col_map.items()
                        if _tt != tgt_col
                    }
            except Exception as exc:  # noqa: BLE001
                failures += 1
                last_exc = exc
            else:
                successes += 1

        # 全部列结构增删完成后，用最终列映射一次性翻译插入列带来的源公式
        if not failures and _pending_new_formula_texts:
            _final_row_map = dict(row_mapping)
            for _rr, _cc, _cell in ExcelLoader._iter_cells(target.worksheet):
                if id(_cell) not in _pending_new_formula_texts:
                    continue
                _stext = _pending_new_formula_texts[id(_cell)]
                _nt = ExcelMerger._translate_formula_references(
                    _stext, _live_col_map, _final_row_map
                )
                _nt = ExcelMerger._translate_sheet_formula_references(
                    _nt, target.worksheet.title, _live_col_map, _final_row_map
                )
                if _nt != _stext:
                    _valx = _cell.value
                    if type(_valx).__name__ == "ArrayFormula":
                        _cell.value = type(_valx)(ref=_valx.ref, text=_nt)
                    else:
                        _cell.value = _nt

        if failures:
            self._post_merge(side)  # 如实显示已生效的部分修改
            _after = self._value_state_signature(
                self.left_sheet_data if side == "left" else self.right_sheet_data
            )
            if _after == _before_values:
                self._dirty[side] = _before_dirty
            QMessageBox.critical(
                self, "复制失败", f"复制列失败 ({failures}/{len(tasks)}):\n{last_exc}"
            )
            return

        self._post_merge(side)
        msg = f"已复制 {len(tasks)} 列到对侧"
        if insert_tasks:
            msg += f"（其中 {len(insert_tasks)} 列为新增插入）"
        if delete_tasks:
            msg += f"（其中 {len(delete_tasks)} 列为删除对侧多出列）"
        if skipped:
            msg += f"（跳过 {skipped} 列无数据）"
        self.update_status(msg)

    def _ctx_copy_single_cell(self) -> None:
        """右键：把选中单元格（值与样式）复制到对侧对应位置（支持多选）。

        仅处理覆盖模式（双侧都有该行）。插入模式（left_only/right_only 行）
        不支持单格复制，会跳过并提示。
        """
        if self._ctx_table is None:
            return
        if not self.diff_result:
            self.update_status("无差异结果，无法复制")
            return

        # 收集选中 (row, col)（去重），无选中时退化为当前单元格
        cells = {(it.row(), it.column()) for it in self._ctx_table.selectedItems()}
        if not cells and self._ctx_row >= 0 and self._ctx_col >= 0:
            cells = {(self._ctx_row, self._ctx_col)}
        if not cells:
            self.update_status("无有效单元格可复制")
            return

        # 按行解析一次，避免重复 resolve
        rows_needed = {r for r, _ in cells}
        row_resolved: dict = {}
        skipped_rows = 0
        for row in rows_needed:
            res = self._resolve_pair_for_row(row, quiet=True)
            if res is None:
                skipped_rows += 1
            elif res[5] in ("insert", "delete"):
                # 插入/删除模式（对侧无该行）不支持单格复制，跳过
                skipped_rows += 1
            else:
                row_resolved[row] = res

        if not row_resolved:
            self.update_status("选中单元格所在行无有效对应行，无法复制")
            return

        side = next(iter(row_resolved.values()))[4]
        _before_values = self._value_state_signature(
            self.left_sheet_data if side == "left" else self.right_sheet_data
        )
        _before_dirty = self._dirty.get(side, False)
        aligned_cols = self.diff_result.aligned_cols
        is_left = self._ctx_table is self.left_table
        aligned_rows = self.diff_result.aligned_rows
        if is_left:
            one_col_map = {
                c.left_col: c.right_col for c in aligned_cols
                if c.left_col is not None and c.right_col is not None
            }
            one_row_map = {
                p.left_row: p.right_row for p in aligned_rows
                if p.left_row is not None and p.right_row is not None
            }
        else:
            one_col_map = {
                c.right_col: c.left_col for c in aligned_cols
                if c.left_col is not None and c.right_col is not None
            }
            one_row_map = {
                p.right_row: p.left_row for p in aligned_rows
                if p.left_row is not None and p.right_row is not None
            }
        failures = 0
        success = 0
        _missing_skipped = 0
        _missing_refs: list = []
        last_exc: Optional[Exception] = None
        for (row, col) in cells:
            resolved = row_resolved.get(row)
            if resolved is None:
                continue
            source, src_idx, target, tgt_idx, _side, _mode = resolved
            # col 是 aligned_col 索引，需映射到实际列索引
            if col >= len(aligned_cols):
                continue
            cp = aligned_cols[col]
            if cp.status != "same":
                # 虚拟空列不支持单格复制
                continue
            src_col = cp.left_col if is_left else cp.right_col
            tgt_col = cp.right_col if is_left else cp.left_col
            src_cell = source.worksheet.cell(
                row=src_idx + 1, column=src_col + 1
            )
            new_formula = None
            _skip_unmapped = False
            if ExcelLoader._is_formula_cell(src_cell):
                src_text = getattr(src_cell.value, "text", src_cell.value)
                if isinstance(src_text, str) and src_text.startswith("="):
                    new_formula = ExcelMerger._translate_formula_references(
                        src_text, one_col_map, one_row_map
                    )
                    new_formula = ExcelMerger._translate_sheet_formula_references(
                        new_formula, target.worksheet.title,
                        one_col_map, one_row_map,
                    )
                    # 缺失依赖列/行不能悄悄沿用原坐标（=B2 可能改读另一字段、
                    # =B3 可能变成自引用）；定义名称不是列引用，需单独识别。
                    try:
                        import re as _re
                        from openpyxl.formula.tokenizer import Tokenizer as _Tok
                        from openpyxl.utils import column_index_from_string as _cidx
                        _defined_names = set()
                        _twb = target.worksheet.parent
                        if _twb is not None:
                            for _dn in _twb.defined_names.values():
                                _defined_names.add(str(getattr(_dn, "name", "")).casefold())
                        # 只有目标工作簿全局与当前目标工作表局部名称在作用域内；
                        # 其他工作表局部名称在此处不可见，不能当作已有定义。
                        for _dn in getattr(target.worksheet, "defined_names", {}).values():
                            _defined_names.add(str(getattr(_dn, "name", "")).casefold())
                        for _tk in _Tok(src_text).items:
                            if not (_tk.type == "OPERAND" and _tk.subtype == "RANGE"):
                                continue
                            _vv = _tk.value
                            for _seg in _vv.split(":"):
                                if "!" in _seg:
                                    _pv, _refpart = _seg.rsplit("!", 1)
                                    if _pv.strip(" '").casefold() != target.worksheet.title.casefold():
                                        continue
                                else:
                                    _refpart = _seg
                                _refpart = _refpart.strip().replace("$", "")
                                if not _refpart or _refpart.casefold() in _defined_names:
                                    continue
                                _mm = _re.fullmatch(r"([A-Za-z]{1,3})([0-9]+)", _refpart)
                                if _mm:
                                    _ci = _cidx(_mm.group(1).upper()) - 1
                                    _ri = int(_mm.group(2)) - 1
                                    if _ci not in one_col_map or _ri not in one_row_map:
                                        _skip_unmapped = True
                                        _missing_refs.append(_refpart)
                                elif _re.fullmatch(r"[A-Za-z]{1,3}", _refpart):
                                    if (_cidx(_refpart.upper()) - 1) not in one_col_map:
                                        _skip_unmapped = True
                                        _missing_refs.append(_refpart)
                                elif _re.fullmatch(r"[A-Za-z_\\][A-Za-z0-9_.]*", _refpart):
                                    # 目标作用域没有该名称：写入会产生 #NAME?
                                    _skip_unmapped = True
                                    _missing_refs.append(_refpart)
                    except Exception:  # noqa: BLE001
                        pass
            if _skip_unmapped:
                _missing_skipped += 1
                continue
            try:
                ExcelMerger.copy_single_cell(
                    source, src_idx, src_col, target, tgt_idx,
                    target_col_idx=tgt_col,
                )
                if new_formula is not None and new_formula != src_text:
                    target.worksheet.cell(
                        row=tgt_idx + 1, column=tgt_col + 1
                    ).value = new_formula
                success += 1
            except Exception as exc:  # noqa: BLE001
                failures += 1
                last_exc = exc

        if success == 0 and failures == 0:
            if _missing_skipped:
                _names = "、".join(dict.fromkeys(_missing_refs))
                self.update_status(
                    f"未复制：公式依赖在目标表中缺失（{_names}），未写入任何单元格"
                )
            return

        if failures:
            self._post_merge(side)  # 部分单元格已生效：刷新显示并标脏
            _after = self._value_state_signature(
                self.left_sheet_data if side == "left" else self.right_sheet_data
            )
            if _after == _before_values:
                self._dirty[side] = _before_dirty
            QMessageBox.critical(
                self, "复制失败", f"复制单元格失败 ({failures}):\n{last_exc}"
            )
            return

        self._post_merge(side)
        msg = f"已复制 {success} 个单元格到对侧"
        if skipped_rows:
            msg += f"（跳过 {skipped_rows} 行无对应行）"
        if _missing_skipped:
            msg += f"（{_missing_skipped} 个因依赖缺失未复制）"
        self.update_status(msg)

    def _ctx_copy_cell(self) -> None:
        """右键：复制选中单元格文本到系统剪贴板（支持多选）。"""
        if self._ctx_table is None:
            return
        self._copy_selected_cells(self._ctx_table)

    # ------------------------------------------------------------------ #
    # 编辑类操作
    # ------------------------------------------------------------------ #
    def copy_cell(self) -> None:
        """复制选中单元格到剪贴板（支持多选）。

        - 多选时按行列整理为 TSV（制表符分隔列，换行分隔行），
          可直接粘贴到 Excel/WPS。
        - 单选时退化为纯文本。
        - 无选中项时优先取当前单元格。
        """
        table = self._focused_table()
        if table is None:
            self.update_status("无活动表格")
            return
        self._copy_selected_cells(table)

    def _focused_table(self) -> Optional[QTableWidget]:
        """返回当前聚焦的表格；若都无焦点则取有选中项的表格。"""
        for table in (self.left_table, self.right_table):
            if table.hasFocus():
                return table
        for table in (self.left_table, self.right_table):
            if table.selectedItems():
                return table
        return None

    def _copy_selected_cells(self, table: QTableWidget) -> None:
        """把表格中选中单元格整理为 TSV 文本写入剪贴板。"""
        items = table.selectedItems()
        if not items:
            # 退化到当前单元格
            row, col = table.currentRow(), table.currentColumn()
            if row < 0 or col < 0:
                self.update_status("无单元格值可复制")
                return
            item = table.item(row, col)
            text = item.text() if item is not None else ""
            QApplication.clipboard().setText(text)
            self.update_status("已复制单元格值")
            return

        # 收集行列范围，构建稀疏字典 {row: {col: text}}
        row_cols: dict = {}
        min_row = min(it.row() for it in items)
        max_row = max(it.row() for it in items)
        min_col = min(it.column() for it in items)
        max_col = max(it.column() for it in items)

        grid: dict = {}
        for it in items:
            grid.setdefault(it.row(), {})[it.column()] = it.text()

        # 按行拼接：缺失单元格留空
        lines = []
        for r in range(min_row, max_row + 1):
            row_dict = grid.get(r, {})
            cells = [row_dict.get(c, "") for c in range(min_col, max_col + 1)]
            lines.append("\t".join(cells))
        text = "\n".join(lines)

        QApplication.clipboard().setText(text)
        count = len(items)
        if count == 1:
            self.update_status("已复制单元格值")
        else:
            self.update_status(
                f"已复制 {count} 个单元格 ({max_row - min_row + 1}行 × "
                f"{max_col - min_col + 1}列)"
            )

    # ------------------------------------------------------------------ #
    # 视图类操作
    # ------------------------------------------------------------------ #
    def _on_toggle_row_numbers(self, checked: bool) -> None:
        self.show_row_numbers = checked
        self.left_table.verticalHeader().setVisible(checked)
        self.right_table.verticalHeader().setVisible(checked)

    def _on_toggle_birds_eye(self, checked: bool) -> None:
        """显示/隐藏全局差异缩略图导航条（行方向）。"""
        self.diff_birds_eye.setVisible(checked)

    def _on_toggle_col_birds_eye(self, checked: bool) -> None:
        """显示/隐藏全局差异缩略图导航条（列方向）。"""
        self.diff_col_birds_eye.setVisible(checked)

    def _on_view_filter_changed(self) -> None:
        """显示差异/相同 过滤变化 —— 触发重渲染。仅左/仅右行始终显示。"""
        self._sync_filter_combo_from_checks()
        self._render_diffs()

    def _on_filter_preset_changed(self, idx: int) -> None:
        """工具栏过滤器预设切换：根据预设同步差异/相同两个过滤开关。

        仅左/仅右行始终显示，不受预设控制。
        - 全部(0)：显示差异 + 相同
        - 差异(1)：仅显示差异（隐藏相同）
        - 相同(2)：仅显示相同（隐藏差异）
        """
        if idx == 0:  # 全部
            show_diff, show_same = True, True
        elif idx == 1:  # 差异
            show_diff, show_same = True, False
        else:  # 相同
            show_diff, show_same = False, True

        for act, val in (
            (self.action_show_diff, show_diff),
            (self.action_show_same, show_same),
        ):
            act.blockSignals(True)
            act.setChecked(val)
            act.blockSignals(False)
        self._render_diffs()

    def _sync_filter_combo_from_checks(self) -> None:
        """根据差异/相同两个过滤开关的实际状态，反向同步工具栏过滤器预设。

        状态匹配某预设时同步显示；不匹配时保留当前选择不动，避免误导。
        """
        d = self.action_show_diff.isChecked()
        s = self.action_show_same.isChecked()

        if d and s:
            idx = 0  # 全部
        elif d and not s:
            idx = 1  # 差异
        elif not d and s:
            idx = 2  # 相同
        else:
            return  # 自定义组合，不更新预设
        self.filter_combo.blockSignals(True)
        self.filter_combo.setCurrentIndex(idx)
        self.filter_combo.blockSignals(False)

    def _on_cell_double_clicked(self, row: int, col: int) -> None:
        """双击单元格：按左右两侧内容综合调整该列宽与该行高。

        左右两个表格使用同一对齐行列结构，调整会同步应用到两侧，
        保证并排视图继续对齐。
        """
        table = self.sender()
        if not isinstance(table, DiffTableView):
            return
        if row < 0 or col < 0:
            return
        left_item = self.left_table.item(row, col)
        right_item = self.right_table.item(row, col)
        left_text = left_item.text() if left_item is not None else ""
        right_text = right_item.text() if right_item is not None else ""
        if not left_text and not right_text:
            return
        self._autofit_cell(row, col, left_text, right_text)

    def _autofit_cell(
        self, row: int, col: int, left_text: str, right_text: str
    ) -> None:
        """双击自适应：优先加宽列，列宽上限为窗口宽度的 80%，再折行。

        再次双击同一单元格时，恢复首次双击前的列宽与行高。
        """
        state = self._fit_cells.get((row, col))
        if state is not None:
            # 再次双击：恢复展开前的尺寸与折行状态
            for side, table in (("left", self.left_table), ("right", self.right_table)):
                table.setColumnWidth(col, state[f"{side}_w"])
                table.setRowHeight(row, state[f"{side}_h"])
                item = table.item(row, col)
                if item is not None:
                    item.setData(CELL_WRAP_ROLE, None)
            self._fit_cells.pop((row, col), None)
            coord = f"{get_column_letter(col + 1)}{row + 1}"
            self.update_status(f"已恢复 {coord} 显示")
            return

        # 记录展开前两侧尺寸，便于恢复
        original = {
            "left_w": self.left_table.columnWidth(col),
            "right_w": self.right_table.columnWidth(col),
            "left_h": self.left_table.rowHeight(row),
            "right_h": self.right_table.rowHeight(row),
        }

        def _make_doc(text: str, font):
            doc = QTextDocument()
            doc.setDefaultFont(font)
            doc.setDocumentMargin(0)
            option = QTextOption()
            option.setWrapMode(QTextOption.WrapAtWordBoundaryOrAnywhere)
            doc.setDefaultTextOption(option)
            doc.setHtml(escape_segment(text))
            return doc

        left_doc = _make_doc(left_text, self.left_table.font()) if left_text else None
        right_doc = (
            _make_doc(right_text, self.right_table.font())
            if right_text
            else None
        )
        ideal_w = 0
        no_wrap_h = 0
        for doc in (left_doc, right_doc):
            if doc is None:
                continue
            ideal_w = max(ideal_w, doc.idealWidth())
            doc.setTextWidth(doc.idealWidth())
            no_wrap_h = max(
                no_wrap_h, int(math.ceil(doc.size().height())) + 12
            )

        # 已完整显示则无需调整（不进入展开状态，也就不需要恢复）
        # 余量需覆盖默认样式绘制（super().paint）的左右文字边距，过小会被 elide 成 "..."
        fit_margin = 24
        fits = all(
            table.columnWidth(col) >= ideal_w + fit_margin
            and table.rowHeight(row) >= no_wrap_h
            for table in (self.left_table, self.right_table)
        )
        if fits:
            self.update_status("内容已完整显示，无需调整")
            return

        max_col_w = int(self.width() * 0.8)
        if ideal_w + fit_margin <= max_col_w:
            # 只加宽列即可完整显示，无需折行
            for table in (self.left_table, self.right_table):
                table.setColumnWidth(col, ideal_w + fit_margin)
                table.setRowHeight(row, max(table.rowHeight(row), no_wrap_h))
                item = table.item(row, col)
                if item is not None:
                    item.setData(CELL_WRAP_ROLE, None)
            coord = f"{get_column_letter(col + 1)}{row + 1}"
            self.update_status(f"已加宽 {coord} 列显示完整内容")
        else:
            # 拉到窗口宽度的 80% 后仍放不下，启用折行
            wrap_heights = []
            for table, text, doc in (
                (self.left_table, left_text, left_doc),
                (self.right_table, right_text, right_doc),
            ):
                table.setColumnWidth(col, max_col_w)
                actual_w = table.columnWidth(col)
                item = table.item(row, col)
                if item is not None and text:
                    item.setData(CELL_WRAP_ROLE, True)
                if doc is None:
                    continue
                doc.setTextWidth(max(1, actual_w - 4))
                wrap_heights.append(
                    int(math.ceil(doc.size().height())) + 12
                )
            needed_h = max(wrap_heights) if wrap_heights else no_wrap_h
            for table in (self.left_table, self.right_table):
                table.setRowHeight(row, max(table.rowHeight(row), needed_h))
            coord = f"{get_column_letter(col + 1)}{row + 1}"
            self.update_status(f"已折行显示 {coord} 内容")

        self._fit_cells[(row, col)] = original

    # ------------------------------------------------------------------ #
    # 帮助
    # ------------------------------------------------------------------ #
    def about(self) -> None:
        QMessageBox.about(
            self, "关于",
            f"ExcelMerge v{APP_VERSION}\n\n"
            "支持差异可视化、多策略合并、合并单元格与公式保留。\n\n"
            "文件格式：仅支持 Microsoft Excel 2007+ 的 .xlsx 格式。\n"
            "旧版 .xls 文件请先在 Excel 中另存为 .xlsx。",
        )

    def show_license_status(self) -> None:
        """展示在线授权状态，并支持立即联网校验。"""
        from src.utils import license

        info = license.activation_info()
        if info:
            box = QMessageBox(self)
            box.setWindowTitle("许可证状态")
            box.setIcon(QMessageBox.Information)
            license_code = info.get("licenseCode", "")
            verify_btn = box.addButton("立即校验", QMessageBox.AcceptRole)
            close_btn = box.addButton("关闭", QMessageBox.RejectRole)
            box.setText(
                f"软件已在线激活\n\n"
                f"激活时间: {info.get('activatedAtText', '')}\n"
                f"到期时间: {info.get('expiresAtText', '')}\n"
                f"最近校验: {info.get('lastVerifiedAtText', '')}\n"
            )
            box.setEscapeButton(close_btn)
            box.exec()
            if box.clickedButton() is verify_btn:
                result = license.check_license()
                if result.get("ok"):
                    QMessageBox.information(self, "许可证状态", "在线校验通过。")
                else:
                    QMessageBox.warning(
                        self,
                        "许可证状态",
                        f"校验未通过: {result.get('reason', '')}\n{result.get('detail', '')}",
                    )
        else:
            QMessageBox.information(
                self, "许可证状态",
                "软件未激活。\n\n重启应用后可自助申请 30 天授权码并在线激活。",
            )

    def show_shortcuts(self) -> None:
        QMessageBox.information(
            self, "快捷键列表",
            "打开左: Ctrl+L\n"
            "打开右: Ctrl+R\n"
            "保存: Cmd/Ctrl+S\n"
            "另存为: Ctrl+Shift+S\n"
            "交换左右: Ctrl+Shift+X\n"
            "重新比较: F5\n"
            "复制单元格: Cmd/Ctrl+C\n"
            "下一个差异: Ctrl+Down\n"
            "上一个差异: Ctrl+Up\n"
            "下一个表差异: Ctrl+PgDown\n"
            "上一个表差异: Ctrl+PgUp",
        )

    # ------------------------------------------------------------------ #
    # 同步滚动
    # ------------------------------------------------------------------ #
    def _sync_scroll(self, source: QTableWidget, target: QTableWidget, axis: str, value: int) -> None:
        """同步另一侧表格的滚动条位置（带防递归守卫）。"""
        if self._sync_scroll_blocked:
            return
        self._sync_scroll_blocked = True
        try:
            if axis == "v":
                target.verticalScrollBar().setValue(value)
            else:
                target.horizontalScrollBar().setValue(value)
        finally:
            self._sync_scroll_blocked = False

    # ------------------------------------------------------------------ #
    # 底部导航栏：坐标追踪 / 标签交互 / 差异红点
    # ------------------------------------------------------------------ #
    def _on_current_cell_changed(self, table: QTableWidget, item) -> None:
        """当前单元格变化时，更新底部导航栏的坐标显示。"""
        if item is None:
            self.bottom_bar.set_coord("-")
            return
        row = item.row()
        col = item.column()
        if row < 0 or col < 0:
            self.bottom_bar.set_coord("-")
            return
        # Excel 风格坐标：列字母 + 1-based 行号
        col_letter = get_column_letter(col + 1)
        self.bottom_bar.set_coord(f"{col_letter}{row + 1}")

    def _on_tab_sheet_activated(self, name: str) -> None:
        """底部标签点击 → 切换两侧到同一 Sheet。"""
        self._switch_to_sheet(name)

    @staticmethod
    def _replace_sheet_refs_in_formula_text(text: str, old_name: str, new_name: str) -> str:
        """把公式文本中 old_name! 的引用改成 new_name!（大小写不敏感）。"""
        import re

        from openpyxl.formula.tokenizer import Tokenizer

        if not isinstance(text, str) or "!" not in text:
            return text
        had_equals = text.startswith("=")
        source_text = text if had_equals else "=" + text
        try:
            tokenizer = Tokenizer(source_text)
        except Exception:  # noqa: BLE001
            return text
        prefix_re = re.compile(
            r"(?:'(?:[^']|'')+'|[^\s'!,:()+\-*/^&=<>%]+)!"
        )
        changed = False

        def _replace(match):
            nonlocal changed
            raw = match.group(0)[:-1]
            name = (
                raw[1:-1].replace("''", "'")
                if len(raw) >= 2 and raw.startswith("'") and raw.endswith("'")
                else raw
            )
            if name.casefold() != old_name.casefold():
                return match.group(0)
            changed = True
            return "'" + new_name.replace("'", "''") + "'!"

        parts = []
        for token in tokenizer.items:
            value = token.value
            if (
                token.type == "OPERAND"
                and token.subtype == "RANGE"
                and "!" in value
            ):
                value = prefix_re.sub(_replace, value)
            parts.append(value)
        if not changed:
            return text
        result = "=" + "".join(parts)
        return result if had_equals else result[1:]

    @staticmethod
    def _rewrite_sheet_references(wb, old_name: str, new_name: str) -> None:
        """只改真实公式（含数组公式）和定义名称，绝不改普通等号文本。"""
        from openpyxl.worksheet.formula import ArrayFormula

        change = MainWindow._replace_sheet_refs_in_formula_text
        for ws in wb.worksheets:
            for _r, _c, cell in ExcelLoader._iter_cells(ws):
                if not ExcelLoader._is_formula_cell(cell):
                    continue
                value = cell.value
                text = getattr(value, "text", None)
                if text is not None:
                    new_text = change(text, old_name, new_name)
                    if new_text != text:
                        if isinstance(value, ArrayFormula):
                            # 恢复 ArrayFormula 对象及原范围，不能退化为普通公式
                            cell.value = ArrayFormula(ref=value.ref, text=new_text)
                        else:
                            cell.value = new_text
                elif isinstance(value, str) and value.startswith("="):
                    new_text = change(value, old_name, new_name)
                    if new_text != value:
                        cell.value = new_text
        for ws in wb.worksheets:
            try:
                for dv in ws.data_validations.dataValidation:
                    for attr in ("formula1", "formula2"):
                        val = getattr(dv, attr, None)
                        if isinstance(val, str):
                            setattr(dv, attr, change(val, old_name, new_name))
                for defined_name in ws.defined_names.values():
                    attr_text = getattr(defined_name, "attr_text", None)
                    if isinstance(attr_text, str):
                        new_attr = change(attr_text, old_name, new_name)
                        if new_attr != attr_text:
                            defined_name.attr_text = new_attr
                for _cf in ws.conditional_formatting:
                    for _rule in _cf.rules:
                        if getattr(_rule, "formula", None):
                            _rule.formula = [
                                change(_f, old_name, new_name)
                                for _f in _rule.formula
                            ]
            except Exception:  # noqa: BLE001
                pass
            try:
                _cseen = set()

                def _rewrite_chart(_o):
                    if id(_o) in _cseen:
                        return
                    _cseen.add(id(_o))
                    if isinstance(_o, list):
                        for _i, _v in enumerate(_o):
                            if isinstance(_v, str):
                                _o[_i] = change(_v, old_name, new_name)
                            elif hasattr(_v, "__dict__"):
                                _rewrite_chart(_v)
                    elif hasattr(_o, "__dict__"):
                        for _k, _v in list(vars(_o).items()):
                            if isinstance(_v, str):
                                _nv = change(_v, old_name, new_name)
                                if _nv != _v:
                                    try: setattr(_o, _k, _nv)
                                    except Exception: pass
                            elif isinstance(_v, list) or hasattr(_v, "__dict__"):
                                _rewrite_chart(_v)
                for _ch in getattr(ws, "_charts", []):
                    _rewrite_chart(_ch)
            except Exception:  # noqa: BLE001
                pass
        try:
            for defined_name in wb.defined_names.values():
                attr_text = getattr(defined_name, "attr_text", None)
                if isinstance(attr_text, str):
                    new_attr = change(attr_text, old_name, new_name)
                    if new_attr != attr_text:
                        defined_name.attr_text = new_attr
        except Exception:  # noqa: BLE001
            pass
        ExcelLoader.invalidate_cached_values(wb)

    def _on_tab_sheet_renamed(self, old_name: str, new_name: str) -> None:
        """底部标签双击重命名 → 校验并同步到两侧 workbook、下拉与公式引用。"""
        if not new_name or new_name == old_name:
            return
        targets = [
            wb for wb in (self.left_wb, self.right_wb)
            if wb is not None and old_name in wb.sheetnames
        ]
        if not targets:
            return

        # 预先检查非法字符与大小写不敏感的重复名（避免改到一半才失败）
        from openpyxl.workbook.child import INVALID_TITLE_REGEX

        if INVALID_TITLE_REGEX.search(new_name) or not new_name.strip():
            QMessageBox.warning(self, "重命名失败", "工作表名称含非法字符")
            return
        for wb in targets:
            for name in wb.sheetnames:
                if name != old_name and name.casefold() == new_name.casefold():
                    QMessageBox.warning(self, "重命名失败", f"名称已存在: {new_name}")
                    return

        attempted = []
        error = None
        try:
            for wb in targets:
                ws = wb[old_name]
                attempted.append((wb, ws))
                if new_name.casefold() == old_name.casefold() and new_name != old_name:
                    # openpyxl 的 avoid_duplicate_name 大小写敏感，会把 data 变成
                    # data1：先临时改一个唯一名，再设置真正的新名
                    tmp = f"__excelmerge_tmp_{id(ws)}__"
                    ws.title = tmp
                    ws.title = new_name
                else:
                    ws.title = new_name
                if ws.title != new_name:
                    raise ValueError(f"工作簿未接受新表名: {new_name}")
        except Exception as exc:  # noqa: BLE001
            error = exc
            for wb, ws in reversed(attempted):
                try:
                    ws.title = old_name
                except Exception:  # noqa: BLE001
                    pass
        if error is not None:
            QMessageBox.warning(self, "重命名失败", f"重命名失败:\n{error}")
            return

        # 全部 workbook 改成功后再提交标签栏、下拉和公式引用
        self.bottom_bar.rename_tab(old_name, new_name)
        for wb in targets:
            try:
                self._rewrite_sheet_references(wb, old_name, new_name)
            except Exception:  # noqa: BLE001
                pass

        for combo in (self.left_sheet_combo, self.right_sheet_combo):
            idx = combo.findText(old_name)
            if idx >= 0:
                combo.blockSignals(True)
                combo.setItemText(idx, new_name)
                combo.blockSignals(False)

        renamed_left = self.left_wb in targets
        renamed_right = self.right_wb in targets
        if self.left_sheet_name == old_name and renamed_left:
            self.left_sheet_name = new_name
        if self.right_sheet_name == old_name and renamed_right:
            self.right_sheet_name = new_name
        if old_name in self._sheet_diff_summary:
            self._sheet_diff_summary[new_name] = self._sheet_diff_summary.pop(old_name)
        if renamed_left:
            self._dirty["left"] = True
            self._backup_done["left"] = False
            self._invalidate_sheet_cache("left")
        if renamed_right:
            self._dirty["right"] = True
            self._backup_done["right"] = False
            self._invalidate_sheet_cache("right")
        self.update_status(f"已重命名: {old_name} → {new_name}（仅本地）")

    def _on_tab_sheet_closed(self, name: str, close_others: bool) -> None:
        """底部标签右键关闭：从标签栏移除（不影响实际 workbook）。"""
        if close_others:
            for n in list(self.bottom_bar.get_sheet_names()):
                if n != name:
                    self.bottom_bar.remove_sheet(n)
            self.update_status(f"已关闭其他标签（保留 {name}）")
        else:
            self.bottom_bar.remove_sheet(name)
            self.update_status(f"已关闭标签: {name}")

    # ------------------------------------------------------------------ #
    # 全工作簿逐 Sheet 差异红点
    # ------------------------------------------------------------------ #
    def _refresh_bottom_bar_sheets(self) -> None:
        """两侧均加载后，重建底部标签栏并启动后台线程预计算所有Sheet差异状态。"""
        if not (self.left_wb and self.right_wb):
            return

        left_names = ExcelLoader.get_sheet_names(self.left_wb)
        right_names = ExcelLoader.get_sheet_names(self.right_wb)

        # 合并去重，保持左侧顺序优先，右侧独有的追加到末尾
        all_names: List[str] = list(left_names)
        for n in right_names:
            if n not in all_names:
                all_names.append(n)

        # 重建前记录激活标签（两侧可停在不同 Sheet 上，激活项属于用户最近一次切换）
        prev_active = self.bottom_bar.get_active()

        # 先初始化：仅一侧存在的Sheet立即标记为有差异，双侧共有的待后台计算
        self._sheet_diff_summary = {}
        initial_diff_set = set()
        for name in all_names:
            in_left = name in left_names
            in_right = name in right_names
            has_diff = not (in_left and in_right)
            self._sheet_diff_summary[name] = has_diff
            if has_diff:
                initial_diff_set.add(name)

        self.bottom_bar.set_sheets(all_names, initial_diff_set)

        # 高亮当前 sheet：优先保持原激活标签（两侧可停在不同 Sheet 上），
        # 否则退回左侧、再退回右侧当前 Sheet
        current = prev_active if prev_active in all_names else (
            self.left_sheet_name or self.right_sheet_name
        )
        if current:
            self.bottom_bar.set_active(current)

        # 停止之前的预计算线程（如果有）
        if self._sheet_summary_worker is not None and self._sheet_summary_worker.isRunning():
            self._sheet_summary_worker.requestInterruption()
            self._sheet_summary_worker.wait()

        # 启动后台线程预计算所有双侧共有Sheet的差异状态
        self._sheet_summary_worker = SheetDiffSummaryWorker(
            self.left_wb, self.right_wb,
            self.left_wb_cached, self.right_wb_cached,
            self.key_cols, self.ignore_cols,
        )
        self._sheet_summary_worker.sheet_result.connect(self._on_sheet_summary_result)
        self._sheet_summary_worker.finished_ok.connect(self._on_sheet_summary_finished)
        self._track_worker(self._sheet_summary_worker)
        self._sheet_summary_worker.start()

    def _on_sheet_summary_result(self, name: str, has_diff: bool) -> None:
        """后台预计算：单个Sheet结果返回，更新红点状态。"""
        if self.sender() is not self._sheet_summary_worker:
            return  # 过期的上一轮 worker（配置/文件已变）结果，不能污染当前摘要
        self._sheet_diff_summary[name] = has_diff
        diff_set = {n for n, h in self._sheet_diff_summary.items() if h}
        self.bottom_bar.update_diff_status(diff_set)

    def _on_sheet_summary_finished(self) -> None:
        """后台预计算：全部Sheet计算完成。"""
        if self.sender() is not self._sheet_summary_worker:
            return
        self._sheet_summary_worker = None

    def _compute_sheet_diff_summary(self) -> None:
        """遍历所有 sheet，计算是否有差异（用于红点标记）。"""
        self._sheet_diff_summary = {}
        if not (self.left_wb and self.right_wb):
            return

        left_names = set(ExcelLoader.get_sheet_names(self.left_wb))
        right_names = set(ExcelLoader.get_sheet_names(self.right_wb))

        for name in left_names | right_names:
            if name not in left_names or name not in right_names:
                # 仅一侧存在 → 有差异
                self._sheet_diff_summary[name] = True
                continue
            try:
                lws = ExcelLoader.get_worksheet(self.left_wb, name)
                rws = ExcelLoader.get_worksheet(self.right_wb, name)
                lcached = (
                    ExcelLoader.get_worksheet(self.left_wb_cached, name)
                    if self.left_wb_cached is not None
                    and name in self.left_wb_cached.sheetnames
                    else None
                )
                rcached = (
                    ExcelLoader.get_worksheet(self.right_wb_cached, name)
                    if self.right_wb_cached is not None
                    and name in self.right_wb_cached.sheetnames
                    else None
                )
                ldata = ExcelLoader.extract_sheet_data(lws, lcached)
                rdata = ExcelLoader.extract_sheet_data(rws, rcached)
                diff = ExcelComparator.compare_sheets(
                    ldata, rdata, self.key_cols, self.ignore_cols
                )
                self._sheet_diff_summary[name] = diff.has_differences()
            except Exception:  # noqa: BLE001
                self._sheet_diff_summary[name] = True

    def _update_current_sheet_diff_status(self, result: DiffResult) -> None:
        """比较完成后，更新当前 sheet 的红点状态。

        红点语义是“同名 Sheet 在两份文件中存在差异”，由后台预计算得出。两侧
        停在不同 Sheet 时本次是跨表比较，结果不对应任何单个标签，保持预计算
        结果不变，避免把跨表差异错记到某一个标签上。
        """
        current = self.left_sheet_name or self.right_sheet_name
        if not current:
            return
        if self.left_sheet_name != self.right_sheet_name:
            return
        has_diff = result.has_differences()
        self._sheet_diff_summary[current] = has_diff
        self.bottom_bar.update_diff_status(
            {n for n, has in self._sheet_diff_summary.items() if has}
        )

    # ------------------------------------------------------------------ #
    # 工具方法
    # ------------------------------------------------------------------ #
    def update_status(self, text: str) -> None:
        """更新状态栏左侧提示文本。"""
        self.status_label.setText(text)

    def closeEvent(self, event) -> None:  # noqa: N802
        """关闭窗口：有未保存修改时提示保存/丢弃/取消，防止静默丢数据。"""
        dirty_sides = [s for s in ("left", "right") if self._dirty[s]]
        if not dirty_sides:
            self._stop_workers_for_quit()
            event.accept()
            return

        btn = QMessageBox.question(
            self,
            "未保存的修改",
            "有未保存的修改，是否保存后退出？",
            QMessageBox.Save | QMessageBox.Discard | QMessageBox.Cancel,
            QMessageBox.Save,
        )
        if btn == QMessageBox.Cancel:
            event.ignore()
            return
        if btn == QMessageBox.Save:
            failures = []
            for side in dirty_sides:
                ok, msg = self._save_side(side, quiet=True)
                if not ok:
                    failures.append(msg)
            if failures:
                QMessageBox.critical(
                    self, "保存失败", "以下文件保存失败，未退出：\n" + "\n".join(failures)
                )
                event.ignore()
                return
        self._stop_workers_for_quit()
        event.accept()

    def _stop_workers_for_quit(self) -> None:
        """退出前停止并等待后台线程，避免 QThread 随进程销毁而崩溃。"""
        workers = list(self._active_workers) + [
            worker for worker in (
            self._compare_worker,
            self._sheet_summary_worker,
            self._load_worker,
            self._reload_worker,
            self._save_worker,
            ) if worker is not None
        ]
        seen = set()
        for worker in workers:
            if id(worker) in seen:
                continue
            seen.add(id(worker))
            try:
                if worker.isRunning():
                    worker.requestInterruption()
                    worker.wait()
            except RuntimeError:
                # Qt 对象已被销毁：已不是活动线程
                pass
        self._active_workers.clear()
