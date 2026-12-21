"""底部导航栏模块 — SheetTab / BottomBar。

位于窗口最下方，提供：
- 左侧：当前单元格坐标（如 A77）
- 右侧：Sheet 标签栏（左右箭头按钮控制横向滑动，标签带差异红点标记）

对应需求：底部导航栏设计。
"""

from __future__ import annotations

from typing import List, Optional, Set

from PySide6.QtCore import QTimer, Qt, Signal
from PySide6.QtGui import QColor, QFont, QIcon, QMouseEvent, QPainter, QPixmap
from PySide6.QtWidgets import (
    QFrame,
    QHBoxLayout,
    QInputDialog,
    QLabel,
    QListWidget,
    QListWidgetItem,
    QMenu,
    QMessageBox,
    QPushButton,
    QScrollArea,
    QWidget,
    QWidgetAction,
)

# 固定的图标尺寸，保持有无红点时文本对齐一致
_ICON_SIZE = 8


def _make_dot_icon(color: str, size: int = _ICON_SIZE) -> QIcon:
    """生成一个圆形实心图标，用于差异红点。"""
    pix = QPixmap(size, size)
    pix.fill(Qt.transparent)
    painter = QPainter(pix)
    painter.setRenderHint(QPainter.Antialiasing)
    painter.setBrush(QColor(color))
    painter.setPen(Qt.NoPen)
    painter.drawEllipse(0, 0, size, size)
    painter.end()
    return QIcon(pix)


def _make_transparent_icon(size: int = _ICON_SIZE) -> QIcon:
    """生成透明图标占位。"""
    pix = QPixmap(size, size)
    pix.fill(Qt.transparent)
    return QIcon(pix)


class SheetTab(QPushButton):
    """单个 Sheet 标签按钮。

    特性：
    - 左侧红点（有差异时显示红色，无差异时透明占位）
    - 可选中（checkable），激活态高亮
    - 双击触发重命名信号
    - 右键菜单提供「关闭」「关闭其他」
    """

    double_clicked = Signal(str)          # 双击 → (sheet_name)
    close_requested = Signal(str, bool)   # 右键关闭 → (sheet_name, close_others)

    def __init__(self, name: str, has_diff: bool = False, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self._name = name
        self._has_diff = has_diff

        self.setCheckable(True)
        self.setText(name)
        self.setCursor(Qt.PointingHandCursor)
        self.setFixedHeight(22)
        # 固定图标区域宽度，避免有无红点时文本跳动
        self.setIconSize(QPixmap(_ICON_SIZE, _ICON_SIZE).size())

        self._refresh_icon()
        self.setContextMenuPolicy(Qt.CustomContextMenu)
        self.customContextMenuRequested.connect(self._on_context_menu)

    @property
    def name(self) -> str:
        return self._name

    def set_name(self, name: str) -> None:
        self._name = name
        self.setText(name)

    def set_has_diff(self, has_diff: bool) -> None:
        if self._has_diff != has_diff:
            self._has_diff = has_diff
            self._refresh_icon()

    def _refresh_icon(self) -> None:
        if self._has_diff:
            self.setIcon(_make_dot_icon("#e53e3e"))
        else:
            self.setIcon(_make_transparent_icon())

    # ------------------------------------------------------------------ #
    # 事件
    # ------------------------------------------------------------------ #
    def mouseDoubleClickEvent(self, event: QMouseEvent) -> None:  # noqa: N802
        if event.button() == Qt.LeftButton:
            self.double_clicked.emit(self._name)
        super().mouseDoubleClickEvent(event)

    def _on_context_menu(self, pos) -> None:
        menu = QMenu(self)
        menu.addAction("关闭", lambda: self.close_requested.emit(self._name, False))
        menu.addAction("关闭其他", lambda: self.close_requested.emit(self._name, True))
        menu.exec(self.mapToGlobal(pos))


class BottomBar(QFrame):
    """底部导航栏。

    布局：[单元格: A77]  ┃  [◀] [ Sheet1 ●  Sheet2  Sheet3 ●  ⇢ ] [▶]

    Sheet 标签放在隐藏滚动条的 QScrollArea 内，标签按钮保持自身固有宽度
    并可在可视区域内横向滑动；左右箭头按钮控制滚动条位移，不改变界面窗口大小。

    信号：
    - sheet_activated(str):       点击标签 → sheet_name
    - sheet_renamed(str, str):    双击重命名 → (old_name, new_name)
    - sheet_close_requested(str, bool): 右键关闭 → (sheet_name, close_others)
    """

    sheet_activated = Signal(str)
    sheet_renamed = Signal(str, str)
    sheet_close_requested = Signal(str, bool)

    # 每次点击箭头滚动的步长（像素）
    _SCROLL_STEP = 120

    def __init__(self, parent: Optional[QWidget] = None) -> None:
        super().__init__(parent)
        self.setObjectName("BottomBar")
        self.setFixedHeight(26)

        self._tabs: dict = {}          # name -> SheetTab
        self._order: List[str] = []    # 标签显示顺序
        self._active_name: str = ""

        layout = QHBoxLayout(self)
        layout.setContentsMargins(6, 0, 6, 0)
        layout.setSpacing(6)

        # ---- 左侧：坐标 ----
        self.coord_label = QLabel("单元格: -")
        self.coord_label.setMinimumWidth(80)
        layout.addWidget(self.coord_label)

        # ---- 分隔线 ----
        sep = QFrame()
        sep.setFrameShape(QFrame.VLine)
        sep.setFixedWidth(1)
        layout.addWidget(sep)

        # ---- 左箭头按钮 ----
        self.btn_prev = QPushButton("◀")
        self.btn_prev.setFixedSize(20, 20)
        self.btn_prev.setCursor(Qt.PointingHandCursor)
        self.btn_prev.setToolTip("向左滚动（右键列出全部标签）")
        self.btn_prev.clicked.connect(self._scroll_left)
        self.btn_prev.setContextMenuPolicy(Qt.CustomContextMenu)
        self.btn_prev.customContextMenuRequested.connect(self._on_nav_context_menu)
        # 红点 overlay：提示左侧隐藏区有差异标签
        self._dot_prev = self._make_dot_overlay(self.btn_prev)
        layout.addWidget(self.btn_prev)

        # ---- 标签滚动区域（隐藏滚动条）----
        # setWidgetResizable(True)：容器可拉伸；
        # 通过给容器设置 minimumWidth（=所有标签宽度之和）让内容撑开超出视口，
        # 从而产生可滚动范围。
        self._scroll = QScrollArea()
        self._scroll.setWidgetResizable(True)
        self._scroll.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self._scroll.setVerticalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        self._scroll.setFrameShape(QFrame.NoFrame)
        self._scroll.setFixedHeight(24)

        self._tabs_container = QWidget()
        self._tabs_container.setObjectName("TabsContainer")
        self._tabs_layout = QHBoxLayout(self._tabs_container)
        self._tabs_layout.setContentsMargins(0, 0, 0, 0)
        self._tabs_layout.setSpacing(2)
        self._tabs_layout.addStretch()  # 末尾弹簧，使标签左对齐

        self._scroll.setWidget(self._tabs_container)
        layout.addWidget(self._scroll, 1)

        # 滚动条范围/位置变化时更新箭头启用状态与红点
        hbar = self._scroll.horizontalScrollBar()
        hbar.rangeChanged.connect(self._update_nav_buttons)
        hbar.valueChanged.connect(self._update_nav_buttons)

        # ---- 右箭头按钮 ----
        self.btn_next = QPushButton("▶")
        self.btn_next.setFixedSize(20, 20)
        self.btn_next.setCursor(Qt.PointingHandCursor)
        self.btn_next.setToolTip("向右滚动（右键列出全部标签）")
        self.btn_next.clicked.connect(self._scroll_right)
        self.btn_next.setContextMenuPolicy(Qt.CustomContextMenu)
        self.btn_next.customContextMenuRequested.connect(self._on_nav_context_menu)
        # 红点 overlay：提示右侧隐藏区有差异标签
        self._dot_next = self._make_dot_overlay(self.btn_next)
        layout.addWidget(self.btn_next)

        self._update_nav_buttons()

    # ------------------------------------------------------------------ #
    # Sheet 标签管理
    # ------------------------------------------------------------------ #
    def set_sheets(self, names: List[str], diff_names: Set[str]) -> None:
        """重设全部 Sheet 标签。diff_names 中为有差异的 sheet 名。"""
        # 清除旧标签
        for tab in self._tabs.values():
            tab.setParent(None)
            tab.deleteLater()
        self._tabs.clear()
        self._order = []
        self._active_name = ""

        for name in names:
            self._create_tab(name, name in diff_names)

        self._update_container_width()

        # 重置滚动位置
        self._scroll.horizontalScrollBar().setValue(0)

        if names:
            self.set_active(names[0])

    def _create_tab(self, name: str, has_diff: bool) -> SheetTab:
        """创建单个标签并加入容器与索引。"""
        tab = SheetTab(name, has_diff)
        # 不能把创建时的 name 捕获进 lambda：标签改名后 lambda 仍发旧名字，
        # 点击新标签会去切旧 Sheet。点击时从 sender 反查当前注册名。
        tab.clicked.connect(self._on_tab_clicked_from_sender)
        tab.double_clicked.connect(self._on_tab_double_clicked)
        tab.close_requested.connect(
            lambda n, others: self.sheet_close_requested.emit(n, others)
        )
        self._tabs[name] = tab
        self._order.append(name)
        # 插在 stretch 之前
        self._tabs_layout.insertWidget(self._tabs_layout.count() - 1, tab)
        return tab

    def _update_container_width(self) -> None:
        """根据布局 sizeHint 设置容器最小宽度，使内容撑开产生滚动范围。

        QScrollArea 在 setWidgetResizable(True) 下，容器宽度至少为
        minimumWidth 与视口宽度中的较大者；当 minimumWidth > 视口宽度时，
        滚动条范围自动产生。

        由于子控件（按钮）的 sizeHint 在控件显示前可能尚未计算完成，
        这里立即设置一次，并额外延迟重试一次以确保生效。
        """
        hint = self._tabs_layout.sizeHint()
        self._tabs_container.setMinimumWidth(hint.width())
        # 延迟再设置一次：确保按钮完成布局后 sizeHint 返回有效值
        QTimer.singleShot(0, self._retry_update_container_width)

    def _retry_update_container_width(self) -> None:
        """延迟重试：按钮完成布局后重新计算容器最小宽度。"""
        hint = self._tabs_layout.sizeHint()
        self._tabs_container.setMinimumWidth(hint.width())
        self._update_nav_buttons()

    def add_sheet(self, name: str, has_diff: bool = False) -> None:
        """追加单个标签。"""
        if name in self._tabs:
            return
        self._create_tab(name, has_diff)
        self._update_container_width()

    def remove_sheet(self, name: str) -> None:
        """移除单个标签。"""
        tab = self._tabs.pop(name, None)
        if tab is None:
            return
        if name in self._order:
            self._order.remove(name)
        tab.setParent(None)
        tab.deleteLater()
        self._update_container_width()
        if self._active_name == name:
            self._active_name = ""
            if self._order:
                self.set_active(self._order[0])

    def set_active(self, name: str) -> None:
        """高亮指定标签，并确保该标签滚动到可视区域内。"""
        self._active_name = name
        for tab_name, tab in self._tabs.items():
            tab.setChecked(tab_name == name)
        # 确保激活标签可见
        tab = self._tabs.get(name)
        if tab is not None:
            self._ensure_visible(tab)

    def get_active(self) -> str:
        return self._active_name

    def update_diff_status(self, diff_names: Set[str]) -> None:
        """更新各标签的红点状态，并刷新箭头红点。"""
        for name, tab in self._tabs.items():
            tab.set_has_diff(name in diff_names)
        self._update_nav_dots()

    def rename_tab(self, old_name: str, new_name: str) -> None:
        """重命名标签。"""
        tab = self._tabs.pop(old_name, None)
        if tab is None:
            return
        tab.set_name(new_name)
        self._tabs[new_name] = tab
        if old_name in self._order:
            idx = self._order.index(old_name)
            self._order[idx] = new_name
        if self._active_name == old_name:
            self._active_name = new_name
        self._update_container_width()

    def get_sheet_names(self) -> List[str]:
        """返回当前标签栏中所有 sheet 名（按显示顺序）。"""
        return list(self._order)

    # ------------------------------------------------------------------ #
    # 坐标显示
    # ------------------------------------------------------------------ #
    def set_coord(self, text: str) -> None:
        self.coord_label.setText(f"单元格: {text}")

    # ------------------------------------------------------------------ #
    # 滚动控制
    # ------------------------------------------------------------------ #
    def _scroll_left(self) -> None:
        """向左滚动一个步长。"""
        hbar = self._scroll.horizontalScrollBar()
        hbar.setValue(hbar.value() - self._SCROLL_STEP)

    def _scroll_right(self) -> None:
        """向右滚动一个步长。"""
        hbar = self._scroll.horizontalScrollBar()
        hbar.setValue(hbar.value() + self._SCROLL_STEP)

    def _ensure_visible(self, tab: SheetTab) -> None:
        """滚动使指定标签完全可见。"""
        # 标签在容器中的左边界
        tab_left = tab.x()
        tab_right = tab_left + tab.width()
        hbar = self._scroll.horizontalScrollBar()
        cur = hbar.value()
        viewport_width = self._scroll.viewport().width()

        if tab_left < cur:
            # 标签在可视区左侧 → 左对齐
            hbar.setValue(tab_left)
        elif tab_right > cur + viewport_width:
            # 标签在可视区右侧 → 右对齐
            hbar.setValue(tab_right - viewport_width)

    def _update_nav_buttons(self, *args) -> None:
        """根据滚动条位置与范围，启用/禁用左右箭头，并刷新红点。"""
        hbar = self._scroll.horizontalScrollBar()
        max_val = hbar.maximum()
        cur_val = hbar.value()
        # 没有溢出内容时两个按钮都禁用
        if max_val <= 0:
            self.btn_prev.setEnabled(False)
            self.btn_next.setEnabled(False)
            self._update_nav_dots()
            return
        self.btn_prev.setEnabled(cur_val > 0)
        self.btn_next.setEnabled(cur_val < max_val)
        self._update_nav_dots()

    def _make_dot_overlay(self, btn: QPushButton) -> QLabel:
        """在按钮右上角创建一个红点 overlay（默认隐藏）。"""
        dot = QLabel(btn)
        dot.setFixedSize(6, 6)
        dot.setStyleSheet(
            "background-color: #e53e3e; border-radius: 3px; border: none;"
        )
        dot.setAttribute(Qt.WA_TransparentForMouseEvents)
        dot.setVisible(False)
        return dot

    def _position_dot(self, btn: QPushButton, dot: QLabel) -> None:
        """把红点定位到按钮右上角。"""
        dot.move(btn.width() - dot.width() - 2, 2)

    def _update_nav_dots(self) -> None:
        """检查视口外（左侧/右侧隐藏区）是否有差异标签，显示对应红点。"""
        # 先定位红点（按钮尺寸固定，可在此确定位置）
        self._position_dot(self.btn_prev, self._dot_prev)
        self._position_dot(self.btn_next, self._dot_next)

        hbar = self._scroll.horizontalScrollBar()
        cur = hbar.value()
        viewport_width = self._scroll.viewport().width()
        vis_left = cur
        vis_right = cur + viewport_width

        has_diff_left = False
        has_diff_right = False
        for name in self._order:
            tab = self._tabs.get(name)
            if tab is None or not tab._has_diff:
                continue
            tab_left = tab.x()
            tab_right = tab_left + tab.width()
            # 标签整体在可视区左侧 → 左隐藏区
            if tab_right <= vis_left:
                has_diff_left = True
            # 标签整体在可视区右侧 → 右隐藏区
            elif tab_left >= vis_right:
                has_diff_right = True

        self._dot_prev.setVisible(has_diff_left)
        self._dot_next.setVisible(has_diff_right)

    # ------------------------------------------------------------------ #
    # 内部回调
    # ------------------------------------------------------------------ #
    def _on_tab_clicked(self, name: str) -> None:
        """点击标签：只发切换请求，激活态由宿主在切换成功后设置。

        宿主可能因未保存确认被取消而中止切换，此时激活态应停留在原标签，
        因此这里不做乐观高亮。
        """
        self.sheet_activated.emit(name)

    def _on_tab_clicked_from_sender(self, _checked: bool = False) -> None:
        """信号槽：用 sender 反查标签当前名（rename_tab 后仍准确）。"""
        sender = self.sender()
        for current_name, tab in self._tabs.items():
            if tab is sender:
                self._on_tab_clicked(current_name)
                return

    def _on_tab_double_clicked(self, name: str) -> None:
        new_name, ok = QInputDialog.getText(
            self, "重命名 Sheet", "新名称:", text=name
        )
        if ok and new_name and new_name != name:
            if new_name in self._tabs:
                QMessageBox.warning(self, "重命名失败", f"名称已存在: {new_name}")
                return
            # 先发请求；只有宿主校验并成功改名工作簿后，才由宿主调用
            # rename_tab 更新界面，避免非法/失败改名先把标签改坏。
            self.sheet_renamed.emit(name, new_name)

    def _on_nav_context_menu(self, pos) -> None:
        """右键点击左右箭头按钮：弹出全部标签列表，便于快速切换。

        - 有差异的标签前显示红点图标
        - 当前激活标签打勾
        - 列表内容过高时可通过滚轮/滚动条正常滚动
        """
        btn = self.sender()
        if btn is None:
            return
        if not self._order:
            return
        sheet_list = QListWidget(self)
        sheet_list.setVerticalScrollBarPolicy(Qt.ScrollBarAsNeeded)
        sheet_list.setHorizontalScrollBarPolicy(Qt.ScrollBarAlwaysOff)
        sheet_list.setFocus()
        font = sheet_list.font()
        for name in self._order:
            tab = self._tabs.get(name)
            item = QListWidgetItem(name, sheet_list)
            if tab is not None and tab._has_diff:
                item.setIcon(_make_dot_icon("#e53e3e"))
            item.setToolTip(name)
            if name == self._active_name:
                # 当前激活项用加粗标识（不用复选框，避免首次点击被勾选切换消费掉）
                item_font = QFont(font)
                item_font.setBold(True)
                item.setFont(item_font)

        item_height = sheet_list.sizeHintForRow(0)
        preferred_height = max(item_height, 0) * len(self._order) + 12
        max_height = self.screen().availableGeometry().height() - 80
        sheet_list.setFixedHeight(max(120, min(preferred_height, max_height, 420)))
        sheet_list.setMinimumWidth(220)

        def activate(item: QListWidgetItem) -> None:
            menu.close()
            self._activate_sheet(item.text())

        # 用 itemPressed：按下即激活，避免首次点击被菜单吞掉导致切换失败
        sheet_list.itemPressed.connect(activate)
        sheet_list.itemActivated.connect(activate)

        action = QWidgetAction(self)
        action.setDefaultWidget(sheet_list)
        menu = QMenu(self)
        menu.addAction(action)
        menu.exec(btn.mapToGlobal(pos))

    def _activate_sheet(self, name: str) -> None:
        """快速切换列表选中：只发切换请求，激活态由宿主设置（同标签点击）。"""
        if name and name != self._active_name:
            self.sheet_activated.emit(name)

    # ------------------------------------------------------------------ #
    # 事件
    # ------------------------------------------------------------------ #
    def showEvent(self, event) -> None:  # noqa: N802
        """控件首次显示时，重新计算容器宽度（此时子控件 sizeHint 已就绪）。"""
        super().showEvent(event)
        QTimer.singleShot(0, self._retry_update_container_width)

    def resizeEvent(self, event) -> None:  # noqa: N802
        """尺寸变化时刷新箭头启用状态。"""
        super().resizeEvent(event)
        self._update_nav_buttons()
