"""Excel 文件读写层 — ExcelLoader。

提供工作簿加载、工作表结构化数据提取、单元格样式/值复制与保存能力，
是后续比较器（Task 3）与合并器（Task 4）的基础设施。
对应需求：FR-01。
"""

from __future__ import annotations

import os
import posixpath
import re
import shutil
import stat
import tempfile
import weakref
import xml.etree.ElementTree as ET
import zipfile
from copy import copy
from dataclasses import dataclass, field
from io import BytesIO
from typing import Dict, List, Optional, Tuple
from xml.sax.saxutils import escape as _xml_escape

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.worksheet import Worksheet

# 样式表路径与命名空间（修复"不合规 fill"时需要按命名空间定位元素）
STYLES_XML_PATH = "xl/styles.xml"
_SPREADSHEET_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
_SPREADSHEET_NS_TAG = "{%s}" % _SPREADSHEET_NS

# openpyxl 无法解析的 fill 写法：<fill/>（自闭合空标签）、<fill>  </fill>（无子元素）。
# 允许可选的命名空间前缀（如 <ns0:fill/>）：第三方工具序列化时可能带前缀，
# 而 openpyxl 对默认命名空间与前缀命名的解析结果一致，都会抛 Fill 类型错误。
_MALFORMED_FILL_RE = re.compile(
    r"<(?:[A-Za-z_][\w.\-]*:)?fill\s*/>"
    r"|<(?:[A-Za-z_][\w.\-]*:)?fill\s*>\s*</(?:[A-Za-z_][\w.\-]*:)?fill\s*>"
)


@dataclass
class SheetData:
    """单个工作表的提取结果。

    字段说明：
    - worksheet: 原始 openpyxl Worksheet 对象，合并器需要它就地修改单元格/样式/合并区域
    - max_row / max_col: 数据区域的最大行/列数
    - values: 字符串化的单元格值二维表（0 索引），合并区域内所有单元格均填左上角值
      （data_only=False 加载，公式单元格保留公式字符串）
    - cached_values: 公式单元格的缓存计算值二维表（0 索引），由 data_only=True 副本提取。
      None 表示无缓存值（如合并后重新提取、或非公式场景），此时比较器仅比较公式。
    - merged_ranges: 合并单元格区域列表，元素为 (min_row, min_col, max_row, max_col)，1 索引
    - header_labels: 列标签，如 ["A","B","C",...]，长度等于 max_col
    - cached_known: 与 cached_values 同形的布尔表，True 表示该格确有缓存结果；
      用来区分“没有缓存结果”和“缓存结果就是空字符串”，避免把未知当差异。
    - value_types: 与 values 同形的 openpyxl data_type 表（f/s/n/b/e/...），
      用来区分文本 "=1+1" 与真正的公式 =1+1。
    """

    worksheet: Worksheet
    max_row: int
    max_col: int
    values: List[List[str]]
    cached_values: Optional[List[List[str]]] = None
    merged_ranges: List[Tuple[int, int, int, int]] = field(default_factory=list)
    header_labels: List[str] = field(default_factory=list)
    cached_known: Optional[List[List[bool]]] = None
    value_types: Optional[List[List[str]]] = None


class ExcelLoader:
    """Excel 读写工具类，全部为静态方法。"""

    @staticmethod
    def load_workbook(path: str) -> Workbook:
        """加载 .xlsx 工作簿。

        - data_only=False：保留公式字符串而非缓存计算值
        - keep_vba=False：不保留 VBA 宏
        - 仅接受 .xlsx 扩展名（大小写不敏感），其它格式抛 ValueError，
          避免 openpyxl 抛出难以理解的底层错误。
        - 注意：openpyxl 的 load_workbook 在当前版本没有 keep_styles 参数，
          样式默认就会被保留，因此此处无需也无法显式传入（PRD 中提到的
          keep_styles=True 并非真实参数，样式保留是默认行为）。
        - 若样式表含不合规 fill（如腾讯文档写出的 `<fill/>`）导致 openpyxl
          解析失败，会自动在临时副本上归一化后重试，不影响数据与观感；
          原件与目标路径均不被改动，详见 `_load_workbook_with_fill_repair`。
        """
        ExcelLoader._check_xlsx_extension(path)
        wb = ExcelLoader._load_workbook_with_fill_repair(
            path, data_only=False, keep_vba=False, rich_text=True
        )
        try:
            import PIL  # noqa: F401
        except Exception:  # noqa: BLE001 — 缺 Pillow 时 openpyxl 会静默丢弃图片
            try:
                ExcelLoader._restore_images_without_pillow(path, wb)
            except Exception:  # noqa: BLE001
                pass
        return wb

    @staticmethod
    def _restore_images_without_pillow(path: str, wb: Workbook) -> None:
        """无 Pillow 时用 zip/XML 直接重建只读占位 Image，避免加载即丢图。"""
        import zipfile

        from openpyxl.drawing.image import Image
        from openpyxl.drawing.spreadsheet_drawing import SpreadsheetDrawing
        from openpyxl.packaging.relationship import get_rels_path, get_dependents
        from openpyxl.xml.constants import IMAGE_NS
        from openpyxl.xml.functions import fromstring

        with zipfile.ZipFile(path) as zf:
            names = set(zf.namelist())
            for ws in wb.worksheets:
                for rel in list(getattr(ws, "_rels", []) or []):
                    try:
                        if not str(getattr(rel, "Type", "")).endswith("/drawing"):
                            continue
                        target = str(getattr(rel, "Target", "")).lstrip("/")
                        if target not in names:
                            continue
                        try:
                            drawing = SpreadsheetDrawing.from_tree(fromstring(zf.read(target)))
                            deps = get_dependents(zf, get_rels_path(target))
                        except Exception:  # noqa: BLE001
                            continue
                        for brel in drawing._blip_rels:
                            try:
                                dep = deps.get(brel.embed)
                                if dep is None or str(dep.Type) != IMAGE_NS:
                                    continue
                                _tgt = str(getattr(dep, "target", getattr(dep, "Target", "")))
                                if _tgt not in names:
                                    continue
                                _data = zf.read(_tgt)
                                _img = Image.__new__(Image)
                                _img.anchor = brel.anchor
                                _img.format = _tgt.rsplit(".", 1)[-1].lower()
                                _img.ref = None
                                _img.width = 0
                                _img.height = 0
                                _img._data = (lambda _b=_data: _b)
                                ws._images.append(_img)
                            except Exception:  # noqa: BLE001
                                continue
                    except Exception:  # noqa: BLE001
                        continue

    @staticmethod
    def _check_xlsx_extension(path: str) -> None:
        """校验文件扩展名为 .xlsx，否则抛出带明确提示的 ValueError。"""
        if not path.lower().endswith(".xlsx"):
            raise ValueError(
                "仅支持 .xlsx 格式，请先将文件另存为 .xlsx 后再打开"
            )

    @staticmethod
    def load_workbook_cached(path: str) -> Workbook:
        """加载 .xlsx 工作簿的 data_only 副本（用于提取公式缓存计算值）。

        data_only=True 时，公式单元格返回 Excel 上次保存时缓存的计算值
        （而非公式字符串）。配合 load_workbook 使用以同时获取公式与计算值。
        注意：若文件从未被 Excel 打开保存，缓存值可能为 None。
        - 同样具备不合规 fill 的自动修复重试，保证两侧（公式/缓存值）用同一份
          可解析的数据，不会出现一侧打开成功、另一侧失败的分裂状态。
        """
        ExcelLoader._check_xlsx_extension(path)
        return ExcelLoader._load_workbook_with_fill_repair(
            path, data_only=True, keep_vba=False
        )

    @staticmethod
    def _load_workbook_with_fill_repair(
        path: str, data_only: bool, keep_vba: bool, rich_text: bool = False
    ) -> Workbook:
        """加载工作簿；样式表含不合规 fill 时，在临时修复副本上重试。

        先按原路径常规加载（绝大多数文件一次成功，无额外开销）。若失败，则
        扫描 `xl/styles.xml`：确有不合规 fill（空 `<fill/>`）时把归档里该 fill
        归一化为等价合法的 `<fill><patternFill patternType="none"/></fill>`
        （Excel 对空 fill 的解读本就是"无填充"，观感不变），写入临时副本后
        重试；否则原样抛错，绝不掩盖真正的解析/损坏问题。

        修复副本在加载完成后即删除：重试得到的 Workbook 已完整驻留内存，
        后续保存由调用方写回原始路径，因此不依赖该副本继续存在。

        - 返回：openpyxl Workbook
        - 抛出：首次加载（或修复副本加载）的原始异常
        """
        try:
            return load_workbook(
                path, data_only=data_only, keep_vba=keep_vba, rich_text=rich_text
            )
        except Exception:  # noqa: BLE001 — 交由修复分支判定是否可救
            repaired_path = ExcelLoader._repair_workbook_in_temp(path)
            if repaired_path is None:
                raise  # 与不合规 fill 无关的失败：保持原有报错语义
        try:
            return load_workbook(
                repaired_path, data_only=data_only, keep_vba=keep_vba,
                rich_text=rich_text,
            )
        finally:
            shutil.rmtree(os.path.dirname(repaired_path), ignore_errors=True)

    @staticmethod
    def _repair_workbook_in_temp(path: str) -> Optional[str]:
        """把含不合规 fill 的工作簿复制到临时目录并修复，返回副本路径。

        修复不动原文件、也不覆盖任何目标路径，仅供内部加载重试使用。
        返回 None 表示该文件不含可修复的空 fill（调用方应原样抛出首次异常）。
        """
        try:
            tmp_dir = None
            with zipfile.ZipFile(path) as zin:
                if STYLES_XML_PATH not in zin.namelist():
                    return None
                styles = zin.read(STYLES_XML_PATH).decode("utf-8")
                if not _MALFORMED_FILL_RE.search(styles):
                    return None
                repaired_styles = ExcelLoader._normalize_malformed_fills(styles)
                if repaired_styles == styles:
                    return None  # 未知写法未发生改写：交给调用方报错

                tmp_dir = tempfile.mkdtemp(prefix="excelmerge_")
                tmp_path = os.path.join(tmp_dir, os.path.basename(path))
                with zipfile.ZipFile(
                    tmp_path, "w", zipfile.ZIP_DEFLATED
                ) as zout:
                    for item in zin.infolist():
                        data = (
                            repaired_styles.encode("utf-8")
                            if item.filename == STYLES_XML_PATH
                            else zin.read(item.filename)
                        )
                        zout.writestr(item, data)
            return tmp_path
        except Exception:  # noqa: BLE001 — 修复失败不应掩盖首次加载异常
            if tmp_dir:
                shutil.rmtree(tmp_dir, ignore_errors=True)
            return None

    @staticmethod
    def _normalize_malformed_fills(styles_xml: str) -> str:
        """把 `xl/styles.xml` 中无子元素的 fill 归一化为合法 `<patternFill>`。

        仅在确实存在不合规 fill 时改写；保留其余全部节点与属性（含 `count`），
        因此对 Excel/WPS 等宽容读取方而言文件语义不变。
        """
        if not _MALFORMED_FILL_RE.search(styles_xml):
            return styles_xml

        root = ET.fromstring(styles_xml)
        fills = root.find(_SPREADSHEET_NS_TAG + "fills")
        if fills is None:
            return styles_xml

        repaired = 0
        for fill in list(fills):
            if len(fill) == 0:  # 无 patternFill / gradientFill 子元素
                pattern_fill = ET.SubElement(
                    fill, _SPREADSHEET_NS_TAG + "patternFill"
                )
                pattern_fill.set("patternType", "none")
                repaired += 1
        if repaired == 0:
            return styles_xml
        return ET.tostring(root, encoding="unicode")

    @staticmethod
    def get_sheet_names(wb: Workbook) -> List[str]:
        """返回工作簿中所有工作表名称。"""
        return wb.sheetnames

    @staticmethod
    def get_worksheet(wb: Workbook, name: str) -> Worksheet:
        """按名称获取工作表。"""
        return wb[name]

    @staticmethod
    def get_merged_ranges(ws: Worksheet) -> List[Tuple[int, int, int, int]]:
        """返回工作表的合并单元格区域列表，元素为 (min_row, min_col, max_row, max_col)。"""
        ranges: List[Tuple[int, int, int, int]] = []
        for mr in ws.merged_cells.ranges:
            ranges.append((mr.min_row, mr.min_col, mr.max_row, mr.max_col))
        return ranges

    @staticmethod
    def _iter_cells(ws: Worksheet):
        """按 (row, col, cell) 遍历实际存在的单元格。

        优先使用 openpyxl 内部的 ``_cells`` 字典（只访问有值的单元格，速度快）；
        若未来版本移除该私有属性，则回退到 ``iter_rows``，保证跨版本稳定。
        """
        cells = getattr(ws, "_cells", None)
        if cells is not None:
            for (row, col), cell in cells.items():
                yield row, col, cell
        else:
            for row in ws.iter_rows():
                for cell in row:
                    if cell.value is not None:
                        yield cell.row, cell.column, cell

    @staticmethod
    def _build_value_grid(
        ws: Worksheet,
    ) -> Tuple[int, int, List[List[str]]]:
        """两次遍历单元格，分别计算边界与填充二维表。

        相比原先"先存 cell_map 字典、再填充 grid"的实现，这里不保留
        ``(row, col) -> str`` 的中间字典，显著降低大表加载时的峰值内存。
        边界判定与填充结果保持不变：仅非空（strip 后）单元格计入边界，
        合并区域计入边界，所有非 None 值单元格在边界内保留原值。

        返回 (max_row, max_col, values)；全空且无合并区域时返回 (0, 0, [])。
        """
        actual_max_row = 0
        actual_max_col = 0
        for row, col, cell in ExcelLoader._iter_cells(ws):
            val = cell.value
            if val is None:
                continue
            s = ExcelLoader._stringify(val)
            if s.strip() != "":
                if row > actual_max_row:
                    actual_max_row = row
                if col > actual_max_col:
                    actual_max_col = col
        # 合并区域计入边界：防止"只有左上角有值"的合并区域被裁掉列/行
        for mr in ws.merged_cells.ranges:
            if mr.max_row > actual_max_row:
                actual_max_row = mr.max_row
            if mr.max_col > actual_max_col:
                actual_max_col = mr.max_col
        if actual_max_row <= 0 or actual_max_col <= 0:
            return 0, 0, []
        values: List[List[str]] = [
            ["" for _ in range(actual_max_col)] for _ in range(actual_max_row)
        ]
        for row, col, cell in ExcelLoader._iter_cells(ws):
            val = cell.value
            if val is None:
                continue
            if 1 <= row <= actual_max_row and 1 <= col <= actual_max_col:
                values[row - 1][col - 1] = ExcelLoader._stringify(val)
        return actual_max_row, actual_max_col, values

    # has_formula_cells 结果按 workbook 对象弱引用缓存：同一 wb 重复询问
    # （加载、重载、保存校验等路径）时免重复全表扫描；wb 被释放后缓存自动失效
    _has_formula_cache = weakref.WeakKeyDictionary()

    @staticmethod
    def has_formula_cells(wb: Workbook) -> bool:
        """判断工作簿中是否存在公式单元格。

        用于决定是否需要额外加载 data_only=True 的缓存值副本：没有公式时
        跳过第二次文件解析，可比对性能有显著收益，且行为完全一致。
        结果按 wb 对象缓存（弱引用）；同一 wb 的任何修改后需重新加载才会
        重新询问，缓存只覆盖“未变更的同一 wb 对象”，行为不变。
        """
        cached = ExcelLoader._has_formula_cache.get(wb)
        if cached is not None:
            return cached
        result = False
        for ws in wb.worksheets:
            for _row, _col, cell in ExcelLoader._iter_cells(ws):
                if ExcelLoader._is_formula_cell(cell):
                    result = True
                    break
            if result:
                break
        ExcelLoader._has_formula_cache[wb] = result
        return result

    @staticmethod
    def extract_sheet_data(
        ws: Worksheet, cached_ws: Optional[Worksheet] = None
    ) -> SheetData:
        """从 Worksheet 提取结构化数据 SheetData。

        - ws: data_only=False 的工作表，公式单元格保留公式字符串。
        - cached_ws: data_only=True 的同名工作表，用于提取公式单元格的缓存计算值。
          传入后 cached_values 字段被填充；为 None 时 cached_values=None
          （比较器退化为仅比较公式）。

        注意：会自动裁剪尾部的空行空列，避免因样式/格式导致max_row/max_col
        远大于实际数据区域，造成内存和UI渲染性能问题。
        """
        merged_ranges = ExcelLoader.get_merged_ranges(ws)

        # 单次遍历 ws._cells 同时计算边界并构建值二维表
        # （替代原先 _find_actual_bounds + 逐格 ws.cell() 双重遍历，大幅提速）
        max_row, max_col, values = ExcelLoader._build_value_grid(ws)

        # 空表保护：行或列为 0 时返回空结构，避免后续循环越界
        if max_row <= 0 or max_col <= 0:
            return SheetData(
                worksheet=ws,
                max_row=0,
                max_col=0,
                values=[],
                cached_values=None,
                merged_ranges=merged_ranges,
                header_labels=[],
            )

        value_types: List[List[str]] = [
            ["" for _ in range(max_col)] for _ in range(max_row)
        ]
        for row, col, cell in ExcelLoader._iter_cells(ws):
            if (
                1 <= row <= max_row
                and 1 <= col <= max_col
                and cell.value is not None
            ):
                value_types[row - 1][col - 1] = getattr(cell, "data_type", "") or ""

        # 合并单元格：用左上角值填充区域内所有单元格，保证比较时一致
        for mr in ws.merged_cells.ranges:
            min_r, min_c = mr.min_row, mr.min_col
            max_r, max_c = mr.max_row, mr.max_col
            # 越界保护：合并区域理论上不会超出 max_row/max_col，此处防御性裁剪
            if not (1 <= min_r <= max_row and 1 <= min_c <= max_col):
                continue
            top_value = values[min_r - 1][min_c - 1]
            top_type = value_types[min_r - 1][min_c - 1]
            for r in range(min_r, max_r + 1):
                for c in range(min_c, max_c + 1):
                    if 1 <= r <= max_row and 1 <= c <= max_col:
                        values[r - 1][c - 1] = top_value
                        value_types[r - 1][c - 1] = top_type

        # 缓存计算值（data_only=True 副本）：用于检测"公式相同但计算值不同"
        cached_values: Optional[List[List[str]]] = None
        cached_known: Optional[List[List[bool]]] = None
        if cached_ws is not None:
            _, _, cached_grid = ExcelLoader._build_value_grid(cached_ws)
            # 对齐到主表尺寸（cached 副本可能因缓存值为空而尺寸略小）
            cached_values = [
                ["" for _ in range(max_col)] for _ in range(max_row)
            ]
            if cached_grid:
                c_rows = len(cached_grid)
                c_cols = len(cached_grid[0]) if c_rows > 0 else 0
                copy_r = min(max_row, c_rows)
                copy_c = min(max_col, c_cols)
                for r in range(copy_r):
                    # 行级切片拷贝，比逐格赋值快
                    cached_values[r][:copy_c] = cached_grid[r][:copy_c]
            cached_known = [
                [False for _ in range(max_col)] for _ in range(max_row)
            ]
            for row, col, cell in ExcelLoader._iter_cells(cached_ws):
                if (
                    1 <= row <= max_row
                    and 1 <= col <= max_col
                    and cell.value is not None
                ):
                    cached_known[row - 1][col - 1] = True
            # 合并单元格同样用左上角缓存值填充
            for mr in cached_ws.merged_cells.ranges:
                min_r, min_c = mr.min_row, mr.min_col
                max_r, max_c = mr.max_row, mr.max_col
                if not (1 <= min_r <= max_row and 1 <= min_c <= max_col):
                    continue
                top_value = cached_values[min_r - 1][min_c - 1]
                top_known = cached_known[min_r - 1][min_c - 1]
                for r in range(min_r, max_r + 1):
                    for c in range(min_c, max_c + 1):
                        if 1 <= r <= max_row and 1 <= c <= max_col:
                            cached_values[r - 1][c - 1] = top_value
                            cached_known[r - 1][c - 1] = top_known

        header_labels = [get_column_letter(i) for i in range(1, max_col + 1)]

        return SheetData(
            worksheet=ws,
            max_row=max_row,
            max_col=max_col,
            values=values,
            cached_values=cached_values,
            merged_ranges=merged_ranges,
            header_labels=header_labels,
            cached_known=cached_known,
            value_types=value_types,
        )

    @staticmethod
    def _stringify(value) -> str:
        """将单元格值统一转为字符串。

        - None -> ""
        - bool -> "TRUE"/"FALSE"（bool 是 int 子类，必须先于 int 判断）
        - 整数值的 float（如 1.0）-> "1"，避免 "1" 与 "1.0" 被误判为差异；
          Excel 常规格式下 1 与 1.0 显示一致，比较时应视为相同
        - 公式（以 "=" 开头的字符串）原样保留
        - ArrayFormula / DataTableFormula 等公式对象：取其 text 属性
          （数组公式文本，如 "=SUM(A1:A2)"），避免 str() 输出对象地址
        - 其它类型直接 str()
        """
        if value is None:
            return ""
        if isinstance(value, bool):
            return "TRUE" if value else "FALSE"
        # 整数值浮点归一化：1.0 -> "1"，消除数值相等但字面不同的假差异
        if isinstance(value, float) and value.is_integer():
            return str(int(value))
        # ArrayFormula 等公式对象：取 text 属性，避免 str() 输出对象地址
        text = getattr(value, "text", None)
        if text is not None:
            return str(text)
        try:
            return str(value)
        except Exception:
            # 未知/异常类型兜底，避免单个单元格导致整个加载流程崩溃
            return ""

    @staticmethod
    def invalidate_cached_values(wb: Workbook) -> None:
        """标记工作簿的公式缓存值已失效（任何写入/移动后调用）。

        缓存结果与公式及它引用的所有输入绑定。只要发生过编辑，就无法低成本
        判断哪些公式仍可沿用旧缓存；此处统一作废全部缓存，保存时让
        fullCalcOnLoad 生效，由 Excel/WPS 打开后重新计算。
        """
        try:
            setattr(wb, "_excelmerge_cache_invalid", True)
        except Exception:  # noqa: BLE001
            pass

    @staticmethod
    def copy_cell_value(
        src_cell, tgt_cell, cached_value: Optional[str] = None
    ) -> None:
        """复制单元格值（公式 + 缓存值）。

        - 普通公式（以 "=" 开头的字符串）原样写入，openpyxl 自动识别为公式。
        - 数组公式（ArrayFormula 对象）：提取其 text（公式文本）以普通公式
          字符串写入目标单元格，避免直接赋值对象导致 ref 仍指向源位置、
          目标单元格引用错误。
        - 其它值（含 None）直接写入。
        - cached_value：源单元格的缓存计算值（来自 data_only=True 副本）。
          写入工作簿的 _pending_cached_values，按 {sheet_name: {coord: value}} 结构存储，
          保存时注入 XML 的 <v> 标签。
        """
        value = src_cell.value
        # ArrayFormula 等公式对象：取 text 属性以普通公式字符串写入
        text = getattr(value, "text", None)
        if text is not None:
            tgt_cell.value = text
        else:
            tgt_cell.value = value
            # 源为普通文本且恰好以 "=" 开头时，openpyxl 赋值会自动判成公式。
            # 只对“真正的文本”纠正回 t="s"：错误值 #N/A 等类型为 e 的字符串
            # 不能被改成文本（否则错误语义丢失）。
            if isinstance(value, str) and getattr(src_cell, "data_type", None) == "s":
                tgt_cell.data_type = "s"

        # 任何单元格值写入都意味着公式/输入可能变了，旧计算结果不再可信
        wb = tgt_cell.parent.parent if tgt_cell.parent else None
        if wb is not None:
            ExcelLoader.invalidate_cached_values(wb)

        # 记录缓存值，保存时注入 XML
        if cached_value is not None:
            ws_name = tgt_cell.parent.title if tgt_cell.parent else None
            if wb is not None and ws_name:
                if not hasattr(wb, "_pending_cached_values"):
                    wb._pending_cached_values = {}  # type: ignore[attr-defined]
                if ws_name not in wb._pending_cached_values:
                    wb._pending_cached_values[ws_name] = {}  # type: ignore[attr-defined]
                wb._pending_cached_values[ws_name][tgt_cell.coordinate] = cached_value  # type: ignore[attr-defined]

    @staticmethod
    def save_workbook(wb: Workbook, path: str, cached_wb: Optional[Workbook] = None) -> None:
        """保存工作簿到指定路径，并注入缓存计算值到公式单元格。

        - cached_wb: data_only=True 加载的同源工作簿副本，用于保留未修改公式单元格的原有缓存值。
          若为 None，则仅注入 _pending_cached_values 中的新缓存值（其他公式单元格缓存值将丢失）。
        - 全部写入真实目标同目录的临时文件；先校验 ZIP / 公式 / 数据读取，成功后才
          os.replace 原子提交。写入或校验失败时原目标逐字节保持不变。
        - 收集所有公式单元格的缓存值（以 cached_wb 为基底，_pending_cached_values 覆盖新增/修改）
        - 解析 workbook.xml 建立 sheet_name -> sheet_xml_path 映射
        - 扫描每个 sheet XML，为有缓存值的公式单元格替换/插入 <v> 标签
        - 只要发生过编辑（缓存已统一作废），或本次没有任何缓存可写，就设置
          fullCalcOnLoad 让 Excel/WPS 打开后重算，绝不把旧结果当新结果。
        """
        cache_invalid = bool(getattr(wb, "_excelmerge_cache_invalid", False))
        cached_values = (
            {} if cache_invalid
            else ExcelLoader._collect_all_cached_values(wb, cached_wb)
        )

        try:
            wb.calculation.fullCalcOnLoad = bool(cache_invalid or not cached_values)
        except Exception:  # noqa: BLE001
            pass

        # 解析符号链接：在真实目标同目录建临时文件，os.replace 才写回真实文件
        target = os.path.realpath(path)
        directory = os.path.dirname(target) or "."
        tmp_path = None
        tmp_injected = None
        image_snapshots = []
        for ws in wb.worksheets:
            for image in getattr(ws, "_images", []):
                try:
                    data = image._data()
                    image.ref = BytesIO(data)
                    image_snapshots.append((image, data))
                except Exception:  # noqa: BLE001
                    continue
        try:
            tmp_fd, tmp_path = tempfile.mkstemp(
                suffix=".xlsx", prefix=".excelmerge_", dir=directory
            )
            os.close(tmp_fd)
            wb.save(tmp_path)
            if cached_values:
                tmp_fd2, tmp_injected = tempfile.mkstemp(
                    suffix=".xlsx", prefix=".excelmerge_", dir=directory
                )
                os.close(tmp_fd2)
                ExcelLoader._inject_cached_values(
                    tmp_path, tmp_injected, cached_values
                )
                os.remove(tmp_path)
                tmp_path = tmp_injected
                tmp_injected = None

            # 校验必须在覆盖前完成：ZIP 结构 + 公式读取 + data_only 读取
            ExcelLoader._validate_saved_workbook(tmp_path)
            # 尽量保留原文件权限（可执行位等）
            if os.path.exists(target):
                try:
                    os.chmod(tmp_path, stat.S_IMODE(os.stat(target).st_mode))
                except OSError:
                    pass
            os.replace(tmp_path, target)
            tmp_path = None
        finally:
            # wb.save 会消耗并关闭 Image.ref 流；恢复为新的 BytesIO，
            # 让同一工作簿可重试保存/继续另存（含 os.replace 失败后的重试）
            for image, data in image_snapshots:
                try:
                    image.ref = BytesIO(data)
                except Exception:  # noqa: BLE001
                    pass
            for leftover in (tmp_path, tmp_injected):
                if leftover and os.path.exists(leftover):
                    try:
                        os.remove(leftover)
                    except OSError:
                        pass

    @staticmethod
    def _validate_saved_workbook(path: str) -> None:
        """校验待提交的 xlsx：ZIP 完整、公式模式可读、data_only 可读。"""
        try:
            with zipfile.ZipFile(path) as zf:
                bad = zf.testzip()
                if bad is not None:
                    raise ValueError(f"ZIP 校验失败: {bad}")
                # 确认所有 sheet XML 都是格式良好的 XML
                for name in zf.namelist():
                    if name.startswith("xl/worksheets/") and name.endswith(".xml"):
                        ET.fromstring(zf.read(name))
            wb = load_workbook(path, data_only=False)
            if ExcelLoader.has_formula_cells(wb):
                load_workbook(path, data_only=True)
        except Exception as exc:  # noqa: BLE001
            raise ValueError(f"保存后完整性校验失败: {exc}") from exc

    @staticmethod
    def _is_formula_cell(cell) -> bool:
        """判断单元格是否为公式单元格。"""
        value = cell.value
        if value is None:
            return False
        # 以 openpyxl 解析出的 data_type 为准：普通文本即使以 "=" 开头
        # （data_type == "s"）也不是公式，不能仅凭字符串首字符判断。
        if getattr(cell, "data_type", None) == "f":
            return True
        # ArrayFormula / DataTableFormula 等公式对象
        if getattr(value, "text", None) is not None:
            return True
        return False

    @staticmethod
    def _collect_all_cached_values(
        wb: Workbook, cached_wb: Optional[Workbook]
    ) -> Dict[str, Dict[str, Tuple[str, str]]]:
        """收集所有公式单元格的缓存值，用于保存时注入XML。

        1. 以 cached_wb（data_only=True副本）中所有公式单元格的缓存值为基底（保留未修改单元格的缓存值）
        2. 用 _pending_cached_values 中的值覆盖（合并操作新增/修改的单元格）
        返回格式: {sheet_name: {coordinate: (文字, 类型标记)}}；
        类型标记为 "str" / "n" / "b" / "e"，保存时据此设置 <c t="...">，
        避免把文本 "00123" 当数字、把数字当字符串。
        """
        result: Dict[str, Dict[str, Tuple[str, str]]] = {}

        # 第一步：从 cached_wb 收集基底缓存值
        if cached_wb is not None:
            for sheet_name in wb.sheetnames:
                if sheet_name not in cached_wb.sheetnames:
                    continue
                ws = wb[sheet_name]
                cached_ws = cached_wb[sheet_name]
                sheet_values: Dict[str, Tuple[str, str]] = {}
                # 遍历主wb中所有实际存在的单元格（_cells 字典，仅碰有值单元格），
                # 对公式单元格从cached_wb取缓存值。
                # 与 iter_rows 相比避免物化整行 EmptyCell，大表保存提速明显。
                for _row, _col, cell in ExcelLoader._iter_cells(ws):
                    if ExcelLoader._is_formula_cell(cell):
                        try:
                            cached_cell = cached_ws[cell.coordinate]
                            entry = ExcelLoader._cached_entry_from_cell(
                                cached_cell, getattr(wb, "epoch", None)
                            )
                            if entry is not None:
                                sheet_values[cell.coordinate] = entry
                        except Exception:
                            pass
                if sheet_values:
                    result[sheet_name] = sheet_values

        # 第二步：用 _pending_cached_values 覆盖（合并操作的新值优先级最高）
        pending: Dict[str, Dict[str, str]] = getattr(
            wb, "_pending_cached_values", {}
        )
        for sheet_name, coords in pending.items():
            if sheet_name not in result:
                result[sheet_name] = {}
            for coord, val in coords.items():
                if isinstance(val, tuple):
                    result[sheet_name][coord] = val
                else:
                    text = str(val)
                    result[sheet_name][coord] = (
                        text, ExcelLoader._infer_cached_kind(text)
                    )

        return result

    @staticmethod
    def _cached_entry_from_cell(
        cached_cell, epoch=None
    ) -> Optional[Tuple[str, str]]:
        """把 data_only 工作簿中的缓存结果转成 (文字, OOXML 类型标记)。"""
        value = cached_cell.value
        if value is None:
            return None
        if isinstance(value, bool):
            return ("1" if value else "0", "b")
        if isinstance(value, (int, float)):
            return (str(value), "n")
        if isinstance(value, str):
            if getattr(cached_cell, "data_type", None) == "e":
                return (value, "e")
            return (value, "str")
        # 日期等：按 Excel 序列值写回，失败则退化为字符串
        try:
            from openpyxl.utils.datetime import to_excel

            # 1904 日期系统（macOS 旧工作簿）必须使用工作簿自己的 epoch，
            # 否则日期序列值会按 1900 日历换算，差 1462 天。
            serial = to_excel(value, epoch) if epoch is not None else to_excel(value)
            return (str(serial), "n")
        except Exception:  # noqa: BLE001
            return (ExcelLoader._stringify(value), "str")

    @staticmethod
    def _infer_cached_kind(text: str) -> str:
        """无类型信息的 pending 值做保守推断：只把普通十进制数字当数值。"""
        stripped = text.strip()
        if re.fullmatch(r"[+-]?(?:\d+(?:\.\d*)?|\.\d+)(?:[eE][+-]?\d+)?", stripped):
            # 保留前导零的文本（如 "00123"）按文本处理
            if len(stripped.lstrip("+-")) > 1 and stripped.lstrip("+-").startswith("0"):
                if not stripped.lstrip("+-").startswith("0."):
                    return "str"
            return "n"
        return "str"

    @staticmethod
    def _get_sheet_xml_mapping(
        zin: zipfile.ZipFile,
    ) -> Dict[str, str]:
        """解析 workbook.xml 和 workbook.xml.rels，返回 {sheet_name: xml_path} 映射。

        xlsx 内部结构:
        - xl/workbook.xml 的 <sheets><sheet name="..." r:id="rIdX"/></sheets>
        - xl/_rels/workbook.xml.rels 的 <Relationship Id="rIdX" Target="worksheets/sheetN.xml"/>

        用 XML 解析器读取并用其反转义后的 name 值：用正则抓 name="..." 会把
        R&amp;D 这样的表名读成字面 "R&amp;D"，与 openpyxl 里的 "R&D" 对不上，
        导致该表缓存全部丢失。
        """
        sheet_name_to_rid: Dict[str, str] = {}
        rid_to_target: Dict[str, str] = {}

        try:
            wb_root = ET.fromstring(zin.read("xl/workbook.xml"))
            rels_root = ET.fromstring(zin.read("xl/_rels/workbook.xml.rels"))
        except Exception:
            return {}

        rel_ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
        rid_attr = "{%s}id" % rel_ns

        for el in wb_root.iter():
            if el.tag.rsplit("}", 1)[-1] != "sheet":
                continue
            name = el.get("name")
            rid = el.get(rid_attr) or el.get("id")
            if name is not None and rid:
                sheet_name_to_rid[name] = rid

        for el in rels_root.iter():
            if el.tag.rsplit("}", 1)[-1] != "Relationship":
                continue
            rid = el.get("Id")
            target = el.get("Target")
            if not rid or not target:
                continue
            if target.startswith("/"):
                target = target.lstrip("/")
            else:
                # Target 相对于 xl/ 目录（如 worksheets/sheet1.xml）
                target = posixpath.normpath(posixpath.join("xl", target))
            rid_to_target[rid] = target

        # 组装 sheet_name -> xml_path
        mapping: Dict[str, str] = {}
        for name, rid in sheet_name_to_rid.items():
            if rid in rid_to_target:
                mapping[name] = rid_to_target[rid]
        return mapping

    @staticmethod
    def _inject_cached_values(
        src_path: str, dst_path: str, cached_values: Dict[str, Dict[str, str]]
    ) -> None:
        """注入缓存计算值到 xlsx 文件的公式单元格 XML。

        - cached_values 格式: {sheet_name: {coordinate: cached_value}}
        - 解析 sheet 名与 XML 路径映射后，对每个 sheet 分别注入对应缓存值。
        - 若无法解析映射（异常情况），退化为兼容旧逻辑：对所有 sheet XML 用全部缓存值注入
          （单 sheet 文件可正常工作）。
        """
        with zipfile.ZipFile(src_path, "r") as zin:
            sheet_mapping = ExcelLoader._get_sheet_xml_mapping(zin)

            with zipfile.ZipFile(dst_path, "w", zipfile.ZIP_DEFLATED) as zout:
                for item in zin.infolist():
                    data = zin.read(item.filename)
                    is_sheet_xml = (
                        item.filename.startswith("xl/worksheets/sheet")
                        and item.filename.endswith(".xml")
                    )
                    if is_sheet_xml:
                        # 找到该 XML 对应的 sheet 名
                        target_sheet = None
                        for name, xml_path in sheet_mapping.items():
                            if xml_path == item.filename:
                                target_sheet = name
                                break
                        # 仅在确实需要注入时才 decode，大 sheet 避免无谓的字符串构建
                        if not (
                            (target_sheet and target_sheet in cached_values)
                            or (not sheet_mapping and cached_values)
                        ):
                            zout.writestr(item, data)
                            continue
                        xml = data.decode("utf-8")
                        if target_sheet and target_sheet in cached_values:
                            value_map = cached_values[target_sheet]
                            xml = ExcelLoader._inject_xml_cached_values(
                                xml, value_map
                            )
                        elif not sheet_mapping:
                            # 无法解析映射时的兼容回退：单sheet场景下把所有缓存值都尝试注入
                            for vmap in cached_values.values():
                                xml = ExcelLoader._inject_xml_cached_values(
                                    xml, vmap
                                )
                        data = xml.encode("utf-8")
                    zout.writestr(item, data)

    @staticmethod
    def _inject_xml_cached_values(
        xml: str, value_map: Dict[str, Tuple[str, str]]
    ) -> str:
        """注入缓存值到单个 sheet XML。

        匹配公式单元格 <c ...><f...>...</f>...<v.../></c> 或 <c ...><f...>...</f>...<v>...</v></c>，
        将 <v> 替换为对应缓存值；若无 <v> 则插入。正确处理 openpyxl 生成的自闭合 <v />。
        缓存文字必须做 XML 转义（& < >），并按缓存值的真实类型写 <c t="...">；
        不能按“看起来像数字”猜类型，否则 "00123" 会被 Excel 当数字 123。
        """
        # 匹配c标签，支持 r 属性不在第一个位置，支持自闭合<v/>
        pattern = re.compile(
            r'<c\s(?P<attrs>[^>]*\br="(?P<ref>[A-Z]+\d+)"[^>]*)>'
            r'(?P<inner>.*?)</c>',
            re.DOTALL
        )

        def replacer(m: re.Match) -> str:
            ref = m.group("ref")
            if ref not in value_map:
                return m.group(0)
            attrs = m.group("attrs")
            inner = m.group("inner")
            entry = value_map[ref]
            if isinstance(entry, tuple):
                cached, kind = entry
            else:
                cached = str(entry)
                kind = ExcelLoader._infer_cached_kind(cached)

            # 必须是公式单元格（包含 <f 标签）
            if "<f" not in inner:
                return m.group(0)

            # 移除所有现有的 v 标签（包括自闭合 <v/> 和成对 <v>...</v>）
            inner = re.sub(r'<v\s[^>]*/>', '', inner)
            inner = re.sub(r'<v(?:\s[^>]*)?>.*?</v\s*>', '', inner, flags=re.DOTALL)

            # 按真实类型处理 <c> 标签上的 t 属性（先移除旧值再设置）
            attrs = re.sub(r'(?:^|\s)t="[^"]*"', '', attrs)
            if kind in ("str", "b", "e"):
                attrs = attrs.rstrip() + f' t="{kind}"'

            # 在 </f> 后面插入新的 <v> 标签
            new_v = f"<v>{_xml_escape(cached)}</v>"
            # 找到 </f> 的位置，在其后插入
            f_close_match = re.search(r'</f\s*>|<f\b[^>]*/>', inner)
            if f_close_match:
                insert_pos = f_close_match.end()
                inner = inner[:insert_pos] + new_v + inner[insert_pos:]
            else:
                # 找不到 </f>，追加到 inner 末尾（不应该发生，但防御性处理）
                inner = inner + new_v

            return f"<c {attrs}>{inner}</c>"

        return pattern.sub(replacer, xml)

    @staticmethod
    def copy_cell_style(src_cell, tgt_cell) -> None:
        """深拷贝源单元格的样式到目标单元格。

        复制项：font、fill、border、alignment、number_format。
        使用 copy.copy 生成独立样式对象，避免目标修改连锁影响源单元格。
        """
        tgt_cell.font = copy(src_cell.font)
        tgt_cell.fill = copy(src_cell.fill)
        tgt_cell.border = copy(src_cell.border)
        tgt_cell.alignment = copy(src_cell.alignment)
        tgt_cell.number_format = src_cell.number_format
        tgt_cell.protection = copy(src_cell.protection)
