"""合并策略执行器 — ExcelMerger。

基于 DiffResult 在 openpyxl Worksheet 上就地执行各类合并策略：
右覆盖、左覆盖、追加差异行、逐项手动合并。
对应需求：FR-04。

行号映射约定：
- SheetData.values 为 0 索引；openpyxl cell 的 row/column 为 1 索引。
- 因此 0-based 行索引 -> worksheet 行号 = idx + 1；0-based 列索引 -> 列号 = idx + 1。
"""

from __future__ import annotations

from copy import copy
from typing import List, Optional, Tuple

from openpyxl import Workbook
from openpyxl.cell.cell import MergedCell
from openpyxl.worksheet.worksheet import Worksheet

from src.core.comparator import ColPair, DiffResult, RowPair
from src.core.excel_loader import ExcelLoader, SheetData


class ExcelMerger:
    """Excel 合并执行器，全部为静态方法。

    所有方法均直接修改传入 SheetData 中的 worksheet 对象（就地修改），
    调用方负责后续保存工作簿。
    """

    @staticmethod
    def copy_sheet_to_workbook(
        source: SheetData, target_wb: Workbook, sheet_name: Optional[str] = None,
        ignore_table_sheet: Optional[str] = None,
    ) -> Worksheet:
        """跨工作簿整表复制一个工作表。"""
        title = sheet_name or source.worksheet.title
        if title in target_wb.sheetnames:
            raise ValueError(f"目标工作簿已存在工作表: {title}")

        source_ws = source.worksheet
        target_ws = target_wb.create_sheet(title)
        cached_values = source.cached_values or []

        for row, col, src_cell in ExcelLoader._iter_cells(source_ws):
            tgt_cell = target_ws.cell(row=row, column=col)
            cached_value = None
            if row <= len(cached_values):
                source_row = cached_values[row - 1]
                if col <= len(source_row):
                    cached_value = source_row[col - 1]
            ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached_value)
            ExcelLoader.copy_cell_style(src_cell, tgt_cell)
            if getattr(src_cell.value, "text", None) is not None:
                from openpyxl.worksheet.formula import ArrayFormula
                if isinstance(src_cell.value, ArrayFormula):
                    tgt_cell.value = ArrayFormula(ref=src_cell.value.ref, text=src_cell.value.text)

        for _dn in list(getattr(source_ws, "defined_names", {}).values()):
            try: target_ws.defined_names.add(copy(_dn))
            except Exception: pass

        for merged_range in source_ws.merged_cells.ranges:
            target_ws.merge_cells(str(merged_range))

        for row_key, row_dim in source_ws.row_dimensions.items():
            target_dim = target_ws.row_dimensions[row_key]
            target_dim.height = row_dim.height
            target_dim.hidden = row_dim.hidden
            target_dim.outlineLevel = row_dim.outlineLevel

        for col_key, col_dim in source_ws.column_dimensions.items():
            target_dim = target_ws.column_dimensions[col_key]
            target_dim.width = col_dim.width
            target_dim.hidden = col_dim.hidden
            target_dim.outlineLevel = col_dim.outlineLevel

        target_ws.freeze_panes = source_ws.freeze_panes
        target_ws.sheet_format = copy(source_ws.sheet_format)
        target_ws.sheet_properties = copy(source_ws.sheet_properties)
        try:
            target_ws.protection = copy(source_ws.protection)
        except Exception:  # noqa: BLE001
            pass
        target_ws.sheet_view.showGridLines = source_ws.sheet_view.showGridLines
        if source_ws.auto_filter.ref:
            target_ws.auto_filter.ref = source_ws.auto_filter.ref
        # 整表覆盖也走这里：手工 copy_sheet 以前会丢掉隐藏状态、批注、
        # 超链接和下拉数据验证。至少把这几类常用结构一并复制。
        target_ws.sheet_state = source_ws.sheet_state
        for row, col, src_cell in ExcelLoader._iter_cells(source_ws):
            tgt_cell = target_ws.cell(row=row, column=col)
            if src_cell.comment is not None:
                tgt_cell.comment = copy(src_cell.comment)
            if src_cell.hyperlink is not None:
                tgt_cell.hyperlink = copy(src_cell.hyperlink)
        for data_validation in source_ws.data_validations.dataValidation:
            target_ws.add_data_validation(copy(data_validation))

        # Excel 表 / 条件格式 / 打印设置：整表覆盖也要保留
        for table in getattr(source_ws, "tables", {}).values():
            from openpyxl.worksheet.table import Table

            _existing_tables = {
                _tt.displayName for _ss in target_wb.worksheets
                if _ss.title != ignore_table_sheet
                for _tt in getattr(_ss, "tables", {}).values()
            } | {
                _tt.name for _ss in target_wb.worksheets
                if _ss.title != ignore_table_sheet
                for _tt in getattr(_ss, "tables", {}).values()
            }
            _new_name = table.displayName
            if _new_name in _existing_tables:
                _i = 2
                while f"{_new_name}_{_i}" in _existing_tables:
                    _i += 1
                _new_name = f"{_new_name}_{_i}"
            new_table = Table(
                displayName=_new_name,
                name=_new_name,
                ref=table.ref,
            )
            new_table.id = table.id
            if getattr(table, "tableStyleInfo", None) is not None:
                new_table.tableStyleInfo = copy(table.tableStyleInfo)
            try:
                target_ws.add_table(new_table)
                if _new_name != table.displayName:
                    import re as _re
                    _old_tok = f"{table.displayName}["
                    _new_tok = f"{_new_name}["
                    for _iter in ExcelLoader._iter_cells(target_ws):
                        _c = _iter[2]
                        if getattr(_c, "data_type", None) == "f" and isinstance(_c.value, str):
                            # 只改结构化引用标记，不改双引号内的文本常量
                            _segs = _re.split(r'("(?:[^"]|"")*")', _c.value)
                            _c.value = "".join(
                                _seg if _i % 2 else _seg.replace(_old_tok, _new_tok)
                                for _i, _seg in enumerate(_segs)
                            )
            except ValueError:
                pass
        for cf in source_ws.conditional_formatting:
            for rule in cf.rules:
                try:
                    target_ws.conditional_formatting.add(
                        str(cf.sqref), copy(rule)
                    )
                except Exception:  # noqa: BLE001
                    pass
        if source_ws.print_area:
            target_ws.print_area = source_ws.print_area
        if source_ws.print_title_rows:
            target_ws.print_title_rows = source_ws.print_title_rows
        if source_ws.print_title_cols:
            target_ws.print_title_cols = source_ws.print_title_cols
        try:
            target_ws.page_margins = copy(source_ws.page_margins)
            target_ws.page_setup = copy(source_ws.page_setup)
            target_ws.print_options = copy(source_ws.print_options)
        except Exception:  # noqa: BLE001
            pass

        # 图片：把源图片字节复制一份，不消耗源 Image 的流
        for image in getattr(source_ws, "_images", []):
            try:
                from io import BytesIO

                from openpyxl.drawing.image import Image as _XLImage

                data = image._data()
                image.ref = BytesIO(data)
                new_image = _XLImage(BytesIO(data))
                try:
                    new_image.anchor = copy(image.anchor)
                except Exception:  # noqa: BLE001
                    pass
                new_image.width = image.width
                new_image.height = image.height
                target_ws.add_image(new_image)
            except Exception:  # noqa: BLE001
                continue

        # 图表：深拷贝图表对象（序列化/浅拷贝会丢系列或引发共享状态）
        for _chart in list(getattr(source_ws, "_charts", [])):
            try:
                from copy import deepcopy
                _new_chart = deepcopy(_chart)
                target_ws.add_chart(_new_chart)
            except Exception:  # noqa: BLE001
                pass
        return target_ws

    @staticmethod
    def replace_sheet_in_workbook(source: SheetData, target_wb: Workbook) -> Worksheet:
        """用源 Sheet 的完整内容替换目标工作簿中的同名工作表（保持原顺序位置）。"""
        title = source.worksheet.title
        if title not in target_wb.sheetnames:
            raise ValueError(f"目标工作簿不存在同名工作表: {title}")
        old_index = target_wb.sheetnames.index(title)
        # 先复制到唯一临时名，成功后再移除旧表：复制抛错时旧表必须原样保留。
        from uuid import uuid4
        _tmp = f"__excelmerge_tmp_{uuid4().hex[:10]}"
        # 旧表马上会被替换，但它仍会让 openpyxl 判新表同名而失败；
        # 先临时摘掉旧表定义，失败则原样恢复。
        _old_ws = target_wb[title]
        _old_tables = dict(getattr(_old_ws, "tables", {}))
        if _old_tables:
            _old_ws.tables.clear()
        try:
            new_ws = ExcelMerger.copy_sheet_to_workbook(
                source, target_wb, _tmp, ignore_table_sheet=title
            )
        except Exception:
            for _k, _v in _old_tables.items():
                _old_ws.tables[_k] = _v
            if _tmp in target_wb.sheetnames:
                target_wb.remove(target_wb[_tmp])
            raise
        target_wb.remove(target_wb[title])
        new_ws.title = title
        # 新表追加在末尾，移回原位置
        current_index = target_wb.sheetnames.index(title)
        if current_index != old_index:
            target_wb.move_sheet(new_ws, offset=old_index - current_index)
        return new_ws

    @staticmethod
    def clone_workbook(source_wb: Workbook) -> Workbook:
        """将源工作簿的全部工作表按原顺序完整复制为一个新工作簿。

        用于文件级整体替换：新工作簿仅含源工作簿内容的副本，
        目标侧路径保持不变，保存时写回目标侧原路径。

        通过 openpyxl 序列化再读回进行深克隆：手写“从空工作簿逐项搬属性”
        会漏掉隐藏状态、批注、超链接、数据验证、条件格式、表格、图表、
        打印设置等；序列化往返能完整保留 openpyxl 支持的结构。
        """
        from io import BytesIO

        from openpyxl import load_workbook as _load_workbook

        # openpyxl 的 Image.ref 是可消费的流：保存后会关闭它，导致源工作簿
        # 之后再次保存报 I/O operation on closed file。先取出图片字节，
        # 保存前和保存后都把 ref 换回全新的 BytesIO，源工作簿才可继续使用。
        image_snapshots = []
        for ws in source_wb.worksheets:
            for image in getattr(ws, "_images", []):
                try:
                    data = image._data()
                    image.ref = BytesIO(data)
                    image_snapshots.append((image, data))
                except Exception:  # noqa: BLE001 — 图片读取失败不阻断克隆
                    continue

        buffer = BytesIO()
        try:
            source_wb.save(buffer)
        finally:
            for image, data in image_snapshots:
                try:
                    image.ref = BytesIO(data)
                except Exception:  # noqa: BLE001
                    pass
        buffer.seek(0)
        new_wb = _load_workbook(buffer)
        # 源工作簿若已编辑过，它的公式缓存本就不可信，新工作簿延续该状态
        if getattr(source_wb, "_excelmerge_cache_invalid", False):
            ExcelLoader.invalidate_cached_values(new_wb)
        return new_wb

    # ------------------------------------------------------------------ #
    # 合并单元格维护（openpyxl 的 insert/delete_rows/cols 不会同步移动
    # merged ranges，必须按 Excel 语义手动调整，否则会错位甚至丢数据）
    # ------------------------------------------------------------------ #
    @staticmethod
    def _map_merged_columns(
        min_c: int, max_c: int, col_mapping: Optional[List[Tuple[int, int]]]
    ) -> Optional[Tuple[int, int]]:
        """把源合并区的列范围映射成目标列范围；不连续/锚点倒置时返回 None。

        min_c/max_c 是 1-based 合并区范围；col_mapping 是 0-based
        (src_col, tgt_col) 列表。合并区要求目标列
        连续且左上角锚点仍是最小列，否则不能安全重建。
        """
        if col_mapping is None:
            return (min_c, max_c)
        mapping = dict(col_mapping)
        try:
            mapped = [mapping[c - 1] for c in range(min_c, max_c + 1)]
        except KeyError:
            return None
        if any(b != a + 1 for a, b in zip(mapped, mapped[1:])):
            return None
        if mapped[0] != min(mapped):
            return None
        return (mapped[0] + 1, mapped[-1] + 1)

    @staticmethod
    def _rebuild_merged_ranges(
        ws: Worksheet, specs: List[Tuple[int, int, int, int]]
    ) -> None:
        """清空并按给定 (min_row, min_col, max_row, max_col) 列表重建合并区域。"""
        ws.merged_cells.ranges.clear()
        for min_r, min_c, max_r, max_c in specs:
            if min_r > max_r or min_c > max_c:
                continue
            try:
                ws.merge_cells(
                    start_row=min_r,
                    start_column=min_c,
                    end_row=max_r,
                    end_column=max_c,
                )
            except Exception:
                # 重叠区域跳过，避免中断整体流程
                continue

    @staticmethod
    def _detach_merged_ranges(ws: Worksheet) -> None:
        """只移除合并关系、不在此刻重新合并（避免提前 merge 清空移动前的数据）。

        openpyxl 的 merge_cells 会把非左上角单元格替换成空的 MergedCell：
        若在 insert_rows 之前就按新位置重建合并区，新位置上的原有邻近数据
        会被提前清空。正确顺序是：先解除合并 → 移动数据 → 再按调整后的
        范围重建。
        """
        ws.merged_cells.ranges.clear()

    @staticmethod
    def _adjust_merged_ranges_for_row_insert(
        ws: Worksheet, insert_row: int
    ) -> List[Tuple[int, int, int, int]]:
        """计算行插入后的合并区域（Excel 语义；只返回，不改动 worksheet）。

        - 完全在插入行上方：不变；
        - 完全在插入行及其下方：整体下移一行；
        - 跨越插入行：向下扩展一行。
        """
        new_specs: List[Tuple[int, int, int, int]] = []
        for mr in ws.merged_cells.ranges:
            if mr.max_row < insert_row:
                new_specs.append(
                    (mr.min_row, mr.min_col, mr.max_row, mr.max_col)
                )
            elif mr.min_row >= insert_row:
                new_specs.append(
                    (mr.min_row + 1, mr.min_col, mr.max_row + 1, mr.max_col)
                )
            else:
                new_specs.append(
                    (mr.min_row, mr.min_col, mr.max_row + 1, mr.max_col)
                )
        return new_specs

    @staticmethod
    def _adjust_merged_ranges_for_row_delete(
        ws: Worksheet, delete_row: int
    ) -> List[Tuple[int, int, int, int]]:
        """计算行删除后的合并区域（Excel 语义；只返回，不改动 worksheet）。

        - 完全在删除行上方：不变；
        - 完全在删除行下方：整体上移一行；
        - 包含删除行：向下收缩一行，收缩后为空则移除。
        """
        new_specs: List[Tuple[int, int, int, int]] = []
        for mr in ws.merged_cells.ranges:
            if mr.max_row < delete_row:
                new_specs.append(
                    (mr.min_row, mr.min_col, mr.max_row, mr.max_col)
                )
            elif mr.min_row > delete_row:
                new_specs.append(
                    (mr.min_row - 1, mr.min_col, mr.max_row - 1, mr.max_col)
                )
            else:
                new_max = mr.max_row - 1
                if new_max >= mr.min_row:
                    new_specs.append(
                        (mr.min_row, mr.min_col, new_max, mr.max_col)
                    )
        return new_specs

    @staticmethod
    def _adjust_merged_ranges_for_col_insert(
        ws: Worksheet, insert_col: int
    ) -> List[Tuple[int, int, int, int]]:
        """计算列插入后的合并区域（镜像行插入语义；只返回，不改动 worksheet）。"""
        new_specs: List[Tuple[int, int, int, int]] = []
        for mr in ws.merged_cells.ranges:
            if mr.max_col < insert_col:
                new_specs.append(
                    (mr.min_row, mr.min_col, mr.max_row, mr.max_col)
                )
            elif mr.min_col >= insert_col:
                new_specs.append(
                    (mr.min_row, mr.min_col + 1, mr.max_row, mr.max_col + 1)
                )
            else:
                new_specs.append(
                    (mr.min_row, mr.min_col, mr.max_row, mr.max_col + 1)
                )
        return new_specs

    @staticmethod
    def _adjust_merged_ranges_for_col_delete(
        ws: Worksheet, delete_col: int
    ) -> List[Tuple[int, int, int, int]]:
        """计算列删除后的合并区域（镜像行删除语义；只返回，不改动 worksheet）。"""
        new_specs: List[Tuple[int, int, int, int]] = []
        for mr in ws.merged_cells.ranges:
            if mr.max_col < delete_col:
                new_specs.append(
                    (mr.min_row, mr.min_col, mr.max_row, mr.max_col)
                )
            elif mr.min_col > delete_col:
                new_specs.append(
                    (mr.min_row, mr.min_col - 1, mr.max_row, mr.max_col - 1)
                )
            else:
                new_max = mr.max_col - 1
                if new_max >= mr.min_col:
                    new_specs.append(
                        (mr.min_row, mr.min_col, mr.max_row, new_max)
                    )
        return new_specs

    @staticmethod
    def _ensure_writable_cell(ws: Worksheet, row: int, col: int):
        """返回可写的目标单元格；若该位置属于某个合并区域，先解除该合并。

        覆盖写入合并单元格的非左上角位置时，openpyxl 返回只读的
        MergedCell（赋值会抛 AttributeError）。合并工具在这里的语义是
        "以复制值覆盖"，因此需要先解除阻碍写入的合并区域。
        """
        cell = ws.cell(row=row, column=col)
        if isinstance(cell, MergedCell):
            for mr in list(ws.merged_cells.ranges):
                if (
                    mr.min_row <= row <= mr.max_row
                    and mr.min_col <= col <= mr.max_col
                ):
                    ws.unmerge_cells(str(mr))
            return ws.cell(row=row, column=col)
        return cell

    @staticmethod
    def _get_cached(
        sheet_data: SheetData, src_row: int, col: int
    ) -> Optional[str]:
        """安全获取 sheet_data.cached_values 中指定单元格的缓存值。

        无 cached_values 或越界时返回 None。
        """
        if (
            sheet_data.cached_values is None
            or src_row is None
            or col is None
            or src_row >= len(sheet_data.cached_values)
        ):
            return None
        row = sheet_data.cached_values[src_row]
        if col >= len(row):
            return None
        v = row[col]
        return v if v != "" else None

    @staticmethod
    def _translate_formula_references(
        formula: str,
        col_map: Optional[dict] = None,
        row_map: Optional[dict] = None,
        deleted_rows: Optional[set] = None,
        deleted_cols: Optional[set] = None,
    ) -> str:
        """按列/行坐标映射改写同表公式的 A1 引用。

        用 openpyxl Tokenizer 只处理 RANGE 操作数、跳过字符串字面量；
        小写引用也识别；跨表引用（含 !）和无法映射的引用保持原样。
        范围在映射后不再连续时展开为逐个引用（如 =SUM(B2:C2)→=SUM(B2,D2)）。
        """
        if not isinstance(formula, str) or not formula.startswith("="):
            return formula
        if not col_map and not row_map:
            return formula
        _col_identity = not col_map or all(k == v for k, v in col_map.items())
        _row_identity = not row_map or all(k == v for k, v in row_map.items())
        if _col_identity and _row_identity and not deleted_rows and not deleted_cols:
            return formula
        import re

        from openpyxl.formula.tokenizer import Tokenizer
        from openpyxl.utils import column_index_from_string, get_column_letter
        from openpyxl.utils.cell import coordinate_to_tuple

        ref_re = re.compile(
            r"^(\$?)([A-Za-z]{1,3})(\$?)([0-9]+)$"
        )

        def _map_one(col_abs, letters, row_abs, digits):
            try:
                ci = column_index_from_string(letters.upper()) - 1
                ri = int(digits) - 1
            except Exception:  # noqa: BLE001
                return None
            if deleted_cols and ci in deleted_cols:
                return "#REF!"
            if deleted_rows and ri in deleted_rows:
                return "#REF!"
            nc = col_map.get(ci) if col_map else ci
            nr = row_map.get(ri) if row_map else ri
            if nc is None or nr is None:
                return None
            return (
                f"{col_abs}{get_column_letter(nc + 1)}{row_abs}{nr + 1}"
            )

        def _map_single(part):
            m = ref_re.match(part)
            if not m:
                return None
            return _map_one(*m.groups())

        def _map_range(value):
            parts = value.split(":")
            if len(parts) != 2:
                return value
            # 整列引用 B:B（不带行号）；插入/删除列后也要迁移
            _wc1 = re.match(r"^(\$?)([A-Za-z]{1,3})$", parts[0].strip())
            _wc2 = re.match(r"^(\$?)([A-Za-z]{1,3})$", parts[1].strip())
            if _wc1 and _wc2:
                try:
                    _a = column_index_from_string(_wc1.group(2).upper()) - 1
                    _b = column_index_from_string(_wc2.group(2).upper()) - 1
                except Exception:  # noqa: BLE001
                    return value
                if _a > _b:
                    _a, _b = _b, _a
                    _wc1, _wc2 = _wc2, _wc1
                _mapped_cols = []
                for _cc in range(_a, _b + 1):
                    if deleted_cols and _cc in deleted_cols:
                        continue
                    _mc = col_map.get(_cc) if col_map else _cc
                    if _mc is None:
                        _mc = _cc
                    _mapped_cols.append(_mc)
                if not _mapped_cols:
                    return "#REF!"
                if _mapped_cols == list(range(_mapped_cols[0], _mapped_cols[-1] + 1)):
                    return (
                        f"{_wc1.group(1)}{get_column_letter(_mapped_cols[0] + 1)}:"
                        f"{_wc2.group(1)}{get_column_letter(_mapped_cols[-1] + 1)}"
                    )
                return ",".join(
                    f"{_wc1.group(1)}{get_column_letter(_mc + 1)}:{_wc1.group(1)}"
                    f"{get_column_letter(_mc + 1)}" for _mc in _mapped_cols
                )
            ma = ref_re.match(parts[0]); mb = ref_re.match(parts[1])
            if not ma or not mb:
                return value
            try:
                c1 = column_index_from_string(ma.group(2).upper()) - 1
                r1 = int(ma.group(4)) - 1
                c2 = column_index_from_string(mb.group(2).upper()) - 1
                r2 = int(mb.group(4)) - 1
            except Exception:  # noqa: BLE001
                return value
            if c1 > c2:
                c1, c2 = c2, c1
                ma, mb = mb, ma
            if r1 > r2:
                r1, r2 = r2, r1
                ma, mb = mb, ma
            mapped = []
            for rr in range(r1, r2 + 1):
                if deleted_rows and rr in deleted_rows:
                    continue
                for cc in range(c1, c2 + 1):
                    if deleted_cols and cc in deleted_cols:
                        continue
                    mc = col_map.get(cc) if col_map else cc
                    mr = row_map.get(rr) if row_map else rr
                    if mc is None:
                        mc = cc
                    if mr is None:
                        mr = rr
                    mapped.append((mc, mr))
            if not mapped:
                return "#REF!"
            original_order = [
                (cc, rr) for rr in range(r1, r2 + 1) for cc in range(c1, c2 + 1)
            ]
            if mapped == original_order:
                # 映射前后坐标完全一致：原样返回（包括 $ 混合绝对引用）
                return value
            cols = sorted({m[0] for m in mapped})
            rows = sorted({m[1] for m in mapped})
            expected_rect = [
                (cc, rr) for rr in rows for cc in cols
            ]
            contiguous_box = (
                cols == list(range(cols[0], cols[-1] + 1))
                and rows == list(range(rows[0], rows[-1] + 1))
                and len(mapped) == len(cols) * len(rows)
            )
            if contiguous_box and mapped == expected_rect:
                # 由存活坐标重建边界（删除首/末端点时不能拼入 #REF!），
                # 同时沿用原始首尾端点的 $ 绝对标记。
                return (
                    f"{ma.group(1)}{get_column_letter(cols[0] + 1)}"
                    f"{ma.group(3)}{rows[0] + 1}:"
                    f"{mb.group(1)}{get_column_letter(cols[-1] + 1)}"
                    f"{mb.group(3)}{rows[-1] + 1}"
                )
            # 被列重排拆成不连续集合：逐格列出；两端 $ 标记一致时沿用
            ca = ma.group(1) if ma.group(1) == mb.group(1) else ""
            ra = ma.group(3) if ma.group(3) == mb.group(3) else ""
            refs = []
            for mc, mr in mapped:
                refs.append(
                    f"{ca}{get_column_letter(mc + 1)}{ra}{mr + 1}"
                )
            return ",".join(refs)

        def _mapped_ordered(value):
            parts = value.split(":")
            if len(parts) != 2:
                return None
            ma = ref_re.match(parts[0]); mb = ref_re.match(parts[1])
            if not ma or not mb:
                return None
            try:
                cc1 = column_index_from_string(ma.group(2).upper()) - 1
                rr1 = int(ma.group(4)) - 1
                cc2 = column_index_from_string(mb.group(2).upper()) - 1
                rr2 = int(mb.group(4)) - 1
            except Exception:  # noqa: BLE001
                return None
            out = []
            for rr in range(min(rr1, rr2), max(rr1, rr2) + 1):
                for cc in range(min(cc1, cc2), max(cc1, cc2) + 1):
                    mc = col_map.get(cc) if col_map else cc
                    mr = row_map.get(rr) if row_map else rr
                    if mc is None:
                        mc = cc
                    if mr is None:
                        mr = rr
                    out.append((mc, mr))
            return out

        # INDEX(range, ...) 的第一个参数是有顺序的数组：映射后顺序若颠倒，
        # 要保留原元素顺序（转成数组常量），不能按坐标排序变成另一段范围。
        def _split_args(text):
            args, buf, depth, quote = [], [], 0, None
            i = 0
            while i < len(text):
                ch = text[i]
                if quote:
                    buf.append(ch)
                    if ch == quote:
                        if i + 1 < len(text) and text[i + 1] == quote:
                            buf.append(text[i + 1]); i += 1
                        else:
                            quote = None
                elif ch in ('"', "'"):
                    quote = ch; buf.append(ch)
                elif ch == "(":
                    depth += 1; buf.append(ch)
                elif ch == ")":
                    depth -= 1; buf.append(ch)
                elif ch == "," and depth == 0:
                    args.append("".join(buf)); buf = []
                else:
                    buf.append(ch)
                i += 1
            args.append("".join(buf))
            return args

        # 字符串字面量先遮住，避免改写其中的 "INDEX(...)" 文本
        _strings = []

        def _mask_string(m):
            _strings.append(m.group(0))
            return "\x00" + str(len(_strings) - 1) + "\x00"

        masked = re.sub(r'"(?:[^"]|"")*"', _mask_string, formula)

        _placeholders = {}

        def _fix_index(m):
            args = _split_args(m.group(1))
            if len(args) == 3 and ":" in args[0]:
                p1, p2 = args[0].strip().split(":")
                ma = ref_re.match(p1); mb = ref_re.match(p2)
                if not ma or not mb:
                    return m.group(0)
                c1 = column_index_from_string(ma.group(2).upper()) - 1
                r1 = int(ma.group(4)) - 1
                c2 = column_index_from_string(mb.group(2).upper()) - 1
                r2 = int(mb.group(4)) - 1
                if c1 > c2 or r1 > r2:
                    return m.group(0)
                ncols = c2 - c1 + 1
                nrows = r2 - r1 + 1
                ordered = _mapped_ordered(args[0].strip())
                if not ordered:
                    return m.group(0)
                _ca = "$" if (ma.group(1) == "$" or mb.group(1) == "$") else ""
                _ra = "$" if (ma.group(3) == "$" or mb.group(3) == "$") else ""

                def _fmt_ref(mc, mr):
                    return f"{_ca}{get_column_letter(mc + 1)}{_ra}{mr + 1}"

                try:
                    rn = int(args[1].strip()); cn = int(args[2].strip())
                    if not (1 <= rn <= nrows and 1 <= cn <= ncols):
                        return m.group(0)
                    mc, mr = ordered[(rn - 1) * ncols + (cn - 1)]
                    ref = _fmt_ref(mc, mr)
                    key = f"__EM_IDX_{len(_placeholders)}__"
                    _placeholders[key] = ref
                    return key
                except ValueError:
                    # 位置参数是动态引用：不能把拆开的多个区域当作多个位置
                    # 参数。单行数组且行号=1 时改写为等价的 CHOOSE(动态列,...)。
                    if args[1].strip() == "1" and nrows == 1 and len(ordered) == ncols:
                        choices = ",".join(_fmt_ref(mc, mr) for mc, mr in ordered)
                        # 动态选择参数本身也可能随行列移动/重排，必须一起转换
                        _dyn = ExcelMerger._translate_formula_references(
                            "=" + args[2].strip(), col_map, row_map,
                            deleted_rows=deleted_rows, deleted_cols=deleted_cols,
                        )[1:]
                        expr = f"CHOOSE({_dyn},{choices})"
                        key = f"__EM_IDX_{len(_placeholders)}__"
                        _placeholders[key] = expr
                        return key
                    return m.group(0)
            return m.group(0)

        masked = re.sub(r"(?i)INDEX\(([^()]*)\)", _fix_index, masked)
        for _idx, _st in enumerate(_strings):
            masked = masked.replace("\x00" + str(_idx) + "\x00", _st)

        try:
            tokenizer = Tokenizer(masked)
        except Exception:  # noqa: BLE001
            return formula
        def _collapse_unqualified_rect(_mapped):
            _parts = _mapped.split(",")
            if len(_parts) < 2:
                return _mapped
            _parsed = []
            for _part in _parts:
                _mm = re.match(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$", _part.strip())
                if not _mm:
                    return _mapped
                _parsed.append(_mm)
            _rcmap = {
                (int(_mm.group(4)), column_index_from_string(_mm.group(2))): _mm
                for _mm in _parsed
            }
            _rset = {r for r, _c in _rcmap}
            _cset = {c for _r, c in _rcmap}
            if len(_rcmap) == len(_rset) * len(_cset):
                _tl = _rcmap.get((min(_rset), min(_cset)))
                _br = _rcmap.get((max(_rset), max(_cset)))
                if _tl is not None and _br is not None:
                    return (
                        f"{_tl.group(1)}{_tl.group(2)}{_tl.group(3)}{_tl.group(4)}:"
                        f"{_br.group(1)}{_br.group(2)}{_br.group(3)}{_br.group(4)}"
                    )
            return _mapped

        _ufunc_stack = []
        _local_lookup_expansions = []
        _ucollapse = {
            "COLUMNS", "COUNTIFS", "SUMIFS", "AVERAGEIF", "AVERAGEIFS",
            "ROWS", "INDEX", "MATCH", "VLOOKUP", "HLOOKUP", "IFERROR",
            "LARGE", "SMALL", "RANK", "CORREL", "SUMPRODUCT", "MEDIAN",
            "MINIFS", "MAXIFS", "SUMIF",
        }
        out: List[str] = []
        for token in tokenizer.items:
            value = token.value
            if token.type == "FUNC" and token.subtype == "OPEN":
                _un = value.strip()
                if _un.endswith("("):
                    _ufunc_stack.append(_un[:-1].strip().upper())
            _ufn = (_ufunc_stack[-1].rsplit(".", 1)[-1] if _ufunc_stack else "")
            if (
                token.type == "OPERAND"
                and token.subtype == "RANGE"
                and "!" not in value
            ):
                if ":" in value:
                    _pre_map = _map_range(value)
                    _umapped = _pre_map
                    if "," in _umapped and _ufn in _ucollapse:
                        _umapped = _collapse_unqualified_rect(_umapped)
                    if (_ufn in ("VLOOKUP", "HLOOKUP") and "," in _pre_map
                            and ":" in _umapped and "," not in _umapped):
                        try:
                            _op = value.split(":")
                            _aa = ref_re.match(_op[0]); _bb = ref_re.match(_op[1])
                            if _aa and _bb:
                                _oc1 = column_index_from_string(_aa.group(2).upper()) - 1
                                _oc2 = column_index_from_string(_bb.group(2).upper()) - 1
                                _local_lookup_expansions.append(
                                    (_ufn, _umapped, _pre_map,
                                     abs(_oc2 - _oc1) + 1)
                                )
                        except Exception:  # noqa: BLE001
                            pass
                    value = _umapped
                elif ref_re.match(value):
                    mapped = _map_single(value)
                    if mapped is not None:
                        value = mapped
            out.append(value)
            if token.type == "FUNC" and token.subtype == "CLOSE" and _ufunc_stack:
                _ufunc_stack.pop()
        result = "=" + "".join(out)
        for key, ref in _placeholders.items():
            result = result.replace(key, ref)

        if _local_lookup_expansions:
            _lmasked = []

            def _lmask_fn(_m):
                _lmasked.append(_m.group(0))
                return "\x03" + str(len(_lmasked) - 1) + "\x03"

            _ltext = re.sub(r'"(?:[^"]|"")*"', _lmask_fn, result)

            def _fix_local_lookup_scan(_txt):
                _out = []
                _pos = 0
                _pat = re.compile(r"(?i)(VLOOKUP|HLOOKUP)\(")
                while _pos < len(_txt):
                    _m = _pat.search(_txt, _pos)
                    if not _m:
                        _out.append(_txt[_pos:])
                        break
                    _out.append(_txt[_pos:_m.start()])
                    _j = _m.end()
                    _depth = 1
                    _quote = None
                    while _j < len(_txt) and _depth:
                        _ch = _txt[_j]
                        if _quote:
                            if _ch == _quote:
                                if _j + 1 < len(_txt) and _txt[_j + 1] == _quote:
                                    _j += 1
                                else:
                                    _quote = None
                        elif _ch in ('"', "'"):
                            _quote = _ch
                        elif _ch == "(":
                            _depth += 1
                        elif _ch == ")":
                            _depth -= 1
                        _j += 1
                    if _depth:
                        _out.append(_txt[_m.start():])
                        break
                    _args = _split_args(_txt[_m.end():_j - 1])
                    _fname = _m.group(1).upper()
                    _changed = False
                    if len(_args) >= 3:
                        _carg = _args[1].strip()
                        for _k, _ng, _pre, _ncols in _local_lookup_expansions:
                            if _k != _fname or _ng != _carg:
                                continue
                            try:
                                _oldidx = int(_args[2].strip())
                                _pp = _pre.split(",")
                                if _fname == "VLOOKUP":
                                    if 1 <= _oldidx <= _ncols:
                                        _chosen = _pp[_oldidx - 1]
                                        _cr, _cc = coordinate_to_tuple(_chosen.replace("$", ""))
                                        _stc = coordinate_to_tuple(_carg.split(":")[0].replace("$", ""))[1]
                                        _newidx = _cc - _stc + 1
                                        if _newidx != _oldidx:
                                            _args[2] = str(_newidx)
                                            _changed = True
                                else:
                                    _nrows = len(_pp) // _ncols if _ncols else 0
                                    if 1 <= _oldidx <= _nrows:
                                        _chosen = _pp[(_oldidx - 1) * _ncols]
                                        _cr, _cc = coordinate_to_tuple(_chosen.replace("$", ""))
                                        _strr = coordinate_to_tuple(_carg.split(":")[0].replace("$", ""))[0]
                                        _newidx = _cr - _strr + 1
                                        if _newidx != _oldidx:
                                            _args[2] = str(_newidx)
                                            _changed = True
                            except Exception:  # noqa: BLE001
                                pass
                            break
                    if _changed:
                        _out.append(_txt[_m.start():_m.end()] + ",".join(_args) + ")")
                    else:
                        _out.append(_txt[_m.start():_j])
                    _pos = _j
                return "".join(_out)

            _ltext = _fix_local_lookup_scan(_ltext)
            for _i, _sv in enumerate(_lmasked):
                _ltext = _ltext.replace("\x03" + str(_i) + "\x03", _sv)
            result = _ltext

        def _rewrite_countif_calls(text):
            """把因范围拆分产生的多参数 COUNTIF 改成等价的多个 COUNTIF 相加。"""
            out = []
            pos = 0
            n = len(text)
            pat = re.compile(r"(?i)COUNTIF\(")
            while pos < n:
                m = pat.search(text, pos)
                if not m:
                    out.append(text[pos:])
                    break
                out.append(text[pos:m.start()])
                j = m.end()
                depth = 1
                quote = None
                while j < n and depth:
                    ch = text[j]
                    if quote:
                        if ch == '"':
                            if j + 1 < n and text[j + 1] == '"':
                                j += 1
                            else:
                                quote = None
                    elif ch == '"':
                        quote = ch
                    elif ch == "(":
                        depth += 1
                    elif ch == ")":
                        depth -= 1
                    j += 1
                if depth:
                    out.append(text[m.start():])
                    break
                inner = text[m.end():j - 1]
                args = _split_args(inner)
                if (
                    len(args) > 2
                    and all(
                        re.match(r"^\$?[A-Za-z]{1,3}\$?[0-9]+$", x.strip())
                        for x in args[:-1]
                    )
                ):
                    crit = args[-1]
                    _joined = "+".join(
                        f"COUNTIF({x.strip()},{crit})" for x in args[:-1]
                    )
                    # 只有 COUNTIF 调用本身就等于整条公式时才不加括号；
                    # 前面或后面有乘除等运算符时必须加括号，保证作用在总和上。
                    _whole = (m.start() == 1 and text[j:].strip() == "")
                    out.append(_joined if _whole else "(" + _joined + ")")
                else:
                    out.append(text[m.start():j])
                pos = j
            return "".join(out)

        if "COUNTIF(" in result.upper():
            _q = []

            def _mask_q(mm):
                _q.append(mm.group(0))
                return "\x01" + str(len(_q) - 1) + "\x01"

            _mres = re.sub(r'"(?:[^"]|"")*"', _mask_q, result)
            _mres = _rewrite_countif_calls(_mres)
            for _qi, _qs in enumerate(_q):
                _mres = _mres.replace("\x01" + str(_qi) + "\x01", _qs)
            result = _mres
        return result

    @staticmethod
    def _translate_sheet_formula_references(
        formula: str, sheet_name: str, col_map=None, row_map=None,
        deleted_rows=None, deleted_cols=None, collapse_vertical: bool = False,
    ) -> str:
        """改写指定工作表中公式的跨表引用（只处理 ref! 的坐标）。"""
        if not isinstance(formula, str) or "!" not in formula:
            return formula
        import re

        from openpyxl.formula.tokenizer import Tokenizer
        from openpyxl.utils import get_column_letter, column_index_from_string
        from openpyxl.utils.cell import coordinate_to_tuple

        _had_equals = formula.startswith("=")
        _src = formula if _had_equals else "=" + formula
        try:
            tokenizer = Tokenizer(_src)
        except Exception:  # noqa: BLE001
            return formula
        out = []

        def _norm(_p):
            _p = _p.strip()
            if _p.startswith("'") and _p.endswith("'"):
                _p = _p[1:-1].replace("''", "'")
            return _p

        def _collapse_vertical(_mapped):
            """同列拆开的引用可安全扩展为连续竖向区域（允许插入行策略，保留 $）。"""
            _parts = _mapped.split(",")
            if len(_parts) < 2:
                return _mapped
            _parsed = []
            for _part in _parts:
                _m = re.match(r"^(\$?)([A-Za-z]{1,3})(\$?)(\d+)$", _part.strip())
                if not _m:
                    return _mapped
                _parsed.append(_m)
            _rcmap = {
                (int(_m.group(4)), column_index_from_string(_m.group(2))): _m
                for _m in _parsed
            }
            _rset = {r for r, _c in _rcmap}
            _cset = {c for _r, c in _rcmap}
            if len(_rcmap) == len(_rset) * len(_cset):
                _tl = _rcmap.get((min(_rset), min(_cset)))
                _br = _rcmap.get((max(_rset), max(_cset)))
                if _tl is not None and _br is not None:
                    return (
                        f"{_tl.group(1)}{_tl.group(2)}{_tl.group(3)}{_tl.group(4)}:"
                        f"{_br.group(1)}{_br.group(2)}{_br.group(3)}{_br.group(4)}"
                    )
            if len({_m.group(2).upper() for _m in _parsed}) == 1:
                _lo = min(_parsed, key=lambda _m: int(_m.group(4)))
                _hi = max(_parsed, key=lambda _m: int(_m.group(4)))
                return (
                    f"{_lo.group(1)}{_lo.group(2)}{_lo.group(3)}{_lo.group(4)}:"
                    f"{_hi.group(1)}{_hi.group(2)}{_hi.group(3)}{_hi.group(4)}"
                )
            if len({int(_m.group(4)) for _m in _parsed}) == 1:
                _lo = min(_parsed, key=lambda _m: column_index_from_string(_m.group(2)))
                _hi = max(_parsed, key=lambda _m: column_index_from_string(_m.group(2)))
                return (
                    f"{_lo.group(1)}{_lo.group(2)}{_lo.group(3)}{_lo.group(4)}:"
                    f"{_hi.group(1)}{_hi.group(2)}{_hi.group(3)}{_hi.group(4)}"
                )
            return _mapped

        def _split_top_args(_s):
            _args = []
            _start = 0
            _depth = 0
            _quote = None
            _i = 0
            while _i < len(_s):
                _ch = _s[_i]
                if _quote:
                    if _ch == _quote:
                        if _i + 1 < len(_s) and _s[_i + 1] == _quote:
                            _i += 1
                        else:
                            _quote = None
                elif _ch in ('"', "'"):
                    _quote = _ch
                elif _ch == "(":
                    _depth += 1
                elif _ch == ")":
                    _depth -= 1
                elif _ch == "," and _depth == 0:
                    _args.append(_s[_start:_i])
                    _start = _i + 1
                _i += 1
            _args.append(_s[_start:])
            return _args

        _changed = False
        _index_expansions = []
        _func_stack = []
        _nested_countif = False
        _probe_stack = []
        for _tk in tokenizer.items:
            if _tk.type == "FUNC" and _tk.subtype == "OPEN":
                _nm0 = _tk.value.strip()
                if _nm0.endswith("("):
                    _nm0 = _nm0[:-1].strip().upper()
                    if _nm0 == "COUNTIF" and "COUNTIF" in _probe_stack:
                        _nested_countif = True
                    _probe_stack.append(_nm0)
            elif _tk.type == "FUNC" and _tk.subtype == "CLOSE" and _probe_stack:
                _probe_stack.pop()

        for token in tokenizer.items:
            value = token.value
            if token.type == "FUNC" and token.subtype == "OPEN":
                _nm = value.strip()
                if _nm.endswith("("):
                    _func_stack.append(_nm[:-1].strip().upper())
            _func = _func_stack[-1] if _func_stack else ""
            _fn = _func.rsplit(".", 1)[-1]
            if token.type == "OPERAND" and token.subtype == "RANGE" and "!" in value:
                _segs = value.split(":")
                if len(_segs) == 2 and "!" in _segs[0] and "!" in _segs[1]:
                    _p1, _r1 = _segs[0].rsplit("!", 1)
                    _p2, _r2 = _segs[1].rsplit("!", 1)
                    if (_norm(_p1).casefold() == sheet_name.casefold()
                            and _norm(_p2).casefold() == sheet_name.casefold()):
                        _mapped = ExcelMerger._translate_formula_references(
                            "=" + _r1 + ":" + _r2, col_map, row_map,
                            deleted_rows=deleted_rows, deleted_cols=deleted_cols,
                        )[1:]
                        _pre_collapse = _mapped
                        if (collapse_vertical or _fn in ("ROWS", "COLUMNS", "INDEX", "COUNTIFS", "SUMIFS", "AVERAGEIFS", "MINIFS", "MAXIFS", "SUMIF", "AVERAGEIF", "MATCH", "VLOOKUP", "HLOOKUP", "IFERROR", "LARGE", "SMALL", "RANK", "CORREL", "SUMPRODUCT", "MEDIAN") or (_fn == "COUNTIF" and _nested_countif)):
                            _mapped = _collapse_vertical(_mapped)
                        if _fn in ("INDEX", "VLOOKUP", "HLOOKUP") and "," in _pre_collapse and "," not in _mapped:
                            try:
                                _nc1 = coordinate_to_tuple(_r1.replace("$", ""))[1]
                                _nc2 = coordinate_to_tuple(_r2.replace("$", ""))[1]
                                _index_expansions.append((_p1 + "!" + _mapped, _pre_collapse, abs(_nc2 - _nc1) + 1))
                            except Exception:
                                pass
                        value = ",".join(_p1 + "!" + _x for _x in _mapped.split(","))
                else:
                    prefix, ref = value.rsplit("!", 1)
                    if _norm(prefix).casefold() == sheet_name.casefold():
                        _mapped = ExcelMerger._translate_formula_references(
                            "=" + ref, col_map, row_map,
                            deleted_rows=deleted_rows, deleted_cols=deleted_cols,
                        )[1:]
                        _pre_collapse = _mapped
                        if (collapse_vertical or _fn in ("ROWS", "COLUMNS", "INDEX", "COUNTIFS", "SUMIFS", "AVERAGEIFS", "MINIFS", "MAXIFS", "SUMIF", "AVERAGEIF", "MATCH", "VLOOKUP", "HLOOKUP", "IFERROR", "LARGE", "SMALL", "RANK", "CORREL", "SUMPRODUCT", "MEDIAN") or (_fn == "COUNTIF" and _nested_countif)):
                            _mapped = _collapse_vertical(_mapped)
                        if _fn in ("INDEX", "VLOOKUP", "HLOOKUP") and "," in _pre_collapse and "," not in _mapped:
                            try:
                                _rp = ref.split(":")
                                if len(_rp) == 2:
                                    _nc1 = coordinate_to_tuple(_rp[0].replace("$", ""))[1]
                                    _nc2 = coordinate_to_tuple(_rp[1].replace("$", ""))[1]
                                    _index_expansions.append((prefix + "!" + _mapped, _pre_collapse, abs(_nc2 - _nc1) + 1))
                            except Exception:
                                pass
                        # 范围被拆成多项时每一项都要带表名，否则第二项变成
                        # 本表引用（如 Details!B2,B4 会错读汇总页的 B4）
                        value = ",".join(prefix + "!" + _x for _x in _mapped.split(","))
            if value != token.value:
                _changed = True
            out.append(value)
            if token.type == "FUNC" and token.subtype == "CLOSE" and _func_stack:
                _func_stack.pop()
        result = "=" + "".join(out)

        if not _changed:
            return formula

        # 范围扩展后，按原索引对应的原始单元格重定位 INDEX 的数值位置参数
        if _index_expansions:
            _imask_strings = []

            def _imask(_m):
                _imask_strings.append(_m.group(0))
                return "\x02" + str(len(_imask_strings) - 1) + "\x02"

            _iscan = re.sub(r'"(?:[^"]|"")*"', _imask, result)

            def _eval_num(_expr):
                _e = _expr.strip()
                if not _e or not re.fullmatch(r"[0-9\s+\-*/().]+", _e):
                    return None
                try:
                    _v = eval(_e, {"__builtins__": {}}, {})
                    if isinstance(_v, (int, float)) and int(_v) == _v:
                        return int(_v)
                except Exception:  # noqa: BLE001
                    return None
                return None

            def _fix_index_scan(_txt):
                _out = []
                _pos = 0
                _pat = re.compile(r"(?i)INDEX\(")
                while _pos < len(_txt):
                    _m = _pat.search(_txt, _pos)
                    if not _m:
                        _out.append(_txt[_pos:])
                        break
                    _out.append(_txt[_pos:_m.start()])
                    _j = _m.end()
                    _depth = 1
                    _quote = None
                    while _j < len(_txt) and _depth:
                        _ch = _txt[_j]
                        if _quote:
                            if _ch == _quote:
                                if _j + 1 < len(_txt) and _txt[_j + 1] == _quote:
                                    _j += 1
                                else:
                                    _quote = None
                        elif _ch in ('"', "'"):
                            _quote = _ch
                        elif _ch == "(":
                            _depth += 1
                        elif _ch == ")":
                            _depth -= 1
                        _j += 1
                    if _depth:
                        _out.append(_txt[_m.start():])
                        break
                    _inner = _txt[_m.end():_j - 1]
                    _args = _split_top_args(_inner)
                    _replaced = False
                    _replace_with = None
                    if len(_args) == 3:
                        for _carg, _pre, _orig_ncols in _index_expansions:
                            if _args[0].strip() != _carg:
                                continue
                            try:
                                _pp = _pre.split(",")
                                _ncols0 = int(_orig_ncols)
                                if _ncols0 <= 0 or len(_pp) % _ncols0:
                                    break
                                _nrows0 = len(_pp) // _ncols0
                                _cn = _eval_num(_args[2])
                                _rn = _eval_num(_args[1])
                                if (_cn is None and _nrows0 == 1 and _rn == 1
                                        and len(_pp) == _ncols0):
                                    # 动态列号无法保证原序时，保留“原字段集合”
                                    # 的显式选择：CHOOSE(原选择器, 原第1项, 原第2项...)
                                    _pref = _carg.rsplit("!", 1)[0] + "!" if "!" in _carg else ""
                                    _choices = ",".join(_pref + _x for _x in _pp)
                                    _replace_with = f"CHOOSE({_args[2].strip()},{_choices})"
                                _chosen = None
                                if _nrows0 == 1 and _cn is not None and 1 <= _cn <= len(_pp):
                                    _chosen = _pp[_cn - 1]
                                elif (_rn is not None and _cn is not None
                                      and 1 <= _rn <= _nrows0 and 1 <= _cn <= _ncols0):
                                    _chosen = _pp[(_rn - 1) * _ncols0 + (_cn - 1)]
                                if _chosen is not None:
                                    _cr, _cc = coordinate_to_tuple(_chosen.replace("$", ""))
                                    _start = coordinate_to_tuple(
                                        _carg.split("!")[-1].split(":")[0].replace("$", "")
                                    )
                                    _nr = _cr - _start[0] + 1
                                    _nc = _cc - _start[1] + 1
                                    if _rn is not None and _nr != _rn:
                                        _args[1] = str(_nr)
                                        _replaced = True
                                    if _cn is not None and _nc != _cn:
                                        _args[2] = str(_nc)
                                        _replaced = True
                            except Exception:  # noqa: BLE001
                                pass
                            break
                    if _replace_with is not None:
                        _out.append(_replace_with)
                    elif _replaced:
                        _out.append(_txt[_m.start():_m.end()] + ",".join(_args) + ")")
                    else:
                        _out.append(_txt[_m.start():_j])
                    _pos = _j
                return "".join(_out)

            _iscan = _fix_index_scan(_iscan)

            def _fix_lookup_scan(_txt):
                _out = []
                _pos = 0
                _pat = re.compile(r"(?i)(VLOOKUP|HLOOKUP)\(")
                while _pos < len(_txt):
                    _m = _pat.search(_txt, _pos)
                    if not _m:
                        _out.append(_txt[_pos:])
                        break
                    _out.append(_txt[_pos:_m.start()])
                    _j = _m.end()
                    _depth = 1
                    _quote = None
                    while _j < len(_txt) and _depth:
                        _ch = _txt[_j]
                        if _quote:
                            if _ch == _quote:
                                if _j + 1 < len(_txt) and _txt[_j + 1] == _quote:
                                    _j += 1
                                else:
                                    _quote = None
                        elif _ch in ('"', "'"):
                            _quote = _ch
                        elif _ch == "(":
                            _depth += 1
                        elif _ch == ")":
                            _depth -= 1
                        _j += 1
                    if _depth:
                        _out.append(_txt[_m.start():])
                        break
                    _args = _split_top_args(_txt[_m.end():_j - 1])
                    _repl = False
                    if len(_args) >= 3 and _m.group(1).upper() in ("VLOOKUP", "HLOOKUP"):
                        _carg = _args[1].strip()
                        for _ecarg, _pre, _orig_ncols in _index_expansions:
                            if _carg != _ecarg:
                                continue
                            try:
                                _ncols0 = int(_orig_ncols)
                                _cn = _eval_num(_args[2])
                                if _m.group(1).upper() == "VLOOKUP":
                                    if _cn is not None and _ncols0 > 0 and 1 <= _cn <= _ncols0:
                                        _chosen = _pre.split(",")[_cn - 1]
                                        _cr, _cc = coordinate_to_tuple(_chosen.replace("$", ""))
                                        _start = coordinate_to_tuple(
                                            _carg.split("!")[-1].split(":")[0].replace("$", "")
                                        )
                                        _newcn = _cc - _start[1] + 1
                                        if _newcn != _cn:
                                            _args[2] = str(_newcn)
                                            _repl = True
                                else:  # HLOOKUP: row index
                                    _pp = _pre.split(",")
                                    if _ncols0 > 0 and len(_pp) % _ncols0 == 0:
                                        _nrows0 = len(_pp) // _ncols0
                                        if _cn is not None and 1 <= _cn <= _nrows0:
                                            _chosen = _pp[(_cn - 1) * _ncols0]
                                            _cr, _cc = coordinate_to_tuple(_chosen.replace("$", ""))
                                            _start = coordinate_to_tuple(
                                                _carg.split("!")[-1].split(":")[0].replace("$", "")
                                            )
                                            _newrn = _cr - _start[0] + 1
                                            if _newrn != _cn:
                                                _args[2] = str(_newrn)
                                                _repl = True
                            except Exception:  # noqa: BLE001
                                pass
                            break
                    if _repl:
                        _out.append(_txt[_m.start():_m.end()] + ",".join(_args) + ")")
                    else:
                        _out.append(_txt[_m.start():_j])
                    _pos = _j
                return "".join(_out)

            _iscan = _fix_lookup_scan(_iscan)
            for _i, _sv in enumerate(_imask_strings):
                _iscan = _iscan.replace("\x02" + str(_i) + "\x02", _sv)
            result = _iscan

        # 带表名的 COUNTIF 被拆开后同样多参数：按顶层实参拆分（识别引号/嵌套）改成合法 COUNTIF 相加
        if "COUNTIF(" in result.upper():
            _masked_strings = []

            def _mask_str(_m):
                _masked_strings.append(_m.group(0))
                return "\x01" + str(len(_masked_strings) - 1) + "\x01"

            _scan = re.sub(r'"(?:[^"]|"")*"', _mask_str, result)
            _scan_orig = _scan

            def _rewrite(_txt):
                _out = []
                _pos = 0
                _pat = re.compile(r"(?i)COUNTIF\(")
                while _pos < len(_txt):
                    _m = _pat.search(_txt, _pos)
                    if not _m:
                        _out.append(_txt[_pos:])
                        break
                    _out.append(_txt[_pos:_m.start()])
                    _j = _m.end()
                    _depth = 1
                    _quote = None
                    while _j < len(_txt) and _depth:
                        _ch = _txt[_j]
                        if _quote:
                            if _ch == _quote:
                                if _j + 1 < len(_txt) and _txt[_j + 1] == _quote:
                                    _j += 1
                                else:
                                    _quote = None
                        elif _ch in ('"', "'"):
                            _quote = _ch
                        elif _ch == "(":
                            _depth += 1
                        elif _ch == ")":
                            _depth -= 1
                        _j += 1
                    if _depth:
                        _out.append(_txt[_m.start():])
                        break
                    _inner = _txt[_m.end():_j - 1]
                    _args = _split_top_args(_inner)
                    _ok = len(_args) > 2 and all(
                        re.match(r"^(?:.+!)?\$?[A-Za-z]{1,3}\$?[0-9]+$", _x.strip())
                        for _x in _args[:-1]
                    )
                    if _ok:
                        _crit = _args[-1]
                        _joined = "+".join(
                            f"COUNTIF({_x.strip()},{_crit})" for _x in _args[:-1]
                        )
                        _whole = (_m.start() == 1 and _txt[_j:].strip() == "")
                        _out.append(_joined if _whole else "(" + _joined + ")")
                    else:
                        _out.append(_txt[_m.start():_j])
                    _pos = _j
                return "".join(_out)

            _scan = _rewrite(_scan)
            for _qi, _qs in enumerate(_masked_strings):
                _scan = _scan.replace("\x01" + str(_qi) + "\x01", _qs)
            result = _scan
        return result if _had_equals else result[1:]

    @staticmethod
    def _formula_text(cell) -> Optional[str]:
        value = cell.value
        if isinstance(value, str) and value.startswith("="):
            return value
        text = getattr(value, "text", None)
        if isinstance(text, str) and text.startswith("="):
            return text
        return None

    @staticmethod
    def _snapshot_formula_texts(sheet_data: SheetData) -> dict:
        """记录当前工作表中真实公式格的对象 id -> 原公式文本。"""
        snap = {}
        for _r, _c, cell in ExcelLoader._iter_cells(sheet_data.worksheet):
            if ExcelLoader._is_formula_cell(cell):
                text = ExcelMerger._formula_text(cell)
                if text is not None:
                    snap[id(cell)] = text
        return snap

    @staticmethod
    def _rewrite_merged_formulas(
        target: SheetData,
        aligned_rows,
        aligned_cols,
        target_col_map: dict,
        src_is_right: bool,
        orig_formulas: dict,
        src_row_map: Optional[dict] = None,
        tgt_row_map: Optional[dict] = None,
        source_written_ids: Optional[set] = None,
    ) -> None:
        """合并完成后，用最终布局映射统一改写所有公式。

        - 目标原有公式：按 target 原坐标 -> 最终坐标 改写
        - 从源复制的公式：按 source 原坐标 -> 最终 target 坐标 改写
        """
        from openpyxl.worksheet.formula import ArrayFormula

        src_col_map = {}
        tgt_col_map = {}
        for i, cp in enumerate(aligned_cols):
            sc, tc = (cp.right_col, cp.left_col) if src_is_right else (cp.left_col, cp.right_col)
            if sc is not None:
                src_col_map[sc] = target_col_map[i]
            if tc is not None:
                tgt_col_map[tc] = target_col_map[i]
        if src_row_map is None or tgt_row_map is None:
            src_row_map = {}
            tgt_row_map = {}
            for i, pair in enumerate(aligned_rows):
                sr, tr = (pair.right_row, pair.left_row) if src_is_right else (pair.left_row, pair.right_row)
                if sr is not None:
                    src_row_map[sr] = i
                if tr is not None:
                    tgt_row_map[tr] = i
        _src_ident = (
            all(k == v for k, v in src_col_map.items())
            and all(k == v for k, v in src_row_map.items())
        )
        _tgt_ident = (
            all(k == v for k, v in tgt_col_map.items())
            and all(k == v for k, v in tgt_row_map.items())
        )
        for _r, _c, cell in ExcelLoader._iter_cells(target.worksheet):
            if not ExcelLoader._is_formula_cell(cell):
                continue
            text = ExcelMerger._formula_text(cell)
            if text is None:
                continue
            cid = id(cell)
            if source_written_ids and cid in source_written_ids:
                # 明确记录过的源公式格：即使文本恰好与旧目标公式相同，
                # 也必须按源坐标体系映射
                c_map, r_map = src_col_map, src_row_map
            elif cid in orig_formulas and orig_formulas[cid] == text:
                c_map, r_map = tgt_col_map, tgt_row_map
            else:
                c_map, r_map = src_col_map, src_row_map
            _identity = (
                (c_map is src_col_map and _src_ident)
                or (c_map is tgt_col_map and _tgt_ident)
            )
            new = text if _identity else ExcelMerger._translate_formula_references(
                text, c_map, r_map
            )
            if "!" in new:
                new = ExcelMerger._translate_sheet_formula_references(
                    new, target.worksheet.title, c_map, r_map
                )
            value_obj = cell.value
            from openpyxl.worksheet.formula import ArrayFormula
            if isinstance(value_obj, ArrayFormula):
                # 数组公式必须保留对象、范围与数组语义；ref 同样要跟随布局
                ref_text = "=" + str(value_obj.ref).lstrip("=")
                new_ref = ExcelMerger._translate_formula_references(
                    ref_text, c_map, r_map
                )[1:]
                if new != text or new_ref != value_obj.ref:
                    cell.value = ArrayFormula(ref=new_ref, text=new)
            elif new != text:
                cell.value = new

        # 其他工作表引用被修改表的公式也要跟随列/行映射
        wb = target.worksheet.parent
        if wb is not None:
            title = target.worksheet.title
            for ws in wb.worksheets:
                if ws is target.worksheet:
                    continue
                for _rr, _cc, cell in ExcelLoader._iter_cells(ws):
                    if not ExcelLoader._is_formula_cell(cell):
                        continue
                    text = ExcelMerger._formula_text(cell)
                    if text is None or "!" not in text:
                        continue
                    new = ExcelMerger._translate_sheet_formula_references(
                        text, title, tgt_col_map, tgt_row_map
                    )
                    if new != text:
                        _v = cell.value
                        if isinstance(_v, ArrayFormula):
                            cell.value = ArrayFormula(ref=_v.ref, text=new)
                        else:
                            cell.value = new
            ExcelMerger._translate_workbook_dependencies(
                wb, title, tgt_col_map, tgt_row_map
            )

    @staticmethod
    def _translate_workbook_dependencies(
        wb, title, col_map=None, row_map=None,
        deleted_rows=None, deleted_cols=None,
    ) -> None:
        """同步工作簿定义名称与数据验证的工作表引用。"""
        for _dn in list(wb.defined_names.values()):
            _at = getattr(_dn, "attr_text", None)
            if isinstance(_at, str) and "!" in _at:
                _nat = ExcelMerger._translate_sheet_formula_references(
                    _at, title, col_map, row_map,
                    deleted_rows=deleted_rows, deleted_cols=deleted_cols,
                    collapse_vertical=True,
                )
                if _nat != _at:
                    _dn.attr_text = _nat
        for _ws in wb.worksheets:
            for _dn in list(getattr(_ws, "defined_names", {}).values()):
                _at = getattr(_dn, "attr_text", None)
                if isinstance(_at, str) and "!" in _at:
                    _nat = ExcelMerger._translate_sheet_formula_references(
                        _at, title, col_map, row_map,
                        deleted_rows=deleted_rows, deleted_cols=deleted_cols,
                        collapse_vertical=True,
                    )
                    if _nat != _at:
                        _dn.attr_text = _nat
            for _dv in getattr(getattr(_ws, "data_validations", None), "dataValidation", []):
                for _attr in ("formula1", "formula2"):
                    _val = getattr(_dv, _attr, None)
                    if not isinstance(_val, str) or not _val:
                        continue
                    if "!" in _val:
                        _nv = ExcelMerger._translate_sheet_formula_references(
                            _val, title, col_map, row_map,
                            deleted_rows=deleted_rows, deleted_cols=deleted_cols,
                            collapse_vertical=True,
                        )
                    elif _ws.title == title:
                        # 本表未限定验证公式也要跟随行列映射；其他工作表的
                        # 本地引用是各自坐标，不能动。
                        _srcv = _val if _val.startswith("=") else "=" + _val
                        _nv = ExcelMerger._translate_formula_references(
                            _srcv, col_map, row_map,
                            deleted_rows=deleted_rows, deleted_cols=deleted_cols,
                        )
                        if not _val.startswith("="):
                            _nv = _nv[1:]
                    else:
                        continue
                    if _nv != _val:
                        setattr(_dv, _attr, _nv)

    @staticmethod
    def _restore_source_merges(source, target, row_map, col_map,
                              restrict_new_rows=None, restrict_new_cols=None) -> None:
        """所有行列插入完成后，按最终映射一次性重建源侧合并区。"""
        for min_r, min_c, max_r, max_c in source.merged_ranges:
            mapped_rows = [row_map.get(r - 1) for r in range(min_r, max_r + 1)]
            mapped_cols = [col_map.get(c - 1) for c in range(min_c, max_c + 1)]
            if any(x is None for x in mapped_rows) or any(x is None for x in mapped_cols):
                continue
            if any(b != a + 1 for a, b in zip(mapped_rows, mapped_rows[1:])):
                continue
            if any(b != a + 1 for a, b in zip(mapped_cols, mapped_cols[1:])):
                continue
            if mapped_rows[0] != min(mapped_rows) or mapped_cols[0] != min(mapped_cols):
                continue
            if restrict_new_rows is not None or restrict_new_cols is not None:
                _touched = (
                    (restrict_new_rows and any(r in restrict_new_rows for r in mapped_rows))
                    or (restrict_new_cols and any(c in restrict_new_cols for c in mapped_cols))
                )
                if not _touched:
                    continue
            nr1, nr2 = mapped_rows[0] + 1, mapped_rows[-1] + 1
            nc1, nc2 = mapped_cols[0] + 1, mapped_cols[-1] + 1
            _overlap = False
            for _mr in list(target.worksheet.merged_cells.ranges):
                if not (_mr.max_row < nr1 or _mr.min_row > nr2
                        or _mr.max_col < nc1 or _mr.min_col > nc2):
                    _overlap = True
                    break
            if _overlap:
                continue
            conflict = False
            for rr in range(nr1, nr2 + 1):
                for cc in range(nc1, nc2 + 1):
                    if rr == nr1 and cc == nc1:
                        continue
                    cell = target.worksheet.cell(row=rr, column=cc)
                    if (cell.value not in (None, "") or cell.comment is not None
                            or cell.number_format not in ("General",)
                            or (cell.fill is not None
                                and getattr(cell.fill, "fill_type", None) not in (None, "none"))):
                        conflict = True
                        break
                if conflict:
                    break
            if conflict:
                continue
            try:
                target.worksheet.merge_cells(
                    start_row=nr1, start_column=nc1, end_row=nr2, end_column=nc2
                )
            except Exception:  # noqa: BLE001
                continue

    @staticmethod
    def _shift_insert_metadata(ws, axis: str, insert_index: int) -> None:
        """插入行/列后，迁移 openpyxl 不会自动移动的工作表级对象范围。"""
        from openpyxl.formatting.formatting import ConditionalFormattingList
        from openpyxl.utils import get_column_letter, column_index_from_string
        from openpyxl.worksheet.cell_range import CellRange

        _maxc = ws.max_column + 8
        _maxr = ws.max_row + 8
        col_map = (
            {i: (i if i < insert_index - 1 else i + 1) for i in range(_maxc)}
            if axis == "col" else None
        )
        row_map = (
            {i: (i if i < insert_index - 1 else i + 1) for i in range(_maxr)}
            if axis == "row" else None
        )

        def _shift_sqref(text):
            _res = []
            for _part in str(text).split():
                _cr = CellRange(_part)
                if axis == "col":
                    if _cr.min_col >= insert_index:
                        _cr.shift(col_shift=1)
                    elif _cr.max_col >= insert_index:
                        _cr.max_col += 1
                else:
                    if _cr.min_row >= insert_index:
                        _cr.shift(row_shift=1)
                    elif _cr.max_row >= insert_index:
                        _cr.max_row += 1
                _res.append(_cr.coord)
            return " ".join(_res)

        def _shift_formula(text):
            if not isinstance(text, str) or not text:
                return text
            _had = text.startswith("=")
            _src = text if _had else "=" + text
            _new = ExcelMerger._translate_formula_references(_src, col_map, row_map)
            _new = ExcelMerger._translate_sheet_formula_references(
                _new, ws.title, col_map, row_map
            )
            return _new if _had else _new[1:]

        # 数据验证：仅移动应用范围；公式由后续统一的
        # _translate_workbook_dependencies 只翻一次，避免重复平移
        for _dv in getattr(getattr(ws, "data_validations", None), "dataValidation", []):
            if _dv.sqref is not None:
                _dv.sqref = _shift_sqref(_dv.sqref)

        # 条件格式：重建列表，避免修改 sqref 破坏 dict key
        _old_cf = list(ws.conditional_formatting)
        if _old_cf:
            _new_cf = ConditionalFormattingList()
            for _cf in _old_cf:
                _nsq = _shift_sqref(_cf.sqref)
                for _rule in _cf.rules:
                    if getattr(_rule, "formula", None):
                        _rule.formula = [_shift_formula(f) for f in _rule.formula]
                    _new_cf.add(_nsq, _rule)
            ws.conditional_formatting = _new_cf

        if getattr(ws, "auto_filter", None) is not None and ws.auto_filter.ref:
            ws.auto_filter.ref = _shift_sqref(ws.auto_filter.ref)

        # Excel 表：ref 与 tableColumns 同步（表头改名/插列）
        for _tbl in list(getattr(ws, "tables", {}).values()):
            _old_ref = _tbl.ref
            _new_ref = _shift_sqref(_old_ref)
            if _new_ref != _old_ref:
                _tbl.ref = _new_ref
                try:
                    if getattr(_tbl, "autoFilter", None) is not None:
                        _tbl.autoFilter.ref = _new_ref
                except Exception:  # noqa: BLE001
                    pass
                from openpyxl.utils.cell import range_boundaries
                _c1, _r1, _c2, _r2 = range_boundaries(_new_ref)
                try:
                    from openpyxl.worksheet.table import TableColumn
                    _names = []
                    for _ci in range(_c1, _c2 + 1):
                        _names.append(str(ws.cell(row=_r1, column=_ci).value or ""))
                    _tbl.tableColumns = [
                        TableColumn(id=_i + 1, name=_nm) for _i, _nm in enumerate(_names)
                    ]
                except Exception:  # noqa: BLE001
                    pass

        # 图表引用文本
        _seen = set()

        def _walk_chart(_o):
            if id(_o) in _seen:
                return
            if hasattr(_o, "__dict__"):
                _seen.add(id(_o))
                for _k, _v in list(_o.__dict__.items()):
                    if isinstance(_v, str):
                        if "!" in _v:
                            _nv = _shift_formula(_v)
                            if _nv != _v:
                                try: setattr(_o, _k, _nv)
                                except Exception: pass
                    elif isinstance(_v, list):
                        for _it in _v:
                            _walk_chart(_it)
                    elif hasattr(_v, "__dict__"):
                        _walk_chart(_v)

        for _ch in list(getattr(ws, "_charts", [])):
            _walk_chart(_ch)
        # 其他工作表的图表也可能引用本表（如 Summary 图表取 Details!B2:B3）
        _pwb = getattr(ws, "parent", None)
        if _pwb is not None:
            for _other in _pwb.worksheets:
                if _other is ws:
                    continue
                for _ch in list(getattr(_other, "_charts", [])):
                    _walk_chart(_ch)

        # 行列隐藏/尺寸等属性随插入平移
        if axis == "col":
            _olddims = list(ws.column_dimensions.items())
            ws.column_dimensions.clear()
            for _key, _dim in _olddims:
                try: _idx = column_index_from_string(_key)
                except Exception: continue
                _ni = _idx + 1 if _idx >= insert_index else _idx
                _newletter = get_column_letter(_ni)
                try:
                    _dim.index = _newletter
                    _dim.min = _ni
                    _dim.max = _ni
                except Exception: pass
                ws.column_dimensions[_newletter] = _dim
        else:
            _olddims = list(ws.row_dimensions.items())
            ws.row_dimensions.clear()
            for _key, _dim in _olddims:
                _ni = _key + 1 if _key >= insert_index else _key
                try: _dim.index = _ni
                except Exception: pass
                ws.row_dimensions[_ni] = _dim

        # 单元格超链接的 ref 不会随列插入自动改名
        for _row in ws.iter_rows():
            for _cell in _row:
                if getattr(_cell, "hyperlink", None) is not None:
                    try: _cell.hyperlink.ref = _cell.coordinate
                    except Exception: pass

    @staticmethod
    def _sync_exclusive_columns(
        diff_result: DiffResult,
        source: SheetData,
        target: SheetData,
        src_is_right: bool,
    ) -> dict:
        """把 source 侧独占列插入 target 对应位置（从右往左，避免位置偏移）。

        列值按对齐行复制：same/different 行两侧都有数据，复制 source 列值；
        target 独有行留空。合并前先同步列结构，保证随后插入的行不会因
        两侧列结构不同而错位或丢数据。

        返回 aligned_col 索引 -> 插入后 target 实际列索引(0-based) 的映射。
        列插入会整体右移原列，后续按对齐行插行时必须用这张表，不能直接用
        对齐索引或插入前的列号。
        """
        aligned_cols = diff_result.aligned_cols
        # 初始：每个对齐列在 target 中的实际列号（未插入前）
        target_map = {}
        for idx, cp in enumerate(aligned_cols):
            tgt_col = cp.left_col if src_is_right else cp.right_col
            if tgt_col is not None:
                target_map[idx] = tgt_col
        row_mapping: List[Tuple[int, int]] = [
            (
                (p.right_row if src_is_right else p.left_row),
                (p.left_row if src_is_right else p.right_row),
            )
            for p in diff_result.aligned_rows
            if p.status in ("same", "different")
            and p.left_row is not None
            and p.right_row is not None
        ]
        # 目标侧已见列数前缀表，避免每个插入点重复扫描 O(n²)
        tgt_seen_prefix = []
        seen = 0
        for c in aligned_cols:
            tgt_seen_prefix.append(seen)
            if (c.left_col if src_is_right else c.right_col) is not None:
                seen += 1
        _sim = dict(target_map)
        for aligned_idx in range(len(aligned_cols) - 1, -1, -1):
            cp = aligned_cols[aligned_idx]
            src_col = cp.right_col if src_is_right else cp.left_col
            tgt_col = cp.left_col if src_is_right else cp.right_col
            if src_col is None or tgt_col is not None:
                continue
            _ii = tgt_seen_prefix[aligned_idx]
            for _k in list(_sim):
                if _sim[_k] >= _ii:
                    _sim[_k] += 1
            _sim[aligned_idx] = _ii
        src_col_to_final = {
            (cp.right_col if src_is_right else cp.left_col): _sim[i]
            for i, cp in enumerate(aligned_cols)
            if (cp.right_col if src_is_right else cp.left_col) is not None
            and i in _sim
        }
        for aligned_idx in range(len(aligned_cols) - 1, -1, -1):
            cp = aligned_cols[aligned_idx]
            src_col = cp.right_col if src_is_right else cp.left_col
            tgt_col = cp.left_col if src_is_right else cp.right_col
            if src_col is None or tgt_col is not None:
                continue
            insert_idx = tgt_seen_prefix[aligned_idx]
            ExcelMerger.insert_column_to_other(
                source, src_col, target, insert_idx, 0, row_mapping,
                allow_spanning=True, merge_col_map=src_col_to_final,
                defer_merges=True,
            )
            # 插入使该位置及之后的 target 列整体右移一位，同步修正映射
            for key in list(target_map):
                if target_map[key] >= insert_idx:
                    target_map[key] += 1
            target_map[aligned_idx] = insert_idx
        return target_map

    @staticmethod
    def _plain_block_guard_allowed(target, source) -> bool:
        """保守判断普通单表是否可用区块批量插入/追加。

        仅当没有合并/DV/CF/表/图表/批注/超链接/隐藏与自定样式/公式、
        无预留行及其他表时启用；其余一律走原逐行插入路径。
        """
        _n = len(target.values)
        if _n <= 0:
            return False
        _ws = target.worksheet
        _src_ws = source.worksheet
        if _ws.max_row != _n:
            return False
        if getattr(target, "merged_ranges", None) or getattr(source, "merged_ranges", None):
            return False
        for _w in (_ws, _src_ws):
            if getattr(_w, "tables", {}):
                return False
            if getattr(getattr(_w, "data_validations", None), "dataValidation", []):
                return False
            if list(_w.conditional_formatting):
                return False
            if getattr(_w, "_charts", []) or getattr(_w, "_images", []):
                return False
            if getattr(_w, "auto_filter", None) is not None and _w.auto_filter.ref:
                return False
            if len(_w.row_dimensions) or len(_w.column_dimensions):
                return False
            if getattr(_w, "_hyperlinks", []) or getattr(_w, "_comments", []):
                return False
            if getattr(_w, "defined_names", None):
                return False
            if _w.protection.sheet:
                return False
            if any(getattr(_c, "has_style", False)
                   for _row in _w.iter_rows()
                   for _c in _row):
                return False
            if any(ExcelLoader._is_formula_cell(_c)
                   for _row in _w.iter_rows()
                   for _c in _row):
                return False
        _wb = _ws.parent
        if _wb is not None:
            if len(_wb.worksheets) > 1:
                return False
            if getattr(_wb, "defined_names", None):
                return False
        return True

    @staticmethod
    def _tail_append_block_allowed(target, source, inserts) -> bool:
        if not inserts:
            return False
        _n = len(target.values)
        if _n <= 0 or any(_i != _n for _i, _ in inserts):
            return False
        return ExcelMerger._plain_block_guard_allowed(target, source)

    @staticmethod
    def _plain_block_insert_allowed(target, source, inserts) -> bool:
        if not inserts:
            return False
        _n = len(target.values)
        if _n <= 0 or any(_i < 0 or _i > _n for _i, _ in inserts):
            return False
        return ExcelMerger._plain_block_guard_allowed(target, source)

    @staticmethod
    def merge_right_to_left(
        diff_result: DiffResult, left: SheetData, right: SheetData
    ) -> None:
        """右覆盖：以右侧为准，将右侧与左侧不同的单元格值及样式复制到左侧。

        - "different" 行：按 diff_cells（aligned_col 索引）逐列把右侧单元格复制到左侧。
          使用 aligned_cols 映射到实际列号。
        - "right_only" 行：在左侧对应位置插入新行并复制右侧整行（保持对齐位置，
          而非追加到末尾）。多个插入按从后往前执行，避免位置偏移。
        - "right_only" 列：先插入左侧对应位置（含表头与匹配行数据），再处理
          行插入，确保两侧列结构不同时不错位、不丢数据。
        """
        aligned_cols = diff_result.aligned_cols
        orig_formulas = ExcelMerger._snapshot_formula_texts(left)
        source_formula_ids = set()

        # 1. 覆盖 different 单元格（必须在插列之前，使用原始列索引）
        for pair in diff_result.aligned_rows:
            if pair.status != "different":
                continue
            left_ws_row = pair.left_row + 1
            right_ws_row = pair.right_row + 1
            for aligned_col in pair.diff_cells:
                if aligned_col >= len(aligned_cols):
                    continue
                cp = aligned_cols[aligned_col]
                if cp.status != "same":
                    continue
                src_cell = right.worksheet.cell(
                    row=right_ws_row, column=cp.right_col + 1
                )
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    left.worksheet, left_ws_row, cp.left_col + 1
                )
                cached = ExcelMerger._get_cached(
                    right, pair.right_row, cp.right_col
                )
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)
                if ExcelLoader._is_formula_cell(src_cell):
                    source_formula_ids.add(id(tgt_cell))

        # 2. 右侧独占列插入左侧（右覆盖：以右侧列结构为准）
        target_map = ExcelMerger._sync_exclusive_columns(
            diff_result, right, left, src_is_right=True
        )

        # 3. right_only 行按位置插入（此时左侧每个对齐列都有实际列，
        #    物理列号 = aligned_idx）
        # 单遍累计左侧已见行数，替代对每个插入点重复前缀求和的 O(n²)
        inserts: List[Tuple[int, int]] = []
        seen_left_rows = 0
        for pair in diff_result.aligned_rows:
            if pair.status == "right_only":
                inserts.append((seen_left_rows, pair.right_row))
            if pair.left_row is not None:
                seen_left_rows += 1
        col_mapping = [
            (cp.right_col, target_map[idx])
            for idx, cp in enumerate(aligned_cols)
            if cp.right_col is not None
        ]
        # 同一插入位置的连续新增行要按源行号从大到小插入：后插入的行排在最前，
        # 最终顺序才与源表一致（从小到大插入会把顺序翻转，如 2,3 -> 3,2）。
        _merge_row_map = {
            p.right_row: i for i, p in enumerate(diff_result.aligned_rows)
            if p.right_row is not None
        }
        if ExcelMerger._tail_append_block_allowed(left, right, inserts):
            _tail_sources = sorted(inserts, key=lambda x: _merge_row_map[x[1]])
            _tail_start = len(left.values)
            for _off, (_idx, src_row) in enumerate(_tail_sources):
                ExcelMerger._append_row(
                    right, src_row, left, 0, col_mapping,
                    target_row_idx=_tail_start + _off,
                    defer_merges=True,
                )
        elif ExcelMerger._plain_block_insert_allowed(left, right, inserts):
            # 同一原插入点的连续新增一次 insert_rows(amount=N)，再顺序填格
            _groups = {}
            for _idx, _src in inserts:
                _groups.setdefault(_idx, []).append(_src)
            for _pos in sorted(_groups, reverse=True):
                _block = sorted(_groups[_pos], key=lambda x: _merge_row_map[x])
                left.worksheet.insert_rows(_pos + 1, amount=len(_block))
                for _off, _src in enumerate(_block):
                    ExcelMerger._append_row(
                        right, _src, left, 0, col_mapping,
                        target_row_idx=_pos + _off, defer_merges=True,
                    )
        else:
            for insert_idx, src_row in sorted(
                inserts, key=lambda x: (x[0], x[1]), reverse=True
            ):
                ExcelMerger.insert_row_to_other(
                    right, src_row, left, insert_idx, 0, col_mapping,
                    allow_spanning=True, source_row_map=_merge_row_map,
                    defer_merges=True,
                )
        ExcelMerger._restore_source_merges(
            right, left, _merge_row_map, dict(col_mapping)
        )
        ExcelMerger._rewrite_merged_formulas(
            left, diff_result.aligned_rows, aligned_cols, target_map,
            src_is_right=True, orig_formulas=orig_formulas,
            source_written_ids=source_formula_ids,
        )

    @staticmethod
    def merge_left_to_right(
        diff_result: DiffResult, left: SheetData, right: SheetData
    ) -> None:
        """左覆盖：以左侧为准，镜像右覆盖操作。

        - "different" 行：按 diff_cells（aligned_col 索引）逐列把左侧单元格复制到右侧。
          使用 aligned_cols 映射到实际列号。
        - "left_only" 行：在右侧对应位置插入新行并复制左侧整行（保持对齐位置，
          而非追加到末尾）。多个插入按从后往前执行，避免位置偏移。
        - "left_only" 列：先插入右侧对应位置（含表头与匹配行数据），再处理
          行插入，确保两侧列结构不同时不错位、不丢数据。
        """
        aligned_cols = diff_result.aligned_cols
        orig_formulas = ExcelMerger._snapshot_formula_texts(right)
        source_formula_ids = set()

        # 1. 覆盖 different 单元格（必须在插列之前，使用原始列索引）
        for pair in diff_result.aligned_rows:
            if pair.status != "different":
                continue
            left_ws_row = pair.left_row + 1
            right_ws_row = pair.right_row + 1
            for aligned_col in pair.diff_cells:
                if aligned_col >= len(aligned_cols):
                    continue
                cp = aligned_cols[aligned_col]
                if cp.status != "same":
                    continue
                src_cell = left.worksheet.cell(
                    row=left_ws_row, column=cp.left_col + 1
                )
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    right.worksheet, right_ws_row, cp.right_col + 1
                )
                cached = ExcelMerger._get_cached(
                    left, pair.left_row, cp.left_col
                )
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)
                if ExcelLoader._is_formula_cell(src_cell):
                    source_formula_ids.add(id(tgt_cell))

        # 2. 左侧独占列插入右侧（左覆盖：以左侧列结构为准）
        target_map = ExcelMerger._sync_exclusive_columns(
            diff_result, left, right, src_is_right=False
        )

        # 3. left_only 行按位置插入
        # 单遍累计右侧已见行数，替代 O(n²) 前缀求和
        inserts: List[Tuple[int, int]] = []
        seen_right_rows = 0
        for pair in diff_result.aligned_rows:
            if pair.status == "left_only":
                inserts.append((seen_right_rows, pair.left_row))
            if pair.right_row is not None:
                seen_right_rows += 1
        col_mapping = [
            (cp.left_col, target_map[idx])
            for idx, cp in enumerate(aligned_cols)
            if cp.left_col is not None
        ]
        # 同一插入位置的连续新增行要按源行号从大到小插入（理由同右覆盖）
        ordered_inserts = sorted(
            inserts, key=lambda x: (x[0], x[1]), reverse=True
        )
        # 左覆盖时目标（右）物理行序可能和左侧对齐序完全不同，不能用
        # 对齐序号当最终行号。先按实际插入顺序模拟最终行序，再建映射。
        row_order = list(range(len(right.values)))
        for insert_idx, src_row in ordered_inserts:
            row_order.insert(insert_idx, ("left_only", src_row))
        pos = {item: i for i, item in enumerate(row_order)}
        src_row_map = {}
        tgt_row_map = {}
        for pair in diff_result.aligned_rows:
            if pair.right_row is not None:
                src_row_map[pair.left_row] = pos[pair.right_row]
                tgt_row_map[pair.right_row] = pos[pair.right_row]
        for item, i in pos.items():
            if isinstance(item, tuple):
                src_row_map[item[1]] = i
        if ExcelMerger._tail_append_block_allowed(right, left, inserts):
            _tail_start = len(right.values)
            _tail_sources = sorted(inserts, key=lambda x: src_row_map[x[1]])
            for _off, (_idx, src_row) in enumerate(_tail_sources):
                ExcelMerger._append_row(
                    left, src_row, right, 0, col_mapping,
                    target_row_idx=_tail_start + _off,
                    defer_merges=True,
                )
        elif ExcelMerger._plain_block_insert_allowed(right, left, inserts):
            _groups = {}
            for _idx, _src in inserts:
                _groups.setdefault(_idx, []).append(_src)
            for _pos in sorted(_groups, reverse=True):
                _block = sorted(_groups[_pos], key=lambda x: src_row_map[x])
                right.worksheet.insert_rows(_pos + 1, amount=len(_block))
                for _off, _src in enumerate(_block):
                    ExcelMerger._append_row(
                        left, _src, right, 0, col_mapping,
                        target_row_idx=_pos + _off, defer_merges=True,
                    )
        else:
            for insert_idx, src_row in ordered_inserts:
                ExcelMerger.insert_row_to_other(
                    left, src_row, right, insert_idx, 0, col_mapping,
                    allow_spanning=True, source_row_map=src_row_map,
                    defer_merges=True,
                )
        ExcelMerger._restore_source_merges(
            left, right, src_row_map, dict(col_mapping)
        )
        ExcelMerger._rewrite_merged_formulas(
            right, diff_result.aligned_rows, aligned_cols, target_map,
            src_is_right=False, orig_formulas=orig_formulas,
            src_row_map=src_row_map, tgt_row_map=tgt_row_map,
            source_written_ids=source_formula_ids,
        )

    @staticmethod
    def append_rows(
        diff_result: DiffResult,
        left: SheetData,
        right: SheetData,
        key_cols: Optional[List[int]] = None,
    ) -> None:
        """追加差异行：仅把 status=="right_only" 的行整行追加到左侧末尾。

        - 不处理 "different" 行，保持左侧原值不变。
        - 右侧独占列先同步到左侧（含表头与匹配行数据），追加行不会丢列。
        - key_cols 参数保留以匹配调用方签名，本方法不依赖它。
        """
        aligned_cols = diff_result.aligned_cols
        orig_formulas = ExcelMerger._snapshot_formula_texts(left)
        original_left_rows = left.worksheet.max_row  # 1-based 行号 = 0-based 追加索引
        if (original_left_rows == 1 and left.worksheet["A1"].value is None
                and not any(c.value is not None for row in left.worksheet.iter_rows()
                            for c in row)):
            original_left_rows = 0
        aligned_rows = diff_result.aligned_rows

        # 先同步右侧独占列，再按对齐索引追加整行
        target_map = ExcelMerger._sync_exclusive_columns(
            diff_result, right, left, src_is_right=True
        )
        col_mapping = [
            (cp.right_col, target_map[idx])
            for idx, cp in enumerate(aligned_cols)
            if cp.right_col is not None
        ]
        right_only_index = 0
        right_only_final_rows = {}
        for pair in aligned_rows:
            if pair.status == "right_only":
                right_only_final_rows[pair.right_row] = original_left_rows + right_only_index
                right_only_index += 1
        for pair in aligned_rows:
            if pair.status == "right_only":
                ExcelMerger._append_row(
                    right, pair.right_row, left, 0, col_mapping,
                    target_row_idx=right_only_final_rows[pair.right_row],
                    defer_merges=True,
                )

        src_col_map = {
            cp.right_col: target_map[i]
            for i, cp in enumerate(aligned_cols) if cp.right_col is not None
        }
        tgt_col_map = {
            cp.left_col: target_map[i]
            for i, cp in enumerate(aligned_cols) if cp.left_col is not None
        }
        src_row_map = {}
        for pair in aligned_rows:
            if pair.right_row is None:
                continue
            if pair.status == "right_only":
                src_row_map[pair.right_row] = right_only_final_rows[pair.right_row]
            elif pair.left_row is not None:
                src_row_map[pair.right_row] = pair.left_row
        tgt_row_map = {
            pair.left_row: pair.left_row
            for pair in aligned_rows if pair.left_row is not None
        }
        for _r, _c, cell in ExcelLoader._iter_cells(left.worksheet):
            if not ExcelLoader._is_formula_cell(cell):
                continue
            text = ExcelMerger._formula_text(cell)
            if text is None:
                continue
            cid = id(cell)
            if cid in orig_formulas and orig_formulas[cid] == text:
                _cc, _rr = tgt_col_map, tgt_row_map
            else:
                _cc, _rr = src_col_map, src_row_map
            new = ExcelMerger._translate_formula_references(text, _cc, _rr)
            new = ExcelMerger._translate_sheet_formula_references(
                new, left.worksheet.title, _cc, _rr
            )
            from openpyxl.worksheet.formula import ArrayFormula
            if isinstance(cell.value, ArrayFormula):
                _newref = ExcelMerger._translate_formula_references(
                    "=" + str(cell.value.ref).lstrip("="), _cc, _rr
                )[1:]
                if new != text or _newref != cell.value.ref:
                    cell.value = ArrayFormula(ref=_newref, text=new)
            elif new != text:
                cell.value = new

        wb = left.worksheet.parent
        if wb is not None:
            for ws in wb.worksheets:
                if ws is left.worksheet:
                    continue
                for _r, _c, cell in ExcelLoader._iter_cells(ws):
                    if not ExcelLoader._is_formula_cell(cell):
                        continue
                    text = ExcelMerger._formula_text(cell)
                    if text is None or "!" not in text:
                        continue
                    new = ExcelMerger._translate_sheet_formula_references(
                        text, left.worksheet.title, tgt_col_map, tgt_row_map
                    )
                    if new != text:
                        from openpyxl.worksheet.formula import ArrayFormula
                        if isinstance(cell.value, ArrayFormula):
                            cell.value = ArrayFormula(ref=cell.value.ref, text=new)
                        else:
                            cell.value = new
            ExcelMerger._translate_workbook_dependencies(
                wb, left.worksheet.title, tgt_col_map, tgt_row_map
            )
        new_rows_for_merge = set(right_only_final_rows.values())
        new_cols_for_merge = {
            target_map[i] for i, cp in enumerate(aligned_cols)
            if cp.left_col is None
        }
        ExcelMerger._restore_source_merges(
            right, left, src_row_map, dict(col_mapping),
            restrict_new_rows=new_rows_for_merge,
            restrict_new_cols=new_cols_for_merge,
        )

    @staticmethod
    def copy_row_to_other(
        source: SheetData,
        source_row_idx: int,
        target: SheetData,
        target_row_idx: int,
        max_col: int,
        col_mapping: Optional[List[Tuple[int, int]]] = None,
    ) -> None:
        """把 source 指定行(0-based)整行值与样式复制到 target 指定行(0-based)。

        - col_mapping: 提供 [(src_col_0based, tgt_col_0based), ...] 时按映射复制，
          只复制映射中的列（用于两侧列结构不同时按对齐列复制）。
          不提供时按位置 0..max_col-1 复制（向后兼容）。
        - target_row_idx 必须是已存在的行。
        """
        src_ws_row = source_row_idx + 1
        tgt_ws_row = target_row_idx + 1
        if col_mapping is not None:
            for src_col, tgt_col in col_mapping:
                src_cell = source.worksheet.cell(row=src_ws_row, column=src_col + 1)
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    target.worksheet, tgt_ws_row, tgt_col + 1
                )
                cached = ExcelMerger._get_cached(source, source_row_idx, src_col)
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)
        else:
            for col in range(max_col):
                ws_col = col + 1
                src_cell = source.worksheet.cell(row=src_ws_row, column=ws_col)
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    target.worksheet, tgt_ws_row, ws_col
                )
                cached = ExcelMerger._get_cached(source, source_row_idx, col)
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)

    @staticmethod
    def insert_row_to_other(
        source: SheetData,
        source_row_idx: int,
        target: SheetData,
        target_insert_row_idx: int,
        max_col: int,
        col_mapping: Optional[List[Tuple[int, int]]] = None,
        allow_spanning: bool = False,
        source_row_map: Optional[dict] = None,
        defer_merges: bool = False,
    ) -> int:
        """在 target 指定位置插入新行，并从 source 复制整行值与样式。

        用于把 left_only/right_only 行复制到对侧对应位置（在虚拟空行处新增行）。

        - col_mapping: 提供 [(src_col_0based, tgt_col_0based), ...] 时按映射复制，
          只复制映射中的列（用于两侧列结构不同时按对齐列复制）。
          不提供时按位置 0..max_col-1 复制（向后兼容）。
        - target_insert_row_idx: 0-based，新行插入后位于该索引位置；
          原该位置及之后的行整体后移（openpyxl insert_rows）。
        - 合并单元格重建：仅处理以源行为左上角的合并区域，在 target 中以插入行
          为新 min_row、保持列范围与行跨度不变重建。
        - 返回插入行号(1-based)。
        """
        insert_ws_row = target_insert_row_idx + 1  # 0-based -> 1-based
        if target.worksheet.parent is not None:
            ExcelLoader.invalidate_cached_values(target.worksheet.parent)
        # 先解除合并、插入行，再按调整后的范围重建：不能先 merge 到新位置，
        # 因为 merge_cells 会清空该位置原有的数据（即要后移的邻近行）。
        new_specs = ExcelMerger._adjust_merged_ranges_for_row_insert(
            target.worksheet, insert_ws_row
        )
        ExcelMerger._detach_merged_ranges(target.worksheet)
        target.worksheet.insert_rows(insert_ws_row)
        ExcelMerger._shift_insert_metadata(target.worksheet, "row", insert_ws_row)
        ExcelMerger._rebuild_merged_ranges(target.worksheet, new_specs)

        src_ws_row = source_row_idx + 1
        if col_mapping is not None:
            for src_col, tgt_col in col_mapping:
                src_cell = source.worksheet.cell(row=src_ws_row, column=src_col + 1)
                # 插行落入既有合并区域（合并区被扩展）时，空值不应解除该合并：
                # 否则“插行扩展合并区”会被随后的空单元格复制悄悄拆掉。
                if isinstance(
                    target.worksheet.cell(row=insert_ws_row, column=tgt_col + 1),
                    MergedCell,
                ) and src_cell.value is None:
                    continue
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    target.worksheet, insert_ws_row, tgt_col + 1
                )
                cached = ExcelMerger._get_cached(source, source_row_idx, src_col)
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)
        else:
            for col in range(max_col):
                ws_col = col + 1
                src_cell = source.worksheet.cell(row=src_ws_row, column=ws_col)
                if isinstance(
                    target.worksheet.cell(row=insert_ws_row, column=ws_col),
                    MergedCell,
                ) and src_cell.value is None:
                    continue
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    target.worksheet, insert_ws_row, ws_col
                )
                cached = ExcelMerger._get_cached(source, source_row_idx, col)
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)

        # 重建以源行为左上角的合并区域
        for min_r, min_c, max_r, max_c in ExcelMerger._find_merged_ranges_for_row(
            source, src_ws_row
        ):
            # 只复制了一行：源合并区若向下跨越未选中的行，重建会把目标
            # 相邻记录的值清空。跳过这样的跨选区合并（保留独立原值）。
            if not allow_spanning and max_r > src_ws_row:
                continue
            mapped_cols = ExcelMerger._map_merged_columns(
                min_c, max_c, col_mapping
            )
            if mapped_cols is None:
                # 列序映射后不连续（无法安全表达为单一合并区）：跳过而不是
                # 用源列号硬 merge（会把目标的有效列内容清掉）
                continue
            min_c, max_c = mapped_cols
            if source_row_map is not None:
                _mapped_rows = [source_row_map.get(_r - 1) for _r in range(min_r, max_r + 1)]
                if any(_r is None for _r in _mapped_rows):
                    continue
                if any(b != a + 1 for a, b in zip(_mapped_rows, _mapped_rows[1:])):
                    continue
                if _mapped_rows[0] != min(_mapped_rows):
                    continue
                new_min_row = _mapped_rows[0] + 1
                new_max_row = _mapped_rows[-1] + 1
            else:
                new_min_row = insert_ws_row
                new_max_row = insert_ws_row + (max_r - min_r)
            _conflict = False
            for _rr in range(new_min_row, new_max_row + 1):
                for _cc in range(min_c, max_c + 1):
                    if _rr == new_min_row and _cc == min_c:
                        continue
                    if target.worksheet.cell(row=_rr, column=_cc).value not in (None, ""):
                        _conflict = True
                        break
                if _conflict:
                    break
            if _conflict or defer_merges:
                # 映射后的合并区会清掉目标独有的非空值：保留原值，跳过合并
                continue
            try:
                target.worksheet.merge_cells(
                    start_row=new_min_row,
                    start_column=min_c,
                    end_row=new_max_row,
                    end_column=max_c,
                )
            except Exception:
                # target 已有重叠合并区域时跳过，避免中断整体流程
                continue

        return insert_ws_row

    @staticmethod
    def copy_single_cell(
        source: SheetData,
        source_row_idx: int,
        col_idx: int,
        target: SheetData,
        target_row_idx: int,
        target_col_idx: Optional[int] = None,
    ) -> None:
        """逐项手动合并：把 source 单个单元格(0-based row, 0-based col)值与样式复制到 target 对应位置。

        target_col_idx 省略时与源列相同（等列序场景）；列重排后源、目标列号
        不同，调用方必须分别传入两侧真实列号，不能再共用一个索引。
        """
        if target_col_idx is None:
            target_col_idx = col_idx
        src_cell = source.worksheet.cell(row=source_row_idx + 1, column=col_idx + 1)
        tgt_cell = ExcelMerger._ensure_writable_cell(
            target.worksheet, target_row_idx + 1, target_col_idx + 1
        )
        cached = ExcelMerger._get_cached(source, source_row_idx, col_idx)
        ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
        ExcelLoader.copy_cell_style(src_cell, tgt_cell)

    @staticmethod
    def copy_column_to_other(
        source: SheetData,
        source_col_idx: int,
        target: SheetData,
        target_col_idx: int,
        max_row: int,
        row_mapping: Optional[List[Tuple[int, int]]] = None,
    ) -> None:
        """把 source 指定列(0-based)整列值与样式复制到 target 指定列(0-based)。

        - row_mapping: 提供 [(src_row_0based, tgt_row_0based), ...] 时按映射复制，
          只复制映射中的行（用于两侧行结构不同时按对齐行复制）。
          不提供时按位置 0..max_row-1 复制（向后兼容）。
        - target_col_idx 必须是已存在的列。
        """
        src_ws_col = source_col_idx + 1
        tgt_ws_col = target_col_idx + 1
        if row_mapping is not None:
            for src_row, tgt_row in row_mapping:
                src_cell = source.worksheet.cell(row=src_row + 1, column=src_ws_col)
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    target.worksheet, tgt_row + 1, tgt_ws_col
                )
                cached = ExcelMerger._get_cached(source, src_row, source_col_idx)
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)
        else:
            for row in range(max_row):
                ws_row = row + 1
                src_cell = source.worksheet.cell(row=ws_row, column=src_ws_col)
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    target.worksheet, ws_row, tgt_ws_col
                )
                cached = ExcelMerger._get_cached(source, row, source_col_idx)
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)

    @staticmethod
    def insert_column_to_other(
        source: SheetData,
        source_col_idx: int,
        target: SheetData,
        target_insert_col_idx: int,
        max_row: int,
        row_mapping: Optional[List[Tuple[int, int]]] = None,
        allow_spanning: bool = False,
        merge_col_map: Optional[dict] = None,
        defer_merges: bool = False,
    ) -> int:
        """在 target 指定位置插入新列，并从 source 复制整列值与样式。

        用于把 left_only/right_only 列复制到对侧对应位置（在虚拟空列处新增列）。

        - row_mapping: 提供 [(src_row_0based, tgt_row_0based), ...] 时按映射复制，
          只复制映射中的行（用于两侧行结构不同时按对齐行复制）。
          不提供时按位置 0..max_row-1 复制（向后兼容）。
        - target_insert_col_idx: 0-based，新列插入后位于该索引位置；
          原该位置及之后的列整体右移（openpyxl insert_cols）。
        - 合并单元格重建：仅处理以源列为左上角的合并区域，在 target 中以插入列
          为新 min_col、保持行范围与列跨度不变重建。
        - 返回插入列号(1-based)。
        """
        insert_ws_col = target_insert_col_idx + 1  # 0-based -> 1-based
        if target.worksheet.parent is not None:
            ExcelLoader.invalidate_cached_values(target.worksheet.parent)
        # 与插行相同：先快照并解除，移动列后再重建，避免提前清空邻近数据
        new_specs = ExcelMerger._adjust_merged_ranges_for_col_insert(
            target.worksheet, insert_ws_col
        )
        ExcelMerger._detach_merged_ranges(target.worksheet)
        target.worksheet.insert_cols(insert_ws_col)
        ExcelMerger._shift_insert_metadata(target.worksheet, "col", insert_ws_col)
        ExcelMerger._rebuild_merged_ranges(target.worksheet, new_specs)

        src_ws_col = source_col_idx + 1
        if row_mapping is not None:
            for src_row, tgt_row in row_mapping:
                src_cell = source.worksheet.cell(row=src_row + 1, column=src_ws_col)
                # 与插行同理：空值复制不能把扩展后的合并区又解除掉
                if isinstance(
                    target.worksheet.cell(row=tgt_row + 1, column=insert_ws_col),
                    MergedCell,
                ) and src_cell.value is None:
                    continue
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    target.worksheet, tgt_row + 1, insert_ws_col
                )
                cached = ExcelMerger._get_cached(source, src_row, source_col_idx)
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)
        else:
            for row in range(max_row):
                ws_row = row + 1
                src_cell = source.worksheet.cell(row=ws_row, column=src_ws_col)
                if isinstance(
                    target.worksheet.cell(row=ws_row, column=insert_ws_col),
                    MergedCell,
                ) and src_cell.value is None:
                    continue
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    target.worksheet, ws_row, insert_ws_col
                )
                cached = ExcelMerger._get_cached(source, row, source_col_idx)
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)

        # 重建以源列为左上角的合并区域
        for min_r, min_c, max_r, max_c in ExcelMerger._find_merged_ranges_for_col(
            source, src_ws_col
        ):
            # 只复制一列：横向跨到未选列/邻列的合并会清空目标邻格，跳过
            if not allow_spanning and (min_c != src_ws_col or max_c != src_ws_col):
                continue
            if merge_col_map is not None:
                try:
                    _mapped_cols = [merge_col_map[_c - 1] for _c in range(min_c, max_c + 1)]
                except KeyError:
                    continue
                if any(_c is None for _c in _mapped_cols):
                    continue
                if any(b != a + 1 for a, b in zip(_mapped_cols, _mapped_cols[1:])):
                    continue
                if _mapped_cols[0] != min(_mapped_cols):
                    continue
                new_min_col = _mapped_cols[0] + 1
                new_max_col = _mapped_cols[-1] + 1
            else:
                new_min_col = insert_ws_col
                new_max_col = insert_ws_col + (max_c - min_c)
            new_min_row, new_max_row = min_r, max_r
            if row_mapping is not None:
                rmap = dict(row_mapping)
                try:
                    mapped_rows = [rmap[r - 1] for r in range(min_r, max_r + 1)]
                except KeyError:
                    continue
                if any(b != a + 1 for a, b in zip(mapped_rows, mapped_rows[1:])):
                    continue
                if mapped_rows[0] != min(mapped_rows):
                    continue
                new_min_row = mapped_rows[0] + 1
                new_max_row = mapped_rows[-1] + 1
            _conflict = False
            for _rr in range(new_min_row, new_max_row + 1):
                for _cc in range(new_min_col, new_max_col + 1):
                    if _rr == new_min_row and _cc == new_min_col:
                        continue
                    if target.worksheet.cell(row=_rr, column=_cc).value not in (None, ""):
                        _conflict = True
                        break
                if _conflict:
                    break
            if _conflict or defer_merges:
                continue
            try:
                target.worksheet.merge_cells(
                    start_row=new_min_row,
                    start_column=new_min_col,
                    end_row=new_max_row,
                    end_column=new_max_col,
                )
            except Exception:
                continue

        # 插入列后表头值已复制：刷新 Excel 表的列名（helper 插入时尚为空）
        for _tbl in list(getattr(target.worksheet, "tables", {}).values()):
            try:
                from openpyxl.utils.cell import range_boundaries
                from openpyxl.worksheet.table import TableColumn
                _c1, _r1, _c2, _r2 = range_boundaries(_tbl.ref)
                _names = [
                    str(target.worksheet.cell(row=_r1, column=_ci).value or "")
                    for _ci in range(_c1, _c2 + 1)
                ]
                if len(_tbl.tableColumns) != len(_names):
                    _tbl.tableColumns = [
                        TableColumn(id=_i + 1, name=_nm) for _i, _nm in enumerate(_names)
                    ]
                else:
                    for _col_obj, _nm in zip(_tbl.tableColumns, _names):
                        _col_obj.name = _nm
            except Exception:  # noqa: BLE001
                pass

        return insert_ws_col

    @staticmethod
    def delete_row(target: SheetData, target_row_idx: int) -> None:
        """删除 target 指定行(0-based)。

        用于从少的一侧（虚拟空行）右键复制到多的一侧时，删除多出的一侧对应的行，
        使两侧行数一致。多个删除按从后往前执行以避免位置偏移。
        """
        from openpyxl.worksheet.formula import ArrayFormula
        del_row = target_row_idx + 1
        if target.worksheet.parent is not None:
            ExcelLoader.invalidate_cached_values(target.worksheet.parent)
        new_specs = ExcelMerger._adjust_merged_ranges_for_row_delete(
            target.worksheet, del_row
        )
        ExcelMerger._detach_merged_ranges(target.worksheet)
        target.worksheet.delete_rows(del_row)
        ExcelMerger._rebuild_merged_ranges(target.worksheet, new_specs)
        # 行被删除后，公式中的行引用也要下移（=B3*2 移到第 2 行变 =B2*2）
        row_map = {
            i: (i if i < target_row_idx else i - 1)
            for i in range(target.worksheet.max_row + 3)
            if i != target_row_idx
        }
        for _r, _c, cell in ExcelLoader._iter_cells(target.worksheet):
            if not ExcelLoader._is_formula_cell(cell):
                continue
            text = ExcelMerger._formula_text(cell)
            if text is None:
                continue
            new = ExcelMerger._translate_formula_references(
                text, None, row_map, deleted_rows={target_row_idx}
            )
            from openpyxl.worksheet.formula import ArrayFormula
            _val = cell.value
            if isinstance(_val, ArrayFormula):
                _ref = ExcelMerger._translate_formula_references(
                    "=" + str(_val.ref).lstrip("="), None, row_map,
                    deleted_rows={target_row_idx},
                )[1:]
                if new != text or _ref != _val.ref:
                    cell.value = ArrayFormula(ref=_ref, text=new)
            elif new != text:
                cell.value = new
        wb = target.worksheet.parent
        if wb is not None:
            for ws in wb.worksheets:
                for _r, _c, cell in ExcelLoader._iter_cells(ws):
                    if not ExcelLoader._is_formula_cell(cell):
                        continue
                    text = ExcelMerger._formula_text(cell)
                    if text is None:
                        continue
                    new = ExcelMerger._translate_sheet_formula_references(
                        text, target.worksheet.title, row_map=row_map,
                        deleted_rows={target_row_idx},
                    )
                    if new != text:
                        _v2 = cell.value
                        if isinstance(_v2, ArrayFormula):
                            cell.value = ArrayFormula(ref=_v2.ref, text=new)
                        else:
                            cell.value = new
            ExcelMerger._translate_workbook_dependencies(
                wb, target.worksheet.title, row_map=row_map,
                deleted_rows={target_row_idx}
            )

    @staticmethod
    def delete_column(target: SheetData, target_col_idx: int) -> None:
        """删除 target 指定列(0-based)。

        用于从少的一侧（虚拟空列）右键复制到多的一侧时，删除多出的一侧对应的列，
        使两侧列数一致。多个删除按从后往前执行以避免位置偏移。
        """
        from openpyxl.worksheet.formula import ArrayFormula
        del_col = target_col_idx + 1
        if target.worksheet.parent is not None:
            ExcelLoader.invalidate_cached_values(target.worksheet.parent)
        new_specs = ExcelMerger._adjust_merged_ranges_for_col_delete(
            target.worksheet, del_col
        )
        ExcelMerger._detach_merged_ranges(target.worksheet)
        target.worksheet.delete_cols(del_col)
        # 数据验证的 sqref 不随 delete_cols 自动移动
        try:
            from openpyxl.worksheet.cell_range import CellRange as _CellRange
            for _dv in getattr(getattr(target.worksheet, "data_validations", None), "dataValidation", []):
                if getattr(_dv, "sqref", None) is None:
                    continue
                _parts_new = []
                for _part in str(_dv.sqref).split():
                    _cr = _CellRange(_part)
                    _lo = _cr.min_col - (1 if _cr.min_col > del_col else 0)
                    _hi = _cr.max_col - (1 if _cr.max_col >= del_col else 0)
                    if _hi < 1 or _lo > _hi:
                        continue
                    _parts_new.append(_CellRange(
                        min_col=_lo, max_col=_hi,
                        min_row=_cr.min_row, max_row=_cr.max_row,
                    ).coord)
                _dv.sqref = " ".join(_parts_new)
        except Exception:  # noqa: BLE001
            pass
        ExcelMerger._rebuild_merged_ranges(target.worksheet, new_specs)
        col_map = {
            i: (i if i < target_col_idx else i - 1)
            for i in range(target.worksheet.max_column + 3)
            if i != target_col_idx
        }
        for _r, _c, cell in ExcelLoader._iter_cells(target.worksheet):
            if not ExcelLoader._is_formula_cell(cell):
                continue
            text = ExcelMerger._formula_text(cell)
            if text is None:
                continue
            new = ExcelMerger._translate_formula_references(
                text, col_map, None, deleted_cols={target_col_idx}
            )
            from openpyxl.worksheet.formula import ArrayFormula
            _val = cell.value
            if isinstance(_val, ArrayFormula):
                _ref = ExcelMerger._translate_formula_references(
                    "=" + str(_val.ref).lstrip("="), col_map, None,
                    deleted_cols={target_col_idx},
                )[1:]
                if new != text or _ref != _val.ref:
                    cell.value = ArrayFormula(ref=_ref, text=new)
            elif new != text:
                cell.value = new
        wb = target.worksheet.parent
        if wb is not None:
            for ws in wb.worksheets:
                for _r, _c, cell in ExcelLoader._iter_cells(ws):
                    if not ExcelLoader._is_formula_cell(cell):
                        continue
                    text = ExcelMerger._formula_text(cell)
                    if text is None:
                        continue
                    new = ExcelMerger._translate_sheet_formula_references(
                        text, target.worksheet.title, col_map=col_map,
                        deleted_cols={target_col_idx},
                    )
                    if new != text:
                        _v2 = cell.value
                        if isinstance(_v2, ArrayFormula):
                            cell.value = ArrayFormula(ref=_v2.ref, text=new)
                        else:
                            cell.value = new
            ExcelMerger._translate_workbook_dependencies(
                wb, target.worksheet.title, col_map=col_map,
                deleted_cols={target_col_idx}
            )

    @staticmethod
    def _append_row(
        source: SheetData,
        source_row_idx: int,
        target: SheetData,
        max_col: int,
        col_mapping: Optional[List[Tuple[int, int]]] = None,
        target_row_idx: Optional[int] = None,
        defer_merges: bool = False,
    ) -> int:
        """内部：把 source 指定行(0-based)追加到 target worksheet 末尾。

        - 追加位置 = target.worksheet.max_row + 1。
        - 逐列(0..max_col-1)复制值与样式。
        - 合并单元格重建：仅处理以源行为左上角(min_row==source_row_idx+1)的合并区域，
          在 target 中以 append_row 为新 min_row、保持 min_col/max_col 与行跨度不变重建。
        - 返回追加行号(1-based)。
        """
        if target_row_idx is not None:
            append_row = target_row_idx + 1
        else:
            append_row = target.worksheet.max_row + 1
        if target.worksheet.parent is not None:
            ExcelLoader.invalidate_cached_values(target.worksheet.parent)
        src_ws_row = source_row_idx + 1

        # 逐列复制值与样式（提供列映射时按对齐列复制，避免结构不同时错位）
        if col_mapping is not None:
            for src_col, tgt_col in col_mapping:
                src_cell = source.worksheet.cell(
                    row=src_ws_row, column=src_col + 1
                )
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    target.worksheet, append_row, tgt_col + 1
                )
                cached = ExcelMerger._get_cached(
                    source, source_row_idx, src_col
                )
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)
        else:
            for col in range(max_col):
                ws_col = col + 1
                src_cell = source.worksheet.cell(row=src_ws_row, column=ws_col)
                tgt_cell = ExcelMerger._ensure_writable_cell(
                    target.worksheet, append_row, ws_col
                )
                cached = ExcelMerger._get_cached(source, source_row_idx, col)
                ExcelLoader.copy_cell_value(src_cell, tgt_cell, cached)
                ExcelLoader.copy_cell_style(src_cell, tgt_cell)

        # 重建以源行为左上角的合并区域
        if defer_merges:
            return append_row
        for min_r, min_c, max_r, max_c in ExcelMerger._find_merged_ranges_for_row(
            source, src_ws_row
        ):
            mapped_cols = ExcelMerger._map_merged_columns(
                min_c, max_c, col_mapping
            )
            if mapped_cols is None:
                continue
            min_c, max_c = mapped_cols
            new_min_row = append_row
            # 保持行跨度(max_r - min_r)不变
            new_max_row = append_row + (max_r - min_r)
            try:
                target.worksheet.merge_cells(
                    start_row=new_min_row,
                    start_column=min_c,
                    end_row=new_max_row,
                    end_column=max_c,
                )
            except Exception:
                # target 已有重叠合并区域时跳过，避免中断整体合并流程
                continue

        return append_row

    @staticmethod
    def _find_merged_ranges_for_row(
        sheet_data: SheetData, row_1based: int
    ) -> List[Tuple[int, int, int, int]]:
        """返回 sheet_data.merged_ranges 中 min_row == row_1based 的所有 range。

        即以该行为左上角的合并区域。
        """
        return [
            (min_r, min_c, max_r, max_c)
            for (min_r, min_c, max_r, max_c) in sheet_data.merged_ranges
            if min_r == row_1based
        ]

    @staticmethod
    def _find_merged_ranges_for_col(
        sheet_data: SheetData, col_1based: int
    ) -> List[Tuple[int, int, int, int]]:
        """返回 sheet_data.merged_ranges 中 min_col == col_1based 的所有 range。

        即以该列为左上角的合并区域。
        """
        return [
            (min_r, min_c, max_r, max_c)
            for (min_r, min_c, max_r, max_c) in sheet_data.merged_ranges
            if min_c == col_1based
        ]
