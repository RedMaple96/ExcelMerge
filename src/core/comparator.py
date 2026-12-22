"""差异比较引擎 — ExcelComparator。

比较两个 SheetData，输出对齐后的行对、列对、差异行/单元格集合与统计信息，
供 GUI（Task 6）可视化与合并器（Task 4）使用。
对应需求：FR-02。

对齐策略：
- 列对齐：基于标题行（第一行）的列名用 LCS 对齐。两侧都有的列 -> same；
  仅左侧有的列 -> left_only（右侧用虚拟空列填充）；仅右侧有的列 -> right_only。
  行签名与行比较只使用 same 列，保证"相同内容不错位"。
- 行对齐（无 key_cols）：基于行内容签名（same 列的值）计算最长公共子序列（LCS），
  完全相同的行作为锚点配对（same）；LCS 间隙中的行按顺序配对比较
  （same/different），多出的行标记为 left_only/right_only。
- 关键列对齐（有 key_cols）：按 key 匹配配对（首次未消费优先），
  未配对的右侧行（right_only）按其原始位置插入到对齐序列的合适位置。
"""

from __future__ import annotations

import bisect
from collections import Counter, defaultdict, deque
from dataclasses import dataclass
from typing import Callable, List, Optional, Set, Tuple

from src.core.excel_loader import SheetData


@dataclass
class ColPair:
    """一对对齐后的列。

    字段：
    - left_col: 左侧列索引(0-based)，None=左侧无此列（右侧独占）
    - right_col: 右侧列索引(0-based)，None=右侧无此列（左侧独占）
    - status: "same" | "left_only" | "right_only"
    - label: 列名（用于显示，取自标题行）
    """

    left_col: Optional[int]
    right_col: Optional[int]
    status: str
    label: str


@dataclass
class RowPair:
    """一对对齐后的行。

    row_index 为 0-based 在各自 SheetData.values 中的索引，None 表示该侧不存在此行。

    字段：
    - left_row: 左侧行索引(0-based)，None=左侧无此行
    - right_row: 右侧行索引(0-based)，None=右侧无此行
    - status: "same" | "different" | "left_only" | "right_only"
    - diff_cells: 对于 "different" 行，记录差异列索引(0-based，aligned_col 索引)；其他状态为空列表
    """

    left_row: Optional[int]
    right_row: Optional[int]
    status: str
    diff_cells: List[int]


@dataclass
class DiffResult:
    """比较结果。

    字段：
    - aligned_rows: 对齐后的行列表（按顺序）
    - aligned_cols: 对齐后的列列表（按顺序）
    - diff_row_indices: aligned_rows 中 status != "same" 的索引列表
    - diff_cell_set: (aligned_row_index, aligned_col_index) 差异单元格集合
    - stats: {"same": int, "different": int, "left_only": int, "right_only": int}
    - max_col: 用于显示的最大列数（= len(aligned_cols)）
    - sheet_missing: 表示当前比较的 Sheet 仅存在于一侧（整表级差异）
    """

    aligned_rows: List[RowPair]
    aligned_cols: List[ColPair]
    diff_row_indices: List[int]
    diff_cell_set: Set[Tuple[int, int]]
    stats: dict
    max_col: int
    sheet_missing: bool = False

    def has_differences(self) -> bool:
        """是否真的存在任何差异（行差异 + 列结构差异）。

        仅统计行 stats 会漏掉"只新增/删除了列"的场景：此时所有行都是
        same，行差异为 0，但 left_only/right_only 列本身就是差异，
        必须在红点等 UI 判定中一并考虑。
        """
        row_diff = (
            self.stats["different"]
            + self.stats["left_only"]
            + self.stats["right_only"]
            > 0
        )
        col_diff = any(
            cp.status in ("left_only", "right_only")
            for cp in self.aligned_cols
        )
        return row_diff or col_diff or self.sheet_missing


class ExcelComparator:
    """Excel 差异比较器，全部为静态方法。"""

    # ------------------------------------------------------------------ #
    # 公共入口
    # ------------------------------------------------------------------ #
    @staticmethod
    def compare_sheets(
        left: SheetData,
        right: SheetData,
        key_cols: Optional[List[int]] = None,
        ignore_cols: Optional[List[int]] = None,
        progress_cb: Optional[Callable[[int, int], None]] = None,
    ) -> DiffResult:
        """比较两个 SheetData。

        - key_cols: 作为匹配键的列索引列表(0-based, aligned_col 索引)。为空或 None 时
          按行顺序对齐（基于内容 LCS 智能对齐）。
        - ignore_cols: 忽略的列索引列表(0-based, aligned_col 索引)，这些列不参与差异判断。
        - 列对齐：基于标题行（第一行）列名 LCS 对齐。多出的列在另一侧用虚拟空列填充。
        - 行对齐：
          * 无 key_cols：基于行内容签名（same 列的值）LCS 对齐。
          * 有 key_cols：按 key 匹配配对。
        - 公式按字面量比较（values 中已是字符串）；若 SheetData 提供
          cached_values（data_only=True 缓存计算值），公式相同但计算值不同
          也判定为差异。
        - progress_cb: 可选回调 (当前已对齐行数, 总行数)，每处理约 200 行
          触发一次，用于 UI 进度反馈；不影响比较逻辑与结果。
        """
        if key_cols is None:
            key_cols = []
        if ignore_cols is None:
            ignore_cols = []
        ignore_set: Set[int] = set(ignore_cols)

        # 1. 列对齐：基于标题行列名 LCS
        aligned_cols: List[ColPair] = ExcelComparator._align_columns(left, right)
        max_col: int = len(aligned_cols)
        # 失效的 key 列不能退化成按位置配对
        for _k in key_cols:
            if _k is None or _k < 0 or _k >= max_col:
                raise ValueError(f"无效的 Key 列索引: {_k}")

        # same 列信息列表：(aligned_idx, left_col, right_col)
        same_col_info: List[Tuple[int, int, int]] = [
            (idx, cp.left_col, cp.right_col)
            for idx, cp in enumerate(aligned_cols)
            if cp.status == "same"
        ]

        aligned_rows: List[RowPair] = []
        diff_row_indices: List[int] = []
        diff_cell_set: Set[Tuple[int, int]] = set()
        stats: dict = {"same": 0, "different": 0, "left_only": 0, "right_only": 0}

        # 进度反馈：包装 append_pair 计数，每 200 行回调一次。
        # 结果与不带进度回调时完全一致（仅额外发射进度）。
        total_rows = len(left.values) + len(right.values)
        progress_state = [0]  # 用列表承载 nonlocal 计数

        def append_pair(
            l_idx: Optional[int],
            r_idx: Optional[int],
            status: str,
            diff_cells: Optional[List[int]] = None,
        ) -> None:
            """追加一个对齐行，并同步更新差异索引/统计/差异单元格集合。"""
            if progress_cb is not None:
                progress_state[0] += 1
                if progress_state[0] % 200 == 0:
                    try:
                        progress_cb(progress_state[0], total_rows)
                    except Exception:  # noqa: BLE001
                        pass
            aligned_idx = len(aligned_rows)
            aligned_rows.append(
                RowPair(
                    left_row=l_idx,
                    right_row=r_idx,
                    status=status,
                    diff_cells=list(diff_cells) if diff_cells else [],
                )
            )
            if status == "same":
                stats["same"] += 1
                return
            diff_row_indices.append(aligned_idx)
            stats[status] += 1
            if status == "different":
                for c in aligned_rows[aligned_idx].diff_cells:
                    diff_cell_set.add((aligned_idx, c))

        # 2. 行对齐
        if not key_cols:
            ExcelComparator._align_by_content(
                left.values, right.values, aligned_cols, same_col_info,
                ignore_set, append_pair,
                left.cached_values, right.cached_values,
                left.value_types, right.value_types,
                left.cached_known, right.cached_known,
            )
        else:
            ExcelComparator._align_by_key(
                left.values, right.values, key_cols, aligned_cols,
                same_col_info, ignore_set, append_pair,
                left.cached_values, right.cached_values,
                left.value_types, right.value_types,
                left.cached_known, right.cached_known,
            )

        # 列被重排时，同样的公式文本可能引用不同的字段（如 =B2/C2 在两种
        # 列序下含义不同）。把右侧公式按列映射翻译到左侧坐标再比较文本。
        reordered_same = [
            cp for cp in aligned_cols
            if cp.status == "same"
            and cp.left_col is not None and cp.right_col is not None
            and cp.left_col != cp.right_col
        ]
        has_row_reorder = any(
            p.left_row is not None and p.right_row is not None
            and p.left_row != p.right_row
            for p in aligned_rows
        )
        if reordered_same or has_row_reorder:
            from src.core.merger import ExcelMerger

            col_map = {
                cp.right_col: cp.left_col for cp in aligned_cols
                if cp.status == "same"
                and cp.left_col is not None and cp.right_col is not None
            }
            row_map = {
                p.right_row: p.left_row for p in aligned_rows
                if p.right_row is not None and p.left_row is not None
            }
            import re as _re
            from openpyxl.formula.tokenizer import Tokenizer as _Tok
            from openpyxl.utils import column_index_from_string as _cidx

            def _mapping_cover_is_provable(_formula):
                """所有引用都在可靠映射内、且无动态引用函数时才允许证明等价。"""
                try:
                    _toks = list(_Tok(_formula).items)
                except Exception:  # noqa: BLE001
                    return False
                for _t in _toks:
                    if _t.type == "FUNC" and _t.subtype == "OPEN":
                        _fnm = _t.value[:-1].upper().rsplit(".", 1)[-1]
                        if _fnm in ("INDIRECT", "OFFSET", "INDEX"):
                            return False
                    if not (_t.type == "OPERAND" and _t.subtype == "RANGE"):
                        continue
                    _val = _t.value
                    for _seg in _val.split(":"):
                        if "!" in _seg:
                            _pv, _rf = _seg.rsplit("!", 1)
                            _pv = _pv.strip()
                            if _pv.startswith("'") and _pv.endswith("'"):
                                _pv = _pv[1:-1].replace("''", "'")
                            if _pv.casefold() != left.worksheet.title.casefold():
                                continue
                        else:
                            _rf = _seg
                        _rf = _rf.replace("$", "").strip()
                        _mm = _re.fullmatch(r"([A-Za-z]{1,3})([0-9]+)", _rf)
                        if _mm:
                            _ci = _cidx(_mm.group(1).upper()) - 1
                            _ri = int(_mm.group(2)) - 1
                            if _ci not in col_map or _ri not in row_map:
                                return False
                            continue
                        if _re.fullmatch(r"[A-Za-z]{1,3}", _rf):
                            if (_cidx(_rf.upper()) - 1) not in col_map:
                                return False
                            continue
                        return False
                return True

            def _prove_formula_equiv(_lv, _rv):
                if not (_mapping_cover_is_provable(_rv)):
                    return False
                try:
                    _tr = ExcelMerger._translate_formula_references(_rv, col_map, row_map)
                    _tr = ExcelMerger._translate_sheet_formula_references(
                        _tr, left.worksheet.title, col_map, row_map
                    )
                except Exception:  # noqa: BLE001
                    return False
                return _tr == _lv

            def _cache_conflict_for_pair(_pair, _cp):
                if left.cached_values is None or right.cached_values is None:
                    return False
                if _pair.left_row is None or _pair.right_row is None:
                    return False
                if _pair.left_row >= len(left.cached_values) or _pair.right_row >= len(right.cached_values):
                    return False
                if cp.left_col >= len(left.cached_values[_pair.left_row]) or cp.right_col >= len(right.cached_values[_pair.right_row]):
                    return False
                _lk = left.cached_known[pair.left_row] if left.cached_known else None
                _rk = right.cached_known[pair.right_row] if right.cached_known else None
                if _lk is not None and (cp.left_col >= len(_lk) or not _lk[cp.left_col]):
                    return False
                if _rk is not None and (cp.right_col >= len(_rk) or not _rk[cp.right_col]):
                    return False
                return left.cached_values[_pair.left_row][cp.left_col] != right.cached_values[_pair.right_row][cp.right_col]

            expanded_rows = False
            cleared_any = False
            for ai, pair in enumerate(aligned_rows):
                if pair.status not in ("same", "different"):
                    continue
                if pair.left_row is None or pair.right_row is None:
                    continue
                lvals = left.values[pair.left_row]
                rvals = right.values[pair.right_row]
                ltypes = left.value_types[pair.left_row] if left.value_types else None
                rtypes = right.value_types[pair.right_row] if right.value_types else None
                if not ltypes or not rtypes:
                    continue
                for ci, cp in enumerate(aligned_cols):
                    if cp.status != "same" or ci in ignore_set:
                        continue
                    if cp.left_col >= len(lvals) or cp.right_col >= len(rvals):
                        continue
                    lv = lvals[cp.left_col]
                    rv = rvals[cp.right_col]
                    if lv != rv:
                        # 地址随重排变化导致文本不同，但引用字段可能等价：
                        # 只有能证明映射后才消去差异。
                        if ci not in pair.diff_cells:
                            continue
                        if ltypes[cp.left_col] != "f" or rtypes[cp.right_col] != "f":
                            continue
                        if not _prove_formula_equiv(lv, rv):
                            continue
                        if _cache_conflict_for_pair(pair, cp):
                            continue
                        pair.diff_cells.remove(ci)
                        cleared_any = True
                        continue
                    if lv == "":
                        continue
                    if ltypes[cp.left_col] != "f" or rtypes[cp.right_col] != "f":
                        continue
                    translated = ExcelMerger._translate_formula_references(
                        rv, col_map, row_map
                    )
                    _qualified_unmapped = False
                    try:
                        import re as _re
                        from openpyxl.formula.tokenizer import Tokenizer as _Tok
                        from openpyxl.utils import column_index_from_string as _cidx
                        if "!" in rv:
                            for _tk in _Tok(rv).items:
                                if (_tk.type == "OPERAND" and _tk.subtype == "RANGE"
                                        and "!" in _tk.value):
                                    for _seg in _tk.value.split(":"):
                                        if "!" not in _seg:
                                            continue
                                        _pref, _ref = _seg.rsplit("!", 1)
                                        _pref = _pref.strip()
                                        if _pref.startswith("'") and _pref.endswith("'"):
                                            _pref = _pref[1:-1].replace("''", "'")
                                        if _pref.casefold() != left.worksheet.title.casefold():
                                            continue
                                        _mm = _re.match(r"^\$?([A-Za-z]{1,3})", _ref.strip())
                                        if _mm and (_cidx(_mm.group(1).upper()) - 1) not in col_map:
                                            _qualified_unmapped = True
                    except Exception:  # noqa: BLE001
                        pass
                    if translated == lv and not _qualified_unmapped:
                        continue
                    if ci not in pair.diff_cells:
                        pair.diff_cells.append(ci)
                    if pair.status == "same":
                        pair.status = "different"
                        stats["same"] -= 1
                        stats["different"] += 1
                        expanded_rows = True
            if cleared_any:
                for _p in aligned_rows:
                    if _p.status == "different" and not _p.diff_cells:
                        _p.status = "same"
            if expanded_rows or cleared_any:
                stats["same"] = sum(1 for _p in aligned_rows if _p.status == "same")
                stats["different"] = sum(1 for _p in aligned_rows if _p.status == "different")
                stats["left_only"] = sum(1 for _p in aligned_rows if _p.status == "left_only")
                stats["right_only"] = sum(1 for _p in aligned_rows if _p.status == "right_only")
                diff_row_indices[:] = [
                    i for i, p in enumerate(aligned_rows) if p.status != "same"
                ]
                diff_cell_set.clear()
                for i, p in enumerate(aligned_rows):
                    if p.status == "different":
                        for c in p.diff_cells:
                            diff_cell_set.add((i, c))

        return DiffResult(
            aligned_rows=aligned_rows,
            aligned_cols=aligned_cols,
            diff_row_indices=diff_row_indices,
            diff_cell_set=diff_cell_set,
            stats=stats,
            max_col=max_col,
        )

    # ------------------------------------------------------------------ #
    # 列对齐
    # ------------------------------------------------------------------ #
    @staticmethod
    def _align_columns(
        left: SheetData, right: SheetData
    ) -> List[ColPair]:
        """基于自动选择的表头行的列名对齐列。

        策略：
        - 表头行选择：扫描两侧共有行，选"同位置非空且值相等单元格数"最多的
          一行（同分取最早）。真实文件常有标题/摘要行，第一行未必是表头；
          只看第一行会让大量空表头参与 LCS，产生歧义并对错列（如把末尾新增列
          识别成中间新增列）。
        - 列数不同时：用 LCS 对齐（保序地检测列增删/移位）。
        - 列数相同时：在三种候选（位置 1:1、LCS、按列名的全局二分匹配）中
          取匹配数最多的方案，匹配数相同时优先保序方案：
          a) 表头值有差异（如 "Name" vs "Name "）→ 位置 1:1 更稳
          b) 列被移位但顺序大体保留 → LCS 更优
          c) 列被整体重排（如 C,B,A vs A,B,C）→ 全局匹配才能正确对齐，
             避免"同名列被当成不同列比较"造成的错位
        - 如果任一侧无数据行，返回空列表。
        - 如果 LCS 完全没有匹配（列名完全不同），退化为位置 1:1 配对。
        """
        n_left = left.max_col
        n_right = right.max_col

        # 提取列名（自动选择的表头行）
        header_row = ExcelComparator._select_header_row(left, right)
        left_names: List[str] = []
        right_names: List[str] = []
        if left.values:
            lrow = left.values[header_row]
            left_names = [lrow[c] if c < len(lrow) else "" for c in range(n_left)]
        if right.values:
            rrow = right.values[header_row]
            right_names = [rrow[c] if c < len(rrow) else "" for c in range(n_right)]

        # 无标题行时退化为顺序配对
        if not left_names and not right_names:
            return []

        # 列数相同：在位置配对 / LCS / 全局匹配中取最优
        if n_left == n_right and n_left > 0:
            positional_matches = sum(
                1 for c in range(n_left) if left_names[c] == right_names[c]
            )
            # 快速路径：逐位置全部匹配时，LCS/二分图匹配数不可能更高，
            # 且 positional 优先级最高，可直接返回（结果与完整评估完全一致）
            if positional_matches == n_left:
                return [
                    ColPair(left_col=c, right_col=c, status="same",
                            label=left_names[c])
                    for c in range(n_left)
                ]
            raw = ExcelComparator._lcs_backtrace(left_names, right_names)
            lcs_matches = sum(1 for item in raw if item[0] == "match")
            bip_pairs = ExcelComparator._match_columns_bipartite(
                left_names, right_names
            )

            # (匹配数, 优先级, 方案名)；匹配数相同优先保序方案
            candidates = [
                (positional_matches, 2, "positional"),
                (lcs_matches, 1, "lcs"),
                (len(bip_pairs), 0, "bipartite"),
            ]
            candidates.sort(key=lambda item: (-item[0], -item[1]))
            best = candidates[0][2]

            if best == "positional":
                return [
                    ColPair(left_col=c, right_col=c, status="same",
                            label=left_names[c])
                    for c in range(n_left)
                ]
            if best == "lcs":
                return ExcelComparator._build_col_pairs_from_lcs(
                    raw, left_names, right_names
                )
            return ExcelComparator._build_col_pairs_from_matching(
                bip_pairs, left_names, right_names
            )

        # 列数不同：始终用 LCS
        raw = ExcelComparator._lcs_backtrace(left_names, right_names)

        # LCS 完全无匹配 → 退化为位置配对
        match_count = sum(1 for item in raw if item[0] == "match")

        # 列数不等时不能只看 LCS：列既重排又增删时，LCS 可能选出一组
        # “碰巧保序”的错误配对（同名同义列会被拆成两份）。先把两侧
        # 各自唯一的同名列优先配掉；若这样配得更多，就用它构建列对。
        if n_left > 0 and n_right > 0 and match_count < min(n_left, n_right):
            lcount = Counter(left_names)
            rcount = Counter(right_names)
            rpos = {
                name: ri for ri, name in enumerate(right_names)
                if name and rcount[name] == 1
            }
            unique_pairs: List[Tuple[int, int]] = []
            for li, name in enumerate(left_names):
                if (
                    name
                    and lcount[name] == 1
                    and name in rpos
                ):
                    unique_pairs.append((li, rpos[name]))
            if len(unique_pairs) > match_count:
                return ExcelComparator._build_col_pairs_from_matching(
                    unique_pairs, left_names, right_names
                )

        if match_count == 0 and n_left > 0 and n_right > 0:
            common = min(n_left, n_right)
            aligned_cols: List[ColPair] = []
            for c in range(common):
                aligned_cols.append(ColPair(
                    left_col=c, right_col=c, status="same",
                    label=left_names[c] if c < len(left_names) else "",
                ))
            for c in range(common, n_left):
                aligned_cols.append(ColPair(
                    left_col=c, right_col=None, status="left_only",
                    label=left_names[c] if c < len(left_names) else "",
                ))
            for c in range(common, n_right):
                aligned_cols.append(ColPair(
                    left_col=None, right_col=c, status="right_only",
                    label=right_names[c] if c < len(right_names) else "",
                ))
            return aligned_cols

        return ExcelComparator._build_col_pairs_from_lcs(
            raw, left_names, right_names
        )

    @staticmethod
    def _select_header_row(left: SheetData, right: SheetData) -> int:
        """选择用于列对齐的表头行。

        表头行是“列名”所在行。得分按顺序比较：
        1) 两侧跨列的值重合数（列被重排也能认出同一行表头）；
        2) 文本型（非纯数字）不同值个数——数据行常见 0/1 等数值，不能因为
           两侧恰巧同值就抢占表头（如列重排后首条数据两侧都是 1,0,0）；
        3) 同位置相等数（更保守的旧判据，作为最后 tie-break）。
        同分取最早。
        """
        n_rows = min(len(left.values), len(right.values))
        if n_rows == 0:
            return 0
        # 用两侧完整宽度比较，不能只取较窄的一侧（否则右表靠后的
        # Price/Qty 不参与命中，数字行可能压过真正的表头）。
        n_cols = max(left.max_col, right.max_col)
        best_row = 0
        best_key = None

        def _is_number(text: str) -> bool:
            try:
                float(text.replace(",", ""))
                return True
            except ValueError:
                return False

        for r in range(n_rows):
            lrow = left.values[r]
            rrow = right.values[r]
            lvals = [lrow[c] for c in range(n_cols) if c < len(lrow) and lrow[c] != ""]
            rvals = [rrow[c] for c in range(n_cols) if c < len(rrow) and rrow[c] != ""]
            cross_matches = sum((Counter(lvals) & Counter(rvals)).values())
            text_values = {
                v for v in (lvals + rvals)
                if v and not _is_number(v.strip())
            }
            same_pos = 0
            for c in range(n_cols):
                lv = lrow[c] if c < len(lrow) else ""
                rv = rrow[c] if c < len(rrow) else ""
                if lv != "" and lv == rv:
                    same_pos += 1
            key = (cross_matches, len(text_values), same_pos)
            if best_key is None or key > best_key:
                best_key = key
                best_row = r
                # 理论最高分（全部跨列重合、全部为非数字文本、同位置全等）
                # → 后续行不可能更优，提前结束（大表快路径，与旧行为等价）。
                if key == (n_cols, n_cols, n_cols):
                    return best_row
        return best_row

    @staticmethod
    def _match_columns_bipartite(
        left_names: List[str], right_names: List[str]
    ) -> List[Tuple[int, int]]:
        """按列名做全局贪心匹配（允许列重排），返回 (left_idx, right_idx) 列表。

        对每个左侧列名，在尚未消费的右侧列中选同名且位置最接近的列，
        既支持整体重排，又尽量保留原有顺序。表头列名通常不重复，
        此贪心策略即最优匹配；重复列名时也能保持稳定。
        """
        unmatched = set(range(len(right_names)))
        pairs: List[Tuple[int, int]] = []
        for li, name in enumerate(left_names):
            best_ri = -1
            best_dist = None
            for ri in unmatched:
                if right_names[ri] != name:
                    continue
                dist = abs(ri - li)
                if best_dist is None or dist < best_dist:
                    best_ri = ri
                    best_dist = dist
            if best_ri >= 0:
                unmatched.discard(best_ri)
                pairs.append((li, best_ri))
        return pairs

    @staticmethod
    def _build_col_pairs_from_matching(
        pairs: List[Tuple[int, int]],
        left_names: List[str],
        right_names: List[str],
    ) -> List[ColPair]:
        """从全局匹配结果构建 ColPair 列表。

        输出顺序以左侧列序为主；未匹配的右侧列追加到末尾，标记 right_only。
        """
        pair_map = {li: ri for li, ri in pairs}
        matched_right = {ri for _li, ri in pairs}
        aligned_cols: List[ColPair] = []
        for li in range(len(left_names)):
            ri = pair_map.get(li)
            if ri is not None:
                aligned_cols.append(ColPair(
                    left_col=li, right_col=ri, status="same",
                    label=left_names[li],
                ))
            else:
                aligned_cols.append(ColPair(
                    left_col=li, right_col=None, status="left_only",
                    label=left_names[li],
                ))
        for ri in range(len(right_names)):
            if ri not in matched_right:
                aligned_cols.append(ColPair(
                    left_col=None, right_col=ri, status="right_only",
                    label=right_names[ri],
                ))
        return aligned_cols

    @staticmethod
    def _build_col_pairs_from_lcs(
        raw: List[Tuple],
        left_names: List[str],
        right_names: List[str],
    ) -> List[ColPair]:
        """从 LCS 回溯结果构建 ColPair 列表。"""
        aligned_cols: List[ColPair] = []
        for item in raw:
            if item[0] == "match":
                _, li, ri = item
                aligned_cols.append(ColPair(
                    left_col=li, right_col=ri, status="same",
                    label=left_names[li],
                ))
            elif item[0] == "left":
                _, li = item
                aligned_cols.append(ColPair(
                    left_col=li, right_col=None, status="left_only",
                    label=left_names[li],
                ))
            else:  # right
                _, ri = item
                aligned_cols.append(ColPair(
                    left_col=None, right_col=ri, status="right_only",
                    label=right_names[ri],
                ))
        return aligned_cols

    # ------------------------------------------------------------------ #
    # 行对齐算法
    # ------------------------------------------------------------------ #
    @staticmethod
    def _row_signature_aligned(
        row: List[str],
        same_col_info: List[Tuple[int, int, int]],
        ignore_set: Set[int],
        side: str,
    ) -> Tuple[str, ...]:
        """计算行签名：在 same 列范围内、排除忽略列后的单元格值元组。

        same_col_info: (aligned_idx, left_col, right_col) 列表
        side: "left" -> 用 left_col 取值；"right" -> 用 right_col 取值

        公式值（以 '=' 开头）统一替换为 '='，避免行号引用差异导致 LCS 错位。
        例如 '=E10' 和 '=E9' 在签名中都变为 '='，使同语义行能正确对齐。
        实际差异判定由 _rows_equal_aligned 负责（保留原始公式值比较）。
        """
        sig: List[str] = []
        for aligned_idx, left_col, right_col in same_col_info:
            if aligned_idx in ignore_set:
                continue
            col = left_col if side == "left" else right_col
            val = row[col] if col is not None and col < len(row) else ""
            # 公式归一化：统一为 '='，避免行号引用差异导致 LCS 错位
            if val and val.startswith("="):
                val = "="
            sig.append(val)
        return tuple(sig)

    @staticmethod
    def _lcs_backtrace(
        left_sigs: List, right_sigs: List
    ) -> List[Tuple]:
        """计算两个签名序列的最长公共子序列并回溯，返回原始对齐序列。

        返回列表元素为：
        - ('match', left_idx, right_idx): 签名相等的配对
        - ('left', left_idx): 仅左侧有的行
        - ('right', right_idx): 仅右侧有的行
        顺序与原始行顺序一致（已 reverse 还原）。

        性能保护：当任一序列长度超过 _LCS_MAX_SIZE 时，退化为简单的
        贪心位置配对，避免 O(n*m) DP 内存/时间爆炸（如16000列场景）。
        """
        n_left = len(left_sigs)
        n_right = len(right_sigs)

        # 性能阈值：超过该大小时不使用标准LCS DP（避免 O(n*m) 内存/时间爆炸），
        # 改用锚点对齐：全局唯一签名先锚定（无窗口距离限制），锚点间隙内
        # 若仍在阈值内则继续用 DP 精确对齐，否则退化为位置配对。
        _LCS_MAX_SIZE = 500
        if n_left > _LCS_MAX_SIZE or n_right > _LCS_MAX_SIZE:
            return ExcelComparator._anchor_align(left_sigs, right_sigs)

        dp: List[List[int]] = [[0] * (n_right + 1) for _ in range(n_left + 1)]
        # 内层循环局部变量绑定：减少 dp/left_sigs/right_sigs 的重复全局/属性查找，
        # 计算结果与原实现逐位一致
        for i in range(1, n_left + 1):
            li = left_sigs[i - 1]
            row = dp[i]
            prev = dp[i - 1]
            for j in range(1, n_right + 1):
                if li == right_sigs[j - 1]:
                    row[j] = prev[j - 1] + 1
                else:
                    a = prev[j]
                    b = row[j - 1]
                    row[j] = a if a >= b else b

        raw: List[Tuple] = []
        i, j = n_left, n_right
        while i > 0 and j > 0:
            if left_sigs[i - 1] == right_sigs[j - 1]:
                raw.append(("match", i - 1, j - 1))
                i -= 1
                j -= 1
            elif dp[i - 1][j] >= dp[i][j - 1]:
                raw.append(("left", i - 1))
                i -= 1
            else:
                raw.append(("right", j - 1))
                j -= 1
        while i > 0:
            raw.append(("left", i - 1))
            i -= 1
        while j > 0:
            raw.append(("right", j - 1))
            j -= 1
        raw.reverse()
        return raw

    @staticmethod
    def _anchor_align(left_sigs: List, right_sigs: List) -> List[Tuple]:
        """锚点对齐：大序列（超过 LCS 阈值）时替代贪心的对齐算法。

        步骤：
        1. 找两侧均唯一的签名作为锚点（哈希索引，无窗口距离限制，
           可匹配任意距离移动的行）；
        2. 对锚点按右侧索引做最长递增子序列（LIS）过滤，丢弃破坏
           保序性的锚点，保证输出与原行顺序一致；
        3. 锚点间隙内：两侧均 ≤ _LCS_MAX_SIZE 时用 LCS DP 精确对齐，
           否则退化为位置配对（间隙内等位匹配，其余标 only）。

        输出格式与 _lcs_backtrace / _greedy_align 完全一致。
        """
        n_left = len(left_sigs)
        n_right = len(right_sigs)

        # 1. 全局唯一签名锚点
        left_count: dict = {}
        for s in left_sigs:
            left_count[s] = left_count.get(s, 0) + 1
        right_count: dict = {}
        right_pos: dict = {}
        for j, s in enumerate(right_sigs):
            right_count[s] = right_count.get(s, 0) + 1
            if left_count.get(s) == 1 and right_count[s] == 1:
                right_pos[s] = j
        anchors: List[Tuple[int, int]] = []
        for i, s in enumerate(left_sigs):
            j = right_pos.get(s)
            if j is not None:
                anchors.append((i, j))

        # 2. LIS 过滤（按右侧索引递增），保留保序锚点链
        if anchors:
            anchors.sort()
            tails: List[int] = []          # LIS 尾部值（右侧索引）
            tail_k: List[int] = []         # 对应 anchors 下标
            prev_k: List[int] = [-1] * len(anchors)
            for k, (_li, ri) in enumerate(anchors):
                p = bisect.bisect_left(tails, ri)
                if p == len(tails):
                    tails.append(ri)
                    tail_k.append(k)
                else:
                    tails[p] = ri
                    tail_k[p] = k
                prev_k[k] = tail_k[p - 1] if p > 0 else -1
            chain: List[Tuple[int, int]] = []
            k = tail_k[-1]
            while k != -1:
                chain.append(anchors[k])
                k = prev_k[k]
            chain.reverse()
            anchors = chain

        # 3. 逐间隙对齐并按顺序拼接输出
        out: List[Tuple] = []
        prev_l = -1
        prev_r = -1
        for li, ri in anchors + [(n_left, n_right)]:
            ExcelComparator._anchor_fill_gap(
                left_sigs, right_sigs, prev_l + 1, li, prev_r + 1, ri, out
            )
            if li < n_left:
                out.append(("match", li, ri))
            prev_l, prev_r = li, ri
        return out

    @staticmethod
    def _anchor_fill_gap(
        left_sigs: List,
        right_sigs: List,
        l0: int,
        l1: int,
        r0: int,
        r1: int,
        out: List[Tuple],
    ) -> None:
        """锚点间隙对齐：小间隙用 LCS DP，大间隙退化位置配对。"""
        nl = l1 - l0
        nr = r1 - r0
        if nl <= 0 and nr <= 0:
            return
        if nl <= 0:
            out.extend(("right", r0 + k) for k in range(nr))
            return
        if nr <= 0:
            out.extend(("left", l0 + k) for k in range(nl))
            return
        _LCS_MAX_SIZE = 500
        if nl <= _LCS_MAX_SIZE and nr <= _LCS_MAX_SIZE:
            sub = ExcelComparator._lcs_backtrace(
                left_sigs[l0:l1], right_sigs[r0:r1]
            )
            for item in sub:
                if item[0] == "match":
                    out.append(("match", l0 + item[1], r0 + item[2]))
                elif item[0] == "left":
                    out.append(("left", l0 + item[1]))
                else:
                    out.append(("right", r0 + item[1]))
            return
        # 大间隙且无锚点：位置配对（等位且签名相同才 match，其余标 only）
        common = min(nl, nr)
        for k in range(common):
            if left_sigs[l0 + k] == right_sigs[r0 + k]:
                out.append(("match", l0 + k, r0 + k))
            else:
                out.append(("left", l0 + k))
                out.append(("right", r0 + k))
        out.extend(("left", l0 + k) for k in range(common, nl))
        out.extend(("right", r0 + k) for k in range(common, nr))

    @staticmethod
    def _greedy_align(left_sigs: List, right_sigs: List) -> List[Tuple]:
        """大序列快速对齐：贪心位置匹配 + 顺序配对。

        - 优先匹配位置相同且签名相等的项
        - 剩余项按顺序配对：短的匹配完后长的标记为独占
        - 时间/空间复杂度 O(n+m)，适合超大序列
        """
        n_left = len(left_sigs)
        n_right = len(right_sigs)
        raw: List[Tuple] = []
        i, j = 0, 0
        while i < n_left and j < n_right:
            if left_sigs[i] == right_sigs[j]:
                raw.append(("match", i, j))
                i += 1
                j += 1
            else:
                # 尝试向右找右侧匹配
                found_j = -1
                search_limit = min(j + 20, n_right)
                for jj in range(j + 1, search_limit):
                    if left_sigs[i] == right_sigs[jj]:
                        found_j = jj
                        break
                if found_j >= 0:
                    for jj in range(j, found_j):
                        raw.append(("right", jj))
                    raw.append(("match", i, found_j))
                    i += 1
                    j = found_j + 1
                    continue
                # 尝试向下找左侧匹配
                found_i = -1
                search_limit = min(i + 20, n_left)
                for ii in range(i + 1, search_limit):
                    if left_sigs[ii] == right_sigs[j]:
                        found_i = ii
                        break
                if found_i >= 0:
                    for ii in range(i, found_i):
                        raw.append(("left", ii))
                    raw.append(("match", found_i, j))
                    i = found_i + 1
                    j += 1
                    continue
                # 都没找到：左侧当前行标记为left_only，推进i
                raw.append(("left", i))
                i += 1
        while i < n_left:
            raw.append(("left", i))
            i += 1
        while j < n_right:
            raw.append(("right", j))
            j += 1
        return raw

    @staticmethod
    def _align_by_content(
        left_values: List[List[str]],
        right_values: List[List[str]],
        aligned_cols: List[ColPair],
        same_col_info: List[Tuple[int, int, int]],
        ignore_set: Set[int],
        append_pair: Callable,
        left_cached: Optional[List[List[str]]] = None,
        right_cached: Optional[List[List[str]]] = None,
        left_types: Optional[List[List[str]]] = None,
        right_types: Optional[List[List[str]]] = None,
        left_known: Optional[List[List[bool]]] = None,
        right_known: Optional[List[List[bool]]] = None,
    ) -> None:
        """默认顺序对齐：基于行内容签名（same 列的值）的 LCS + 间隙配对。

        - 等长快速路径：直接顺序配对比较（保持 different 判定，避免 LCS 开销）。
        - 行数不等：用 LCS 找完全相同行作为锚点（same）；间隙中等长部分配对
          比较（same/different），多出行标记 left_only/right_only。
        """
        n_left = len(left_values)
        n_right = len(right_values)
        # 预计算列比较规格：过滤 ignore/非 same 列，逐行比较免重复过滤
        cmp_spec = ExcelComparator._build_compare_spec(aligned_cols, ignore_set)

        # 等长快速路径
        if n_left == n_right:
            for i in range(n_left):
                equal, diff_cells = ExcelComparator._rows_equal_fast(
                    left_values[i], right_values[i], cmp_spec,
                    left_cached[i] if left_cached else None,
                    right_cached[i] if right_cached else None,
                    left_types[i] if left_types else None,
                    right_types[i] if right_types else None,
                    left_known[i] if left_known else None,
                    right_known[i] if right_known else None,
                )
                append_pair(
                    i, i, "same" if equal else "different",
                    [] if equal else diff_cells,
                )
            return

        # 行数不等：LCS 对齐
        left_sigs = [
            ExcelComparator._row_signature_aligned(r, same_col_info, ignore_set, "left")
            for r in left_values
        ]
        right_sigs = [
            ExcelComparator._row_signature_aligned(r, same_col_info, ignore_set, "right")
            for r in right_values
        ]
        raw = ExcelComparator._lcs_backtrace(left_sigs, right_sigs)

        k = 0
        while k < len(raw):
            if raw[k][0] == "match":
                _, li, ri = raw[k]
                # 签名匹配后仍需验证实际值（公式归一化可能导致签名相同但值不同）
                equal, diff_cells = ExcelComparator._rows_equal_fast(
                    left_values[li], right_values[ri], cmp_spec,
                    left_cached[li] if left_cached else None,
                    right_cached[ri] if right_cached else None,
                    left_types[li] if left_types else None,
                    right_types[ri] if right_types else None,
                    left_known[li] if left_known else None,
                    right_known[ri] if right_known else None,
                )
                append_pair(
                    li, ri, "same" if equal else "different",
                    [] if equal else diff_cells,
                )
                k += 1
            else:
                left_block: List[int] = []
                right_block: List[int] = []
                while k < len(raw) and raw[k][0] != "match":
                    if raw[k][0] == "left":
                        left_block.append(raw[k][1])
                    else:
                        right_block.append(raw[k][1])
                    k += 1
                common = min(len(left_block), len(right_block))
                for m in range(common):
                    li = left_block[m]
                    ri = right_block[m]
                    equal, diff_cells = ExcelComparator._rows_equal_fast(
                        left_values[li], right_values[ri], cmp_spec,
                        left_cached[li] if left_cached else None,
                        right_cached[ri] if right_cached else None,
                        left_types[li] if left_types else None,
                        right_types[ri] if right_types else None,
                        left_known[li] if left_known else None,
                        right_known[ri] if right_known else None,
                    )
                    append_pair(
                        li, ri, "same" if equal else "different",
                        [] if equal else diff_cells,
                    )
                for m in range(common, len(left_block)):
                    append_pair(left_block[m], None, "left_only")
                for m in range(common, len(right_block)):
                    append_pair(None, right_block[m], "right_only")

    @staticmethod
    def _align_by_key(
        left_values: List[List[str]],
        right_values: List[List[str]],
        key_cols: List[int],
        aligned_cols: List[ColPair],
        same_col_info: List[Tuple[int, int, int]],
        ignore_set: Set[int],
        append_pair: Callable,
        left_cached: Optional[List[List[str]]] = None,
        right_cached: Optional[List[List[str]]] = None,
        left_types: Optional[List[List[str]]] = None,
        right_types: Optional[List[List[str]]] = None,
        left_known: Optional[List[List[bool]]] = None,
        right_known: Optional[List[List[bool]]] = None,
    ) -> None:
        """关键列对齐：按 key 配对（首次未消费优先）+ right_only 按原始位置插入。

        key_cols 是 aligned_col 索引。
        """
        n_left = len(left_values)
        n_right = len(right_values)

        left_keys = [
            ExcelComparator._build_key_aligned(
                left_values[i], key_cols, aligned_cols, "left",
                left_types[i] if left_types else None,
            )
            for i in range(n_left)
        ]
        right_keys = [
            ExcelComparator._build_key_aligned(
                right_values[j], key_cols, aligned_cols, "right",
                right_types[j] if right_types else None,
            )
            for j in range(n_right)
        ]

        # key -> 右侧行号队列：每匹配一个键就弹出最靠前的未用行（首次未消费
        # 优先，保留重复键先到先配）。旧实现每匹配一次都从头线性扫到下一个
        # 同键，唯一键时会扫到列表末尾 → O(n²)（12000 行约 2s）。
        right_positions: dict = defaultdict(deque)
        for j in range(n_right):
            right_positions[right_keys[j]].append(j)
        pairs: List[Tuple[int, Optional[int]]] = []
        consumed_right: Set[int] = set()
        for i in range(n_left):
            candidates = right_positions.get(left_keys[i])
            if candidates:
                j = candidates.popleft()
                pairs.append((i, j))
                consumed_right.add(j)
            else:
                pairs.append((i, None))

        unconsumed_right = [j for j in range(n_right) if j not in consumed_right]

        # 每个未消费右侧行按“其前面已有多少已配对的右侧行”分组。
        # 这个计数必须与“当前已实际输出的右侧配对数量”比较，而不是与
        # enumerate(pairs) 的下标比较——pairs 里还夹着 left_only 行，
        # 会把 right_only 行挂到前一匹配行之前（如 1,4,3）。
        paired_right_sorted = sorted(
            ri for (_li, ri) in pairs if ri is not None
        )
        right_by_rank: dict = defaultdict(list)
        for j in unconsumed_right:
            rank = bisect.bisect_left(paired_right_sorted, j)
            right_by_rank[rank].append(j)
        for v in right_by_rank.values():
            v.sort()
        cmp_spec = ExcelComparator._build_compare_spec(aligned_cols, ignore_set)

        emitted_right = 0
        for (li, ri) in pairs:
            # 在下一个已匹配右侧行出现之前，挂上这一段右侧独占行
            for j in right_by_rank.pop(emitted_right, []):
                append_pair(None, j, "right_only")
            if ri is None:
                append_pair(li, None, "left_only")
            else:
                equal, diff_cells = ExcelComparator._rows_equal_fast(
                    left_values[li], right_values[ri], cmp_spec,
                    left_cached[li] if left_cached else None,
                    right_cached[ri] if right_cached else None,
                    left_types[li] if left_types else None,
                    right_types[ri] if right_types else None,
                    left_known[li] if left_known else None,
                    right_known[ri] if right_known else None,
                )
                append_pair(
                    li, ri, "same" if equal else "different",
                    [] if equal else diff_cells,
                )
                emitted_right += 1
        for j in right_by_rank.pop(emitted_right, []):
            append_pair(None, j, "right_only")

    @staticmethod
    def _build_key_aligned(
        values_row: List[str],
        key_cols: List[int],
        aligned_cols: List[ColPair],
        side: str,
        value_types_row: Optional[List[str]] = None,
    ) -> str:
        """拼接 key：用 "\\x00" 连接各 key 列的值。

        key_cols 是 aligned_col 索引。
        """
        parts: List[str] = []
        for aligned_idx in key_cols:
            if aligned_idx >= len(aligned_cols):
                parts.append("")
                continue
            cp = aligned_cols[aligned_idx]
            col = cp.left_col if side == "left" else cp.right_col
            _val = values_row[col] if col is not None and col < len(values_row) else ""
            if value_types_row is not None and col is not None and col < len(value_types_row):
                _val = f"{value_types_row[col]}\x1f{_val}"
            parts.append(_val)
        return "\x00".join(parts)

    @staticmethod
    def _rows_equal_aligned(
        left_row: List[str],
        right_row: List[str],
        aligned_cols: List[ColPair],
        ignore_set: Set[int],
        left_cached_row: Optional[List[str]] = None,
        right_cached_row: Optional[List[str]] = None,
    ) -> Tuple[bool, List[int]]:
        """比较两行（在 aligned_cols 范围内、排除 ignore_set）。

        - same 列：比较两侧公式（values）与缓存计算值（cached_values），
          公式或缓存值任一不同即判定为差异。无缓存值时退化为仅比较公式。
        - left_only / right_only 列：不参与比较（跳过），保证"相同内容不错位"

        返回 (是否全等, 差异列的 aligned_col 索引列表)。
        """
        spec = ExcelComparator._build_compare_spec(aligned_cols, ignore_set)
        return ExcelComparator._rows_equal_fast(
            left_row, right_row, spec, left_cached_row, right_cached_row
        )

    @staticmethod
    def _build_compare_spec(
        aligned_cols: List[ColPair], ignore_set: Set[int]
    ) -> List[Tuple[int, int, int]]:
        """预计算参与行比较的列规格：(aligned_idx, left_col, right_col)。

        过滤掉 ignore 列与非 same 列后仅剩必要元组，供 _rows_equal_fast
        每行直接迭代，避免逐行重复做过滤与 ColPair 属性访问。
        """
        return [
            (idx, cp.left_col, cp.right_col)
            for idx, cp in enumerate(aligned_cols)
            if idx not in ignore_set and cp.status == "same"
        ]

    @staticmethod
    def _rows_equal_fast(
        left_row: List[str],
        right_row: List[str],
        spec: List[Tuple[int, int, int]],
        left_cached_row: Optional[List[str]] = None,
        right_cached_row: Optional[List[str]] = None,
        left_types_row: Optional[List[str]] = None,
        right_types_row: Optional[List[str]] = None,
        left_cached_known_row: Optional[List[bool]] = None,
        right_cached_known_row: Optional[List[bool]] = None,
    ) -> Tuple[bool, List[int]]:
        """_rows_equal_aligned 的快速版：直接迭代预计算列规格，结果完全一致。"""
        has_cached = left_cached_row is not None and right_cached_row is not None
        diff_cells: List[int] = []
        for idx, l_col, r_col in spec:
            lv = left_row[l_col] if l_col is not None and l_col < len(left_row) else ""
            rv = right_row[r_col] if r_col is not None and r_col < len(right_row) else ""
            if lv != rv:
                diff_cells.append(idx)
                continue
            # 文本 "=1+1" 和公式 =1+1 值字符串相同但语义不同：类型不同即差异
            if lv != "" or rv != "":
                if left_types_row is not None and right_types_row is not None:
                    lt = (
                        left_types_row[l_col]
                        if l_col is not None and l_col < len(left_types_row)
                        else ""
                    )
                    rt = (
                        right_types_row[r_col]
                        if r_col is not None and r_col < len(right_types_row)
                        else ""
                    )
                    if lt and rt and lt != rt:
                        diff_cells.append(idx)
                        continue
            # 公式相同：若两侧都有缓存计算值，进一步比较计算值
            # （检测"公式相同但计算结果不同"的差异）
            if has_cached:
                # “没有缓存”是未知状态，不等于“缓存结果为空”：一侧未知时
                # 不能把另一侧的结果拿来比较，否则保存后会出现凭空差异。
                if left_cached_known_row is not None and (
                    l_col is None
                    or l_col >= len(left_cached_known_row)
                    or not left_cached_known_row[l_col]
                ):
                    continue
                if right_cached_known_row is not None and (
                    r_col is None
                    or r_col >= len(right_cached_known_row)
                    or not right_cached_known_row[r_col]
                ):
                    continue
                lcv = (
                    left_cached_row[l_col]
                    if l_col is not None and l_col < len(left_cached_row)
                    else ""
                )
                rcv = (
                    right_cached_row[r_col]
                    if r_col is not None and r_col < len(right_cached_row)
                    else ""
                )
                if lcv != rcv:
                    diff_cells.append(idx)
        return (len(diff_cells) == 0), diff_cells
