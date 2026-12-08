"""ExcelLoader 单元测试 — FR-01。

使用 unittest，测试数据通过 openpyxl 在临时目录中动态生成 .xlsx 文件。
覆盖：公式保留、样式加载、合并单元格填充、多工作表、保存持久化、
.xls 拒绝、样式复制、空表保护，以及字符串化与列标签等补充用例。
另含「样式表不合规 fill（空 `<fill/>`）」的容错加载回归用例 —— 该类文件由
腾讯文档等第三方工具写出，openpyxl 直接加载会抛
`expected <class 'openpyxl.styles.fills.Fill'>` 而整个工作簿无法解表。
"""

import os
import re
import shutil
import tempfile
import unittest
import xml.etree.ElementTree as ET
import zipfile
from unittest.mock import MagicMock

from openpyxl import Workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side

from src.core.excel_loader import ExcelLoader, SheetData

# 测试夹具自带命名空间常量，避免与实现细节耦合
_SPREADSHEET_NS = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"


def _count_empty_fill(styles_xml: str) -> int:
    """统计样式表里的空 fill 写法（`<fill/>` 与序列化产生的 `<fill />`）。"""
    return len(re.findall(r"<fill\s*/>", styles_xml))


def _serialize_like_real_file(root: ET.Element) -> bytes:
    """把样式树序列化成"默认命名空间、无前缀"的形态。

    真实坏文件（腾讯文档导出）用的是默认命名空间，而 ElementTree 遇到
    openpyxl 注册过的 ns0 映射时会输出 `<ns0:fill/>`。这里统一去掉前缀，
    保证夹具形态与被测样本一致（否则等于用另一种写法在测）。
    """
    xml = ET.tostring(root, encoding="unicode")
    xml = re.sub(r"<(/?)(?:\w+):", r"<\1", xml)  # 去掉元素上的 ns0: 前缀
    xml = re.sub(r'\s+xmlns:\w+="[^"]*"', "", xml, count=0)  # 去掉前缀声明
    xml = xml.replace(
        "<styleSheet", f'<styleSheet xmlns="{_SPREADSHEET_NS[1:-1]}"', 1
    )
    return xml.encode("utf-8")


def _spreadsheet_ns(tag: str) -> str:
    """给样式表标签补上 SpreadsheetML 命名空间（写测试夹具用）。"""
    return _SPREADSHEET_NS + tag


def corrupt_styles_to_empty_fill(src_path: str, dst_path: str) -> None:
    """把工作簿的 styles.xml 改写成含空 `<fill/>` 的不合规形态。

    复现腾讯文档写出的真实坏法：`<fills>` 里出现无子元素的 fill，同时保留
    一个引用它的 cellXfs 条目（原文件里正是 cellXfs[4] → fillId=4）。
    命名空间统一用默认前缀（与真实文件一致），避免序列化出 `<ns0:fill/>`
    这类前缀形态而偏离被测样本。
    """
    with zipfile.ZipFile(src_path) as zin, zipfile.ZipFile(
        dst_path, "w", zipfile.ZIP_DEFLATED
    ) as zout:
        for item in zin.infolist():
            data = zin.read(item.filename)
            if item.filename == "xl/styles.xml":
                root = ET.fromstring(data.decode("utf-8"))
                fills = root.find(_spreadsheet_ns("fills"))
                fills.insert(4, ET.Element(_spreadsheet_ns("fill")))  # 空 <fill/>
                fills.set("count", str(len(list(fills))))
                cell_xfs = root.find(_spreadsheet_ns("cellXfs"))
                for xf in list(cell_xfs):
                    if xf.get("numFmtId") == "0":  # 与真实文件同位的样式条目
                        xf.set("fillId", "4")
                        xf.set("applyFill", "1")
                        break
                ET.register_namespace("", _SPREADSHEET_NS)
                data = _serialize_like_real_file(root)
            zout.writestr(item, data)


def make_broken_workbook(testcase: unittest.TestCase, dst_path: str) -> None:
    """在 dst_path 生成"含空 fill、原始 openpyxl 打不开"的工作簿夹具。

    - 生成后自检：空 fill 确实写入、且原始 load_workbook 确实抛 TypeError；
      若某天 openpyxl 自身变得宽容，则跳过测试而不是误报回归。
    - 夹具与真实坏文件（腾讯文档导出，cellXfs 指向空 fill）结构一致。
    """
    clean = dst_path + ".clean.xlsx"
    wb = Workbook()
    ws = wb.active
    ws["A1"], ws["B1"], ws["C1"] = "策略名称", "策略序号", "场次ID"
    ws["A2"], ws["B2"], ws["C2"] = "连败", 1, 101
    wb.save(clean)
    corrupt_styles_to_empty_fill(clean, dst_path)

    with zipfile.ZipFile(dst_path) as zf:
        styles = zf.read("xl/styles.xml").decode("utf-8")
    testcase.assertEqual(_count_empty_fill(styles), 1, "夹具未写入空 fill")

    # 原始 openpyxl 直读应失败（修复分支的前提）
    from openpyxl import load_workbook as _raw_load

    try:
        _raw_load(dst_path)
    except TypeError:
        return
    testcase.skipTest("openpyxl 已能容忍空 fill，本回归夹具失效")


class ExcelLoaderTest(unittest.TestCase):
    """ExcelLoader 功能测试。"""

    def setUp(self):
        self.tmpdir = tempfile.mkdtemp()
        self.addCleanup(self._cleanup)

    def _cleanup(self):
        shutil.rmtree(self.tmpdir, ignore_errors=True)

    def _path(self, name: str) -> str:
        return os.path.join(self.tmpdir, name)

    # 1. 公式保留：data_only=False 时公式字符串应保留在 values 中
    def test_formula_preserved(self):
        path = self._path("formula.xlsx")
        wb = Workbook()
        ws = wb.active
        ws["A1"] = 1
        ws["B1"] = 2
        ws["C1"] = "=A1+B1"
        wb.save(path)

        wb2 = ExcelLoader.load_workbook(path)
        data = ExcelLoader.extract_sheet_data(wb2.active)
        # C1 位于第 1 行第 3 列 -> values[0][2]
        self.assertEqual(data.values[0][0], "1")
        self.assertEqual(data.values[0][1], "2")
        self.assertEqual(data.values[0][2], "=A1+B1")

    # 2. 样式加载：保存后重载，样式应可访问且不崩溃
    def test_styles_accessible_after_reload(self):
        path = self._path("styles.xlsx")
        wb = Workbook()
        cell = wb.active["A1"]
        cell.value = "styled"
        cell.fill = PatternFill(start_color="FFFF0000", end_color="FFFF0000", fill_type="solid")
        cell.font = Font(bold=True)
        side = Side(style="thin")
        cell.border = Border(left=side, right=side, top=side, bottom=side)
        cell.alignment = Alignment(horizontal="center")
        wb.save(path)

        wb2 = ExcelLoader.load_workbook(path)
        cell2 = wb2.active["A1"]
        self.assertTrue(cell2.font.bold)
        self.assertIn("FF0000", cell2.fill.fgColor.rgb)
        self.assertEqual(cell2.alignment.horizontal, "center")
        self.assertEqual(cell2.border.left.style, "thin")

    # 3. 合并单元格：A1:B2 区域内所有单元格都应填充 A1 的值
    def test_merged_cells_filled_with_top_left_value(self):
        path = self._path("merged.xlsx")
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "merged_value"
        ws.merge_cells("A1:B2")
        wb.save(path)

        wb2 = ExcelLoader.load_workbook(path)
        data = ExcelLoader.extract_sheet_data(wb2.active)
        # values[0][0]=A1, [0][1]=B1, [1][0]=A2, [1][1]=B2
        self.assertEqual(data.values[0][0], "merged_value")
        self.assertEqual(data.values[0][1], "merged_value")
        self.assertEqual(data.values[1][0], "merged_value")
        self.assertEqual(data.values[1][1], "merged_value")
        self.assertIn((1, 1, 2, 2), data.merged_ranges)

    # 4. 多工作表：get_sheet_names 返回全部工作表名
    def test_multi_sheet_names(self):
        path = self._path("multi.xlsx")
        wb = Workbook()
        wb.active.title = "Sheet1"
        ws2 = wb.create_sheet("Sheet2")
        ws2["A1"] = "hello"
        wb.save(path)

        wb2 = ExcelLoader.load_workbook(path)
        self.assertEqual(ExcelLoader.get_sheet_names(wb2), ["Sheet1", "Sheet2"])
        ws = ExcelLoader.get_worksheet(wb2, "Sheet2")
        self.assertEqual(ws["A1"].value, "hello")

    # 5. 保存持久化：修改单元格后保存重载，变更应保留
    def test_save_persists_change(self):
        path = self._path("save.xlsx")
        wb = Workbook()
        wb.active["A1"] = "before"
        wb.save(path)

        wb2 = ExcelLoader.load_workbook(path)
        wb2.active["A1"] = "after"
        ExcelLoader.save_workbook(wb2, path)

        wb3 = ExcelLoader.load_workbook(path)
        self.assertEqual(wb3.active["A1"].value, "after")

    # 6. .xls 拒绝：非 .xlsx 扩展名应抛 ValueError
    def test_xls_extension_rejected(self):
        with self.assertRaises(ValueError):
            ExcelLoader.load_workbook("fake.xls")
        # 无扩展名同样应被拒绝
        with self.assertRaises(ValueError):
            ExcelLoader.load_workbook("no_extension")

    # 7. copy_cell_style：复制后目标应具备相同样式，且为深拷贝
    def test_copy_cell_style_deep(self):
        wb = Workbook()
        ws = wb.active
        src = ws["A1"]
        src.value = "src"
        src.fill = PatternFill(start_color="FF00FF00", end_color="FF00FF00", fill_type="solid")
        src.font = Font(bold=True, italic=True, size=14)
        src.number_format = "0.00"
        tgt = ws["B1"]

        ExcelLoader.copy_cell_style(src, tgt)

        self.assertTrue(tgt.font.bold)
        self.assertTrue(tgt.font.italic)
        self.assertEqual(tgt.font.size, 14)
        self.assertIn("00FF00", tgt.fill.fgColor.rgb)
        self.assertEqual(tgt.number_format, "0.00")

        # 深拷贝验证：修改目标不应影响源
        tgt.font = Font(bold=False)
        self.assertTrue(src.font.bold)

    # 8. 空表保护：max_row=0 时不应崩溃，返回空结构
    def test_empty_sheet_does_not_crash(self):
        ws_mock = MagicMock()
        ws_mock.max_row = 0
        ws_mock.max_column = 0
        ws_mock.merged_cells.ranges = []

        data = ExcelLoader.extract_sheet_data(ws_mock)

        self.assertIsInstance(data, SheetData)
        self.assertEqual(data.max_row, 0)
        self.assertEqual(data.max_col, 0)
        self.assertEqual(data.values, [])
        self.assertEqual(data.header_labels, [])
        self.assertEqual(data.merged_ranges, [])

    # 补充：header_labels 正确生成
    def test_header_labels(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = 1
        ws["C1"] = 3  # 写入 C1 使 max_column=3
        data = ExcelLoader.extract_sheet_data(ws)
        self.assertEqual(data.header_labels, ["A", "B", "C"])
        # 中间空单元格 B1 应为 ""
        self.assertEqual(data.values[0][1], "")

    # 补充：bool / None 字符串化规则；尾部全空列不参与边界（裁剪）
    def test_stringify_bool_and_none(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = True
        ws["B1"] = False
        ws["C1"] = None
        data = ExcelLoader.extract_sheet_data(ws)
        self.assertEqual(data.values[0][0], "TRUE")
        self.assertEqual(data.values[0][1], "FALSE")
        # C1 为 None，属于尾部全空列，不进入数据边界
        self.assertEqual(data.max_col, 2)
        self.assertEqual(len(data.values[0]), 2)

    # 补充：整数值 float 归一化，避免 1 vs 1.0 的假差异
    def test_integral_float_normalized(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = 1
        ws["B1"] = 1.0
        ws["C1"] = 2.5
        data = ExcelLoader.extract_sheet_data(ws)
        self.assertEqual(data.values[0], ["1", "1", "2.5"])

    # 补充：copy_cell_value 公式与普通值分支
    def test_copy_cell_value_formula_and_plain(self):
        wb = Workbook()
        ws = wb.active
        ws["A1"] = "=A2+1"
        ws["A2"] = 42
        ws["A3"] = None

        ExcelLoader.copy_cell_value(ws["A1"], ws["B1"])
        ExcelLoader.copy_cell_value(ws["A2"], ws["B2"])
        ExcelLoader.copy_cell_value(ws["A3"], ws["B3"])

        self.assertEqual(ws["B1"].value, "=A2+1")
        self.assertEqual(ws["B2"].value, 42)
        self.assertIsNone(ws["B3"].value)

    # 容错回归：不合规空 fill（腾讯文档写出）的文件也必须能打开并解表
    def test_load_workbook_tolerates_empty_fill_style(self):
        broken = self._path("broken.xlsx")
        make_broken_workbook(self, broken)

        repaired_wb = ExcelLoader.load_workbook(broken)
        self.assertEqual(repaired_wb.sheetnames, ["Sheet"])
        data = ExcelLoader.extract_sheet_data(
            ExcelLoader.get_worksheet(repaired_wb, "Sheet")
        )
        self.assertEqual(data.values[0][:3], ["策略名称", "策略序号", "场次ID"])
        self.assertEqual(data.values[1][:3], ["连败", "1", "101"])
        self.assertEqual(data.max_row, 2)

    # 容错回归：data_only 副本同样可修复，避免两侧状态分裂
    def test_load_workbook_cached_tolerates_empty_fill_style(self):
        broken = self._path("broken_cached.xlsx")
        make_broken_workbook(self, broken)

        cached_wb = ExcelLoader.load_workbook_cached(broken)
        self.assertEqual(cached_wb.sheetnames, ["Sheet"])
        self.assertEqual(cached_wb["Sheet"]["A1"].value, "策略名称")

    # 修复是"复制到临时副本"，不得改动原文件与目标路径
    def test_repair_does_not_touch_original_file(self):
        broken = self._path("broken_untouched.xlsx")
        make_broken_workbook(self, broken)
        with open(broken, "rb") as fh:
            before = fh.read()

        ExcelLoader.load_workbook(broken)

        with open(broken, "rb") as fh:
            self.assertEqual(fh.read(), before)
        with zipfile.ZipFile(broken) as zf:
            self.assertEqual(
                _count_empty_fill(zf.read("xl/styles.xml").decode("utf-8")), 1
            )

    # 修复副本用完即删，不在 /tmp 留垃圾
    def test_repair_temp_copy_is_cleaned_up(self):
        broken = self._path("broken_tmp.xlsx")
        make_broken_workbook(self, broken)

        created = []
        real_mkdtemp = tempfile.mkdtemp

        def _spy(*args, **kwargs):
            path = real_mkdtemp(*args, **kwargs)
            created.append(path)
            return path

        with unittest.mock.patch(
            "src.core.excel_loader.tempfile.mkdtemp", side_effect=_spy
        ):
            ExcelLoader.load_workbook(broken)

        self.assertEqual(len(created), 1, "应恰好创建一次修复副本目录")
        self.assertFalse(os.path.exists(created[0]), "修复副本目录应已清理")

    # fill 归一化：空 fill → patternType="none"，其余填充与样式条目不动
    def test_normalize_malformed_fills_only_touches_empty_fill(self):
        styles = (
            '<styleSheet xmlns="http://schemas.openxmlformats.org/'
            'spreadsheetml/2006/main"><fills count="3">'
            '<fill><patternFill patternType="none"/></fill>'
            "<fill/>"
            '<fill><patternFill patternType="solid">'
            '<fgColor rgb="FF2F5597"/></patternFill></fill>'
            "</fills></styleSheet>"
        )
        repaired = ExcelLoader._normalize_malformed_fills(styles)
        root = ET.fromstring(repaired)
        fills = list(root.find(_spreadsheet_ns("fills")))

        self.assertEqual(len(fills), 3)
        self.assertEqual(fills[0][0].get("patternType"), "none")
        # 原空 fill 被补成合法形态；solid 填充保持原样
        self.assertEqual(len(fills[1]), 1)
        self.assertEqual(fills[1][0].get("patternType"), "none")
        self.assertEqual(fills[2][0].get("patternType"), "solid")
        self.assertEqual(fills[2][0][0].get("rgb"), "FF2F5597")
        self.assertEqual(
            root.find(_spreadsheet_ns("fills")).get("count"), "3"
        )

        # 已合法的样式表应原样返回（不做无谓改写）
        self.assertEqual(
            ExcelLoader._normalize_malformed_fills(styles.replace("<fill/>", "")),
            styles.replace("<fill/>", ""),
        )

    # 非 fill 原因的失败不得被"修复"掩盖：报错语义保持原样
    def test_repair_is_not_attempted_for_other_failures(self):
        plain = self._path("plain.xlsx")
        with open(plain, "w") as fh:
            fh.write("not a zip at all")

        with self.assertRaises(Exception) as cm:
            ExcelLoader.load_workbook(plain)
        self.assertNotIsInstance(cm.exception, TypeError)

    # 修复分支只对样式表问题生效：无 styles.xml 的归档仍按原报错抛出
    def test_repair_returns_none_without_styles_xml(self):
        no_styles = self._path("no_styles.xlsx")
        with zipfile.ZipFile(no_styles, "w") as zf:
            zf.writestr("hello.txt", "hi")
        self.assertIsNone(ExcelLoader._repair_workbook_in_temp(no_styles))


if __name__ == "__main__":
    unittest.main()
