"""验证：含空 <fill/> 的配置表能经 ExcelMerge 加载路径正常解表。

复现用户报错场景：git difftool --dir-diff 生成 /var/folders/.../T/git-blob-*/ 临时目录，
其中是仓库 blob 原样内容；ExcelMerge 走 LoadWorkbookWorker → ExcelLoader.load_workbook。
运行：python3 .rundata/verify_empty_fill_repair.py <含空 fill 的 xlsx 路径>
（也可用环境变量 EXCELMERGE_FILL_FIXTURE 指定）。默认不依赖开发机绝对路径。
"""

import hashlib
import os
import shutil
import sys
import tempfile

sys.path.insert(0, os.path.dirname(os.path.dirname(os.path.abspath(__file__))))

from openpyxl import load_workbook as raw_load  # noqa: E402
from src.core.excel_loader import ExcelLoader  # noqa: E402
from src.gui.workers import LoadWorkbookWorker  # noqa: E402

SRC = os.environ.get("EXCELMERGE_FILL_FIXTURE", "")


def sha(path: str) -> str:
    with open(path, "rb") as fh:
        return hashlib.sha256(fh.read()).hexdigest()


def main() -> int:
    src = sys.argv[1] if len(sys.argv) > 1 else SRC
    if not src or not os.path.isfile(src):
        print("用法: python3 .rundata/verify_empty_fill_repair.py <含空 fill 的 xlsx 路径>")
        print("     或设置环境变量 EXCELMERGE_FILL_FIXTURE=<路径>")
        return 2
    blob_dir = tempfile.mkdtemp(prefix="git-blob-")
    try:
        blob = os.path.join(blob_dir, os.path.basename(src))
        shutil.copy2(src, blob)
        before = sha(blob)

        print(f"[1] blob 路径: {blob}")

        try:
            raw_load(blob)
            print("[2] 原始 openpyxl 直读: 意外成功（夹具失效）")
            return 1
        except TypeError as exc:
            print(f"[2] 原始 openpyxl 直读: 复现失败 -> TypeError: {exc}")

        worker = LoadWorkbookWorker(blob)
        captured = {}
        worker.loaded.connect(lambda wb, c: captured.update(wb=wb, cached=c))
        worker.failed.connect(lambda msg: captured.update(error=msg))
        worker.run()  # 同线程直接跑，等价于后台线程 run()

        if "error" in captured:
            print(f"[3] 走 ExcelMerge 加载路径: 仍然失败 -> {captured['error']}")
            return 1

        wb = captured["wb"]
        print(f"[3] 走 ExcelMerge 加载路径: 成功，{len(wb.sheetnames)} 个 Sheet -> {wb.sheetnames}")
        # 真实业务文件有“波动策略”表；通用夹具可能只有默认首表
        sheet_name = "波动策略" if "波动策略" in wb.sheetnames else wb.sheetnames[0]
        ws = wb[sheet_name]
        print(f"[4] 数据可读性抽查 {sheet_name}!A1:C1 = "
              f"{[[ws.cell(row=1, column=c).value for c in (1, 2, 3)]]}")

        same = sha(blob) == before
        print(f"[5] 待比对 blob 未被改动: {same}")
        return 0 if same else 1
    finally:
        shutil.rmtree(blob_dir, ignore_errors=True)


if __name__ == "__main__":
    raise SystemExit(main())
