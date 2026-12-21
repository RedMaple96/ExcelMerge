#!/usr/bin/env bash
# 安装 ExcelMerge 命令行工具 excelmerge-diff 到 /usr/local/bin
# 用法: bash scripts/install-cli.sh

set -e

SCRIPT_DIR="$(cd "$(dirname "$0")" && pwd)"
# 可通过环境变量改安装目录，便于无 sudo 的安装验证
CLI_DIR="${EXCELMERGE_CLI_DIR:-/usr/local/bin}"
TARGET="$CLI_DIR/excelmerge-diff"

echo "==> 安装 ExcelMerge 命令行工具..."

APP_PATH=""
for candidate in "/Applications/ExcelMerge.app" "$SCRIPT_DIR/../dist/ExcelMerge.app"; do
    if [ -x "$candidate/Contents/MacOS/ExcelMerge" ]; then
        APP_PATH="$(cd "$candidate" && pwd)"
        break
    fi
done

if [ -z "$APP_PATH" ]; then
    echo "❌ 未找到 ExcelMerge.app（需包含 Contents/MacOS/ExcelMerge 可执行文件）"
    echo "   请先运行 bash packaging/mac_build.sh 打包并复制到 /Applications"
    exit 1
fi

APP_EXEC="$APP_PATH/Contents/MacOS/ExcelMerge"

# 安装一个直接 exec 真实应用可执行文件的包装脚本。
# 不能把包内的 excelmerge-diff.sh 复制出 .app：它只能按自身相对位置找 .app，
# 移出后找不到（大小写不敏感卷上还可能在 /usr/local/bin 找到自己，递归 exec）。
# 用 exec（而不是 open -n）可保留参数并让 Git 等到应用退出，临时文件不会被提前清理。
TMP_SCRIPT="$(mktemp "${TMPDIR:-/tmp}/excelmerge-cli.XXXXXX")"
trap 'rm -f "$TMP_SCRIPT"' EXIT

{
    echo '#!/usr/bin/env bash'
    echo '# 由 ExcelMerge scripts/install-cli.sh 生成：直接启动 .app 内可执行文件'
    printf 'exec "%s" "$@"\n' "$APP_EXEC"
} > "$TMP_SCRIPT"
chmod 755 "$TMP_SCRIPT"

if [ ! -d "$CLI_DIR" ]; then
    echo "❌ 安装目录不存在: $CLI_DIR"
    exit 1
fi

if [ -w "$CLI_DIR" ]; then
    install -m 755 "$TMP_SCRIPT" "$TARGET"
else
    sudo install -m 755 "$TMP_SCRIPT" "$TARGET"
fi

echo "✅ 安装完成！"
echo "   命令行工具已安装到: $TARGET"
echo "   启动目标: $APP_EXEC"
echo ""
echo "SourceTree 配置方法："
echo "  1. 打开 SourceTree → 偏好设置 → Diff"
echo "  2. External Diff: Custom"
echo "  3. Diff Command: $TARGET"
echo "  4. Arguments: \$LOCAL \$REMOTE"
echo ""
echo "或者（更简单，和 BeyondCompare 一样）："
echo "  Diff Command: $APP_EXEC"
echo "  Arguments: \$LOCAL \$REMOTE"
echo ""
echo "Git 命令行配置（可选）："
echo "  git config --global difftool.excelmerge.cmd '$TARGET \"\$LOCAL\" \"\$REMOTE\"'"
