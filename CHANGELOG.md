# Changelog

All notable changes to this project will be documented in this file.

The format is based on [Keep a Changelog](https://keepachangelog.com/en/1.1.0/),
and this project follows [Semantic Versioning](https://semver.org/).

## [Unreleased]

### Fixed

- **第三轮复验（76fb15d）**：公式按最终行列布局统一重写（插入行/列、左右覆盖、追加、删除行列、单格右键复制、范围不连续、小写引用等）；纵向合并区随行映射；普通等号文本不再变成公式；删除被引用工作表后作废缓存；修复改名的大小写/定义名称/数组公式/文本；修复图片保存重试与整表复制图片、表样式；修复完成线程的引用泄漏、部分失败状态和上一差异初始定位。
- **第二轮复验（29ac74a）· 保存目的地**：外部合并中只更换另一侧参考文件时，不再解除 `$MERGED` 写回绑定，待保存的合并结果仍写回输出；两侧最终指向同一文件（含符号链接）时阻止“保存全部”互相覆盖并保留未保存状态。
- **第二轮复验 · 切表与线程**：有未保存修改时保存/丢弃并单侧切表会完成切换（先记下请求表名，重载不再把它重置回旧表）；丢弃重载失败会中止切换；所有启动过的后台线程被统一跟踪并在退出前等待，杜绝 QThread 被销毁异常；批量复制部分失败会刷新界面并标记未保存。
- **第二轮复验 · 合并与公式**：列重排下新增行的合并区按列映射重建；插空列不会解除被扩展的合并区；删除行列会作废公式缓存；重排后公式引用按列/行映射改写（不再自引用）；1904 日期 workbook 的缓存日期写回正确；文本 `=1+1` 与公式 `=1+1` 可区分；丢失缓存不再被当成结果差异；`#N/A` 保持错误类型。
- **第二轮复验 · 表结构与界面**：整表覆盖保留 Excel 表/条件格式/打印区域；含图片工作簿克隆不消耗源图片流；列不等宽时优先唯一同名列配对（重排+新增列不再重复）；重命名非法表名时全量回退且不留下失效公式引用；多列独占差异可连续导航。
- 修复样式：修复同一张表第二次保存仍写旧数据（保存重载后 SheetData 未重新绑定新 Worksheet）；保存失败时不再继续换文件/退出；保存改为同目录临时文件 + 校验 ZIP/公式/data_only 读取 + `os.replace` 原子提交，失败时原文件字节不变。
- **公式缓存**：缓存文本按 XML 转义并保留真实类型（`00123` 不再变数字），含 `&` 的表名能正确匹配缓存；任何编辑统一作废旧缓存并设置 `fullCalcOnLoad`；等号开头的普通文本不再被当公式；无缓存公式显示公式本身。
- **合并正确性（审查 P0）**：修复列重排后单格复制/新增行写错列；修复合并区插行提前 merge 清空相邻数据；修复连续新增行顺序颠倒、混合增删按旧行号删错行（统一从后往前执行）。
- **外部合并与界面摘要**：换文件成功后解除 `$MERGED` 写回绑定，交换左右后目标侧跟随；备份使用实际写入路径；修改忽略列/跨表写入后重算各 Sheet 红点；仅新增列时差异导航不再提示“无差异”、差异视图不再隐藏整表；重命名标签后点击取新名；单侧保存不再抛异常。
- **整文件替换与解析**：文件级替换经序列化往返保留隐藏表、批注、超链接、数据验证等；表头识别优先文本/跨列名称重合，重复值数据行不再抢占表头；关键列匹配中右侧独占行顺序修正。
- **性能**：关键列匹配由 O(n²) 线性扫描改为 `key -> deque[行号]` 索引（12,000 行 2.03s → 0.04s）；失效 SheetData 缓存即时释放，不再持有旧 Workbook。
- 修复 CLI 安装：统一安装名 `excelmerge-diff`，安装直接 `exec` 真实 .app 可执行文件的包装脚本（不再复制会相对定位失败/自递归的包内脚本，并让 Git 等待应用退出）。
- 修复样式表含不合规空 `<fill/>` 的 `.xlsx` 无法打开的问题：此类文件由腾讯文档等第三方工具写出（`<fill>` 无 `patternFill`/`gradientFill` 子元素），openpyxl 解析样式表时抛 `TypeError: expected <class 'openpyxl.styles.fills.Fill'>`，导致整个工作簿解表失败、弹「无法加载文件」。现在加载失败会先检查 `xl/styles.xml`，确认是该问题则在临时副本上把空 fill 归一化为 `<patternFill patternType="none"/>`（Excel 本就把它读作“无填充”，观感不变）后重试；原件与目标路径都不改动，临时副本用完即删。与 fill 无关的解析失败仍按原样报错，不掩盖真实损坏。

## [1.0.5] - 2026-11-20

### Added

- 新增 Sheet 级差异定位：工具栏“上一个表差异 / 下一个表差异”（Ctrl+PgUp / Ctrl+PgDown），按底部标签顺序在所有“有差异的 Sheet”之间循环跳转，两侧同步切换，状态栏显示 `Sheet 差异 n/m`；逐 Sheet 差异仍在后台预计算时提示“Sheet 差异计算中”，不误报无差异。

### Changed

- 两侧 Sheet 支持独立切换：手动切换任一侧下拉不再把对侧强制同步到同名 Sheet，可以做跨表比较；只在打开/替换文件与点击底部标签栏时两侧对齐到同一个 Sheet。
- 行级差异定位精确到单元格：上一个/下一个差异落在该行第一个真正有差异的单元格，不再停在行首；整行独占（仅左/仅右，含整表缺失）时落在该侧第一个非虚拟列。
- 未保存修改确认按受影响侧收窄：只切换单侧 Sheet 时不再被对侧未保存修改打断，也不会把对侧改动重载丢弃。
- 底部标签激活态改由主窗口在切换成功后设置，取消切换时高亮正确回退。

### Fixed

- 修复长文本单元格内有多处差异时，两处差异之间的未变内容被整段标红的问题：字符级高亮改为“行级对齐 + 行内字符级切分”，只标出真正变化的片段（旧实现只做公共前后缀切分，会把首尾差异之间的内容全部判为差异）。
- 修复跨表比较结果被错记到单个 Sheet 标签红点的问题。

## [1.0.4] - 2026-08-27

### Added

- 新增 Sheet 级整表覆盖：右键菜单“复制当前整表到对侧（覆盖）”，用源侧当前工作表完整内容替换对侧同名工作表（保留对侧工作表顺序）。
- 新增文件级整体替换：编辑菜单“文件级替换：左侧覆盖右侧 / 右侧覆盖左侧”，用一侧工作簿全部内容（含所有工作表与顺序）完整替换另一侧，保存后写回被替换侧原路径。

### Fixed

- 修复底部栏 Sheet 快速切换列表首次点击切换失败、再点箭头误触右键菜单的问题。
- 修复双击单元格自适应后内容末尾被省略号截断的问题，加大列宽与行高边距。
- 修复 diff 高亮代理的文本换行显示问题。

### Changed

- Sheet 快速切换列表去除复选框，当前激活项改为加粗标识。
- 授权模式重构为在线激活。

### Added

- 新增整表复制/删除功能，优化底部标签右键菜单。
- 新增 Sheet 缺失（仅一侧存在）比较支持。

## [1.0.2] - 2026-08-14

### Fixed

- 修复列对齐错位：合并区域计入行列边界、列重排按列名对齐、自动选择真实表头行。
- 修复合并单元格在插入/删除行列后错位或丢失，覆盖写前自动解除阻碍合并。
- 修复批量合并时两侧列结构不同导致的错位，合并前先同步独占列。
- 修复仅新增/删除列时 Sheet 标签不显示红点的问题。
- 修复查看差异时字符级高亮 delegate 崩溃。
- 修复退出或换文件时未保存修改被静默丢弃的问题。
- 修复打包依赖与资源问题：spec 纳入版本控制、移除幽灵依赖、内置命令行启动脚本。

### Added

- 新增单元格内字符级差异高亮，只高亮差异片段。
- 新增双击未完全显示的单元格自动调整列宽与行高。
- 新增关闭窗口/覆盖打开文件时的未保存确认。

## [0.1.0] - 2026-06-30

### Added

- Added English and Simplified Chinese project documentation.
- Added GitHub-friendly repository badges and language switch links.
- Added quick start, requirements, installation, usage examples, and API reference sections.
- Added contribution guide, license section, contact section, and release notes structure.
- Added `LICENSE` and `CHANGELOG.md` as baseline repository documents.

### Notes

- This is the initial documented release baseline for the repository.

[0.1.0]: https://github.com/RedMaple96/ExcelMerge/releases/tag/v0.1.0
[1.0.2]: https://github.com/RedMaple96/ExcelMerge/releases/tag/v1.0.2
[1.0.4]: https://github.com/RedMaple96/ExcelMerge/releases/tag/v1.0.4
[1.0.3]: https://github.com/RedMaple96/ExcelMerge/releases/tag/v1.0.3
[1.0.5]: https://github.com/RedMaple96/ExcelMerge/releases/tag/v1.0.5
