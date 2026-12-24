# PhraseLoom

统一 CLI：`qatools phraseloom --help`。原有 `phraseloom` 命令继续兼容。

PhraseLoom 把原始 Excel 整理成干净、去重、可选按相似结构分组的 Strings
工作簿，并在翻译完成后生成保留原结构的回填文件。

它不做 TM 预填、术语抽取或自动生成译文。

## 安装

```powershell
python -m venv .venv
.venv\Scripts\python -m pip install -e .
```

运行测试：

```powershell
python -m unittest discover -s tests/phraseloom_tests -v
```

只运行完整 Strings 流程回归：

```powershell
python -m unittest discover -s tests/phraseloom_tests `
  -p test_strings_workflow_e2e.py -v
```

该用例会临时生成测试工作簿，自动完成“清洗 -> 自动完成 -> 填写测试译文
-> 回填”，并逐行验证重复文本、数字模板、关卡号、版本序列、颜色值、
Angle Tag、BBCode、花括号 Placeholder、已有 Target、自动完成、
首条 Sample/Context，以及相似句分组选项和最终工作簿结构。

## 日常流程

```text
原始 Excel
  -> 导出 Strings
  -> 译者填写 Target
  -> 回填译文
  -> 保留原格式的翻译结果
```

桌面界面：

```powershell
qatools phraseloom gui
```

交互式终端：

```powershell
qatools phraseloom
```

桌面 GUI 只有“导出 Strings”主页面。翻译完成后，点击页面右下角的
“回填译文…”并选择一个 Strings 工作簿，程序会直接开始回填，不再打开
单独的回填页面。交互式终端仍按“导出 / 回填”两个动作运行。

选择原始 Excel 或[粘贴路径](../docs/gui-conventions.md#路径输入)后自动[预览表头及前 5 行并选择列](../docs/gui-conventions.md#选列预览)，
预览第一张工作表，选定 Source / Target / Context 后按数字索引回填，对应导出时使用的表。

## 1. 导出 Strings

```powershell
qatools phraseloom export source.xlsx
```

默认生成：

```text
source_strings.xlsx
```

导出规则：

- Source 为空：忽略。
- 按实际有内容的单元格读取，不按 Excel 声明范围补齐空行、空列，也不因连续空行停止；
  稀疏数据始终保留原始行号。新增 Target 列按实际内容所在的最右列定位，不受格式尾列影响。
- Target 已有内容：视为已完成，不进入翻译清单且不修改。
- Source 单元格内有多行文本：默认将每个非空行作为独立 Segment 导出；
  回填时按原始顺序、空行和换行符精确合并回同一个 Target 单元格。
- 字面量 `\n`、`\r`（反斜杠加字母）会转换为 Protected Token；它们不是
  单元格中的真实换行，回填时会精确恢复为原始 marker。
- 纯数字、纯符号或 Tag-only：自动将 Source 作为 Target，不进入翻译清单。
- 完全相同的待翻译 Source：合并为一条。
- 沿用原有 Translation Unit 清洗：数字等可变部分压缩为模板，例如
  `通用补偿器LV1` 到 `LV4` 只导出 `通用补偿器LV{num1}`。
- 默认按各 Unit 首次出现的原始行排列，不启用相似句分组。
- 用户主动开启后，才对清洗结果进行相似结构分组。
- 只有同一模板的变体会合并；普通相似句不会合并，也不会自动生成 Target。

默认识别 `source`、`target` 和可选的 `context` 列。列名不同
时可以指定：

```powershell
qatools phraseloom export source.xlsx `
  --source-col en `
  --target-col fr `
  --context-col screen
```

需要相似句分组时显式启用：

```powershell
qatools phraseloom export source.xlsx --group-similar
```

不希望拆分多行 Source 时关闭分行：

```powershell
qatools phraseloom export source.xlsx --no-split-lines
```

此时每个多行 Source 单元格会作为一个完整 String 导出和回填。桌面 GUI 中
可通过“按换行拆分多行 Source”复选框配置相同行为。

输出工作簿包含两个可见部分：

1. `strings`：真正需要用户翻译的内容。
2. `completed`：已有 Target，以及自动完成的纯数字、纯符号和 Tag-only 行。

`strings` 的可见列：

```text
group | source | target | sample_sources | context | occurrences
```

`string_id`、原始行位置和原工作簿副本保存在隐藏内容中，不需要人工编辑。
Strings 包格式为 **2.0**，工作表按顺序为 `strings`、`completed`、`_strings_map`、
`_metadata` 和 `_original_file`，后三张隐藏。原文件以完整字节副本保存到
`_original_file`：每块 22,500 字节编码为最多 30,000 字符的 Base64，按两列连续存储，
低于 Excel 单元格长度上限；元数据记录原文件长度、块数和 SHA-256 校验值。

原表不再作为 export 的普通工作表存在。所有工作表范围只覆盖实际记录与协议列，
原表中的格式尾行、尾列、虚高 `dimension` 及真实稀疏坐标都不会扩大导出文件的
工作表范围或 SheetJS `!ref`。备份大小随原文件字节数增长，不按原表矩形面积展开。

外部翻译工具应编辑 `strings` 并保留整个包中的隐藏数据。第一张表就是 `strings`；
即使外部工具遍历全部表，也不会因原表的幽灵行列展开巨量空白格。

`source` 中的 `{num1}` 和 Protected Token 是需要原样保留的清洗占位符。
`sample_sources` 显示模板首个原始 Source；`context` 显示同一原始行中的
参考语境，保证两列相互对应。这两列仅供翻译参考，不参与回填。

`completed` 的可见列：

```text
status | source | target | context
```

`existing_target` 表示原文件已有译文；`auto_passthrough` 表示 Source 会原样
写入 Target。该工作表只供复核，不需要用户处理。

## 相似句分组

相似句分组是默认关闭的可选功能。它只负责发现相似结构并调整显示顺序。

例如：

```text
Pikachu launched an attack
Squirtle launched an attack
Bulbasaur launched an attack
```

开启后会进入同一组，但三条 Source 仍然分别填写 Target。

分组的输入是清洗后的 Translation Unit，而不是原始行。模板变体只需翻译
一次，回填时 PhraseLoom 会按隐藏映射恢复每一行的原始变量值和 Tag。

相似度只计算可翻译文字，`{num1}`、`{1}` 等变量和 Tag 占位符不作为相似
依据。普通相似组采用严格组内匹配：每个成员必须和同组其他成员两两相似，
短标题也不会仅因被长描述包含而吸附长段落。

不开启时，`group` 为空，所有 Unit 按原始首次出现顺序排列。开启后：

1. 未聚类 Unit 排在前面，并保持原始首次出现顺序。
2. 聚类 Unit 统一排在后面。
3. 同组内容连续排列；组与组内均按最早原始行排序。

相似句分组不抽取术语或结构变量，也不会用分组结果拼接译文。

## 2. 回填译文

译者填写 `strings` 工作表中的 Target 后运行：

```powershell
qatools phraseloom restore source_strings.xlsx
```

默认生成：

```text
source_translated.xlsx
```

回填时会：

- 只接受 2.0 格式；旧包、缺失或未知版本会明确提示重新导出，不做旧包兼容回填。
- 校验备份的块序号、长度及 SHA-256，从包内恢复原始工作簿，无需原文件仍在磁盘上。
  缺块、重复块或损坏的备份会报错，且不会写出或覆盖回填文件。
- 将一条去重译文写回所有对应位置。
- 将 `{num1}` 等模板变量展开为每个原始 Source 对应的值。
- 将 Protected Token 恢复为原始 Tag、占位符或字面量 `\n` / `\r` marker。
- 保留导出前已经存在的 Target。
- 将 `completed` 中的自动完成行写回空 Target。
- 恢复原工作表的顺序、可见状态和格式。
- 检查 Tag、变量、占位符和字面量 marker 是否遗漏或增加。
- 仅在存在空 Target 或保护内容问题时生成 `*_restore_issues.xlsx`。

回填结果按原始坐标和格式保存，因此原文件本来具有的远端数据或格式范围也会恢复；
这里保证范围紧凑的是用于外部翻译的 Strings 导出包，不会通过压缩真实行位置或删除
原始格式来改变最终工作簿。

## 实现位置

唯一 GUI 页面实现在 `qt_page.py`（PySide6）；`gui.py` 只负责将
`phraseloom gui`、`phraseloom-gui` 和脚本入口转接到工具箱的 PhraseLoom 页面。
开发约束见 [AGENTS.md](AGENTS.md)，调用参数统一见 [CLI 手册](../docs/cli-usage.md#phraseloom)。
