---
name: remove-spaces
description: |
  生成或编辑 Word .docx 文档时使用：去掉主正文里中文汉字与 ASCII 英文字母、阿拉伯数字之间的普通半角空格，让中文行文更自然（如“用 Python 3 开发 Word 文档”改为“用Python 3开发Word文档”）。附带保留格式、限定范围并保护代码/链接/域等内容的 .docx 清理脚本。
license: MIT
metadata:
  version: "1.0.0"
---

# remove-spaces

只做一件事：在生成或编辑 `.docx` 时，删除中文正文里**汉字与 ASCII 英文字母、阿拉伯数字之间的普通半角空格**，同时保住其它字符、格式和受保护内容。继续使用你原有的 Word/office 工具写文档；本 skill 负责规则、范围和可验证的清理脚本。

脚本位于本 skill 目录的 `scripts/remove_spaces.py`。需要 Python 3 和 `lxml`（DSH 的 Office 运行环境已包含）。用当前环境可用的 Python，例如 DSH 中 `load_workspace_dependencies` 返回的 `python`。Windows PowerShell 可用 `& '<python>' '<脚本>' ...` 调用。

## 1. 先划范围

只处理 `.docx` 的**主正文段落**：文档标题、各级标题、普通段落、列表项、图表题注，以及正文内超链接的显示文字。主正文里的 HYPERLINK 域显示文字也处理。

这些地方保持原样，不处理：

- 表格、页眉页脚、脚注尾注、批注、文本框和形状、文档属性；
- 自动目录、页码、交叉引用等自动域的结果；脚本也会跳过其它非 HYPERLINK 域结果；
- 内联内容控件/模板占位符、修订段落（含仅格式修订）；块级内容控件/其它非直接段落；脚本会跳过并报告；
- `.doc`、`.docm`、PDF 不直接支持，只支持普通 `.docx`。

仅对中文生效，简体、繁体都处理。日文段落（含假名，或 Word 语言标记判为日文）、韩文段落及明确标成其它非中文语言的段落跳过。中文段内被显式标为日文、韩文或非英语外语的片段会作为受保护外语内容隔离，不删除其内部或紧邻的空格；英文校对标记（`en-*`）不隔离，因为中文稿件里的英文词通常带这种标记。没有语言标记且没有反证时按中文处理。对于未标记的英语教学、双语对照等本就不该处理的段落，用 `--protect-paragraph` 整段保护。

## 2. 规则边界

删除条件是：一段连续的一个或多个 **U+0020 普通空格**，其紧邻前一个字符和后一个字符，恰好一边是汉字、另一边是 ASCII 英文字母或阿拉伯数字；两个方向都算：

- `用 Python 3 开发 Word 文档，第 3 版。` → `用Python 3开发Word文档，第3版。`
- `Hello world 你好` → `Hello world你好`
- `A 股和 B 站` → `A股和B站`
- `VS Code`、`2025 12 18` 保持原样；`Python 与 3` 之间的空格不删。

这些也不是目标：中文标点不算汉字，所以 `你好， world` 的逗号后空格不动；仅中文与中文之间的空格不动（`第 三 章` 不动）；全角字母/数字、汉字数字不算这里的“英文/数字”；制表符、换行、不换行空格 U+00A0、全角空格 U+3000 和其它 Unicode 空白都不动。

## 3. 永不擅自改写的字面内容

以下内容内部的空格永远不删：代码/内联代码、命令、URL、电子邮箱、文件路径、域代码或模板占位符、要求逐字保留的引文、英语教学或双语对照中靠空格区分结构的例子。正常标题、正文、列表、题注并不自动算技术内容。

脚本自带这些启发式保护，并报告被它跳过、原本符合删除条件的候选：

- 名称含 `Code`、`Code Char`、`Verbatim`、`Preformatted`、`Macro Text`、“代码/源码/程式碼/原始碼”等的段落样式或字符样式；
- 反引号包住的内联代码（如 `` `pip install pandas` ``）；
- `http://`、`https://`、`ftp://`、`www.` URL，电子邮箱，Windows 路径（`C:\...`、`\\server\...`）；
- `{{...}}`、`${...}`、`<%...%>` 占位符。

脚本识别不了语义，也识别不了没有代码样式、没有反引号的代码，或带空格的路径、逐字引文、教学例子。遇到这些内容，调用脚本时用 `--protect=LITERAL` 精确保护字面值（可重复；含空格、以 `-` 开头时写 `--protect=...`），或用 `--protect-paragraph` 保护整段（如 `4`、`7-9`）。

保护范围是字面文本本身：它内部的空格保留，但它两侧的普通空格仍按规则处理。要连两侧排版空格也保留，就把空格一并写进被保护的字面值，或保护整段。无法确认是否安全、或无法确认能保住格式/域/结构时，保留原样并报告位置和原因，不猜着删。

冲突优先级：用户本次的明确要求 > 指定模板/样式的明确例外 > 本 skill 的默认规则。用户说“这篇保留中西文空格”或模板明确要求加空格时，不做默认清理。

## 4. 生成新 `.docx`

1. **起草时就按规则写**：中文与英文/数字相接处不放普通空格；受保护字面内容按其原文照写。
2. 把文档保存为 `.docx`，先标出脚本看不出的受保护范围：`--protect=...` 或 `--protect-paragraph ...`。
3. 对**新生成的文档**运行：

   ```text
   <python> <skill目录>/scripts/remove_spaces.py apply "文档.docx" --all --json
   ```

4. 读 JSON 报告。`ok` 为 `true` 且没有错误后，检查 `summary`、`skipped`、`skipped_paragraphs`、`protected_structures`、`excluded_blocks`、`warnings`。`written` 为 `false` 且 `would_change` 为 `false` 表示本来就无需改动，不是失败。不要因为 `written=false` 就反复重跑。

需要保留原件时加 `--output "新文件.docx"`；要预览候选而不写盘时加 `--dry-run`。默认先写临时包，重新打开核对文本节点和 ZIP 内容后再替换；写入前后都会核对源文件摘要，若源文件在期间被其它程序改写则中止。

## 5. 编辑已有 `.docx`

**只处理本次新增或改动的文字。** 不要顺手清理整篇旧文档；只有用户明确要求整篇规范化时才可对旧文档用 `--all`。新写的句子最好在写入时就按规则写好；受保护内容原样插入。

需要脚本做确定性后处理时：

1. 先只读查看当前正文段落号与文本：

   ```text
   <python> <skill目录>/scripts/remove_spaces.py inspect "文档.docx" --json
   ```

   `paragraphs[].index` 是主正文直接段落编号（从 1 起，不含表格、块级内容控件等；块级控件会在 `excluded_blocks` 单独报告）；`text` 中每个 `U+FFFC` 是一个不可编辑的受保护行内结构/外语片段占位符。`--ranges` 的偏移按这里的 `text` 计：Unicode 码点、从 0 起、结束位不含。

2. 新增整段，或整段全部重写时，只选这些段落：

   ```text
   <python> <skill目录>/scripts/remove_spaces.py apply "文档.docx" --paragraphs 4,7 --json
   ```

3. 只改了旧段落里的部分文字时，只选本次改动覆盖的字符范围：

   ```text
   <python> <skill目录>/scripts/remove_spaces.py apply "文档.docx" --ranges "4:10-25,4:40-47" --json
   ```

   范围必须完整覆盖一整段连续空格时才会删；只切到一部分的候选会被当作 `partially_selected` 跳过并报告，不会删半个边界。

`--all`、`--paragraphs`、`--ranges` 三选一且必填，防止误清洗。`--protect` 和 `--protect-paragraph` 同样适用于以上命令。段落号或范围越界、字段结构不完整、文件被锁、源文件在处理期间被改写、包校验失败时，脚本拒绝写入并保留原件。

## 6. 完成后的告知

根据脚本报告简要说明：改了哪个文件（或输出到了哪里）、删了多少处边界（`boundaries_removed`）共多少个普通空格（`spaces_removed`）、跳过了多少候选（`boundaries_skipped`）及原因（`skipped[].reasons`）。如果 `skipped_paragraphs` 非空，说明哪些段落因修订或语言整段跳过；如果 `protected_structures` 非空，说明有受保护域、内联控件、对象或外语片段未处理。如果 `excluded_blocks` 非空，说明有多少段落位于块级内容控件等非直接结构中未纳入处理。`warnings` 不能略过。预览模式要明确说尚未写入；出错时明确说未改文件。

`skipped` 非空不等于失败。只有 `ok` 才是执行结果；不要把跳过项吞掉后只报“已清理”。

## 7. 脚本速查

```text
python scripts/remove_spaces.py inspect FILE.docx [--json]
python scripts/remove_spaces.py apply FILE.docx --all [--protect=LITERAL] [--protect-paragraph SPEC] [--dry-run] [--output PATH] [--json]
python scripts/remove_spaces.py apply FILE.docx --paragraphs 2,5-7 [--json]
python scripts/remove_spaces.py apply FILE.docx --ranges "2:10-24,2:40-45" [--json]
python scripts/remove_spaces.py --help
```

测试用例在 `tests/test_remove_spaces.py`。
