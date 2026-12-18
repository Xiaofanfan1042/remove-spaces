# remove-spaces

[![Tests](https://github.com/Xiaofanfan1042/remove-spaces/actions/workflows/tests.yml/badge.svg?branch=main)](https://github.com/Xiaofanfan1042/remove-spaces/actions/workflows/tests.yml)

一个用于生成和编辑 Word `.docx` 的 Agent Skill：删除中文正文里汉字与 ASCII 英文字母、阿拉伯数字之间多余的普通半角空格，让中文行文更像日常写作习惯，同时保留格式并保护代码、链接、域等不该动的内容。

> **English quick note:** `remove-spaces` is an Agent Skill for Word `.docx` files. It removes ordinary spaces between Chinese characters and ASCII letters/digits in main-body prose while preserving formatting and protected content. It requires Python 3.10+ and `lxml`. Clone this repository into a skills directory (the default folder name `remove-spaces` already matches the skill name), then see the installation commands below.

## 效果示例

```text
用 Python 3 开发 Word 文档，第 3 版。
→ 用Python 3开发Word文档，第3版。

Hello world 你好
→ Hello world你好
```

`Python 3` 里的空格保留；英文词之间的空格、数字与数字之间的空格、中文与中文之间的空格都不动。

## 适用范围

- 只处理 `.docx` 的**主正文**：标题、普通段落、列表项、图表题注，以及正文内超链接的显示文字。
- 不碰表格、页眉页脚、脚注尾注、批注、文本框和形状、文档属性，以及目录、页码、交叉引用等自动域。
- 代码样式、反引号内联代码、URL、邮箱、Windows 路径、占位符、修订段落和显式标记的外语片段会被保护；不确定的候选会保留并报告。
- 只对中文（简繁）生效；日文、韩文和被标成其它非中文语言的段落跳过。未标记且无反证时按中文处理。
- 仅支持普通 `.docx`；不直接处理 `.doc`、`.docm` 或 PDF。

完整规则、生成流程、编辑已有文档时的范围控制和脚本 JSON 字段说明见 [SKILL.md](SKILL.md)。

## 环境要求

- Python 3.10 或更高版本。
- 运行脚本需要 `lxml`；运行测试还需要 `python-docx`。
- DSH（DeepSeek Harness）自带的 Office 运行时已经含有所需库，通常无需另装。

非 DSH 环境安装运行时依赖：

```bash
python -m pip install -r requirements.txt
```

## 安装

> **目录名：** 仓库名与 skill 的 `name` 都是 `remove-spaces`，`git clone` 的默认目录名已经是正确的。安装时保持这个目录名即可，不要自行改成 `remove-space`，因为部分严格校验目录名的 Agent Skills 客户端会要求两者一致。

### DSH 个人级安装（所有工作区可用）

Linux / macOS：

```bash
mkdir -p ~/.dsh/skills
git clone https://github.com/Xiaofanfan1042/remove-spaces.git ~/.dsh/skills/remove-spaces
```

Windows PowerShell：

```powershell
New-Item -ItemType Directory -Force -Path "$HOME\.dsh\skills" | Out-Null
git clone https://github.com/Xiaofanfan1042/remove-spaces.git "$HOME\.dsh\skills\remove-spaces"
```

### DSH 工作区级安装（只对当前项目）

在项目根目录执行（Linux / macOS）：

```bash
mkdir -p .dsh/skills
git clone https://github.com/Xiaofanfan1042/remove-spaces.git .dsh/skills/remove-spaces
```

Windows PowerShell：

```powershell
New-Item -ItemType Directory -Force -Path ".dsh\skills" | Out-Null
git clone https://github.com/Xiaofanfan1042/remove-spaces.git ".dsh\skills\remove-spaces"
```

DSH 新步骤会自动发现该目录；之后直接提出 Word 任务，或显式调用 `/remove-spaces`。

### 其它 Agent Skills 客户端

保持仓库内容完整，把它放进对应工具的 skills 目录，并把目录命名为 `remove-spaces`。各客户端的 skills 路径不同，以各自文档为准。运行时先确保当前 Python 环境已安装 `lxml`。

### 更新

如果你当初是 `git clone` 到 skills 目录的：

```bash
git -C ~/.dsh/skills/remove-spaces pull --ff-only
```

Windows PowerShell 对应：

```powershell
git -C "$HOME\.dsh\skills\remove-spaces" pull --ff-only
```

## 直接使用脚本

在仓库目录里也可以不经过 agent，直接检查或清理文档：

```bash
python scripts/remove_spaces.py inspect "文档.docx" --json
python scripts/remove_spaces.py apply "文档.docx" --all --json
```

`--all` 只用于新生成的文档，或用户明确要求整篇清理的旧文档。编辑已有文档时只处理本次新增或改写的范围：

```bash
python scripts/remove_spaces.py apply "文档.docx" --paragraphs 4,7 --json
python scripts/remove_spaces.py apply "文档.docx" --ranges "4:10-25,4:40-47" --json
```

更多参数见 `python scripts/remove_spaces.py --help`，行为边界与报告字段见 [SKILL.md](SKILL.md)。

## 运行测试

```bash
python -m pip install -r requirements-dev.txt
python -m unittest discover -s tests -v
```

当前版本有 32 项回归测试，覆盖规则边界、run 拆分、格式保留、表格/页眉页脚排除、字段与超链接、样式语言继承、代码与外语保护、修订跳过、范围限定、ZIP 部件保真和写入前校验。GitHub Actions 会在 `main` 分支和 Pull Request 上运行同一套测试。

## 许可

[MIT](LICENSE) © 2026 Xiaofanfan1042
