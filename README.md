# 扫描版PDF转WORD

> Agent Skill：扫描版/影印版 PDF 转流式可编辑 Word，并按原版版式精排（题号、选项、公式、插图位置、页码与页眉）。

[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
![Agent Skill](https://img.shields.io/badge/Agent%20Skill-SKILL.md-1F3A5F)
![Version](https://img.shields.io/badge/version-1.0.1-1F3A5F)

当前版本 **v1.0.1**（20261227）。作者：iamatium。

## 它能做什么

- **整本扫描书转可编辑 Word**：调用 MinerU 云端 `vlm` + OCR，先做版面分析再按阅读顺序重建，输出真正的段落、表格、图片，而不是「背景图 + 绝对定位文本框」。
- **先评估再动手**：检测页数、文字层、页面尺寸与本机硬件，区分文字版 / 扫描版 / 是否可上传云端，避免选错路线。
- **Token 不经过对话**：API Token 由用户在自己的终端运行 `auth` 配置，技能只读「是否已配置」状态。
- **只改版式不改内容**：删除自动编号与强制换行，按 Markdown 补回文字题号；OCR 误识列清单交用户确认，不擅改正文。
- **题号与选项精确对齐**：全角点 `．` + 宋体 + 点后无空格；按标记实际宽度悬挂缩进，折行与点后文字严格对齐；选项统一左边界，选择题括号统一 4 个空格。
- **公式优先字符化**：能用普通字符表达的一律字符化（上下标用字符格式、根号用 `√`），确实无法字符化的复杂公式才用 LaTeX 格式。
- **物理量字体规范**：三角函数 `tan`/`sin`/`cos` 正体；速度字母 `v`（含下标、撇号、`v-t`）Book Antiqua 斜体；其余物理量斜体 Times New Roman，单位与数字正体。
- **还原原稿插图位置**：按 layout JSON 把单图放回右侧文字环绕、多图成排居中并带图注，尺寸贴近原稿，统一转灰度。
- **全卷两端对齐**，栏目题头五号微软雅黑不加粗，页眉靠右、页码居中且可指定起始页，题块不跨页。
- **消除拼写检查红波浪线**：给全部文本 run 加 `w:noProof`，字符化公式不再被编辑器当成英文单词标红。
- **可验证**：导出 PDF 预览，用文本坐标核验折行对齐，比对文字、图片、公式对象数量，并逐页目检。

## 安装

### 方式一：放入 Agent 的 skills 目录

将本仓库根目录（含 `SKILL.md`）复制到所用 Agent 的 skills 目录，并重命名为 `scan-pdf-to-word`：

| 平台 | 位置 |
|---|---|
| WorkBuddy（用户级） | `~/.workbuddy/skills/scan-pdf-to-word/` |
| WorkBuddy（项目级） | `<项目>/.workbuddy/skills/scan-pdf-to-word/` |
| Claude Code | `~/.claude/skills/scan-pdf-to-word/` |
| Codex | `~/.codex/skills/scan-pdf-to-word/` |

### 方式二：导入 .skill 包

下载 Releases 中的 `scan-pdf-to-word-workbuddy-v1.0.1.zip`（或改名为 `.skill`），在支持导入的客户端中直接导入。

### 方式三：自行打包

```bash
python tools/build_market.py
```

生成的 `dist/scan-pdf-to-word-workbuddy-v1.0.1.zip` 符合 WorkBuddy 技能市场包格式（市场展示字段在打包时注入，根目录 `SKILL.md` 保持跨客户端兼容）。

## 使用

直接用自然语言触发，例如：

- 「把这本扫描版 PDF 转成 Word，版式尽量和原书一样」
- 「把桌面上的 a152.pdf 转成可编辑 Word，按原版页码排」
- 「这份影印教材转成 docx，公式和插图位置要保留」

技能会按「PDF 评估 → 安装 CLI / 配置 Token → MinerU 解析 → 质检 → 排版整理 → 导出预览目检 → 交付」流程执行。

## 环境依赖

| 组件 | 用途 | 说明 |
|---|---|---|
| Python 3.9+ | 排版脚本 | `pip install python-docx Pillow PyMuPDF pypdf` |
| MinerU 官方 CLI | PDF 解析 | `mineru-open-api.exe` v0.5.9 验证通过，Windows 单文件、零依赖 |
| mineru.net API Token | 云端 OCR | 用户自行在 `https://mineru.net/apiManage/token` 领取并运行 `auth` 配置 |
| Microsoft Word（Windows，可选） | 导出 PDF 预览 | 通过 COM 调用；无 Word 时可用 LibreOffice |

本地部署 MinerU 需 CUDA 显存 ≥4 GB、内存 ≥16 GB、磁盘 ≥20 GB；不满足时走云端。

## 快速命令

```powershell
# 1. 检测 PDF
python scripts/check_pdf.py "C:\Users\Think\Desktop\a152.pdf"

# 2. 安装 MinerU CLI（Windows，手动下载，不用 irm|iex）
$dir = Join-Path $HOME '.mineru\bin'
New-Item -ItemType Directory -Path $dir -Force | Out-Null
Invoke-WebRequest -Uri 'https://cdn-mineru.openxlab.org.cn/open-api-cli/latest/mineru-open-api-cli-windows-amd64.exe' -OutFile (Join-Path $dir 'mineru-open-api.exe') -UseBasicParsing
& "$dir\mineru-open-api.exe" auth        # 由用户自行输入 Token

# 3. 整本解析
& "$HOME\.mineru\bin\mineru-open-api.exe" extract "书.pdf" -f docx,md -o "out" --model vlm --ocr --language ch --timeout 1200

# 4. 排版整理
python scripts/format_docx.py "out\书.docx" "out\书_排版.docx" --header "页眉书名" --start-page 148 --img-scale 0.38 --md "out\书.md" --layout-json "scripts\layout.example.json"

# 5. 导出预览 PDF
powershell -File scripts/export_preview.ps1 -Src "out\书_排版.docx" -Pdf "out\书_排版预览.pdf"
```

## 目录结构

```
.
├── SKILL.md                       # 技能主说明（触发词、流程、约定）
├── README.md
├── LICENSE
├── package.json
├── scripts/
│   ├── format_docx.py             # 核心：DOCX 清理、样式、题号/选项、公式字符化、插图、字体
│   ├── layout.example.json        # layout JSON 样例（9 页样张配置）
│   ├── check_pdf.py               # PDF 页数/文字层/尺寸快速检测
│   └── export_preview.ps1         # Windows 用 Word 导出 PDF 并取页数
├── references/
│   ├── typesetting-spec.md        # 完整排版规范
│   ├── layout-json.md             # layout JSON 字段说明
│   └── troubleshooting.md         # 实战排错手册
└── tools/
    └── build_market.py            # 打包 WorkBuddy 技能市场上传 zip
```

## 更新记录

- **v1.0.1**（20261227）：以「综合练习三」9 页样张（页码 148–156）为实战样本，沉淀 MinerU 云端转换 + 书稿排版全流程：全角点题号与悬挂缩进、选项对齐、括号四空格、公式字符化、物理量正斜体、插图浮动/成排、全卷两端对齐、`w:noProof`、预览与坐标核验。

## 适用与边界

- 面向中文扫描版/影印版书稿、教辅与试卷，尤其适合高中理科；其他书稿可沿用流程并按原稿调整 layout JSON。
- 扫描件内容会上传至 mineru.net 云端；涉密材料请勿使用云端路线。
- OCR 不可能 100% 准确：模糊字迹、彩页、竖排、手写批注处需人工抽查；按「只改版式不改内容」原则，识别疑问会列清单确认。
- 字符化公式便于直接编辑，但复杂分式和根式在字符化后不如原生公式美观，遇此情况按用户要求改用 LaTeX 格式。

## License

[MIT](LICENSE) © 2026 iamatium
