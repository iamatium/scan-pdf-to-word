---
name: scan-pdf-to-word
description: "扫描版 PDF（尤其是高中理科教辅、试卷、整本书）转可编辑 Word 并按原版版式精排。当用户要求把扫描件/影印件/图片版 PDF 转成 Word、docx、可编辑文档，或要求转换后保留原题号、选项、公式、插图位置与页码时使用本技能。"
agent_created: true
metadata:
  version: "1.0.1"
  date: "20261227"
  author: "iamatium"
---

# 扫描版PDF转WORD　v1.0.1（20261227）

把扫描版/影印版 PDF 转成**流式可编辑的 Word**，并尽可能还原原版版式：题号全角点悬挂缩进、选项对齐、公式字符化、物理量字体、插图位置、页码与页眉。以高中理科教辅和试卷为样板，其他中文书稿可沿用。

## 原则

1. **只改版式，不改内容**。发现 OCR 误识、错别字或科学性错误，列清单交用户确认，不擅自改正文；明显的转换错误（缺字、乱码）可改但逐条列出。
2. **一切格式走样式**，不做逐段手工调整。
3. **先出样张确认，再排全书**。整本书按章/按 20–50 页分批处理，避免内存耗尽与错误扩散。
4. **不改动原 PDF**，输出另存新文件。
5. **Token 不经过对话**。API Token 由用户在自己的终端配置，不写入日志、脚本或仓库。

## 流程

### 1. 评估与选型

先运行 `python scripts/check_pdf.py <书.pdf>` 查看页数、文件大小、文字层字符数与页面尺寸，再确认：

| PDF 类型 | 路线 |
|---|---|
| 有文字层、纯文字 | 可直接用 `pdf2docx` 或 MinerU `pipeline` 档 |
| 扫描版、影印版、公式/图表多 | **MinerU 云端 `vlm` + `--ocr`**，用本技能 |
| 涉密、不能上传云端 | 不调用云端；本地 MinerU 需 CUDA 显存 ≥4 GB、内存 ≥16 GB、磁盘 ≥20 GB，先核对硬件再决定 |

明确三件事：页数、是否横排简体中文、用途（重新排版且大体同原版 / 只改局部文字）。若本机无 NVIDIA GPU 且磁盘紧张，直接走云端并告知用户文件会上传至 mineru.net。

### 2. 安装官方 CLI 与配置 Token

Windows 单文件二进制，无需 Python 环境。**不要用 `irm ... | iex` 远程执行脚本**（易被安全策略拦截），手动下载：

```powershell
$dir = Join-Path $HOME '.mineru\bin'
New-Item -ItemType Directory -Path $dir -Force | Out-Null
$dest = Join-Path $dir 'mineru-open-api.exe'
Invoke-WebRequest -Uri 'https://cdn-mineru.openxlab.org.cn/open-api-cli/latest/mineru-open-api-cli-windows-amd64.exe' -OutFile $dest -UseBasicParsing
Unblock-File -Path $dest -ErrorAction SilentlyContinue
& $dest version
```

让用户在自己的 PowerShell 窗口中自行配置 Token（保存到 `~/.mineru/config.yaml`）：

```powershell
& "$HOME\.mineru\bin\mineru-open-api.exe" auth
```

用 `auth --show` 只检查「是否已配置」，不读取 Token 内容。若报 `HTTP 401 / A0202 user authenticate failed`，指引用户到 `https://mineru.net/apiManage/token` 核对或重新生成 **API Token**（`sk-` 开头），不要猜 Token 格式。

### 3. 整本解析

```powershell
& "$HOME\.mineru\bin\mineru-open-api.exe" extract "书.pdf" -f docx,md -o "输出目录" --model vlm --ocr --language ch --timeout 1200
```

同时导出 `.docx` 与 `.md`（Markdown 用于取题号顺序和核对内容）。单文件限制以 MinerU 当前文档为准；超限时按页拆分后分批转换再合并。

### 4. 质检转换结果

用 `python -c` 读取 DOCX 并核对：段落数、图片数 `w:drawing`、公式数 `m:oMath`；去空白后比对原稿文字层与 `a152.md` 关键句；随机抽 2–3 页渲染原 PDF 与转换结果对照。记录 OCR 可疑处（如分式 `f/2` 被识成 `f/4`），留待用户确认。

### 5. 排版整理

核心脚本 `scripts/format_docx.py` 完成全部版式工作：

```bash
python scripts/format_docx.py 原始.docx 排版.docx \
  --header "页眉书名" --start-page 148 --img-scale 0.38 \
  --md 原始.md --layout-json layout.json
```

脚本按序执行：拆段（行内选项 / 强制换行）→ 样式驱动 → 页面与页眉页码 → 悬挂缩进与题号/选项全角点 → 按 layout JSON 还原插图浮动/成排与分页 → 选择题括号四空格 → 公式字符化 → 物理量字体与三角函数正体 → 题块同页 → 全部文本 run 加 `w:noProof` → 插图转灰度。

参数与 layout JSON 字段见 `references/layout-json.md`；完整排版规范见 `references/typesetting-spec.md`。常用约定：

- 题号 `1．`、`2．` 与选项 `A．`、`B．` 用**全角点 + 宋体 + 点后无空格**；折行与点后文字严格对齐（按标记实际宽度设悬挂缩进，并切断 `Normal` 继承的 `firstLineChars`）。
- 选择题题干末尾括号统一为 `（    ）`（精确 4 个空格）。
- 全卷两端对齐 `JUSTIFY`；标题、插图、图注居中。
- 栏目题头（如「一、单项选择题」）五号（10.5 pt）微软雅黑、不加粗。
- 公式优先字符化（上下标用字符格式、根号用 `√`）；确实无法字符化的复杂公式才用 LaTeX 格式。
- 三角函数 `tan` / `sin` / `cos` 正体；速度字母 `v` 用 **Book Antiqua 斜体**；其余物理量斜体 Times New Roman。
- A4、上下 2.5 cm、内侧 2.5 cm、外侧 2.0 cm 对称页边距；正文宋体 10.5 pt、行距 1.3；插图灰度且不越版心。

### 6. 预览与目检

Windows 用 `scripts/export_preview.ps1` 调用本机 Word 导出 PDF 并取页数，再用 PyMuPDF 渲染逐页目检：

```powershell
powershell -File scripts/export_preview.ps1 -Src "排版.docx" -Pdf "预览.pdf"
```

核对：页数与原稿是否一致、无大片空白、题块不被拆页、图随题走、折行左边界坐标对齐、红波浪线是否消除。若目标 DOCX 被预览器或 Word 占用导致无法覆盖，先另存新文件名并提示用户关闭占用，切勿强杀进程。

### 7. 交付

交付排版后的 `.docx` 与预览 `.pdf`，并说明：页数、图片/公式数量、与原文的差异清单（OCR 误识、图注修正等）、哪些内容未经改动待确认。

## 环境依赖

- Python 3.9+，依赖 `python-docx`、`Pillow`、`PyMuPDF`（预览检查）；检测脚本用 `pypdf`。
- MinerU 官方 CLI `mineru-open-api`（v0.5.9 验证通过）及 mineru.net API Token。
- Windows 预览导出需要本机 Microsoft Word（COM）；无 Word 时可用 LibreOffice 替代。

## 参考

- `references/typesetting-spec.md`：完整排版规范（页面、字体、样式、公式、插图、检查清单）
- `references/layout-json.md`：layout JSON 字段说明与样张配置
- `references/troubleshooting.md`：实战问题与修复办法（401、悬挂缩进、分页链、红波浪线、文件占用等）

## 版本记录

- v1.0.1（20261227）：总结「综合练习三」9 页扫描/转换样张的完整实践，含 MinerU 云端流程、题号与选项全角点对齐、公式字符化、物理量正斜体、插图还原、两端对齐与拼写检查抑制。
