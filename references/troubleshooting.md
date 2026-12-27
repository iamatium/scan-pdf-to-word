# 排错手册（来自 v1.0.1 实战）

## 1. MinerU CLI 报 `HTTP 401 / A0202 user authenticate failed`

- 先运行 `auth --show` 只确认是否配置（不要打印 Token），检查 48 位左右、无空白字符。
- 若 Token 有效仍 401：让用户到 `https://mineru.net/apiManage/token` 重新生成 **API Token**（`sk-` 开头）并重新运行 `auth`。旧格式 Token 会被服务器拒绝。
- 不要直接把 Token 贴进对话或写进脚本/日志。

## 2. Windows 安装被安全策略拦截

`irm https://.../install.ps1 | iex` 会被拦截。读取脚本内容确认它只是下载单个 exe 后，手动执行 `Invoke-WebRequest` 下载到 `~/.mineru/bin/mineru-open-api.exe`，再 `Unblock-File`。

## 3. 页数比原稿多很多

常见原因：MinerU 把插图输出为 13–15 cm 宽，而原稿多为 5–7 cm；同时自动编号占行。
处理：用 `--img-scale 0.38` 恢复原图比例；删除自动编号并按 Markdown 题号补回文字题号；再用 layout JSON 控制成排图与分页。

## 4. 悬挂缩进不生效 / 折行未对齐

- `Normal` 带 `firstLineChars="200"`，子样式若不显式清零，字符缩进会压过厘米悬挂缩进。用 `_clear_inherited_indent_chars()` 清除并写 `firstLineChars=0`、`hangingChars=0`。
- 题号/选项标记用全角点后，按标记实际宽度设悬挂缩进：1–9 题 0.556 cm，10–20 题 0.74 cm，选项统一 0.74 cm。
- 用 PDF 文本坐标核验折行：Pronto 用 PyMuPDF `get_text("dict")` 比较行 `bbox[0]`。

## 5. 一题被拆到两页或出现大片空白

- `keep_with_next` 串成长链（图 → 图注 → 下一题）会把整串推到下一页，造成空白。只在「题干/选项 → 插图」和「插图 → 图注」之间绑定，且图后若不是图注则不绑定。
- 对题块内的段落设 `keep_together`（段内不跨页）和除末段外 `keep_with_next`（题块同页）。
- 浮动图（anchor）可能干扰分页；必要时改用成排表格或显式 `page_break_before_q`。
- 若仍对不齐原稿分页，直接使用 `page_break_before_q` 按原稿位置强制分页。

## 6. 字符化公式触发红波浪线

字符化后数学字母串不再是公式对象，Word / 编辑器会做英文拼写检查并标红（如 `sinθ≈tanθ`、`xOy`、`b′:b`）。不打印，但影响观感。
处理：给全部文本 run 加 `<w:noProof/>`（本脚本已默认启用）。

## 7. `mgtanθ` 中 `tan` 仍是斜体

MinerU 常把公式字符拆成多个 run（`m`、`g`、`t`、`a`、`n`、`θ`）。必须先合并相邻的简单文本 run 再做正则替换，并放宽边界正则（如 `tan` 后可直接跟 `θ`）。
同理，拆 `v` 单独设 Book Antiqua 斜体时也要处理混在正文 run 里的情况。

## 8. 目标 DOCX 无法覆盖

文件被 WorkBuddy 预览面板或 Word 打开时会被锁定，覆盖失败。
处理：另存新文件名交付；通过 `edsdk.py call get_pool_status` 查看编辑器池，必要时请用户关闭预览后再同步回原文件名。不要强杀 Word 进程。

## 9. OCR 误识与「只改版式不改内容」

样张中 MinerU 把第 20 题 c 小问的 `x=f/2` 误识为 `x=f/4`。按规范保持原样，在交付说明中列清单请用户对照原书确认；用户确认后再改。

## 10. 图注编号错乱

OCR 可能把「图3/图4」识成「图2/图A」或漏识。可用 layout JSON 的 `rows[].captions` 覆盖，并在交付说明中列出修正项。
