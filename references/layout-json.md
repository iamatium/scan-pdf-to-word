# layout JSON 说明

MinerU 输出的 DOCX 只保留阅读顺序，插图位置会丢失。通过 `--layout-json` 传入一份按原稿目测/坐标量得的配置文件，把每张图放回原位，并控制分页、括号与题号。完整样例见 `scripts/layout.example.json`。

## 顶层字段

| 字段 | 类型 | 说明 |
|---|---|---|
| `float_right` | 数组 | 单图右侧浮动、文字环绕的配置 |
| `rows` | 数组 | 多图成排（表格实现）配置 |
| `choice_questions` | 整数数组 | 需要在题干末尾加 `（    ）` 四空格括号的选择题题号 |
| `page_break_before_q` | 整数数组 | 在这些题的题干前强制分页，用于对齐原稿分页 |
| `page_break_before_option_q` | 整数数组 | 在这些题的第一个选项前强制分页 |
| `keep_with_next_q` | 整数数组 | 这些题的题干与后续选项/图强制同页 |

## `float_right` 条目

```json
{"image": 0, "q": 4, "anchor": "options", "width": 4.2}
```

| 键 | 说明 |
|---|---|
| `image` | 图片序号（0 起，按 DOCX 中 `w:drawing` 出现顺序，可用检查脚本列出） |
| `q` | 归属题号 |
| `anchor` | 锚点位置：`options`（该题选项区）或 `subq1` / `subq2` / `subq3`（第 N 个小问） |
| `width` | 图片宽度（cm） |
| `v_offset` | 可选，相对锚点垂直偏移（cm），用于微调上下位置 |

## `rows` 条目

```json
{"images": [20, 21], "widths": [6.2, 5.2], "cols": [8.0, 8.0], "captions": ["图3", "图4"]}
```

| 键 | 说明 |
|---|---|
| `images` | 本排图片序号列表 |
| `widths` | 每张图宽度（cm），与 `images` 一一对应 |
| `cols` | 每个表格列宽（cm），与 `images` 一一对应 |
| `captions` | 可选，覆盖自动识别的图注文字（用于修正 OCR 误识的图号） |

## 制作步骤

1. 渲染原 PDF 每一页，记录每张图所在页、所属题号、大致尺寸（cm）与左右位置。
2. 列出排版稿中 `w:drawing` 的顺序与所在段落，建立「图片序号 ↔ 原稿图片」映射。
3. 单图且右侧有文字的写 `float_right`；多图并排的写 `rows`。
4. 根据原稿分页写 `page_break_before_q`，根据原稿选择题写 `choice_questions`。
5. 生成后导出 PDF 逐页对照，微调 `width`、`v_offset`、`page_break_before_q` 直到页数与图文位置贴近原稿。

## 命令示例

```bash
python scripts/format_docx.py a152.docx a152_排版.docx \
  --header "高三物理总复习测试" --start-page 148 --img-scale 0.38 \
  --md a152.md --layout-json scripts/layout.example.json
```

`--img-scale` 是全局缩放系数（相对 MinerU 输出图宽），用于快速恢复原稿比例；`layout.json` 中给定的 `width` 优先级更高。
