# NATIVE-TABLES — 真实二维数据表的原生 PowerPoint 表格流程

## 判定：什么才是“真表”

满足以下之一才算 D 类，必须 `<a:tbl>`：有表头行 + 多列 + 多个数据行；行列有语义对应；可逐格读出文本/数值。

- 表格截图、位图 -> 不允许。
- 用一堆文本框/矩形拼表格 -> 不允许。
- 多列表格是“一维列表式项目说明”时按 A 类的标题/说明文本做，不要误投成表；拿不准时以“是否需要行×列二维索引”为准。
- 版式容器（如 9 列的卡片、时序流程）不是数据表；按 B/A 类。

## 1. 从 PDF 发现网格

1. `pdf_probe.py` 的 `DRAWINGS SUMMARY` 常能看到重复 fill 矩形：表头 `#5B9BD5`、正文 `#EAEFF7`/`#D2DEEF` 等，白色 stroke 是网格线。
2. 用 `page.get_drawings()` 的 `rect` 求列边/行边：所有填充矩形左/右边界去重成 xs，上/下边界去重成 ys。验证 `ys` 与 `xs` 的每个格子都有对应填充。
3. 每格文本：`page.get_text('text', clip=cell_rect, sort=True)`；clip 要向内缩 ~0.12pt，避开边框；`clean()` 只做每行 strip / 去空行，保留原文换行。
4. 先打印每格 `repr()`；对照 160dpi 源页渲染逐格目视，确认标点、全半角、数字、空格。
5. 保存 `pNN_table_grid_draft.json`：`xs`、`ys`、`cells`。

示例：

```python
import pymupdf as fitz
doc = fitz.open(pdf); page = doc[pno-1]
xs = [...]   # column edge (pt), length = cols+1
ys = [...]   # row edge (pt), length = rows+1
cells = []
for r in range(len(ys)-1):
    row=[]
    for c in range(len(xs)-1):
        clip=fitz.Rect(xs[c]+0.12, ys[r]+0.12, xs[c+1]-0.12, ys[r+1]-0.12)
        row.append(clean(page.get_text('text', clip=clip, sort=True)))
    cells.append(row)
```

## 2. Payload 字典

`native_tables.py` 接受 `{"tables": [TABLE, ...]}`。TABLE 示例：

```json
{
  "page": 47,
  "name": "p47_international_projects",
  "bbox_pt": [53.96, 75.71, 906.04, 494.87],
  "column_widths_pt": [56.29, 444.85, 87.69, 74.25, 102.0, 87.0],
  "row_heights_pt": [33.79, 27.33, 88.88, 27.33, 46.02, 57.77, 41.49, 40.94, 55.61],
  "header_rows": 1,
  "merges": [],
  "cells": [["序号", "项目名称", "…"]],
  "style": {
    "header": {"fill":"#5B9BD5","font":"Microsoft YaHei","ea":"Microsoft YaHei","size":12.0,"bold":true,"color":"#FFFFFF","align":"center","margins":[0.8,0.8,0.1,0.1],"line_spacing":1.0},
    "first_column": {"fill":"#5B9BD5","font":"Microsoft YaHei","ea":"Microsoft YaHei","size":12.0,"bold":true,"color":"#FFFFFF","align":"center","margins":[0.5,0.5,0.1,0.1]},
    "columns": {"1": {"fill":"#EAEFF7","font":"Microsoft YaHei","ea":"Microsoft YaHei","size":12.0,"bold":false,"color":"#000000","align":"left","margins":[5.26,0.8,0.1,0.1]}},
    "body": {"fill":"#EAEFF7","font":"Microsoft YaHei","ea":"Microsoft YaHei","size":12.0,"bold":false,"color":"#000000","align":"center","margins":[0.5,0.5,0.1,0.1]}
  },
  "border": {"color": "#FFFFFF", "width_pt": 1.0}
}
```

- style 解析顺序：header 行 → 第0列 `first_column` → `columns[str(c)]` → `body`。
- `margins` 顺序：[left, right, top, bottom]（pt）；默认 [0.5,0.5,0.1,0.1]。
- `align` = center / left / right / justify；`valign` = middle（默认）/top/bottom。
- `merges` 元素 = `{"row":0,"col":1,"row_span":1,"col_span":2}`。被合并覆盖的格文本留空，验证用 `cell.is_spanned`。
- `cells` 中换行用 `\n`；每行是独立段落，`line_spacing` 默认 1.0。
- 不需要在 style 重复 header_rows；`header_rows` 在 table 顶层（本技能仅把 `r < header_rows` 的行当 header）。

## 3. 页面占位与 insert

1. builder 在表格 bbox 放一个白色 rect：`id='p47-native-table-slot'`，完整名字符合 `p\d+-native-table-slot`。
2. 正常导出 raw PPTX（SVG gate 通过）。
3. 运行：

```powershell
& $py -X utf8 "$SKILL_DIR/scripts/native_tables.py" insert raw.pptx payload.json out.pptx
& $py -X utf8 "$SKILL_DIR/scripts/native_tables.py" verify out.pptx payload.json --out verification.json --forbid-placeholders
```

`insert` 会找所有 `pNN-native-table-slot`，只插 payload 中有 page 的槽；没 payload 的槽会保留并 warning。正式批量时**必须把全部表 payload 传入**，之后 `--forbid-placeholders` 确保无残留。

`native_tables.py` 的插入细节（与已验证实现一致）：
- 使用 No Style, No Grid tableStyleId `{2D5ABB26-0587-4C30-8999-92F81FD0307C}`；`first_row=false` 等 banding 全关，所有 fill/border 显式写入；
- 先设列宽/行高，逐格 solid fill、四边 white 1pt border、margins、vertical anchor；
- `run.font.name` 设西文字体，并在 `a:rPr` 下写 `a:ea`（eastAsia）为同/指定字体；`size`、`bold`、`color` 显式设置；
- **空单元格**必须写一个短 run（例如 size 9.96pt 或按该格字号）+ `endParaRPr` 的 sz/b/fill，否则 PowerPoint 的 18pt 默认段落标记会把行撑高。
- 合并用 `cell.merge` 后再填文本，覆盖格不再写文本。

## 4. 逐格验证（必须）

`verify` 检查：表维度、表框 left/top/width/height、列宽/行高、合并 origin/span/covered 空、有效格文本（按行 strip 归一化换行）、fill、font(西文)、ea、size、bold、color、alignment。
必须看到 `errors: []` 且 `cells_text_verified` 等于有效格数。

## 5. PowerPoint COM 行高实测（必须）

```powershell
$ps32 = 'C:/Windows/SysWOW64/WindowsPowerShell/v1.0/powershell.exe'
& $ps32 -NoProfile -ExecutionPolicy Bypass -File "$SKILL_DIR/scripts/inspect_ppt_table_rows.ps1" -PptxPath final.pptx | Tee-Object $work/table_metrics.txt
& $py -X utf8 "$SKILL_DIR/scripts/table_height_check.py" "$work/table_metrics.txt" payload_all.json --out $work/height_checks.json
```

- PowerShell `Tee-Object` 默认写 UTF-16 LE；`table_height_check.py` 自动识别 UTF-16/UTF-8。
- 实测值 vs `row_heights_pt`：max diff ≤ 0.01pt，表高/宽/left/top 同样要对。`all_ok=true` 才可交付。
- **只做 verify 不够**：python-pptx 读出的行高只是写入值，PowerPoint 可能因为段落/字号/margin 把行撑大。必须 PowerPoint 实际打开量测。
- 一旦某行被撑大：检查空 run 的默认 18pt、margins、line_spacing、字体/字号、`word_wrap`。回到 payload 调整，重新 insert，不要直接改 pptx。

## 6. 小样 → 批量

1. 为第一张真表创建独立 `project/pNN_native_table_pilot/`（仅 1 张 SVG + header logo 等最小资源）。
2. 先 gate → raw → insert → verify → PowerPoint 实际导出 slide1 → COM 量测 → 目视。全部通过后，再开始其他页。
3. 把该页表插进完整 raw 时，一次性传全部表：旧表 payload + 新表 payload = 合并 payload。
4. 合并后再次 verify、再次 PowerPoint 渲染（全 deck）与 COM 量测；旧表的 slide XML 应保持逐字节一致（回归检查）。
5. 小样 payload 可只 1 表用于小样；`native_tables.py` 的 `--forbid-placeholders` 只应在大样/最终合并时使用。

## 7. PowerPoint 样式差异提醒

- 表格文本可能因中文自动换行不同；用原始 PDF 的行断点 + 足够列宽，不要靠自动换行。
- `Rtl`/`lang` 会继承；若中文 segmentation 异常，确认 `a:ea` 字体。
- 默认表格 style 会覆盖显式填充的观感；设 tableStyleId 并把 first_row/banding 关掉，显式填每格。
- `columns` 只有 data rows 的覆盖；header 的统一样式用 `header`；如果 header 的某列要不同，先扩表工具或拆开逻辑，不要往 PPTX 手工补。
