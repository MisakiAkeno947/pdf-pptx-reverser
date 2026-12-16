# PAGE ROUTES — 第 <start>–<end> 页逐页路线（先分析后制作）

- 源 PDF：`<path>`（页数 / 尺寸 / 只读 SHA-256）
- 分析材料：`pages_<range>_analysis/pageNN.png`（160 dpi）、`pageNN.txt`、补充的 `dump_lines_joined.py` 输出。
- 上一轮基线：`<file>`（页数、bytes、SHA-256）；旧页只读。
- 分类：A 图文/证书/照片；B 关系形状；C 可视图（用户许可才可位图保留）；D 真实二维数据表。

## 总体判断

<概述本章节、A/B/C/D 数量、哪些是真表、是否有小样前置、是否有整页截图风险。>

## 逐页路线表

| 页码 | 源页主题与结构 | 类型 | 制作路线（先分析） |
|---:|---|---|---|
| 1 | <主题/元素> | A/B/C/D | <文本/图片/形状/表格怎样重建；新提取还是复用；是否小样> |
| ... | | | |

## 原生表格重点（如有）

- 行×列、有效格、合并、多行格、表框 bbox、列宽、行高、字体/字号/颜色、对齐。
- 先做 `project/pNN_native_table_pilot/` 单页小样；通过 quality gate、verify、PowerPoint 渲染、COM 行高后再批量。

## 图片与资源计划

- 新提取 <n> 个 xref：<列表>。
- 复用已验证资源：<xref → file, SHA 相同>。
- 裁剪：<xref, crop 像素/原因/最终放置>。
- 页眉/页脚模板沿用已验证 builder。

## 验收路线

- SVG gate：exit 0、errors=0、blocking=0。
- 导出 postflight：passed / passed-with-warnings。
- 原生表 verify errors=[]；COM 行高=设计。
- PowerPoint 16 实际渲染；文本审计 missing=0/extra=0；旧页回归。
- 报告、START/WORKFLOW/QUICKSTART/NEXT_CHAT_PROMPT、manifest、ZIP 独立更新。
