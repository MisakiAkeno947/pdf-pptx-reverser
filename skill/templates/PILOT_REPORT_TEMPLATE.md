# PILOT — 第 <p> 页「<title>」原生表格单页小样报告

- 小样项目：`project/p<p>_native_table_pilot/`（仅 1 张 SVG + 最小必要资源）
- 小样成品：`pages_x_y_analysis/p<p>_pilot_final.pptx`（1 页，<bytes> bytes，SHA-256 `<hash>`）
- 原始导出：`.../p<p>_pilot_raw.pptx`（表格为占位，不是交付物）
- 证据：`quality_check.txt`、`export.log`、`structure.txt`、`verification.json`、`powerpoint/slide01.png`、`powerpoint_table_metrics.txt`

## 1. 分析：真表判定与网格

<行数×列数、表头、有效格、合并、多行格、表框 bbox、列宽、行高、字号/字体/颜色/对齐。>

## 2. 小样流程与结果

1. builder 生成 1280×720 SVG；表格 bbox 放白色占位 `p<p>-native-table-slot`。
2. SVG 质量检查：1 个 SVG，exit 0、errors=0。
3. 导出：postflight status、slides=1。
4. insert：<rows>×<cols> `<a:tbl>`；verify：rows/cols/merges/cells_text_verified/errors=[]。
5. inspect_pptx：对象计数；无整表截图、无占位残留。
6. PowerPoint 16 打开并导出 1280×720；目视对照源 PDF Δ<Page>。
7. COM 实测：left/top/width/height；行高数组与设计逐行一致（max diff）。
8. 小样 fidelity：MAE、>20%（仅辅助）。

## 3. 文本确认要点

<全半角、空格、换行、特殊字符；多行格；未纠错；NFKC 文本审计 missing/extra。>

## 4. 复现与放行

<命令顺序；通过后才批量；合并 payload 全部表；最终 verify/COM。>
