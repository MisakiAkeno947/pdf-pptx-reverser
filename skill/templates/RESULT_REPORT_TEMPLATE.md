# PDF → 可编辑 PPTX 阶段结果报告（第 <start>–<end> 页）

- 源 PDF：`<path>`（<n> 页，<w>×<h> pt，只读，SHA-256 `<hash>`）
- 本批：第 <start>–<end> 页（<n> 页）。前 <prev> 页沿用交接基线，未修改；合并交付为 `<final.pptx>`（<N> 页，<bytes> bytes，SHA-256 `<hash>`）。
- 上一轮基线：`<baseline.pptx>`；历史基线保留未动。
- 工具链：ppt-master-comfyui Quick / SVG→DrawingML 导出；真实表用 `python-pptx` 受控后处理（原生 `<a:tbl>`）；Microsoft PowerPoint 16.0 实际渲染验收。
- 本报告是独立 Markdown，未写入 PPT 正文/备注；`notes_parts=[]`、`placeholders=[]`。

## 1. 结论

<逐页完成情况、A/B/C/D 分类统计、是否小样/无整页截图、旧页回归结果。>

## 2. 逐页路线分析与结果

| 页码 | 主题 | 类型 | 采用路线 | 最终结果（文本框/图片/其他原生形状/表格/分组） |
|---:|---|---|---|---|
| ... | | | | |
| **本批合计** | | | | |

## 3. 原生表格：单页小样、批量与逐格验证

### 3.1 先做单页小样

<pilot 项目路径、pilot 文件/哈希/页数、gate、verify、PowerPoint 渲染、COM 行高结果。>

### 3.2 本批新原生表

| 页码 | 表格名 | 行×列 | 合并 | 有效格 | 表框 | COM 表高 | verify |
|---|---|---:|---:|---:|---|---:|---|

### 3.3 内容与样式要点

<字体、字号、填色、对齐、多行格、原文照录要点。>

## 4. 对象统计与原生性

<逐页对象表与总计数、与基线的 delta、notes/placeholder。>

## 5. 验收检查

1. SVG 质量检查：exit 0、errors=0、blocking=0；warnings 的解释。
2. 导出 postflight：status、quality_gate、slides、warnings。
3. PowerPoint 16 实际渲染：<N> 页 PNG；逐页目视结论。
4. 文本召回：每页 missing/extra；归一化字符数。
5. 原生表逐格验证 errors=[]。
6. notes=0 / placeholders=[] / gradient_text_runs。
7. 旧页回归：ZIP 旧部件计数/5 个允许变化、旧 PNG 哈希、逐页对象审计。
8. 最终文件大小与 SHA-256。

## 6. 版式保真度指标（辅助）

<每页 MAE / >20 差异比例、均值；说明它只辅助，不代替目视。>

## 7. 图片资源、裁剪与已知限制

<新提取/复用/裁剪/全透明层/文字阴影位图处理/裁剪的关键原因/其他限制。>

## 8. 交付物与关键文件

<文件表>

## 9. 完成定义核对

- [ ] ...
