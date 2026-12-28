---
name: pdf-pptx-reverser
description: 仅用于“简单”PDF 演示稿的辅助重建为可编辑 PPTX：页面有文本层，内容主要是少量普通文字、简单形状、独立图片和简单表格；复杂稿不适用——扫描/图片型 PDF、复杂图表与流程图、密集公式、复杂多栏版式、复杂表格或大规模高保真生产请改用专业工具或人工。复杂程度是否合适先用 quality_gate.py preflight 和人工判断。Turn only simple PDF slide decks into editable PowerPoint decks; not for complex layouts or scanned documents.
whenToUse: 用户要求把简单的、带文本层的 PDF 演示稿转为可编辑 PPTX，或对既有输出做质量验收时使用。若输入是扫描件、复杂图表/公式/多栏版面、复杂表格或要求严格像素级/大规模交付，不要使用本技能，先明确告知不适用。
---

# PDF → 可编辑 PPTX 逆转器（v0.2.0）

> 适用：把**简单的 PDF 演示稿**（有文本层、少量普通文字/简单形状/独立图片/简单表格）逆向重建成真正可编辑的 PowerPoint；也用于续做、修复、验收已有转换项目。
> `SKILL_DIR` 是本技能资源的绝对目录（加载结果 `<skill_resources>` 会给出）。下面命令中的 `$SKILL_DIR` 都替换成该目录。

## 适用范围（硬限制，先读）

**本 Skill 仅适用于简单 PDF 演示稿的辅助转换；复杂 PDF 演示稿不适用。**

- **可以尝试的简单稿：**带完整文本层；建议先做 1–5 页小样；页面主要是标题、段落/列表、少量简单形状、独立照片/Logo；如果有表格，只是少量结构清晰的表；用户接受 Agent 辅助 + 人工复核，并愿意在 PowerPoint 中打开验收。
- **复杂稿不要接：**扫描/图片型 PDF（无文本层）；有大量复杂关系图、流程图、数据图/Excel 图表、3D/艺术字/密集公式；多栏杂志式排版；大量旋转、裁切、嵌套组合、浮动装饰；复杂合并/超大表格；动画、音视频；要求严格像素级还原、批量无人值守或高一致交付的稿件。
- **随时可以停止：**即使 preflight 通过，如果读稿后发现某一页复杂度明显超出上述“简单稿”，应停止这一页/整个任务，向用户说明“本技能仅面向简单转换，复杂稿不适用”，建议改由人工或更专业的工具处理，**不要硬做、不要静默用整页图片替代**。

## 硬规则（不得妥协）

1. **正文/标题/列表/表格文字/图注/页眉/页脚/页码必须原生可编辑**；照片、证书、Logo 各自是独立图片对象。禁止把整页截图当“可编辑幻灯片”。
2. **真实二维数据表必须是真正的 PowerPoint 表格 `<a:tbl>`**：逐格填回、逐格反查，不得用文本框拼网格或截图。第一张真表先做**单页小样**并跑通验证，通过后才批量。
3. **不要改动已完成页**。每轮先记录基线 SHA-256/bytes；最终必须做旧页回归（ZIP 旧部件 SHA 对比 + 旧页 PowerPoint 重渲染 PNG 哈希 + 逐页对象审计）。
4. **结果报告/说明是独立文件，不进 PPT**；导出必须 `--no-notes`，交付前确认 `notes=0`、`placeholders=[]`。
5. **源 PDF 只读**，不做“语义纠错”：只按 PDF 文本层转录，保留原文全/半角、空格、换行、标点和特殊字符。
6. **证据优先**：不能只说“成功”。必须给出质量检查 exit 0/errors=0、逐格验证、实际 PowerPoint 打开渲染、文本召回、行高实测、旧页回归等证据；不能验证的部分如实说明。
7. **兼容性不能省**：主交付 `.pptx` 只用 ECMA-376 1st edition（PowerPoint 2007 已有）的命名空间/元素；跑 `compat_audit.py` 的 `baseline_2007_clean=true`，并在 Office 16 实际渲染 + `.ppt` 另存/重开/回存验证。不要宣称“每代 2007–365 都实机测过”，本环境只能做到 L0+L1+L2（见 `references/COMPATIBILITY.md`）。

## 推荐工具链

- **最低需求按用途分层：**基础使用与静态质检（`doctor` / `preflight` / `audit`）需要 DSH `^0.4.0-rc.1`、Python 3.12 和锁定的 `requirements.txt`，**不需要** PowerPoint 或 `ppt-master-comfyui`；完整转换导出另需 `ppt-master-comfyui`（本版验证到 6.10.0）；高保真验收另需 Windows + Microsoft PowerPoint 桌面版 COM（本版实测 PowerPoint 16，16.0 build 4266）。
- 完整转换时按 `ppt-master-comfyui` 的 Quick / Generate PPTX 路线用 SVG→DrawingML 导出；只用它已通过 gate 的 SVG 转 PPTX 工具。它提供 `svg_quality_checker.py`、`svg_to_pptx.py` 等。
- 本技能自带独立验收/取证脚本（见文末速查），不依赖 `ppt-master-comfyui`。
- Python 依赖：`pymupdf`、`Pillow`、`python-pptx`、`lxml`、`numpy`（见 `requirements.txt`）。在 DSH 里先用 `load_workspace_dependencies` 取 Python；若该解释器缺 `pymupdf` 等，征得用户同意后安装，或用用户已可用的 Python。
- 高保真验收需要 Windows + Microsoft PowerPoint COM（`C:/Windows/SysWOW64/WindowsPowerShell/v1.0/powershell.exe`）。没有 PowerPoint 时只能做静态质检并如实说明；LibreOffice 仅作可选查看/诊断，不是已完成验收的替代证明。
- **质量工具入口（v0.1.1）：**换机器先跑 `quality_gate.py doctor`；看 PDF 先跑 `preflight`；阶段检查跑 `audit --pdf ... --pptx ... --out-dir ...`。它把扫描预检、文本/对象/兼容检查合成一个退出码，但**只是静态入口，不替代 PowerPoint 实渲染、COM 行高、旧页回归和往返验收**。详见 `references/QUALITY_TOOLS.md`。

## 先读参考（按需）

| 文件 | 什么时候读 |
|---|---|
| `references/WORKFLOW.md` | 第一次做整条流程，或需要逐步命令/交接结构 |
| `references/NATIVE-TABLES.md` | PDF 有真实二维表，需要做小样、payload、逐格验证、行高实测 |
| `references/PITFALLS.md` | 设计装图、裁图、坐标、文本、导出、COM 时 |
| `references/COMPATIBILITY.md` | PowerPoint 2007→Office 365 / `.ppt`+`.pptx` 兼容标准、命令与实测结果 |
| `references/QUALITY_TOOLS.md` | v0.1.1 `doctor` / `preflight` / `audit` 的用法、退出码、证据文件和边界 |
| `templates/PAGE_ROUTES_TEMPLATE.md` | 写逐页路线 |
| `templates/RESULT_REPORT_TEMPLATE.md` | 写最终结果报告 |
| `templates/PILOT_REPORT_TEMPLATE.md` | 写真表小样报告 |

## 工作流

### 0. 开工前核对（不改源）

- 先跑 `& $py -X utf8 "$SKILL_DIR/scripts/quality_gate.py" doctor`；缺必装依赖先处理。PowerPoint/导出器缺失在 doctor 里只警告，但高保真验收仍需 PowerPoint。
- 确认输入 PDF 的绝对路径、页数、页面尺寸（通常是 960×540 pt）与 SHA-256；把它视为只读。
- 若是续做/交接包：先读包里的 `QUICKSTART_*.md`，再核对 manifest、ZIP `testzip`、基线成品 SHA-256。把本轮新证据写到新文件名，不覆盖旧证据。
- 建独立工作目录/证据目录，所有报告、分析、渲染都放在成品 PPT 之外。
- 逐页范围要明确（例如 41–50），不要预设后面页面结构。

### 1. 逐页侦察（先不做稿）

先看有没有扫描页：`& $py -X utf8 "$SKILL_DIR/scripts/quality_gate.py" preflight --pdf "$pdf"`。若退出 1（`no_text_layer`），先告诉用户这些页没有可提取文本层，需要 OCR 或由用户明确接受纯图片页；**不要静默把它们当普通可编辑页，也不要默认用整页图片替代**。

```powershell
$py = '<带依赖的 Python 可执行文件>'   # 按本机实际路径替换
& $py -X utf8 "$SKILL_DIR/scripts/pdf_probe.py" "$pdf" 41 50 "$analysis_dir"
```

`pdf_probe.py` 会为每页输出 160dpi `pageNN.png` 与 `pageNN.txt`：文本 span（字体/字号/颜色/origin/bbox）、图片 xref/smask/尺寸/rect、绘图（fill/stroke/rect/nitems）摘要。必须逐页打开 PNG 看，同时读文本层。

每页要先分类：

- **A 图文/证书/照片**：标题/正文原生文本 + 独立图片（可含小图标、logo、证书、拼版照片）。
- **B 关系形状/时间轴/流程**：优先原生形状 + 原生文本重建。
- **C 可视图**：只有用户明确允许时才可位图保留；否则重建。不得默默把整页正文当 C。
- **D 真实二维数据表**：必须有表头/行列语义；走 `references/NATIVE-TABLES.md`，先单页小样。

### 2. 先写逐页路线，再制作

新建 `PAGE_ROUTES_*.md`（模板见 `templates/PAGE_ROUTES_TEMPLATE.md`），逐页写：主题/结构 → 分类 → 制作路线 → 图片/文本处理 → 是否真表/是否先小样。不要在路线没写之前批量制作。

### 3. 图片资源计划

- 从 PDF 提取时优先使用原始 xref 字节；有 `smask` 时把主图和 mask 合成为 RGBA PNG。不要把全透明图层放进 PPT（先检查 alpha 范围/目视）。
- **`get_images()` / `get_image_rects()` 给出的 bbox 不一定是可见区**：PDF 可能用 clip / tiling Pattern 裁剪。要读 `page.get_contents()` 或检查像素来确定实际可见矩形。
- 图片延伸到页脚以下或超出页边时：按 PDF 可见区裁像素（保留比例），并记录 crop；否则 content group bounds 会与 footer group 重叠（质量检查 error）。
- 同一图片可用 xref 字节 SHA-256 与已有资源比较，相同则复用，避免重复。
- 图片对象应独立：照片、证书、Logo 各一对象；不要合成一整页图片。
- 可选：`scripts/pdf_image_extract.py` 按 JSON 计划提取（支持 smask 合成与 crop）；`scripts/pdf_probe.py` 输出的图片清单可作为计划底稿。

### 4. 用 SVG 逐页重建，再导出 PPTX

- 用 1280×720 SVG（960×540 pt ×4/3）；PDF pt → px 乘 4/3。页面背景、页眉 Logo、渐变线、标题、页脚通常是独立 root 元素/组。
- 文本坐标按 PDF span 的 origin（基线）和字号/字重/颜色写；多行段落用 `<tspan x=... dy=...>` 保持可编辑为一段。只把原文 span 的空白/全半角照录。
- 给 root 内容组写 `data-pptx-bounds="x y w h"`：单位是 **SVG 像素**；内容组的 bounds 绝不能与 header-title / footer group 的 bounds 相交。超界 warning 超过约 5% 才 error；小溢出优先扩大 bounds（但不要盖到页脚）。
- 页眉/页脚模板沿用通过验证的 builder；页面逐页组合，不要手改内部 XML。
- 导出前必须跑 `ppt-master` 的最终 SVG gate：`svg_quality_checker.py <project> --quick-generate --canonical-authoring --stage final --json`，必须 exit 0、errors=0、blocking=0。改任何 SVG 后要重跑，否则 `--quick-generate` 会报 stale。
- 导出（Windows 上原版 `svg_to_pptx.py` 可能因 `Path.mkdir(mode=0o700)` 权限失败）：

```powershell
& $py -X utf8 "$SKILL_DIR/scripts/export_pptx_local.py" $proj --quick-generate --no-notes -o "$analysis_dir/p01_p50_raw.pptx"
```

`export_pptx_local.py` 通过 `PPT_MASTER_SKILL_DIR`（未设时用 `~/.dsh/skills/ppt-master-comfyui`）找到已安装的 ppt-master-comfyui，仅去掉 Windows 下 Path.mkdir 的 mode 参数。若你的 skill 目录不同，请先设置该环境变量。

### 5. 真实二维表：先单页小样

1. 把第一张真表单独做 `project/pNN_native_table_pilot/`（仅 1 张 SVG + 必要 Logo 资源），构建时给该页留在精确 bbox 的白色占位元素（名字 `pNN-native-table-slot`）。
2. 导出 raw → 用 `scripts/native_tables.py insert`（或参考实现）插入原生表格 → `... verify` 检查每个单元格文本/合并/填充/字体 → PowerPoint 实际打开渲染 → COM 实测行高/列宽/表框等于设计。全部通过后才批量。
3. payload 至少包含：`page`、`name`、`bbox_pt`、`column_widths_pt`、`row_heights_pt`、`header_rows`、`merges`、`cells`，以及本工具的 `style`（header/first_column/columns/body）；字体、字号、字重、字色、填充、对齐、边距、行距都明确。
4. 文本必须来自 PDF 文本层并逐格对照渲染核对；多行格保留原换行；无空白/合并时不造空格，不语义纠错。
5. 合并时把**全部表**一次性传入（旧表 + 新表）；不能只传新表，否则旧占位残留。
6. 插入后必须做 PowerPoint COM 实测：PowerPoint 的行/段落默认样式会把行撑高；只有实测行高=设计值才算过。详见 `references/NATIVE-TABLES.md`。

### 6. 验收（逐项留证据）

先跑统一静态检查（文本/对象/兼容；`--pages` 只限制文本比对，对象/兼容看整个 PPTX）：

```powershell
& $py -X utf8 "$SKILL_DIR/scripts/quality_gate.py" audit --pdf "$pdf" --pptx "$final_pptx" --out-dir "$work/quality_gate"
# 或省略 PDF 只做结构检查（报告会标 scope=pptx_only，未做文字覆盖比对）
& $py -X utf8 "$SKILL_DIR/scripts/quality_gate.py" audit --pptx "$final_pptx" --out-dir "$work/quality_gate_structure"
```

静态检查 exit 0（`PASS` 或 `PASS_WITH_WARNINGS`）只是阶段通过；还必须继续下面的完整验收。

```powershell
# 文本召回：NFKC 归一化 + 去空白后的字符多重集必须 missing=0 / extra=0
& $py -X utf8 "$SKILL_DIR/scripts/audit_text.py" "$pdf" "$final_pptx" 41 50 --out "$work/text_audit.json"
& $py -X utf8 "$SKILL_DIR/scripts/inspect_pptx.py" "$final_pptx" "$work/pptx_structure.txt"
& $py -X utf8 "$SKILL_DIR/scripts/audit_deck.py" "$final_pptx" "$work/final_audit.json"
# 旧页回归：ZIP 部件与 PowerPoint 重渲染 PNG 哈希（参数按实际路径替换）
& $py -X utf8 "$SKILL_DIR/scripts/compare_pptx_parts.py" --old $baseline_pptx --new $final_pptx --out $work/zip_diff.txt
& $py -X utf8 "$SKILL_DIR/scripts/compare_renders.py" --old-dir $old_render_dir --new-dir $new_render_dir --pages 1-40 --out $work/old_renders.txt
# manifest 与 ZIP（--zip 可选；会核对 ZIP 条目 = manifest + manifest 自己）
& $py -X utf8 "$SKILL_DIR/scripts/manifest.py" make $pack --out manifest_sha256.txt
& $py -X utf8 "$SKILL_DIR/scripts/manifest.py" verify $pack manifest_sha256.txt --zip $zip_path
```

PowerPoint 实际渲染与 COM 行高：

```powershell
& 'C:/Windows/SysWOW64/WindowsPowerShell/v1.0/powershell.exe' -NoProfile -ExecutionPolicy Bypass `
  -File "$SKILL_DIR/scripts/render_powerpoint_slides.ps1" -PptxPath $final_pptx -OutDir $render_dir
& 'C:/Windows/SysWOW64/WindowsPowerShell/v1.0/powershell.exe' -NoProfile -ExecutionPolicy Bypass `
  -File "$SKILL_DIR/scripts/inspect_ppt_table_rows.ps1" -PptxPath $final_pptx | Tee-Object $work/table_metrics.txt
& $py -X utf8 "$SKILL_DIR/scripts/table_height_check.py" "$work/table_metrics.txt" "$payload.json" --out "$work/height_checks.json"
```

验收必备：SVG gate exit0/errors0；表格逐格 errors=[]；PowerPoint 打开 50 页并导出 1280×720 每页图；文本审计 0/0；notes=0/placeholders=0；旧页 ZIP 回归只允许 5 个包级部件变化（`[Content_Types].xml`、`docProps/app.xml`、`docProps/core.xml`、`ppt/presentation.xml`、`ppt/_rels/presentation.xml.rels`）且旧页 PNG 哈希一致；逐页对象统计与基线逐字段相等。

### 6.4 兼容性：PowerPoint 2007 → Office 365，PPT + PPTX

“最高本地兼容基线”由三层证据组成（详见 `references/COMPATIBILITY.md`）：

1. **L0 OOXML 2007 基线**：`python "$SKILL_DIR/scripts/compat_audit.py" "$final_pptx" --out "$work/compat_audit.json"`，要 `baseline_2007_clean=true`。它检查是否混入 2010+ 的 `p14/a14/p15` 等非 2006 namespace、XML 是否良构、关系目标能否解析。若只在 presProps 等 extLst 里有非关键 2010 元数据：`compat_audit.py "$final_pptx" --fix "$compat_pptx" --out ...`；它只删含非 2007 ns 的 extLst，其他逐字节不动。清理后必须重跑 audit，并 PowerPoint 重渲染（`compare_renders.py`）全页与清理前哈希相同。
2. **L1 Office 16 实机**：PowerPoint 16 实际打开/渲染（`render_powerpoint_slides.ps1`）、文本、表、行高都验。
3. **L2 旧 .ppt 往返**：`save_legacy_ppt.ps1 -PptxPath "$compat_pptx" -OutDir "$compat_dir"` 用 PowerPoint SaveAs `.ppt` → 重开 → SaveAs 回 `.pptx` → `roundtrip_check.py` 必须 ok=true（slide 数、尺寸、表数、逐页 `a:t` 拼接逐字符相同）→ `image_diff.py` 只作目视辅助。主交付仍是 `.pptx`，`.ppt` 是可选另存副本。
4. **不能虚报 L3**：本机只有 Office 16 build 4266；无法实跑 2007/2010/2013/2016 每一代。报告要明说：2007 baseline 是 ECMA-376 静态兼容基线 + Office 16 实测 + .ppt 往返，不能写成“每代实机通过”。

### 7. 报告与交接

- 写独立 `RESULT_REPORT_PAGES_<start>_<end>.md`、必要时 `PILOT_REPORT_pNN_NATIVE_TABLE.md`；另写 `START_HERE_P01_PXX.md`、`WORKFLOW_FOR_NEXT_CHAT_P01_PXX.md`、低 token `QUICKSTART_P01_PXX.md`、`NEXT_CHAT_PROMPT.txt`。
- manifest 用相对路径（POSIX 风格）列出包根所有文件（排除 manifest 自身、`__pycache__`、`.pptx-build-*`），SHA-256 大写；ZIP 根目录直接放文件（无顶层文件夹），并包含 manifest 自身；另生成 `.sha256` 侧边文件。
- 报告不要写进 PPT 的正文或备注。交付前将源 PDF 的 SHA-256 与成品/ ZIP 的 SHA-256 写好。

## 脚本速查（都在 `$SKILL_DIR/scripts/`）

| 脚本 | 用途 |
|---|---|
| `pdf_probe.py <pdf> <start> <end> <outdir>` | 渲染页面 PNG、写文本/图片/绘图清单 |
| `pdf_image_extract.py <pdf> <spec.json> [--out-dir DIR]` | 按 JSON 计划提取 xref（smask 合成 RGBA、crop、复用校验） |
| `inspect_pptx.py <pptx> [out.txt]` | 递归列出 Pptx 原生对象/文字/图片 |
| `audit_text.py <pdf> <pptx> <start> <end> [--out json]` | 字符多重集召回审计 |
| `audit_deck.py <pptx> <out.json>` | 对象统计、notes、占位、gradient text run |
| `native_tables.py insert|verify ...` | 原生表插入 / 逐格验证（通用 style payload） |
| `table_height_check.py <metrics.txt> <payload.json> --out json` | 解析 COM 行高、对比设计值（自动识别 UTF-16） |
| `render_powerpoint_slides.ps1 -PptxPath ... -OutDir ...` | PowerPoint 16 实际渲染 |
| `inspect_ppt_table_rows.ps1 -PptxPath ...` | PowerPoint COM 行高/表框实测 |
| `compare_pptx_parts.py --old a.pptx --new b.pptx --out ...` | ZIP 部件级旧页回归 |
| `compare_renders.py --old-dir ... --new-dir ... --pages 1-40 --out ...` | 旧页 PNG 哈希回归 |
| `manifest.py make|verify ...` | SHA-256 manifest 与 ZIP 清单检查 |
| `export_pptx_local.py ...` | ppt-master-comfyui 的 Windows 导出包装 |
| `compat_audit.py <pptx> [--out json] [--fix out.pptx]` | 2007 基线审计；受控移除含 2010+ namespace 的 extLst |
| `save_legacy_ppt.ps1 -PptxPath ... -OutDir ...` | PowerPoint SaveAs `.ppt` → 重开 → 回存 `.pptx` 的可移植性往返 |
| `roundtrip_check.py original roundtrip` | 往返后 slide 数/尺寸/表数/逐页文本完全相同 |
| `image_diff.py <dirA> <dirB> --pages ...` | 对两次 PowerPoint 渲染做 MAE/差异像素计量 |
| `quality_gate.py doctor|preflight|audit ...` | v0.1.1：环境体检、扫描页预检、统一静态验收与 JSON/TXT 证据 |

## 快速避坑（细节见 references/PITFALLS.md）

- PDF 图片 bbox ≠ 可见区：用 Pattern/clip 或像素扫描确认；P50 的宽幅照片必须按 Pattern 裁剪框放置。
- 图片到页脚/页边：按可见区裁像素，不要直接缩扁或越界；记录 crop。
- 文本位置：用 span 的 `origin` 作为 SVG 基线；pt→px ×4/3；多行用 tspan+line_dy。
- 字体用原名（Microsoft YaHei / SimHei / Calibri 等）；不能只按字号目测。
- 质量检查的 warning 是 advisory；`exit 0 + errors=0 + blocking=0` 才是通过。不要为了消除 warning 乱改文本/合并语义。
- PowerPoint COM 在 sandbox 下可能 `80080005 Server execution failed`；切到完整权限 PowerShell 或按环境说明重试。COM 输出默认 UTF-16，解析时注意。

## 完成标准（DoD）

- [ ] `quality_gate.py audit` 静态检查 exit0（PASS/PASS_WITH_WARNINGS）；警告已解释；明确它不替代下方实机项。
- [ ] 逐页分类/路线先写；A/B/C/D 明确，无未授权整页截图。
- [ ] 新页 SVG gate exit0/errors0；导出 postflight passed-with-warnings（或 passed）；raw 非交付物。
- [ ] 所有真实表为原生 `<a:tbl>`；先小样后批量；逐格 `errors=[]`；COM 行高=设计。
- [ ] PowerPoint 实际渲染全部新页并逐页目视；旧页回归通过。
- [ ] 文本 missing=0/extra=0；notes=0；placeholders=[]。
- [ ] 独立报告、manifest、ZIP、.sha256 侧边文件完整。
- [ ] 兼容性：2007 OOXML baseline clean（必要时 --fix 后重渲染哈希相同）；Office 16 实机；.ppt 往返 ok；roundtrip_check ok=true；如实写明未做的 L3 历史版本实机。
