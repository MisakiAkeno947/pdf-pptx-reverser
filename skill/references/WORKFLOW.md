# WORKFLOW — 从 PDF 到可编辑 PPTX 的完整流程

本文件是 `SKILL.md` 的展开版。`SKILL_DIR` 是本技能目录（含 `SKILL.md`、`references/`、`scripts/`、`templates/`）。所有脚本都是可选加速器；流程本身才是必须遵守的门禁。

## 1. 角色与产物

| 阶段 | 产物 | 出来前必须通过 |
|---|---|---|
| Plan / 侦察 | `pages_XX_analysis/pageNN.png`、`pageNN.txt`、`PAGE_ROUTES_*.md` | 逐页分类明确，路线先写 |
| 资源 | `images/`、images manifest、reused 清单 | 原字节、alpha、裁剪、crop 记录 |
| 页面 | `project/.../svg_output/NN_*.svg`、builders | 最终 SVG gate exit0/errors0 |
| 导出 | `*_raw.pptx`、export log | gate 与 export postflight passed |
| 真表 | 单页小样、payload、verify、COM 指标 | 小样通过 → 批量合并 |
| QA | 实际 PowerPoint 渲染、文本审计、旧页回归、最终报告 | 见验收矩阵 |
| 兼容 | 2007 基线审计、.ppt 往返验证、比较报告 | L0+L1+L2（见 COMPATIBILITY.md） |
| 包装 | manifest、ZIP、`.sha256`、START/QUICKSTART | manifest 0 bad、zip testzip None |

建议工作布局（可按你已有交接包改名）：

```
pack/
  deck_p01-p50.pptx
  RESULT_REPORT_PAGES_41_50.md
  PILOT_REPORT_P47_NATIVE_TABLE.md
  manifest_sha256_p01_p50.txt
  pages_41_50_analysis/  (PAGE_ROUTES, raw, export log, table payload, verification, metrics...)
  preview/                (PowerPoint renders, contact sheets, fidelity metrics, audits)
  project/<deck_name>/    (svg_output, images, sources, validation)
  builders/               (build_pNN.py)
  tools/                  (本技能 scripts 的副本或直接调用 SKILL_DIR/scripts)
```

## 2. Plan：先看懂 PDF，再动手

### 2.1 基线取证

- 记录输入 PDF 页数、页面尺寸、SHA-256。PDF 永远只读。
- 已有交接包：先读 `QUICKSTART_*.md`（低 token 入口），然后 `manifest verify`、核对上一轮成品 SHA-256 与 bytes；用新文件名保存本轮基线审计，绝不覆盖旧证据。
- 起始基线内容：`inspect_pptx.py`、`audit_deck.py`、`Get-FileHash`。

### 2.2 逐页侦察

```powershell
& $py -X utf8 "$SKILL_DIR/scripts/pdf_probe.py" $pdf 41 50 $analysis_dir
```

每页输出：
- `pageNN.png`：160 dpi 页面渲染；
- `pageNN.txt`：`PAGE` 概况、`TEXTBLOCK` + 每行 span（font,size,color,origin,bbox,text）、`IMAGEBLOCK`、`IMAGES`（xref,smask,w,h,cs,rects）、`DRAWINGS SUMMARY` 与 notable drawings。

再根据需要写一个临时 `dump_lines_joined.py`，把每行 span 拼成整行并打印 origin/字号/颜色，用于复制原文和绝对坐标。注意 `join` 时不要丢原文空格（可用 repr）。

### 2.3 分类与路线

先写 `PAGE_ROUTES_*.md`，每页只选一类：
- **A 图文/证书/照片/说明/封底**：原生文字 + 独立图片；
- **B 关系形状/时间轴/流程**：原生形状 + 标题/文字；
- **C 可视图**：复杂图/图表——用户明确许可才可位图保留，否则重建；
- **D 真实二维数据表**：走 `references/NATIVE-TABLES.md`，先做单页小样。

路线里写清：各元素的文字来源、图片 xref/裁剪、是否复用、估计的文本框/图片/表格数、是否要小样。没有路线不批量做页面。

## 3. Do：重建页面

### 3.1 文字

- PDF 文本层为准；保留全/半角、空格、换行、标点、`╳`、`²`、`₂` 等字符。不要“纠错”，不要把语义上等价的写法统一。
- 文本坐标用 span 的 `origin`（基线）及其字号、颜色、weight。pt→SVG px 乘 4/3。
- 同一段落的多行用 `tspan`（或导出器支持的 <tspan x dy>）保持成一个文本对象。行距 = 后一行 baseline 减前一行。
- 同一行内不同颜色/字重的 run 用 tspan；保持原文顺序。
- 页眉 logo、渐变线、标题、页脚、页码都是原生对象；沿用已验证模板。
- 少用自动换行，以显式 span 行与原始基线位置为准，避免 PowerPoint 字体重排造成换行/溢出。

### 3.2 图片

- 提取用原 xref 原始字节；`smask` → 主图+mask 合成 RGBA（不是把 mask 当独立图）。
- 检查 alpha：如果 alpha 全 0，不要放进 PPT；如果只有一层可见，只放可见层。
- **可见区**：`get_image_rects` 的 bbox 可能忽略 clip / tiling Pattern。用 PDF content stream 或像素扫描确认后，决定是否裁切原像素。示例：图片 bbox 是 624.46,193.53–975.8,412.63 pt，但 Pattern 裁剪到 644.26,266.05–960,355.10 pt，按原像素裁 (71,260)–(1205,580) 后放置。
- 延伸到页脚以下/页边的图片按可见区裁像素，保持相对位置/比例；不要把图片缩扁。裁切框写入 manifest。
- 与已有图片 SHA-256 相同则复用；文档里说明复用关系。
- 每个图片对象用 `image_pt(..., par='none')` 固定位置；一般不要 meet/cover 造成偏移。

### 3.3 SVG 页面与 bounds

- 1280×720 viewBox；页眉 root-level group 与内容 group、footer group。
- `data-pptx-bounds` 是 SVG **px**，不是 PDF pt；内容组 bounds 不能和 header-title/footer 等 root group 相交。
- 典型纵向区间：标题/页眉到 y≈70px，内容约 y≈90–671px，footer 从 y=672px 起。
- 用已验证的 `svgkit.py` / `common_pages*.py` builder。别直接在导出的 pptx 里手改文字。
- 修改任何 SVG 后重跑：`svg_quality_checker.py <project> --quick-generate --canonical-authoring --stage final --json`。必须 exit0、errors=0、blocking=0。`--quick-generate` 会用 report 的 freshness 检查。

## 4. Export

```powershell
& $py -X utf8 "$SKILL_DIR/scripts/export_pptx_local.py" $proj --quick-generate --no-notes -o $analysis_dir/pXX_raw.pptx
```

- `--no-notes` 确保没有报告/说明进入备注。raw 不是交付物（表占位等还未插）。
- Windows 下若原版导出器 `Path.mkdir(mode=0o700)` PermissionError，使用本包装器；它要求 ppt-master-comfyui 已安装（`PPT_MASTER_SKILL_DIR` 或默认路径）。
- 导出日志必须看 `[POSTFLIGHT] status=... quality_gate=... slides=...`。warning 若存在要解释；blocking 错误不允许。

## 5. 原生表（Pilot → Batch）

完整细节见 `references/NATIVE-TABLES.md`。节奏：
1. 1 张真表 → 单页 pilot 项目（1 SVG + 必有资源）→ raw → 插入 → verify → PowerPoint 渲染 → COM 行高。
2. 全通过后才批量其他页；合并 payload 一次传全部表（包括旧表）→ verify → 重新导出/渲染验收。
3. 任何行高被文字撑大都不算通过；必须 COM 实测。

## 6. QA 验收矩阵

| 检查 | 命令/证据 | 通过条件 |
|---|---|---|
| SVG gate | `svg_quality_checker.py ... --stage final --json` | exit0、errors=0、blocking=0；warning-only 可解释 |
| 导出 | export log/report | postflight passed 或 passed-with-warnings；slides 正确 |
| 原生表 | `native_tables.py verify` | errors=[]；每格文本/合并/填充/字体/对齐/尺寸通过 |
| 表实际行高 | PowerPoint COM + `table_height_check.py` | 每行与设计差 ≤0.01pt；表框/宽同设计 |
| 实际渲染 | PowerPoint 16 `render_powerpoint_slides.ps1` | 全部新页 1280×720 导出并逐页目视，无缺页/缺图/遮挡 |
| 文本召回 | `audit_text.py` | 每页 missing=0 / extra=0 |
| 对象审计 | `inspect_pptx.py`、`audit_deck.py` | notes=0, placeholders=[]；对象数/变化可解释 |
| 旧页回归 A | `compare_pptx_parts.py` | 旧页 slide XML/资产全同；只允许 5 个包级部件变；旧 slide 无变化 |
| 旧页回归 B | `compare_renders.py` | 旧页 PNG SHA-256 全同 |
| 旧页回归 C | per_slide audit 对比 | 旧页对象统计逐字段相等 |
| manifest | `manifest.py verify ... --zip ...` | 0 bad；testzip None；ZIP 条目=manifest+manifest 自身 |
| 保真度 | 1280×720 像素 MAE / >20 差异比 | 辅助指标；不能代替目视 |
| 2007 基线 | `compat_audit.py final.pptx` | `baseline_2007_clean=true`；如 `--fix`，重渲染需 50/50 哈希相同 |
| .ppt 往返 | `save_legacy_ppt.ps1 ...` → `roundtrip_check.py` | `status=ok`；slides/tables/size/text 全部一致；notes=0 |
| 往返渲染 | `image_diff.py` + 目视 | 只有轻微抗锯齿差；无错位/缺字/溢出 |

### 6.1 PowerPoint 实际渲染

```powershell
& 'C:/Windows/SysWOW64/WindowsPowerShell/v1.0/powershell.exe' -NoProfile -ExecutionPolicy Bypass `
  -File "$SKILL_DIR/scripts/render_powerpoint_slides.ps1" -PptxPath $final -OutDir $render_dir
```

如果 `New-Object -ComObject PowerPoint.Application` 报 **80080005 Server execution failed**：先确认无残留 POWERPNT，检查是否沙盒限制。本机经验：`workspace-write` 下 COM 启动失败；用完整权限 PowerShell 后成功。不要改脚本；在可用环境重试并记录证据。

### 6.2 文本审计的边界

`audit_text.py` 进行 NFKC + 去掉所有空白后的字符多重集比较。它证明“字没有丢/没有多”，不证明位置/字形/换行完全一致。还要目视。也正因去空白，它不约束空格个数；空格/全半角仍需按 PDF 文本层原文照录。

### 6.3 旧页回归

追加页面时，旧页的 slideN.xml、rels、media 必须相同。通常只允许以下 5 个包级部件变化：`[Content_Types].xml`、`docProps/app.xml`、`docProps/core.xml`、`ppt/presentation.xml`、`ppt/_rels/presentation.xml.rels`。
`compare_pptx_parts.py` 默认只允许这 5 个；任何旧 slide 或资产变化会让 exit 1。同时用 PowerPoint 实际重渲染旧页比 SHA-256（不能用旧的 LibreOffice 截图代替）。追加新页后旧页 PNG 应该完全一致。

### 6.4 兼容性（PowerPoint 2007 → Office 365 / .ppt + .pptx）

完整定义与 v0.1.0 实测结果见 `references/COMPATIBILITY.md`。要点：

1. `compat_audit.py final.pptx --out compat_audit.json` 必须 `baseline_2007_clean=true`。若发现非 2007 命名空间（通常是 `ppt/presProps.xml` 的 p14 元数据），用 `compat_audit.py final.pptx --fix cleaned.pptx` 受控清理 → 重新 audit → PowerPoint 重渲染并与清理前 PNG 哈希 50/50 相同。
2. `save_legacy_ppt.ps1` 用 PowerPoint SaveAs `.ppt`（1）→ 重开 → SaveAs `.pptx`（24）→ 回读 JSON；`roundtrip_check.py original roundtrip` 必须 ok=true（逐页 `a:t` 精确相同、slide 尺寸与表数相同）。
3. `.ppt` 与 `.pptx` 各实际渲染一次，用 `image_diff.py` 量化 + 目视；重存会因抗锯齿导致 PNG 哈希/MAE 不严格为 0，所以用指标+目视。
4. 没有旧版 Office 实机就要如实写：v0.1.0 只做到 OOXML 2007 静态基线 + Office 16 实际 + .ppt 往返，不是“每代实机”。

## 7. 报告与交接

至少产出：独立 `RESULT_REPORT_PAGES_<a>_<b>.md`（每页路线、表格、对象计数、验收、保真度、限制）、`PILOT_REPORT_pNN_NATIVE_TABLE.md`（若有真表）、`PAGE_ROUTES_*.md`、更新后的 START/QUICKSTART/WORKFLOW/NEXT_CHAT_PROMPT、manifest、ZIP、`.sha256` 侧边文件。

- manifest 行格式：`<SHA> <bytes> <relative/path>`；不含 manifest 自身、`__pycache__`、`.pptx-build-*`。
- ZIP 直接包含包根文件（不要多一个顶层目录），并包含 manifest 自身；`--zip` 验证允许唯一未列出的条目是 manifest 自己。
- ZIP 的 `.sha256` 侧边文件写 `HASH  filename`。
- 不要把报告写入 PPT 的正文/备注；`notes=0` 必须验证。

## 8. 中断/接续

- 先读 `QUICKSTART_*.md`，不要重读全部文档。
- 重做/修改只影响用户指定页；先记下当前成品 SHA-256。
- 改 SVG → 重跑 gate → 重导出 raw → **全部表**重插 → verify → PowerPoint 渲染 → 文本审计 → 旧页回归 → manifest/ZIP。
- 若改公共脚本（如 `insert_native_tables.py`/`svgkit.py`），必须确认旧页 slide XML 不变。
