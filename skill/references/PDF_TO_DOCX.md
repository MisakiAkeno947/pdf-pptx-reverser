# PDF → Word（DOCX）路线（v0.3.0）

`pdf_to_docx.py` 把**简单的文档型 PDF**转换成可编辑 Word 文档。它不是版式复制工具，也不是 PDF 渲染器：默认处理有文本层的简单文档，只保留可编辑文字、检测到的简单网格表和独立图片，是一种流式重排。

**v0.3.0 新增可选 `--ocr-draft`：** 对无文本层页面用随包 RapidOCR PP-OCRv6 tiny 生成 OCR 文字草稿；默认关闭，默认路径遇到扫描页仍以 exit 2 拒绝。OCR 草稿段落是原生可编辑的 Word 文字，但**不是** PDF 原生文本层、**不是**原生表格、不保证阅读顺序或版式，必须人工在 Word 中核对。只适用于“简单文字版式”的扫描页；复杂版面仍不适用。

## 什么时候适合 / 不适合

| 适合（简单文档，默认） | 不适合（请改用专业工具或人工） |
|---|---|
| 页面有真实文本层；页数少（建议先做 1–5 页小样） | 扫描件、纯图片页默认拒绝；仅用户显式 `--ocr-draft` 时可做简单版式的 OCR 文字草稿 |
| 以普通段落、标题、列表为主 | 复杂多栏、杂志式排版、浮动/绝对定位 |
| 少量结构清楚、无合并的网格表 | 合并单元格、嵌套表、超大表格、复杂公式表 |
| 独立照片 / Logo / 简单插图 | 复杂图表、流程图、关系图、数据图、3D/艺术字 |
| 接受“流式重排 + 人工在 Word 中整理” | 要求像素级还原、原分页一致、批量无人值守、高标准排版 |

**复杂稿不适用。** 即使转换命令能以 exit 0 结束，只要文档明显超出上表简单范围，也应在人工复核时停止并告知用户“不适用”。

## 用法

```powershell
$py = '<带锁定依赖的 Python 3.12 可执行文件>'
$s = "$SKILL_DIR/scripts"

# 1) 先看文本层；有扫描页会失败，不做 OCR
& $py -X utf8 "$s/quality_gate.py" preflight --pdf "$pdf"

# 2) 转换（默认最多 30 页；也支持 --pages 1-3,5；默认拒绝覆盖已有文件）
& $py -X utf8 "$s/pdf_to_docx.py" "$pdf" "$work/out/result.docx" `
    --pages 1-5 --report "$work/word_report.json"

# 3) 结构 + 逐页文字覆盖审计
& $py -X utf8 "$s/audit_docx.py" "$work/out/result.docx" --out "$work/docx_audit.json"
& $py -X utf8 "$s/audit_docx_text.py" "$pdf" "$work/out/result.docx" `
    --pages 1-5 --out "$work/docx_text_audit.json"

# 4) 统一静态检查（一次得到 preflight / docx_audit / docx_text_audit / quality_report）
& $py -X utf8 "$s/quality_gate.py" audit --pdf "$pdf" --docx "$work/out/result.docx" `
    --out-dir "$work/quality_gate_docx"
```

### 可选 OCR 草稿（v0.3.0，显式开启）

仅在用户明确同意并接受“草稿、非原生文本层、须人工核对”时使用。先安装可选依赖与随包 tiny 模型（模型已随仓库打包在 `skill/models/rapidocr_tiny/`）：

```powershell
& $py -m pip install -r requirements-ocr.txt
# 预检草稿：仅对无文本层页；默认不调用 OCR
& $py -X utf8 "$s/quality_gate.py" preflight --pdf "$pdf" --ocr --out-dir "$work/ocr_preflight"
# Word 草稿：OCR 段落 + 文本来源标记；不声称原生表/原版式
& $py -X utf8 "$s/pdf_to_docx.py" "$pdf" "$work/out/ocr_draft.docx" `
    --pages 1-5 --ocr-draft --report "$work/word_ocr_report.json"
# 草稿审计：基准为 OCR 文本（只证明转录一致，不证明识别无错）
& $py -X utf8 "$s/quality_gate.py" audit --pdf "$pdf" --docx "$work/out/ocr_draft.docx" `
    --ocr --out-dir "$work/quality_gate_ocr_draft"
```

- 不安装 `requirements-ocr.txt` 时，默认路径照常工作；`--ocr` / `--ocr-draft` 会明确报“可选 OCR 依赖缺失”。
- 预检 `--ocr` 只替换无文本层的 `no_text_layer` 硬失败为 `ocr_draft_used` 警告，并在 `ocr_report.json` / `ocr_text.txt` 留下草稿证据。
- DOCX 的 OCR 页面不检测/创建原生表（因为扫描页只有栅格图），只写可编辑文字段落；报告里 `text_sources` 标为 `ocr:rapidocr_tiny`。
- `quality_gate.py audit --pptx --ocr` 暂不支持，会明确报错；OCR 仅接在 preflight 和 DOCX 草稿路线。

退出码：转换与审计脚本 `0`=成功/通过，`1`=审计失败，`2`=参数、依赖、文件或内容问题（如扫描页、输出已存在、损坏 PDF）。

## 生成的对象

- **文字**：按 PDF 文本块生成 Word 段落；同一文本块内保留换行；`font.size` 与粗体/斜体/颜色尽量照录（字号范围 6–64pt，超出回退 11pt）；中文使用 `SimSun` 东亚字体，英文 `Calibri`。
- **简单网格表**：检测到规则线框、无合并、有文字的表格 → 原生 Word 表格（带边框、首行加粗、按 PDF 列宽比例设置列宽）。合并单元格或跨行合并的表格**不会**伪装成原生表，会输出警告并把文字保留在正文，需人工处理。
- **图片**：按 `get_image_info(xrefs=True)` 提取的独立图片 → Word 内嵌图片，宽度按 PDF 中显示宽度适配页面可用宽度（保持自身宽高比）；接近整页（≥ 页面 80% 面积）的图片仍会嵌入但给出警告，请检查是否是扫描/复杂版面。
- **分页**：每个源 PDF 页后插入一个 Word 分页符，保证逐页文字审计按源页对齐；不是复杂的版式分页。
- 源 PDF 只读，不修改。

## 不支持 / 已知限制

- **默认不做 OCR**；扫描页（无可提取文本层）会报错退出（exit 2），不会静默生成空文档或整页图片文档。显式 `--ocr-draft` 才会用本地 RapidOCR tiny 输出 OCR 文字草稿（非原生层、不保证版式/读序/表格，需人工核对）。
- 不保留原绝对坐标、复杂多栏、浮动位置、精细分页、页眉页脚位置、公式、图表、注释、水印等。
- 图片形状细节（裁剪、旋转等）不重建；正文样式只是基础近似。
- 合并/复杂表格退化为正文文字 + 警告，不保证结构化。
- 没有做 Word 实机自动验收；本版只做了 LibreOffice 查看（人工目视）与结构/文字审计。请在 Microsoft Word 中实际打开复核。
- 默认最多 30 页；`--max-pages` 可调整，但更大的文档建议改用专业工具。
- OCR 草稿依赖 `requirements-ocr.txt`（RapidOCR 3.10.1 + onnxruntime 1.32.0，约 164 MB 新增磁盘）与随包 PP-OCRv6 tiny 两模型（约 6.3 MB）；这是可选分支，不是默认依赖。

## 审计的含义

- `audit_docx.py`：ZIP/XML 完整性；段落数、原生表/行/格数、图片数、显式分页数、文本字符数、分页文本。
- `audit_docx_text.py`：按显式分页符逐页比对 PDF 与 DOCX 文字；沿用 NFKC + 去空白字符多重集，`missing=0 / extra=0` 才算通过。它不验证位置、分页版式、字体或视觉保真。
- `quality_gate.py audit --docx`：合并上述两项、扫描预检与页数一致性检查；`--out-dir` 写出 `quality_report.json/txt`、`preflight.json`、`docx_audit.json`、`docx_text_audit.json`。静态 PASS 不等于 Word 实机验收通过。

## 本次实跑（基础路线，v0.3.0）

- 合成 2 页简单 PDF → DOCX：1 张 4×3 原生表、1 张图片、中文/英文可编辑段落；`quality_gate.py audit --docx` 返回 `PASS`，`missing=0 / extra=0`。
- 删除 DOCX 一段文字 → `docx_text_mismatch`（exit 1）；扫描 PDF → exit 2 明确拒绝；已有输出拒绝覆盖；损坏 PDF → exit 2；超页数上限 → exit 2。
- 生成的 DOCX 经 LibreOffice 转 PDF 目视：内容显示正确，共 2 页（非 Microsoft Word 实机验收）。

## v0.3.0 OCR 草稿实跑（2026-12-28）

- 合成中文扫描页 PDF → `preflight --ocr`：RapidOCR 3.10.1 + PP-OCRv6 tiny（det 1.83 MB + rec 4.49 MB，不加载分类模型），识别 15 行，平均置信度 0.999，输出 `ocr_report.json` / `ocr_text.txt`；默认不加 `--ocr` 仍 exit 1（`no_text_layer`）。
- `pdf_to_docx.py --ocr-draft`：生成 15 段可编辑 OCR 文字（1 页、0 原生表、0 图片，未重复嵌入整页扫描图）；报告 `text_sources` 为 `ocr:rapidocr_tiny`，状态 `PASS_WITH_WARNINGS`；默认不加 `--ocr-draft` 仍 exit 2 拒绝。
- `audit --docx --ocr`：`PASS_WITH_WARNINGS`，`missing=0 / extra=0`（1 页）；审计明确标注基准是 OCR 草稿，只证明 DOCX 与 OCR 转录一致，不证明识别无错。
- 用 LibreOffice 转 PDF 目视：标题/正文/表格识别文字都显示为可编辑文本，行序按 OCR 行框分组排序；原表在真实扫描中结构未转成原生 Word 表（不适用，需人工核对）。
- 默认 PPTX 路线、原 16:9/4:3/扫描回归、DOCX 基础回归与插件契约测试继续全部通过（见 `docs/VALIDATION.md`）。
