# PDF逆转器 · v0.3.0

> GitHub 仓库：<https://github.com/MisakiAkeno947/pdf-pptx-reverser>
>
> DeepSeek Harness（DSH）的 PDF → 可编辑 Office 工作流 skill 插件。
> 版本 **0.3.0** · MIT 许可 · DSH `^0.4.0-rc.1`

> **仅适用于简单转换，复杂稿不适用**
>
> 本插件只面向**简单的、带文本层的 PDF**：
> - **简单演示稿 → PPTX**：标题、正文、列表、少量简单形状、独立照片/Logo、少量结构清楚的网格表；
> - **简单文档 → DOCX（Word）**：普通文章/报告类文字、简单网格表、独立图片（流式重排，不保证原版式）；
> - **扫描页（v0.3.0，显式可选）**：用户明确同意后，可用随包 RapidOCR PP-OCRv6 **tiny** 对简单版式扫描页生成 OCR 草稿文字（默认关闭；非原生文本层、不保证版式与表格，须人工核对）。
>
> **不适用的复杂稿包括：**扫描/图片型 PDF 默认不接（即使显式 `--ocr`，也只做简单文字版式的 OCR 草稿，不还原复杂版面）；复杂图表/流程图/关系图、密集公式、复杂多栏版面、复杂/合并或超大表格、大量旋转/阴影/艺术字、动画音视频，以及要求严格像素级还原、批量化、无人值守或高标准分页的文档。遇到这些情况，请改用专业工具或人工制作。
>
> **开始前先做 1–5 页小样，并跑 `quality_gate.py preflight`。** 即使在制作过程中，只要发现某一页明显超出上述简单范围，也应停止并说明“不适用”，不要硬做或用整页截图冒充可编辑结果。

## v0.3.0 更新：可选本地 RapidOCR tiny OCR 草稿（默认关闭）

用户明确同意后，可对扫描页启用可选的 **RapidOCR 3.10.1 + PP-OCRv6 tiny** 本地 OCR 草稿分支：

```powershell
python -m pip install -r requirements-ocr.txt      # 可选；默认路径不需要
python skill/scripts/quality_gate.py preflight --pdf D:/in/scanned.pdf --ocr --out-dir D:/out/ocr_preflight
python skill/scripts/pdf_to_docx.py D:/in/scanned.pdf D:/out/ocr_draft.docx --pages 1-5 --ocr-draft --report D:/out/ocr_report.json
python skill/scripts/quality_gate.py audit --pdf D:/in/scanned.pdf --docx D:/out/ocr_draft.docx --ocr --out-dir D:/out/qa_ocr
```

- **默认不变**：不装 OCR 依赖、不加 `--ocr` / `--ocr-draft` 时，默认 `preflight` 遇到无文本页仍以 exit 1 报 `no_text_layer`，DOCX 转换仍以 exit 2 拒绝。OCR 不会拖慢简单稿。
- **显式才用**：`preflight --ocr` 仅对无文本层页面生成 OCR 草稿（`ocr_draft_used` 警告 + `ocr_report.json` / `ocr_text.txt`）；`pdf_to_docx.py --ocr-draft` 生成可编辑文字段落，报告把来源标为 `ocr:rapidocr_tiny`，不伪造原生表，不重复嵌入整页扫描图。
- **诚实审计**：`audit --docx --ocr` 的文字比对基准是 OCR 草稿；报告明确写“只证明 DOCX 与 OCR 结果转录一致，不证明 OCR 识别无错，须人工核对”。`audit --pptx --ocr` 暂不支持，会明确拒绝。
- **模型**：随包只放 `PP-OCRv6_det_tiny.onnx`（1.83 MB）与 `PP-OCRv6_rec_tiny.onnx`（4.49 MB），约 **6.3 MB**，不加载分类模型；模型从 RapidOCR ModelScope v3.10.0 固定版本下载并做 SHA-256 校验（见 `skill/models/rapidocr_tiny/MODEL_INFO.md`）。本地推理，不调用任何云端 API。
- **代价**：可选依赖 `requirements-ocr.txt`（RapidOCR 3.10.1 + onnxruntime 1.32.0）本机实测新增约 164 MB 磁盘（本机原本已有 onnxruntime 1.32.0，所以不用重复装）；全新机器还要再加 onnxruntime，总计约 90 MB 下载 / 212 MB 磁盘，属于可选安装，不装不影响默认路径。
- **仍不适用**：复杂版面/图表/公式/多栏、复杂或合并表格；OCR 草稿是文字，不是原版式/原表格重建；识别可能有漏字误字，必须人工在 Word 中核对。

## 插件改名：PDF转PPT逆转器 → PDF逆转器（v0.3.0）

v0.3.0 把插件从只做 PPTX 扩展为同时支持 **PDF → 可编辑 Word（DOCX）**，因此名称从“PDF转PPT逆转器”改为 **“PDF逆转器”**。原 PDF→PPTX 能力与适用边界全部保留。

- DSH 插件标识：`pdf-reverser`
- 包名：`dsh-skill-pdf-reverser`
- GitHub 仓库地址不变（仍用于保留历史 issue/release 与已有关注者）。

**从旧版本升级：** 旧版是 `dsh-skill-pdf-pptx-reverser` / `pdf-pptx-reverser`。安装 v0.3.0 前，请在 DSH 的 Plugins 页面移除或关闭旧插件，再添加本项目目录并启用；新会话里用 `pdf-reverser` 触发。旧版本记录保留在 `CHANGELOG.md` 与 `docs/` 中，不再作为当前触发名。

## 两条能力路线

### 1）PDF → PPTX（原有路线，保留）

适用于简单的 PDF 演示稿，由 Agent 按逐页路线用 SVG 重建，再导出真正可编辑的 PowerPoint：

- 原生文字/标题/列表；照片、Logo 等独立图片；
- 真实二维小表先做单页 `<a:tbl>` 小样，逐格验证后再批量；
- 实际 PowerPoint 渲染、文本审计、旧页回归、兼容性审计等验收脚本齐全。

> 复杂稿不适用：扫描件、复杂图表/公式/多栏、复杂合并表格或大规模高保真生产请勿使用。

### 2）PDF → DOCX（Word，v0.3.0 新增）

适用于**有文本层的简单文档**，通过 `skill/scripts/pdf_to_docx.py` 一条命令生成 `.docx`：

```powershell
python skill/scripts/pdf_to_docx.py D:/in/simple.pdf D:/out/result.docx --pages 1-5 --report D:/out/word_report.json
python skill/scripts/quality_gate.py audit --pdf D:/in/simple.pdf --docx D:/out/result.docx --out-dir D:/out/quality_gate
```

能力与边界：

- **可编辑**：正文为原生 Word 段落；检测到的简单网格表为原生 Word 表格；独立图片为内嵌图片，不是把整页拍成一张图片。
- **只做简单文档的流式重排**：不保留原 PDF 的绝对坐标、复杂浮动排版、复杂分栏或精确分页；不承诺像素级还原。
- **默认不支持**：扫描件/纯图片页默认以 exit 2 明确拒绝；仅在用户明确选择 `--ocr-draft`（v0.3.0 可选草稿，见上）时输出 OCR 文字并标注来源，须人工核对。复杂合并表格不伪装成原生表，会给出警告并把文字保留在正文，需人工核对。
- 默认最多转换 30 页（`--max-pages` 可调）；输出文件已存在时拒绝覆盖；先跑 1–5 页小样确认可用再扩大范围。
- 中文依赖 SimSun 字体显示，英文为 Calibri；字体缺失时由 Word 替换，请在实际 Word 中复核。

详细说明见 `skill/references/PDF_TO_DOCX.md`。

## 质量工具（doctor / preflight / audit）

```powershell
python skill/scripts/quality_gate.py doctor
python skill/scripts/quality_gate.py preflight --pdf D:/in/simple.pdf
python skill/scripts/quality_gate.py audit --pdf D:/in/simple.pdf --pptx D:/out/final.pptx --out-dir D:/out/qa_pptx
python skill/scripts/quality_gate.py audit --pdf D:/in/simple.pdf --docx D:/out/result.docx --out-dir D:/out/qa_docx
```

- `doctor`：检查 Python 3.12、锁定依赖（含 `python-docx`）、核心 helper、可选导出器与 PowerPoint/LibreOffice 可见性；不启动 PowerPoint。
- `preflight`：默认只检查 PDF 有没有可用文本层，发现扫描/无文本页会明确失败（`no_text_layer`），不调用 OCR，也不改文件；需要用户明确使用 `--allow-empty-text-pages`。v0.3.0 加 `--ocr` 时才对无文本页用本地 RapidOCR tiny 生成草稿并标注 `ocr_draft_used`（默认仍关闭）。
- `audit --pptx`：原 PPTX 静态路线，合并页数、扫描预检、文字覆盖、notes/占位、对象审计与 OOXML 2007 静态基线。
- `audit --docx`：Word 静态路线，做 DOCX 结构审计（分页/段落/原生表/图片）、扫描页预检与逐页文字覆盖比对；存在合并表标记会给出提醒。加 `--ocr` 时，无文本页以本地 RapidOCR tiny 草稿作基准并明确标注“只证明转录一致，不证明识别无错”。
- 退出码 `0` 通过（可能是 `PASS_WITH_WARNINGS`），`1` 是硬失败，`2` 是用法/依赖错误。
- `audit` 是**静态检查入口**，不替代 PowerPoint/Word 实际打开与渲染、COM 表行高、目视保真、旧页回归或 `.ppt` 往返。

`quality_gate.py` 的详细用法与未覆盖范围见 `skill/references/QUALITY_TOOLS.md`。

## 安装与运行环境

1. 打开 DSH 的 **Plugins** 页面，用 **Add plugin** 选择本项目目录（含 `package.json`、`cordis.patch.yml`）。也可以让 Agent 调 `plugin_manager install_bundle`，target 指向这个目录。若旧版仍在，请先移除旧版。
2. 启用 **PDF逆转器**。它是 Host-only bundle：只注册一张 skill，不启动服务、不改主题或快捷键、不联网。
3. 新会话里明确从一小份简单稿开始：

```text
用 pdf-reverser 先试做这份简单 PDF 的前 3 页，给我路线和样张；如果超出简单转换范围就停下来告诉我。
```

或指定 Word：

```text
用 pdf-reverser 把这份简单文档的前 3 页转成可编辑 Word（DOCX）。
```

### 最低需求（按用途分层）

| 用途 | 需要什么 | 说明 |
|---|---|---|
| **基础：Skill 分析/路线及静态质检** | DSH `^0.4.0-rc.1`、Python 3.12、精确锁定的 `requirements.txt`（`pymupdf==2.2`、`Pillow==13.0.0`、`python-pptx==1.0.2`、`python-docx==1.2.0`、`lxml==6.2.1`、`numpy==2.5.5`） | 运行 `doctor` / `preflight` / `audit` 走 PPTX 或 DOCX 路线都**不需要 PowerPoint / Word，也不需要 `ppt-master-comfyui`**。本版只在 Windows 11 实测，其他系统未验证。 |
| **PDF→DOCX 转换（默认）** | 上述基础依赖 | 不需要额外外部服务，不调用 OCR。生成的 DOCX 建议在 Word 中打开人工复核。 |
| **可选 OCR 草稿（扫描页）** | 另装 `requirements-ocr.txt`（RapidOCR 3.10.1 + onnxruntime 1.32.0）；随包 `skill/models/rapidocr_tiny/` 两个模型约 6.3 MB | 只在显式 `--ocr` / `--ocr-draft` 时使用；本地推理不联网；输出只是文字草稿（非原生文本层/非原生表，不保证读序/版式），须人工核对。 |
| **PDF→PPTX 转换导出** | 基础依赖之外另需 `ppt-master-comfyui`（本版验证到 `6.10.0`，可用 `PPT_MASTER_SKILL_DIR` 指定目录）及其 `scripts/svg_to_pptx.py`、`scripts/attribution_guard.py` | 缺目录或关键脚本时 `export_pptx_local.py` 会直接报错。 |
| **高保真验收/完整交付** | 另需 Windows + Microsoft PowerPoint 桌面版 COM（本版实测 PowerPoint 16，16.0 build 4266） | 没有 PowerPoint 时只能做静态质检，不能宣称完成高保真渲染、COM 行高和完整交付验收；LibreOffice 只作为可选的查看/诊断工具，`quality_gate.py` 不执行渲染。 |

## 包里有什么

```text
package.json / cordis.patch.yml / index.js / icon.svg
locale/{zh,en}.json          插件页标题/说明（“PDF逆转器”）
skill/SKILL.md               技能主说明、两条路线与简单/复杂边界
skill/references/            WORKFLOW / QUALITY_TOOLS / PDF_TO_DOCX / NATIVE-TABLES / PITFALLS / COMPATIBILITY
skill/templates/             PAGE_ROUTES / RESULT_REPORT / PILOT_REPORT 模板
skill/scripts/               quality_gate / pdf_to_docx / audit_docx / audit_docx_text / pdf_probe / native_tables / ...
tests/smoke_test.py          原有 PPTX 合成小样自测
tests/quality_tools_test.py  原 v0.1.1 公开回归（正常样例 + 故意失败样例，无 Office/网络）
tests/docx_tools_test.py     v0.3.0 PDF→Word 回归（转换、结构/文字审计、扫描拒绝、覆盖保护等）
tests/ocr_tools_test.py      v0.3.0 可选 OCR 草稿回归（默认仍拒绝；--ocr/--ocr-draft 草稿与来源标注）
tests/plugin_contract_test.mjs  DSH 宿主注册契约与清单回归（Node 内置测试）
tests/fixture_factory.py     PPTX 路线合成样例生成器
skill/models/rapidocr_tiny/  随包 PP-OCRv6 tiny ONNX 两个模型（约 6.3 MB）与 MODEL_INFO.md
requirements-ocr.txt         可选 OCR 依赖（显式安装，默认不需要）
docs/VALIDATION.md           验证记录
docs/RELEASE_REPORT_v0.3.0.md  v0.3.0 审阅报告
docs/INTRODUCTION_FOR_REVIEW_v0.3.0.md  v0.3.0 审阅介绍
docs/GITHUB_RELEASE_v0.3.0.md  v0.3.0 GitHub Release 文案
docs/RELEASE_REPORT_v0.3.0.md  v0.3.0 审阅报告
docs/INTRODUCTION_FOR_REVIEW_v0.3.0.md  v0.3.0 审阅介绍
docs/GITHUB_RELEASE_v0.3.0.md  v0.3.0 GitHub Release 文案
```

## v0.3.0 验证摘要：基础路线（Word/PPTX，2026-12-28）

- `selfcheck.py` → SELFCHECK PASS；`smoke_test.py` → SMOKE TEST PASS；`quality_tools_test.py` → QUALITY TOOLS TEST PASS；`docx_tools_test.py` → DOCX TOOLS TEST PASS；`node --test tests/plugin_contract_test.mjs` → PASS；`quality_gate.py doctor` → OK。
- **Word 路线**：用合成的 2 页简单 PDF（中文标题/正文、1 张图片、1 张 4×3 网格表）转换：生成 1 张原生 Word 表、1 张图片、可编辑段落；统一 `audit --docx` 结果为 `PASS`（文字 `missing=0 / extra=0`，DOCX 结构含分页、表、图片）。
- **负例**：删除 DOCX 中一段文字 → `docx_text_mismatch` 失败；纯扫描 PDF → 转换 exit 2 明确拒绝；已有输出 → 拒绝覆盖；损坏 PDF → exit 2；超 `--max-pages` → 拒绝。合并单元格表格不伪装成原生表，给出警告并保留正文文字。
- **人工目视**：生成的 DOCX 经 LibreOffice 转 PDF 后查看：中文标题、正文、图片、4×3 原生表正确显示，共 2 页（LibreOffice 仅作本次人工查看，不是 Word 实机验收）。
- **PPTX 路线回归**：既有 16:9 / 4:3 / 扫描页样例与负例继续通过；**未重跑**真实 PPTX 的 PowerPoint 实机渲染、COM 行高或 `.ppt` 往返，历史证据保持不变。

## v0.3.0 验证摘要：可选 OCR 草稿（2026-12-28）

- 本地实测：合成中文扫描页 → `preflight --ocr` 使用 RapidOCR 3.10.1 + PP-OCRv6 tiny，识别 15 行、平均置信度 0.999，输出 `ocr_report.json` / `ocr_text.txt`；默认不加 `--ocr` 仍 `no_text_layer` exit 1。
- `pdf_to_docx.py --ocr-draft` 生成 15 段可编辑 OCR 文字草稿（1 页，0 原生表，0 图片；未重复嵌入整页扫描图），报告 `text_sources` 为 `ocr:rapidocr_tiny`；默认不加参数仍 exit 2 拒绝。
- `quality_gate.py audit --docx --ocr` → `PASS_WITH_WARNINGS`，`missing=0 / extra=0`；报告标注基准为 OCR 草稿、只证明转录一致。
- `tests/ocr_tools_test.py` 新增并通过：模型 SHA-256 校验、默认拒绝、显式 OCR 证据、DOCX 来源标记、PPTX `--ocr` 明确拒绝、中文扫描页草稿；原有 `smoke_test`、`quality_tools_test`、`docx_tools_test` 与插件契约测试继续通过。
- 用 LibreOffice 转 PDF 目视 1 页 OCR 草稿：文字可读、按行分组排序；扫描表中的文字仍是普通段落（未转原生 Word 表格）——这是草稿路线边界，不是缺陷。

**历史记录不等于适用承诺：** v0.1.0 的 50 页复杂工程记录是历史技术回归案例，不代表本插件可以处理任意复杂演示稿；v0.3.0 对外仍只推荐简单稿。

## 已知限制

- 仍不是全自动/一键高质量转换器；PPTX 路线需 Agent 按简单页面重建，DOCX 路线只做简单文档流式重排。
- 默认没有 OCR；只有显式 `--ocr` / `--ocr-draft` 才用本地 RapidOCR tiny 生成 OCR 文字草稿（非原生文本层/非原生表，不保证版式，须人工核对）；不加开关时 `preflight` 仍只做预检和明确报错。
- `quality_gate.py` 不替代 PowerPoint/Word 实际渲染、COM 表行高、目视保真、旧页回归或 `.ppt` 往返。
- DOCX 路线不保证像素级版式/分页；合并表格不转为原生表；中文字体依赖 SimSun，英文 Calibri；需在实际 Word 中复核。
- 本机没有 PowerPoint 2007/2010/2013/2016 每一代实机；PPTX 兼容性只到 L0 + L1 + L2 的历史验证，不宣称逐代实机通过。
- `ppt-master-comfyui` 导出器路径与版本不同可能影响导出；本版验证到 6.10.0，缺目录/关键脚本会明确报错。
- v0.3.0 只在 Windows 11 + DSH `0.4.0-rc.1` + Python 3.12.10 实测。
- 不提供独立 UI 页面，只在 Plugins 里注册一项 skill；不收集、不上传任何文档数据。

## 自检

```powershell
python skill/scripts/selfcheck.py
python tests/smoke_test.py
python tests/quality_tools_test.py
python tests/docx_tools_test.py
python tests/ocr_tools_test.py
node --test tests/plugin_contract_test.mjs
```

## License

MIT，见 [LICENSE](LICENSE)。
