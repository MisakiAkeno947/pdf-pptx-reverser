# Changelog

## 0.3.0 — 2026-12-28

- **新增显式可选的本地 OCR 草稿分支**：`quality_gate.py preflight --ocr`、`pdf_to_docx.py --ocr-draft`、`quality_gate.py audit --docx --ocr`；使用 RapidOCR 3.10.1 + 随包 **PP-OCRv6 tiny**（det 1.83 MB + rec 4.49 MB，约 6.3 MB，不加载分类模型）。
- **默认路径完全不变**：不加 `--ocr` / `--ocr-draft` 时，扫描页仍按原样 preflight exit 1（`no_text_layer`）、DOCX 转换 exit 2 拒绝；不安装 OCR 依赖也能正常使用原有 PPTX/DOCX 路线。
- 新增 `skill/scripts/ocr_tiny.py`（本地 OCR 草稿，输出逐行文字/置信度/框/来源标记 `ocr:rapidocr_tiny`）及 `skill/models/rapidocr_tiny/` 模型文件与 SHA-256 清单；新增可选依赖 `requirements-ocr.txt`（`rapidocr==3.10.1`、`onnxruntime==1.32.0`）。
- OCR 草稿只输出可编辑文字段落，**不伪造原生 Word 表格**、不重复嵌入整页扫描图、不保证原版式/阅读顺序/识别零错误；`audit --docx --ocr` 明确标注“只证明转录一致，不证明 OCR 识别无错”。`audit --pptx --ocr` 暂不支持并明确报错。
- 新增 `tests/ocr_tools_test.py`（可选 OCR 未安装自动 SKIP；默认拒绝；`--ocr` 证据；DOCX 来源标记；中文扫描草稿；PPTX OCR 守卫）；CI 安装可选 OCR 依赖并跑该测试。`doctor` 增加可选的 RapidOCR/模型/tiny 检查，缺 OCR 依赖只警告不影响基础自检。
- 更新 README、SKILL、`references/PDF_TO_DOCX.md`、验证记录，新增 v0.3.0 审阅报告/介绍/Release 文案。仍为本地审阅稿，未上传 GitHub；未做新的 Word/PowerPoint 实机渲染验收。
- **插件改名：PDF转PPT逆转器 → PDF逆转器**。DSH 插件标识改为 `pdf-reverser`，包名为 `dsh-skill-pdf-reverser`；原有 PDF→PPTX 路线保留，GitHub 仓库地址不变。
- **新增 PDF→Word（DOCX）路线**：`skill/scripts/pdf_to_docx.py` 面向有文本层的简单文档，生成原生 Word 段落、简单网格原生表与独立内嵌图片；不保证像素级版式/分页一致。
- 新增 `audit_docx.py`（DOCX 结构审计）与 `audit_docx_text.py`（逐页文字覆盖审计）；`quality_gate.py audit --docx` 接入统一静态检查，输出 `quality_report` / `preflight` / `docx_audit` / `docx_text_audit`。
- 新增 `python-docx==1.2.0` 锁定依赖；`doctor`、`selfcheck` 与 CI 同步覆盖 DOCX。
- 扫描件/纯图片页在 Word 转换中明确 exit 2 拒绝，不做 OCR；合并或复杂表格不伪装原生表，给出警告并保留正文文字；默认最多 30 页，默认拒绝覆盖已有文件。
- 新增 `tests/docx_tools_test.py`（合成 2 页 PDF 转换、表格/图片/文字验证、统一审计、删字负例、扫描拒绝、页码/页数保护、覆盖保护、损坏 PDF）。
- 更新 README、SKILL、插件页 locale、LICENSE 署名；新增 `skill/references/PDF_TO_DOCX.md`、v0.3.0 审阅报告/介绍/Release 文案。
- 仅本地改动与审阅稿；未上传 GitHub，未做新的 PowerPoint/Word 实机验收。PPTX 历史 50 页证据与旧发布记录保持原样。

## 0.2.0 — 2026-12-28

- **适配 DSH 0.4.0-rc.1。** `engines.dsh` 从 `^0.3.0-rc.2` 更新为 `^0.4.0-rc.1`；旧范围不接受 DSH 0.4，导致 bundle 虽已保存为启用，插件行却无法加载。本版不再声明支持 DSH 0.3.x。
- 对照当前 DSH 的 `upgrade-guide` 索引与 `@deepseek-ai/dsh-skill` 0.4.0-rc.1 源码核对了 `ctx.skills.register(...)`：`name`、`description`、`whenToUse`、`source`、`provider`、`path`、`resourceBase`、`content`、`invocation` 字段均仍被接受。插件注册实现无需改写。
- 按当前插件清单规范补充 `./package.json` 导出，继续保留 `./locale/*.json` 与 `./icon`。
- 新增 `tests/plugin_contract_test.mjs`：在不依赖 DSH 进程的 Node 测试里验证 Host 插件导出、skill 注册字段、资源文件存在与清单基线；`.github/workflows/quality.yml` 增加 Node 24 和该测试步骤。
- 在运行中的 DSH 0.4.0-rc.1 实跑验证：`set_bundle` 返回 `application: applied`、`warnings: []`；插件行 `include:pdf-pptx-reverser` 为 `enabled: true` / `fiberPhase: active`；当前会话技能目录出现该 skill，加载正文标题为 v0.2.0。
- 转换流程、适用范围、Python 依赖与既有质量工具行为不变；`selfcheck.py`、`smoke_test.py`、`quality_tools_test.py` 与 `quality_gate.py doctor` 继续通过。
- 更新 README、SKILL 标题与最低需求、插件页中英文说明、验证记录及 v0.2.0 发布审阅资料。真实 PowerPoint 渲染、COM 行高、旧页回归与 `.ppt` 往返沿用 v0.1.x 的历史实机证据，本次未重跑也不扩大声明。

## 0.1.1 — 2026-12-16

- **明确适用范围：本插件仅适用于简单 PDF 演示稿的辅助转换，复杂演示稿不适用。** 遇到扫描件、复杂图表、密集公式、复杂版式或需要高质量大规模交付的稿件，请停止并改用专业工具或人工制作。
- 新增 `skill/scripts/quality_gate.py` 统一质量入口：`doctor`（环境体检）、`preflight`（扫描页/文本层预检）、`audit`（扫描预检 + 文本覆盖 + 对象 + 2007 兼容性静态审计）。
- `audit` 支持 `--out-dir` 留证（总报告 JSON/TXT，以及 preflight/text/deck/compat 子报告），退出码 0/1/2；明确标注不替代 PowerPoint 实渲染、COM 行高、目视、旧页回归和 .ppt 往返。
- 扫描件处理采用“预检后明确失败”的 fail-closed 方式；可显式 `--allow-empty-text-pages` 接受无文本页，不调用 OCR、不静默用整页图片替代。
- 新增 `skill/scripts/skill_env.py`；`export_pptx_local.py` 在缺 `ppt-master-comfyui` 或缺少关键脚本时给出清晰错误，并报告版本差异（本版验证 6.10.0）。
- `requirements.txt` 锁定已验证的 Python 3.12 依赖版本；`package.json` 升到 0.1.1，分发白名单补上 requirements、docs 与回归测试。
- 新增公开合成回归：`tests/fixture_factory.py`、`tests/quality_tools_test.py`（16:9、4:3、扫描页；含删字、占位、备注、非基线元数据负例）以及 `.github/workflows/quality.yml`（普通 Linux CI；测试本身不调用 Office 或外部服务）。
- 更新 `README.md`、`skill/SKILL.md`、`skill/references/QUALITY_TOOLS.md` 和 `docs/VALIDATION.md`；`selfcheck.py` 增加新脚本与精确依赖检查。
- 手动实跑后修复：复用 `--out-dir` 时清理本工具旧报告，避免上一次的 `text_audit.json`/`preflight.json` 冒充本次证据（保留其他文件）；多页同类问题在人类摘要中按页码范围合并；损坏 PDF 用中文错误提示并以退出码 2 结束。
- 同步更新 README、SKILL 与发布说明中的“简单/复杂”适用边界，并补充 `docs/RELEASE_REPORT_v0.1.1.md` 与 GitHub Release 文案。
- 最低需求按用途分层：DSH + Python 3.12 + 锁定依赖可运行 Skill 分析与静态质检，不要求 PowerPoint 或 `ppt-master-comfyui`；完整转换导出另需 `ppt-master-comfyui`，高保真验收另需 Windows + Microsoft PowerPoint 桌面版 COM（本版实测 PowerPoint 16）。

## 0.1.0 — 2026-12-16

- 初始公开版本：DeepSeek Harness skill 插件，注册 `pdf-pptx-reverser` skill。
- 汇总 PDF→可编辑 PPTX 工作流：逐页路线、原生文字、独立图片、单页原生表小样、批量合并、文本/表格/渲染/旧页回归。
- **PowerPoint 2007→Office 365 / PPT+PPTX 兼容适配**：新增 `compat_audit.py`（ECMA-376 1st edition / 2007 基线检查与受控 --fix）、`save_legacy_ppt.ps1`（PowerPoint 实际 .ppt 另存/重开/回存）、`roundtrip_check.py`（逐页文本、表数、尺寸对比）、`image_diff.py`。
- 50 页真实工程兼容回归：2007 baseline clean；清理前后 50/50 渲染哈希相同；.ppt 往返后 50 页 / 10 表 / 15,862 字符逐页精确相同；往返渲染平均 MAE 0.748/255。
- 自带 helper：pdf_probe、pdf_image_extract、native_tables、audit_text、audit_deck、inspect_pptx、table_height_check、compare_pptx_parts、compare_renders、manifest、PowerPoint 渲染/COM 脚本、selfcheck。
- 补充 `references/COMPATIBILITY.md` 与 70/30 书面-口语风格的 README / 审阅介绍。
- 合成 fixture smoke test、selfcheck 与 50 页真实项目回归通过。
