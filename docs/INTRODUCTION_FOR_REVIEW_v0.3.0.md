# 更新介绍 · 审阅稿（v0.3.0）

> 状态：**已发布 GitHub v0.3.0**（Release: <https://github.com/MisakiAkeno947/pdf-pptx-reverser/releases/tag/v0.3.0>）。详细说明见 `docs/RELEASE_REPORT_v0.3.0.md`。

## 一句话

**v0.3.0 是一次真正的大更新，不是小修小补。** 插件改名 **PDF逆转器**，从只转 PPT 扩成 **PPTX + Word（DOCX）** 两条路线，还加上了**显式可选的本地 RapidOCR tiny OCR 草稿**，给扫描页开了一个“文字草稿”小口子。默认路径没动、默认不装 OCR；复杂稿照旧不适用。

## 这次大更新的三件大事

1. **改名**：显示名 **PDF逆转器**；DSH 标识 `pdf-reverser`；包名 `dsh-skill-pdf-reverser`；GitHub 仓库地址不变。
2. **PDF→Word（DOCX）**：`pdf_to_docx.py` 生成原生 Word 段落、简单网格原生表、独立图片；`audit_docx.py` / `audit_docx_text.py` 和 `quality_gate.py audit --docx` 做结构、扫描预检、逐页文字覆盖。
3. **可选 RapidOCR tiny OCR 草稿**：
   - `quality_gate.py preflight --ocr`：只对无文本页跑本地 RapidOCR 3.10.1 + PP-OCRv6 tiny，输出 `ocr_report.json` / `ocr_text.txt`；不加 `--ocr` 仍 exit 1。
   - `pdf_to_docx.py --ocr-draft`：扫描页输出可编辑文字草稿，来源 `ocr:rapidocr_tiny`；不伪造原生表、不重复放整页扫描图；不加参数仍 exit 2 拒绝。
   - `audit --docx --ocr`：基准是 OCR 草稿，明确写“只证明 DOCX 与 OCR 转录一致，不证明识别无错”；`audit --pptx --ocr` 暂不支持。
   - 随包两模型约 6.3 MB；可选依赖 `requirements-ocr.txt`；本地推理不调用云端；不装也不影响默认路线。

## 为什么说它“大”

- 能力从“一条 PPTX 路线”扩成“PPTX + Word 两条路线”，再叠加一条显式可选的本地 OCR 草稿路线；
- 质量工具同步扩到 DOCX 与 OCR 草稿来源审计，默认旧路线行为不变；
- 改名、新能力、审阅资料、发布说明全部统一打包进同一个 **v0.3.0**，不再拆成多个小版本。

## 我怎么验的

- `selfcheck.py`、`smoke_test.py`、`quality_tools_test.py`、`docx_tools_test.py`、`ocr_tools_test.py`、Node 插件契约测试、`doctor` 全过。
- 合成中文扫描页：默认 preflight exit 1；`preflight --ocr` 识别 15 行、平均置信度约 0.999；`--ocr-draft` 输出 15 段可编辑文字（0 原生表、0 重复图片）；`audit --docx --ocr` PASS_WITH_WARNINGS，`missing=0 / extra=0` 且基准标为 OCR 草稿。
- 基础 Word 路线：合成 2 页简单 PDF → 1 张 4×3 原生 Word 表、1 张图片、中英文段落，`audit --docx` PASS。
- LibreOffice 目视 OCR 草稿 1 页：文字可读、按行排序；扫描表仍是普通段落。**不是 Microsoft Word 实机验收**；也没重跑 PowerPoint 实机。

## 审核与发布结果

用户已接受本版范围与约 6.3 MB 的 tiny 模型随包。发布已完成：commit `7d8bcaa`，tag `v0.3.0`，GitHub Release <https://github.com/MisakiAkeno947/pdf-pptx-reverser/releases/tag/v0.3.0>；本地 DSH profile 已迁移为 `dsh-skill-pdf-reverser` 0.3.0 并启用验证。

已上传 GitHub，并完成本地 profile 迁移与启用验证。
