# v0.3.0 — PDF逆转器大更新：改名 + PDF→Word + 可选 RapidOCR tiny OCR 草稿

> **这次是一次大更新，不是小修小补。** 插件从“只转 PPT”升级为 **PPTX + Word（DOCX）**，还加上显式可选的本地 **RapidOCR tiny OCR 草稿**。但老规矩不变：**复杂稿仍不适用**。OCR 只生成文字草稿，默认关闭，**不是原生文本层/不是原版式或表格还原，必须人工核对**。

## 本版重点（大更新三件事）

- **改名**：PDF转PPT逆转器 → **PDF逆转器**；DSH 标识 `pdf-reverser`；包名 `dsh-skill-pdf-reverser`；GitHub 仓库地址不变。
- **新增 PDF→Word（DOCX）**：`pdf_to_docx.py` 生成原生 Word 段落、简单网格原生表、独立内嵌图片；新增 `audit_docx.py`、`audit_docx_text.py`、`quality_gate.py audit --docx`；依赖锁定 `python-docx==1.2.0`。
- **新增显式可选 OCR 草稿（RapidOCR tiny）**：
  - `quality_gate.py preflight --ocr`：只对无文本页跑本地 RapidOCR 3.10.1 + PP-OCRv6 tiny，留 `ocr_report.json` / `ocr_text.txt`；不加参数仍 exit 1。
  - `pdf_to_docx.py --ocr-draft`：生成可编辑 OCR 文字草稿，来源标 `ocr:rapidocr_tiny`；不伪造原生表、不重复嵌入整页扫描图；默认仍拒绝扫描页（exit 2）。
  - `quality_gate.py audit --docx --ocr`：明确标注基准为 OCR 草稿，“只证明转录一致，不证明识别无错”；`audit --pptx --ocr` 暂不支持。
  - 随包 PP-OCRv6 tiny det/rec 两模型约 6.3 MB（不加载分类模型，SHA-256 校验）；可选依赖 `requirements-ocr.txt`；默认 `requirements.txt` 保持不变；本地推理不调用云端 API。
- `doctor`、`selfcheck`、CI 与新增 `tests/ocr_tools_test.py` 覆盖可选 OCR；默认路径行为不变。

## 实测摘要

- `selfcheck`、`smoke_test`、`quality_tools_test`、`docx_tools_test`、`ocr_tools_test`、Node 插件契约测试全过；`doctor` OK。
- 合成中文扫描页：默认 preflight exit 1；`preflight --ocr` 识别 15 行、平均置信度约 0.999；`--ocr-draft` 生成 15 段可编辑文字（0 原生表、0 重复图片）；`audit --docx --ocr` 为 PASS_WITH_WARNINGS（`missing=0 / extra=0`，基准明确为 OCR 草稿）。
- 基础 Word 路线：合成 2 页简单 PDF → 原生表 1 张、图片 1 张、中英文段落，`audit --docx` PASS。
- LibreOffice 目视 OCR 草稿：文字可读；扫描表仍是普通段落（草稿边界）；**不是 Microsoft Word 实机验收**，也未重跑 PowerPoint 实机。

## 升级与改名提示

- 旧标识 `pdf-pptx-reverser` / 旧包名 `dsh-skill-pdf-pptx-reverser` 已改为 `pdf-reverser` / `dsh-skill-pdf-reverser`。升级时在 DSH Plugins 移除/关闭旧插件，再添加本项目目录并启用；新会话用 `pdf-reverser` 触发。
- 最低需求：DSH `^0.4.0-rc.1`、Python 3.12、锁定基础依赖；PPTX 导出另需 `ppt-master-comfyui`（验证 6.10.0）；高保真验收另需 Windows + Microsoft PowerPoint；OCR 草稿另需可选 `requirements-ocr.txt`。
- 详细审阅记录见 `docs/RELEASE_REPORT_v0.3.0.md`、`docs/INTRODUCTION_FOR_REVIEW_v0.3.0.md`、`docs/REVIEW_LOG_v0.3.0.md` 与 `docs/VALIDATION.md`。
