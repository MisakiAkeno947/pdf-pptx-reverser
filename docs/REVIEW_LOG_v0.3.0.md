# v0.3.0 审阅日志（合并版）

- **审阅对象：** PDF逆转器 v0.3.0（基线 v0.2.0）
- **状态：** 已发布 GitHub v0.3.0（commit `7d8bcaa`，tag `v0.3.0`）；本地 DSH profile 已迁移并启用验证
- **版本说明：** 正式只发布 **v0.3.0**；这是一次大更新，把改名 + PDF→Word + 可选 RapidOCR tiny OCR 草稿合并为一个版本发布。

## 2026-12-28 · 立项与改名

- 用户要求扩展 PDF→Word、插件改名“PDF逆转器”，先审阅后上传；确认版本号统一为 **v0.3.0**。
- 插件显示名/标识/包名：`PDF逆转器` / `pdf-reverser` / `dsh-skill-pdf-reverser`；GitHub 仓库地址不变。

## 实现记录

- **Word 路线**：新增 `pdf_to_docx.py`（原生段落、简单网格原生表、独立图片、分页符；默认 30 页、拒绝覆盖、默认拒绝扫描页）；新增 `audit_docx.py`、`audit_docx_text.py`、`audit_docx_gate.py`；`quality_gate.py audit --docx` 合并结构、扫描预检、文字覆盖。
- **可选 OCR**：用户选定 RapidOCR + tiny 模型并融入现有插件。新增 `ocr_tiny.py`：RapidOCR 3.10.1 + 随包 PP-OCRv6 tiny det/rec 两模型（约 6.3 MB，180 DPI，不加载分类模型，SHA-256 校验，本地推理）。
  - `preflight --ocr`：只对无文本页，`ocr_draft_used` 警告 + OCR 证据；默认路径仍 exit 1。
  - `pdf_to_docx.py --ocr-draft`：无文本页输出可编辑文字段落，来源 `ocr:rapidocr_tiny`；不伪造原生表、不重复嵌入整页扫描图；默认仍 exit 2 拒绝。
  - `audit --docx --ocr`：基准为 OCR 草稿，报告标注“只证明转录一致，不证明识别无错”；`audit --pptx --ocr` 明确拒绝。
- **依赖**：新增可选 `requirements-ocr.txt`（`rapidocr==3.10.1`、`onnxruntime==1.32.0`）；默认 `requirements.txt` 仍 6 个锁定项。
- **CI/体检**：`doctor` 可选 OCR 检查；`selfcheck.py` 检查新脚本与模型；`tests/ocr_tools_test.py`；Node 插件契约测试同步 v0.3.0。
- **文档与版本**：所有有效版本标记统一为 v0.3.0；README、SKILL、locale、CHANGELOG、VALIDATION、审阅报告/介绍/Release 文案同步。历史 v0.1.x、v0.2.0 记录保持原样。

## 2026-12-28 · 文案审核修改

- 用户要求：更新说明要**非常强调本次更新的重大**、**全部去掉梗**、保持约 40% 口语比例。
- 已重写 `docs/RELEASE_REPORT_v0.3.0.md`、`docs/INTRODUCTION_FOR_REVIEW_v0.3.0.md`、`docs/GITHUB_RELEASE_v0.3.0.md` 与 `docs/REVIEW_LOG_v0.3.0.md`：明确写清这是“真正的大更新”，列出改名、PDF→Word、可选 RapidOCR tiny OCR 草稿三件大事；删除所有梗和玩梗表述，保留口语化段落约四成；事实、命令、数字、边界未改。
- 删除了早期仅含工具/Word 部分的本地草稿归档（未跟踪、被当前合并版替代），避免陈旧内容与梗残留。

## 验证记录

- 全量通过：`selfcheck.py`、`smoke_test.py`、`quality_tools_test.py`、`docx_tools_test.py`、`ocr_tools_test.py`、`node --test tests/plugin_contract_test.mjs`、`doctor`。
- 合成中文扫描页：默认 preflight FAIL（`no_text_layer`）；`preflight --ocr` 15 行、平均置信度约 0.999；默认 DOCX exit 2；`--ocr-draft` 15 段文字、0 原生表、0 图片、来源 `ocr:rapidocr_tiny`；`audit --docx --ocr` PASS_WITH_WARNINGS、`missing=0 / extra=0`，明确标 OCR 草稿基准。
- 基础 Word：合成 2 页简单 PDF → 1 张 4×3 原生 Word 表、1 张图片、中英文段落，`audit --docx` PASS。
- LibreOffice 目视基础 DOCX 与 OCR 草稿 OK；**不是 Microsoft Word 实机验收**。

## 2026-12-28 · 发布与 profile 迁移

- 用户确认接受 v0.3.0 范围与约 6.3 MB 的 tiny 模型随包。
- 提交 `7d8bcaa`（release: v0.3.0 rename, PDF→Word, optional RapidOCR tiny OCR draft），创建并推送 tag `v0.3.0`；推送 `main` 与 tag 成功。
- 创建 GitHub Release：<https://github.com/MisakiAkeno947/pdf-pptx-reverser/releases/tag/v0.3.0>（id 500813977，非 draft、非 prerelease，target commit 7d8bcaa）。
- 本地 profile 迁移：通过 `plugin_manager` 移除旧 bundle `dsh-skill-pdf-pptx-reverser`（application applied，无警告），安装本地目录 `D:\gongzuoqu2\projects\pdf-pptx-reverser` 为 `dsh-skill-pdf-reverser` 0.3.0（application applied，无警告）；清理旧的孤立 node_modules junction；运行时只存在新包 `include:pdf-reverser`，技能目录加载 `pdf-reverser` v0.3.0。

## 未做 / 边界

- 未做 Word/PowerPoint 新实机验收；未做复杂版面/表格结构还原、未接云端 VLM。
