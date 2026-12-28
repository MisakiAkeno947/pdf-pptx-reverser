# PDF逆转器 v0.3.0 审阅报告

- **日期：** 2026-12-28
- **目标仓库：** <https://github.com/MisakiAkeno947/pdf-pptx-reverser>
- **基线版本：** v0.2.0（公开 main）
- **目标版本：** **v0.3.0**
- **目标 DSH：** `^0.4.0-rc.1`
- **发布状态：** 已发布 GitHub v0.3.0（2026-12-28）；commit `7d8bcaa`，tag `v0.3.0`，Release <https://github.com/MisakiAkeno947/pdf-pptx-reverser/releases/tag/v0.3.0>

## 1. 一句话结论

**v0.3.0 是一次真正的大更新，不是小修小补。** PDF逆转器不再只是“简单 PDF 转 PPT”，而是扩成了 **PPTX + Word（DOCX）两条路线**；这版还把插件名称、Word 导出、Word 审计和可选的本地 OCR 草稿一起并入了同一个 v0.3.0 发布。

这版的三个大件，一句话各说一遍：

1. **改名**：PDF转PPT逆转器 → **PDF逆转器**；DSH 标识 `pdf-reverser`，包名 `dsh-skill-pdf-reverser`，GitHub 仓库地址不变。
2. **PDF→Word（DOCX）**：新增 `pdf_to_docx.py`，简单文档输出原生 Word 段落、简单网格原生表、独立图片；配套 DOCX 结构/文字审计和统一 `audit --docx`。
3. **可选本地 OCR 草稿（RapidOCR tiny）**：`preflight --ocr`、`pdf_to_docx.py --ocr-draft`、`audit --docx --ocr`，默认关闭；用户显式开启才用本地 RapidOCR 3.10.1 + 随包 PP-OCRv6 tiny 生成 OCR 文字草稿。

**但它依然不是万能转换器。** 默认路径没变：不加 OCR 开关时，扫描页还是被明确拒绝；不装 OCR 依赖照常用原有路线。OCR 只给简单扫描页出文字草稿——**不是原生文本层，不是原版式/表格还原，必须人工核对**。复杂图表、公式、多栏、复杂或合并表格、像素级交付，还是那句话：不适用，改用专业工具或人工。

## 2. 为什么说这是大更新

### 2.1 能力面：从一条路变成两条半

- 原来只做 PPTX；现在既能做 PPTX，也能做可编辑 Word。
- 原来扫描页一律卡在 `no_text_layer`；现在加了一条显式可选的本地 OCR 草稿路线，用户主动说“可以接受草稿、愿意核对”时才启用。
- 质量工具也跟着扩了：DOCX 结构审计、逐页文字覆盖、OCR 草稿来源标注都接进统一入口；PPTX 老路线和旧质量门槛没动。

### 2.2 交付面：一次版本打包

- 版本号统一为 **v0.3.0**：改名、PDF→Word、可选 RapidOCR tiny OCR 草稿合并在同一个版本里，不再另开一个 OCR 小版本。
- README、SKILL、locale、CHANGELOG、审阅报告、Release 文案、验证记录全部同步到 v0.3.0。
- 历史旧报告（v0.1.x、v0.2.0）保持原样，不回头改历史。

### 2.3 边界面：功能加了，限制没丢

- OCR 默认关闭、不拖慢简单稿；不装可选依赖也不影响默认 preflight/audit/DOCX/PPTX。
- 扫描页没加 `--ocr` 时仍 exit 1（`no_text_layer`），DOCX 转换仍 exit 2 拒绝；显式草稿走的是另一条有来源标注的路线，不能冒充原生文本层。
- 复杂稿仍不适用：这条没因为更新而放宽。

## 3. 各块具体成色

### 3.1 改名与兼容

- 插件页显示名：**PDF逆转器**；英文 **PDF reverser**；DSH 标识 / Skill 名 / provider：`pdf-reverser`；包名 `dsh-skill-pdf-reverser`；`cordis.patch.yml` 的 id/name 同步。
- 历史 v0.1.x、v0.2.0 报告与旧发布记录保留旧名。
- 本地 DSH profile 已完成迁移：旧 bundle `dsh-skill-pdf-pptx-reverser` 已移除，新包 `dsh-skill-pdf-reverser` 0.3.0 已安装并启用（`application: applied`，无警告）；技能目录已加载 `pdf-reverser` v0.3.0。
- DSH 引擎范围仍 `^0.4.0-rc.1`。

### 3.2 PDF→Word（DOCX，v0.3.0 新增）

- 入口：`skill/scripts/pdf_to_docx.py <input.pdf> <output.docx> [--pages 1-5] [--max-pages N] [--report ...] [--ocr-draft]`。
- 正文为原生 Word 段落；规则、无合并、有文字的简单网格表做成原生 Word 表（按比例列宽、边框、首行加粗）；图片独立嵌入；页间插分页符。
- 默认最多 30 页；默认拒绝覆盖已有文件；源 PDF 只读。
- 默认仍拒绝扫描页（exit 2）；复杂或合并表格不伪装原生表，警告并把文字留在正文。
- **定位：简单文档的流式重排**，不保证原版式、复杂多栏、精确分页或像素级一致。
- 新增 `audit_docx.py`、`audit_docx_text.py`、`audit_docx_gate.py`；`quality_gate.py audit --docx` 把 DOCX 结构审计、扫描页预检、逐页文字覆盖合并检查并输出证据文件。
- 默认依赖新增锁定 `python-docx==1.2.0`（默认 `requirements.txt` 现为 6 个锁定项）。

### 3.3 可选本地 OCR 草稿（v0.3.0 新增）

- 模块：`skill/scripts/ocr_tiny.py`；引擎 **RapidOCR 3.10.1**，本地 ONNX Runtime 推理，不调用任何云端 API。
- 随包 **PP-OCRv6 tiny** 两个模型：det 1,829,618 bytes + rec 4,489,813 bytes，合计约 **6.3 MB**；`Global.use_cls=False`，不加载分类模型；SHA-256 校验通过（`skill/models/rapidocr_tiny/MODEL_INFO.md`）。
- **默认不启用**：不带 `--ocr` / `--ocr-draft` 时，`preflight` 遇扫描页仍 exit 1（`no_text_layer`），DOCX 转换仍 exit 2 拒绝；不装 OCR 依赖不影响默认路线。
- `preflight --ocr`：只对无文本层页面跑 tiny OCR；用 `ocr_draft_used` 警告替换该页失败，保留 `no_text_layer` 记录，输出 `ocr_report.json` / `ocr_text.txt`；所选页全有原生文本时跳过 OCR。
- `pdf_to_docx.py --ocr-draft`：无文本页输出可编辑 OCR 文字段落，来源标 `ocr:rapidocr_tiny`；**不伪造原生 Word 表**，不重复嵌入整页扫描图；按 OCR 行框聚类成行并左到右排序。状态 `PASS_WITH_WARNINGS`。
- `audit --docx --ocr`：无文本页比对基准是 OCR 草稿，报告 `ocr_draft_pages`、`ocr_source`，明确写“只证明 DOCX 与 OCR 转录一致，不证明 OCR 识别无错，须人工核对”；`audit --pptx --ocr` 暂不支持并明确报错（exit 2）。
- 可选依赖 `requirements-ocr.txt`：`rapidocr==3.10.1`、`onnxruntime==1.32.0`；默认 `requirements.txt` 仍 6 个锁定项。

## 4. 验证结果（本轮实跑）

- `selfcheck.py` → PASS；`doctor` → OK（显示可选 OCR tiny 就绪）。
- `smoke_test.py`、`quality_tools_test.py`、`docx_tools_test.py`、`ocr_tools_test.py`、Node 插件契约测试（3/3）全部通过。
- 合成中文扫描页：
  - 默认 `preflight` → FAIL，`no_text_layer`（exit 1）。
  - `preflight --ocr` → `PASS_WITH_WARNINGS`，识别 15 行、平均置信度约 0.999，输出 `ocr_report.json` / `ocr_text.txt`。
  - 默认 DOCX 转换 → exit 2 拒绝；`--ocr-draft` → 1 页 15 段可编辑文字、0 原生表、0 重复图片，`text_sources=ocr:rapidocr_tiny`。
  - `audit --docx --ocr` → `PASS_WITH_WARNINGS`，`missing=0 / extra=0`（1 页），`ocr_draft_pages=[1]`，基准标为 OCR 草稿。
  - LibreOffice 转 PDF 目视：文字可读、按行分组排序；扫描表里的文字仍为普通段落（未转原生 Word 表，属声明边界）；**不是 Microsoft Word 实机验收**。
- 基础 Word 路线：合成 2 页简单 PDF → 1 张 4×3 原生 Word 表、1 张图片、中英文段落，`audit --docx` PASS；合成 DOCX 经 LibreOffice 目视 2 页显示正常。
- 体积实测（本机 Windows / Python 3.12）：tiny 随包模型约 6.3 MB；本机新增 OCR 依赖约 164 MB 磁盘（opencv-headless 是大头）；全新机器还要加 onnxruntime，约 90 MB 下载 / 212 MB 磁盘，属可选安装，不装不影响默认路线。

### 没做 / 没宣称

- 未做 Microsoft Word / PowerPoint 新实机验收；只做结构/文字审计 + LibreOffice 目视。
- 未实现复杂版面/表格结构重建、未做云端 VLM；OCR 仅文字草稿，阅读顺序/版式/识别零错误都不保证；复杂稿仍不适用。
- GitHub 已发布 v0.3.0；本地 DSH profile 旧包链接已迁移并验证启用。
- 历史 PPTX 真实渲染、COM 行高、`.ppt` 往返仍引用 v0.1.x 历史证据，未重跑。

## 5. 升级提示

- 版本 **v0.2.0 → v0.3.0**（本次大更新：改名 + PDF→Word + 可选 RapidOCR tiny OCR 草稿）。
- 包名/插件标识改为 `dsh-skill-pdf-reverser` / `pdf-reverser`；DSH 引擎范围仍 `^0.4.0-rc.1`。
- 默认依赖 `requirements.txt` 不变；OCR 是可选 `requirements-ocr.txt`，不装不影响默认路径。
- 旧版本升级时请在 DSH Plugins 移除/关闭旧插件，再用本项目目录添加启用，新会话用 `pdf-reverser` 触发。

## 6. 审核结论与发布结果

用户已确认接受本版范围（2026-12-28），发布已完成：

1. 接受 **v0.3.0** 作为这次大更新版本（含改名、PDF→Word、可选 RapidOCR tiny OCR 草稿）。
2. 接受 OCR 默认关闭、显式 `--ocr` / `--ocr-draft`，且约 6.3 MB 的 tiny 模型随包提交进仓库。
3. 已提交、打 `v0.3.0` tag、推送 GitHub `main`、创建 GitHub Release，并迁移本地 DSH profile 的旧包链接、验证启用。

**GitHub Release：** <https://github.com/MisakiAkeno947/pdf-pptx-reverser/releases/tag/v0.3.0>
