# 质量工具（v0.3.0）

> **先看范围：本 skill 仅适用于简单 PDF（演示稿 → PPTX；简单文档 → DOCX），复杂稿不适用。** 本页的 `preflight`/`audit` 只能检查文本层和若干客观项，**不能判断“内容是否复杂”或证明复杂稿可交付**；复杂度必须由人按 `SKILL.md` 的边界判断。复杂图表、公式、多栏版面、复杂/合并表格、扫描件等请停止并改用专业工具或人工。

`quality_gate.py` 把常用的**环境体检、扫描页预检、静态验收**收成一个入口。它调用原来的 `audit_text.py`、`audit_deck.py`、`compat_audit.py`，没有另造一套判定标准。

## 先跑什么

```powershell
$py = '<带固定依赖的 Python 3.12 可执行文件>'
$gate = "$SKILL_DIR/scripts/quality_gate.py"

# 1) 换电脑后先体检：不启动 PowerPoint，不改任何配置
& $py -X utf8 $gate doctor

# 2) 开工前看 PDF 有没有扫描页；这一步不调用 OCR、不改文件
& $py -X utf8 $gate preflight --pdf "D:/in/deck.pdf"

# 3) 对一份 PDF 和 PPTX 做统一静态检查，并留下证据文件
& $py -X utf8 $gate audit --pdf "D:/in/deck.pdf" --pptx "D:/out/final.pptx" `
  --pages 1-10 --out-dir "D:/work/quality_gate_p01_p10"

# 3b) 对一份 PDF 和 DOCX（Word 路线）做统一静态检查
& $py -X utf8 $gate audit --pdf "D:/in/doc.pdf" --docx "D:/out/result.docx" `
  --pages 1-10 --out-dir "D:/work/quality_gate_docx"

# 4) v0.3.0 可选 OCR 草稿（默认不启用；需先装 requirements-ocr.txt）
& $py -X utf8 $gate preflight --pdf "D:/in/scanned.pdf" --ocr --out-dir "D:/work/ocr_preflight"
& $py -X utf8 $gate audit --pdf "D:/in/scanned.pdf" --docx "D:/out/ocr_draft.docx" --ocr --out-dir "D:/work/qa_ocr"
```

退出码：**0** = 通过（可能是 `PASS_WITH_WARNINGS`）；**1** = 有硬失败；**2** = 参数/依赖/文件读取等工具使用错误。脚本默认输出中文摘要；加 `--json` 只输出机器可读 JSON。

## doctor：环境体检

检查 Python ≥ 3.12、`requirements.txt` 的精确版本、是否可导入 PyMuPDF / Pillow / python-pptx / python-docx / lxml / numpy、核心 helper 是否齐全、可选的 `ppt-master-comfyui` 导出器及 PowerPoint COM / LibreOffice 是否可见。

- 缺必装依赖 → `FAIL`（退出 1）。
- 没有 PowerPoint、LibreOffice 或 `ppt-master-comfyui` → 只是提醒（退出 0），因为静态检查仍可运行；但**不能因此跳过实际 PowerPoint 验收**。
- PowerPoint 一项只检查 `PowerPoint.Application` ProgID 是否可见，不启动 PowerPoint。高保真渲染仍需实际运行 `render_powerpoint_slides.ps1`。
- 导出器按 `PPT_MASTER_SKILL_DIR` 或 `~/.dsh/skills/ppt-master-comfyui` 查找；本版验证到 ppt-master-comfyui `6.10.0`，版本不同会提醒。

## preflight：扫描件预检（不是 OCR）

逐页读 PDF 文本层：`text_chars` 是去掉空白后的字符数。

- **0 个字符**：默认 `FAIL`，代码 `no_text_layer`，提示先 OCR 或确认是纯图片页。
- **1–9 个字符**（默认提醒阈值 10，可用 `--low-text-threshold` 调整）：`WARN`，需要人工核对。
- 若用户明确接受无文本页，可加 `--allow-empty-text-pages`：零文本页从失败降为提醒，而且**不对这些页做字符覆盖比对**。

它不会调用 OCR，也不会自动删页或改文件。对扫描件目前只能明确说“需要 OCR”，不能宣称已可编辑。

## audit：统一静态验收

有 `--pdf` 时：

1. 比较 PDF 页数与 PPTX 幻灯片数；不一致直接硬失败。
2. 跑扫描页预检（同上）。
3. 对页数相同的页做文字覆盖比较：沿用 `audit_text.py` 的 NFKC + 忽略空白字符多重集规则；非空 `missing` 或 `extra` 都失败。零文本页不拿 0=0 当通过。
4. 调用 `audit_deck.py`：notes 部件、`*-native-table-slot` 占位是硬失败；渐变文字 run 与大面积无文字的图片页只给提醒（不直接判不可读或伪可编辑），交人结合实渲染判断。
5. 调用 `compat_audit.py`：`baseline_2007_clean` 必须为 true（XML、关系目标与命名空间基线；它不是逐代 Office 实机测试）。

只给 `--pptx` 时也可以做第 4、5 项，但清楚标注 `scope=pptx_only`，没有做文字覆盖比对。`--pages 1-3,5` 只限制 PDF 预检与文字比对，对象/兼容检查仍看整个 PPTX。

### 可选 OCR 草稿（v0.3.0，仅显式开启）

- 默认 `preflight` 仍是 `no_text_layer` 失败，不加 `--ocr` 不调用 OCR。
- `preflight --ocr`：只对无文本层页面调用随包 RapidOCR + PP-OCRv6 tiny；把该页的 `no_text_layer` 硬失败改为 `ocr_draft_used` 警告，证据目录新增 `ocr_report.json` / `ocr_text.txt`；状态为 `PASS_WITH_WARNINGS`。若所选页全有原生文本层，则跳过 OCR（`ocr.status=SKIP`）。
- `audit --docx --ocr`：无文本页的逐页文字覆盖基准是 OCR 草稿，报告增加 `ocr_draft_pages` 与 `ocr_source` 检查；**只能证明 DOCX 与 OCR 草稿转录一致，不证明 OCR 识别无错**。
- `audit --pptx --ocr` **暂不支持**，会明确报错（exit 2），避免假装做了 OCR 文字核对。
- 缺少 `requirements-ocr.txt` 依赖、随包 tiny 模型缺失/校验失败时，`--ocr` 给出明确错误；默认路径不受影响。

`--out-dir` 会写：

| 文件 | 内容 |
|---|---|
| `quality_report.json` | 总报告、检查项、问题、输入 SHA-256、未覆盖范围 |
| `quality_report.txt` | 与人读摘要相同的纯文本 |
| `preflight.json` | 逐页扫描预检 |
| `text_audit.json` | 逐页 missing/extra 明细（有 PDF 且完成文字比对时） |
| `deck_audit.json` | 原始对象审计 |
| `compat_audit.json` | 原始兼容性审计 |
| `ocr_report.json` / `ocr_text.txt` | 显式 `--ocr` 时的 OCR 草稿明细/文字（`preflight`）；`audit --docx --ocr` 的证据目录也会含 `ocr_report.json` |

`--out-dir` 视为**本次运行**的证据目录：写入前会删除本工具已知的旧报告文件名（`quality_report.*`、`preflight*.json/txt`、`text_audit.json`、`deck_audit.json`、`compat_audit.json`），避免复用目录时把上一次的文字/PDF 证据误看成本次结果；目录中的其他文件保留不动。需要同时保留两份结果时，请用不同目录。

## 哪些不是它的职责

`quality_gate.py` 是**静态质量入口**，不能替代原流程的完整验收。它不执行：

- PowerPoint 实际打开与逐页渲染、目视检查；
- 原生表的 PowerPoint COM 行高/列宽实测；
- 字体替换与视觉保真判断（文字召回也不证明位置、换行一致）；
- 旧页回归（ZIP 部件 + 旧页 PNG 哈希）；
- `.ppt` 往返实机验证。

这些仍按 `SKILL.md` 的验收矩阵逐项做。报告写 `PASS` 或 `PASS_WITH_WARNINGS` 时，只能表述成“通过静态质检”，不能说成“全部交付验收已通过”。

## 公开回归样例

`tests/fixture_factory.py` 只生成合成内容，不依赖公司资料、网络或 PowerPoint：

- `editable_16x9`：4 页；原生文字、形状、图片、带横向/纵向合并的原生表格；应 `audit PASS`。
- `editable_4x3`：1 页；4:3；应 `audit PASS`。
- `scanned`：1 页；只有扫描图片；`preflight` 应失败。

```powershell
python tests/fixture_factory.py --out tests/_public_fixture
python tests/quality_tools_test.py
```

回归还包括负例：删掉源文字、残留表占位、添加备注、保留 python-pptx 的 2010 元数据，必须让静态检查失败。CI 只在普通 Linux 上跑这些不调用 Office 或外部服务的测试（依赖安装除外）；真正的 Office 渲染与往返仍由有 PowerPoint 的 Windows 环境验收。
