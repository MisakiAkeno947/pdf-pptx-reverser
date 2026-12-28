# Validation record

## v0.2.0 DSH 0.4.0-rc.1 兼容性验证（2026-12-28）

本次只验证 DSH 宿主兼容性与既有工具链回归；**转换流程和“仅简单 PDF 演示稿”的适用边界未改变**，也不把历史 PowerPoint 实机结论说成本次重跑。

环境：Windows 11 / DSH `0.4.0-rc.1`（desktop profile）/ Python 3.12.10 / 精确锁定依赖（PyMuPDF 2.2、Pillow 13.0.0、python-pptx 1.0.2、lxml 6.2.1、numpy 2.5.5）。

### 1. 兼容定位

- 适配前包清单为 `engines.dsh: ^0.3.0-rc.2`；当前运行版本 `0.4.0-rc.1` 不在该范围内。
- 适配前 `list_bundles` 里 bundle 虽 `enabled: true`，但 `rows: []`；`list_plugins` 中找不到对应插件行，会话技能目录也没有它。
- 已核对当前安装包的 `docs/upgrade-guide/README.md` 从 `v0.3.0-rc.2` 到 `v0.4.0-alpha.3` 的相邻版本条目，并直接查看 `@deepseek-ai/dsh-skill` `0.4.0-rc.1` 的 `src/index.ts`：`ctx.skills.register(...)` 仍接受注册所用的字段，未发现需要改写插件实现或配置的破坏性变更。

### 2. DSH 实跑加载

| 检查 | 结果 |
|---|---|
| `plugin_manager set_bundle`（`dsh-skill-pdf-pptx-reverser`, `enabled: true`） | `stage: enable`、`application: applied`、`warnings: []` |
| `plugin_manager list_bundles` | 版本 `0.2.0`，`enabled: true`，`rows` 含 `pdf-pptx-reverser` → `dsh-skill-pdf-pptx-reverser` → `include:pdf-pptx-reverser` |
| `plugin_manager list_plugins` | `include:pdf-pptx-reverser`：`enabled: true`、`fiberPhase: active` |
| 当前会话技能目录 | 重新发布后包含 `pdf-pptx-reverser` |
| 加载 skill | 成功；provider `pdf-pptx-reverser`，资源目录 `D:/gongzuoqu2/projects/pdf-pptx-reverser/skill`，正文首行 `# PDF → 可编辑 PPTX 逆转器（v0.2.0）` |

### 3. 自动化回归与体检

```text
python skill/scripts/selfcheck.py             → SELFCHECK PASS
python tests/smoke_test.py                    → SMOKE TEST PASS
python tests/quality_tools_test.py            → QUALITY TOOLS TEST PASS
node --test tests/plugin_contract_test.mjs    → 3 tests, 3 pass, 0 fail
python skill/scripts/quality_gate.py doctor   → OK
```

新增的 `tests/plugin_contract_test.mjs` 覆盖 Cordis Host 导出、`ctx.skills.register(...)` 注册字段与资源文件存在性、`package.json` 的 DSH 基线与 `./package.json` 导出。`quality_tools_test.py` 继续覆盖正常合成样例及删字、占位、备注、非 2007 基线、扫描预检、缺导出器等负例。

### 4. 本次未重跑 / 不宣称

- 未重跑真实 50 页工程的 PowerPoint 实渲染、COM 行高、逐页目视、旧页回归与 `.ppt` 往返；这些仍属于 v0.1.x 的历史实机证据。
- 只在 Windows 11 + DSH `0.4.0-rc.1` 实跑；`^0.4.0-rc.1` 按 SemVer 接受同一 0.4 系列，未逐个测试其他 0.4 版本，也不声明 v0.2.0 支持 DSH 0.3.x。
- 结构化摘要在 `docs/evidence/dsh_v0_4_0_rc_1.json`。

---

## v0.1.1 质量工具增强（2026-12-16）

本验证只覆盖简单 PDF 演示稿与质量工具自身；**不表示复杂稿可交付，复杂稿不适用**。历史 50 页工程只作为 v0.1.0 技术回归记录保留。

最低需求采用分层口径：基础使用与静态质检只需 DSH、Python 3.12 和锁定依赖（不需要 PowerPoint 或 `ppt-master-comfyui`）；完整转换导出另需 `ppt-master-comfyui`；高保真验收另需 Windows + Microsoft PowerPoint 桌面版 COM（本版实测 PowerPoint 16）。本版仅在 Windows 11 实测。

环境：Windows 11 / Python 3.12.10 / DSH 0.3.0-rc.2；`requirements.txt` 精确锁定并通过 doctor：`pymupdf 2.2`、`Pillow 13.0.0`、`python-pptx 1.0.2`、`lxml 6.2.1`、`numpy 2.5.5`；`ppt-master-comfyui 6.10.0` 可见；PowerPoint COM ProgID 可见（doctor 未启动 PowerPoint，不是本次渲染验收）。

### 1. 新入口

| 命令 | 本次结果 |
|---|---|
| `python skill/scripts/quality_gate.py doctor` | `OK`，exit 0；Python、5 个锁定依赖、核心 helper、导出器 6.10.0、COM ProgID、LibreOffice 诊断全部可见 |
| `python skill/scripts/quality_gate.py preflight --pdf <fixture>` | 4 页 16:9 样例与 1 页 4:3 样例 PASS；1 页纯图片扫描样例 FAIL（exit 1，`no_text_layer`）；加 `--allow-empty-text-pages` 后 `PASS_WITH_WARNINGS`（exit 0，不比对无文本页） |
| `python skill/scripts/quality_gate.py audit --pdf <fixture> --pptx <fixture> --out-dir <dir>` | 16:9 4 页样例（1 张合并单元格的原生表）PASS；4:3 1 页样例 PASS；均输出 `quality_report.json/txt`、`preflight.json`、`text_audit.json`、`deck_audit.json`、`compat_audit.json` |
| `python skill/scripts/quality_gate.py audit --pptx <已有50页清理稿>` | **仅结构范围** `PASS_WITH_WARNINGS`，exit 0：50 slides / tables 10 / notes_parts 0 / placeholders 0 / baseline_2007_clean=true；2 个渐变文字 run 作为人工提醒，不直接判失败。没有配套 PDF，因此未做文字覆盖比对 |

### 2. 公开回归（不调用 Office 或外部服务）

```text
python skill/scripts/selfcheck.py        → SELFCHECK PASS
python tests/smoke_test.py               → SMOKE TEST PASS
python tests/quality_tools_test.py       → QUALITY TOOLS TEST PASS
```

`tests/fixture_factory.py` 生成 3 组完全合成样例：`editable_16x9`（4 页，原生文字/形状/图片/带纵横向合并的原生表）、`editable_4x3`（1 页）、`scanned`（1 页纯扫描图片）。`quality_tools_test.py` 实际覆盖：

- 正常样例：统一审核 exit 0、文字 `missing=0/extra=0`、notes/占位为空、2007 基线为真、证据文件存在；
- 扫描样例：预检/审核 exit 1，报告 `no_text_layer`；显式接受无文本页后为 `PASS_WITH_WARNINGS`，并提醒大面积无文字图片；
- 负例：删掉源文字 → `text_missing`；残留 `p1-native-table-slot` → `table_placeholder`；加备注 → `notes_present`；未清理的 python-pptx 默认模板 → `compat_2007_baseline`；PDF/PPTX 页数不等 → `page_count_mismatch`；越界页码 → exit 2；
- 导出器路径：正常 `--help` exit 0；把 `PPT_MASTER_SKILL_DIR` 指向不存在目录时，在导入导出器前给出缺少的目录/文件并以 exit 1 退出。
- 手动实跑补充：中文/带空格/相对路径通过；复用同一 `--out-dir` 时只清理本工具旧证据并保留用户其他文件（已加回归）；多页同类问题在摘要中合并为 `第 1-6 页`（已加单测）；损坏 PDF 给出“无法打开 PDF...”中文提示并以 exit 2 退出（已加回归）。

### 3. 尚未验证

- 没有调用 OCR，也没有给扫描页自动生成可编辑文字；`v0.1.1` 的扫描处理只做“预检后明确失败/显式接受”。
- `quality_gate.py` 是静态入口，没有替代或重跑真实 50 页工程的 PowerPoint 实渲染、COM 表行高、逐页目视、旧页回归和 `.ppt` 往返；这些仍引用 v0.1.0 的历史实机证据。
- 新增的 `.github/workflows/quality.yml` 已随上传在 GitHub Actions 实际运行：发布提交 `41ea43e` 的 `quality` 成功（<https://github.com/MisakiAkeno947/pdf-pptx-reverser/actions/runs/49825642045>）；它运行与本地相同的无 Office 合成回归。

---

# Validation record — 0.1.0（历史记录）

验证日期：2026-12-16。环境：Windows / DSH **0.3.0-rc.2** / Python 3.12 + `pymupdf`, `Pillow`, `python-pptx`, `lxml`, `numpy` / Microsoft PowerPoint 16.0。

## 1. 安装与加载

- `plugin_manager install_bundle` → `stage: enable`, **`application: applied`**, `enabled: true`, `warnings: []`，安装版本 `0.1.0`。
- 安装后 DSH 的 skill catalog 立即出现 `pdf-pptx-reverser`；`skill({name:'pdf-pptx-reverser'})` 返回完整正文与 `resourceBase = <repo>/skill`。
- 在 DSH 的 **插件 → 已安装** 页面实际看到一行：标题 **PDF转PPT逆转器**、中文描述、自绘 icon、右侧启用开关为开。此项是浏览器 accessibility tree + 截图实际观察，不是仅读文件推测。
- 英文 locale 元数据已提供 (`locale/en.json`) 但本会话中文界面没有切英文目视；浅色主题未切（本机当前为深色红黑主题）。暗色主题下标题/说明/icon 正常，未见 fallback 默认图。

## 2. 静态检查与合成测试

```text
python skill/scripts/selfcheck.py   → SELFCHECK PASS
python tests/smoke_test.py         → SMOKE TEST PASS
```

`smoke_test.py` 用临时目录合成 1 页 PDF（2 条文本）和带 `p1-native-table-slot` 的 raw PPTX，实际执行：
`pdf_probe.py` → `audit_text.py` → `native_tables.py insert/verify`（2×2，4 格） → `table_height_check.py` → `manifest.py make/verify`。全部退出 0。

## 3. 真实 50 页工程回归（使用上一轮已验证的转换成品，只读）

真实项目的本地证据没有放进公开 repo（其中含公司资料/本机路径）；以下为可复核的计数/哈希摘要，完整 JSON 见 `docs/evidence/acceptance_summary.json`。

| 检查 | 结果 |
|---|---|
| 最终成品 | 50 页，17,844,078 bytes，SHA-256 `092A4CD3…3556`（完整值在 summary）；slides 通过 |
| 原生表 | 10 张，530 有效格，`errors=[]`；P47 9×6 的 54 格全部通过通用 `native_tables.py verify` |
| 文本审计 41–50 | 全部 `missing=0 / extra=0`（NFKC + 去空白） |
| ZIP 旧部件回归 | 225 旧部件：220 identical / 5 expected package-level changes / 0 lost / 45 added；old slides changed: [] |
| 旧页 PowerPoint 渲染 | 40/40 PNG SHA-256 相同 |
| COM 行高 | `table_height_check.py` 对 10 表全部 `ok=true`；P47 行高 33.79,27.33,88.88,27.33,46.02,57.77,41.49,40.94,55.61 pt，max diff 0.0 |
| manifest | 780 files checked, bad 0；ZIP 781 entries，testzip None；唯一额外条目为 manifest 自身 |
| pdf_probe | 用新安装的脚本重跑第 47 页，产出 page47.png + page47.txt（exit 0） |

### 3.1 原生表通用 helper 的等价性验证

用 `native_tables.py insert`（payload 加 style 后）在之前 P47 pilot raw 上重新插入 9×6 表；`verify` 返回 `cells_text_verified=54, errors=[]`。再用本包的 `render_powerpoint_slides.ps1` 重新导出 slide01.png，SHA-256 = **`D359974217CA3A30BC72CC5F14E9BC5525AA1077C099C2DB0E643AF250CF3FBD`**，与原 pilot 的 PowerPoint 渲染完全相同。COM 实测行高也逐行一致。

## 4. 兼容性验收（v0.1.0 新增）

本地仅安装 PowerPoint **16.0 build 4266**（Office 16），因此如实把最高可达级别做到 **L0 + L1 + L2**：

| 层 | 检查 | 结果 |
|---|---|---|
| L0 OOXML 2007 基线 | `compat_audit.py` 检查 elements namespace / XML / rels | 原始 50 页成品有 2 个 p14 元素（`ppt/presProps.xml`）；`--fix` 移除该 `extLst` 后 `baseline_2007_clean=true`；slides 50 / tables 10 / text_runs 1223 |
| L0 清理安全性 | 清理前后 PowerPoint 渲染 50 页逐页 SHA-256 | 50/50 相同 |
| L1 Office 16 实机 | `render_powerpoint_slides.ps1` | 50 页 1280×720 成功导出 |
| L2 .ppt 往返 | `save_legacy_ppt.ps1`：.pptx → SaveAs .ppt → 重开 → SaveAs .pptx | `status=ok`；source/ppt/roundtrip 均 50 页；ppt_tables=roundtrip_tables=10；顶层 shape 312；notes=0 |
| L2 文本/表/尺寸 | `roundtrip_check.py` | `ok=true`；15,862 字符逐页**精确相同**（`text_exact_diff_pages=[]`）；表数逐页相等；slide 尺寸相同 |
| L2 对象审计 | `audit_deck.py` roundtrip | totals 1043 与 per_slide 全部相等；notes=0 / placeholders=0 |
| L2 渲染 | `image_diff.py`（original vs legacy .ppt） | 50 页均值 MAE 0.748/255，>20 差异像素 0.95%；最大单页 page20 MAE 5.854 / 5.21%；并排目视只看到重存抗锯齿差 |
| L3 历史版本逐代实机 | PowerPoint 2007/2010/2013/2016 每代实际打开 | **未做**（无那些版本），不作虚假声明 |

更详细定义/命令/数据：`skill/references/COMPATIBILITY.md`、`docs/evidence/acceptance_summary.json` 的 `compatibility` 字段。兼容验收使用本地 50 页真实工程副本（清理后：`tests/evidence/compat_clean_p01_p50.pptx`；旧 `.ppt` / roundtrip 都在 `tests/evidence/legacy_compat/`，未放进公开 repo）。

## 5. 已知未验证/限制

- 未在全新 profile 上做卸载重装；安装只验证了当前 desktop profile（本包是普通的本地 bundle，无常驻服务）。
- 未测 macOS/Linux 的 PowerPoint（本机只有 Windows + Microsoft PowerPoint 16）；没有 PowerPoint 环境时只能降级到 LibreOffice 并明确标注。
- 英文界面/浅色主题的 plugin 展示没有目视；JSON locale 与 icon 路径已静态检查。
- v0.1.0 不是一键转换器：真正的逐页 SVG 重建/表格坐标提取仍需 Agent 按 `SKILL.md` 操作。

## 6. 可重复的 smoke 命令

```powershell
python skill/scripts/selfcheck.py
python tests/smoke_test.py
```
