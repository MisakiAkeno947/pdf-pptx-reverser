# Changelog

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
