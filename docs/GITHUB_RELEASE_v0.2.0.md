# v0.2.0 — 适配 DSH 0.4.0-rc.1

> **仅适用于简单 PDF 演示稿；复杂稿不适用。** 本版是 DSH 兼容性更新，不改变转换流程与适用范围。

## 本版重点

- **适配 DSH `0.4.0-rc.1`**：`package.json` 的 `engines.dsh` 由 `^0.3.0-rc.2` 更新为 `^0.4.0-rc.1`。旧范围不接受 DSH 0.4，会出现 bundle 已启用但插件行未加载的情况。
- 对照当前 DSH 的升级指南索引与 `@deepseek-ai/dsh-skill` 0.4.0-rc.1 源码核对后确认：现有 `ctx.skills.register(...)` 注册字段继续有效，无需改写技能注册实现。
- 补充 `./package.json` 导出；保留原有 `./locale/*.json` 与 `./icon`。
- 新增 `tests/plugin_contract_test.mjs`，并在 GitHub Actions 增加 Node 24 契约测试步骤。
- 同步版本号至 `0.2.0`，更新 README、CHANGELOG、SKILL、插件页说明及验证/发布文档。

## 实跑验证

- 当前运行环境：Windows 11 / DSH `0.4.0-rc.1` / Python 3.12.10。
- `plugin_manager set_bundle` 重新组合后返回 `application: applied`、`warnings: []`。
- 插件行 `include:pdf-pptx-reverser`：`enabled: true`、`fiberPhase: active`；bundle 版本显示 `0.2.0`。
- 当前会话技能目录出现 `pdf-pptx-reverser`，实际加载成功，正文标题为 v0.2.0，资源目录指向 `skill/`。
- `python skill/scripts/selfcheck.py` → PASS；`python tests/smoke_test.py` → PASS；`python tests/quality_tools_test.py` → PASS；`node --test tests/plugin_contract_test.mjs` → 3/3 PASS；`python skill/scripts/quality_gate.py doctor` → OK。

## 升级提示

- 请先将 DSH 升级到 `0.4.0-rc.1` 或兼容的 0.4.x。**v0.2.0 不再声明支持 DSH 0.3.x**；仍使用旧版 DSH 的用户请继续使用 v0.1.1。
- 本版未改变 Python 依赖与质量工具：基础使用与静态质检需要 Python 3.12 及 `requirements.txt` 锁定依赖，不需要 PowerPoint 或 `ppt-master-comfyui`；完整转换导出另需 `ppt-master-comfyui`；高保真验收另需 Windows + Microsoft PowerPoint 桌面版 COM（历史实测 PowerPoint 16）。
- 建议先做 1–5 页简单小样并运行 `quality_gate.py preflight`；扫描件、复杂图表/流程图、密集公式、复杂多栏/复杂表格、动画音视频及大规模高保真生产不适用。
- 本次未重跑真实 PowerPoint 渲染、COM 行高、旧页回归与 `.ppt` 往返，仍引用 v0.1.x 的历史实机证据。

详细审阅记录见仓库 `docs/RELEASE_REPORT_v0.2.0.md`；兼容性与回归记录见 `docs/VALIDATION.md` 和 `docs/evidence/dsh_v0_4_0_rc_1.json`。
