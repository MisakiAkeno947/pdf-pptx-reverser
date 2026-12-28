# 更新介绍 · 审阅稿（v0.2.0）

> 审核结果：**用户已于 2026-12-28 审核通过并已上传 GitHub**。以下保留原审阅稿内容，发布记录见 `docs/RELEASE_REPORT_v0.2.0.md`；Release：<https://github.com/MisakiAkeno947/pdf-pptx-reverser/releases/tag/v0.2.0>。

## 一句话

v0.2.0 是一次 **DSH 兼容性更新**：把插件从旧的 DSH 0.3 声明升到当前运行的 DSH `0.4.0-rc.1`，让它重新被 DSH 识别、启用并能加载出技能。PDF→PPTX 的转换流程没有改，适用范围仍是“仅简单 PDF 演示稿”。

## 之前为什么加载不了

- 旧版 `package.json` 写的是 `engines.dsh: "^0.3.0-rc.2"`，当前 DSH 是 `0.4.0-rc.1`。在 0.x 版本里，`^0.3.0-rc.2` 不接受 0.4，所以 DSH 把整个 bundle 拒了。
- 当时 profile 里虽然保存了“已启用”，插件列表里却找不到 `pdf-pptx-reverser` 这一行——这不是权限或网络问题，是兼容声明过旧。

## 这版具体改了什么

1. **兼容声明**：`engines.dsh` 改为 `^0.4.0-rc.1`，与当前运行的 DSH 精确对齐；不再声明支持 0.3.x。
2. **插件清单**：补上 `./package.json` 导出，符合当前 DSH 插件读取清单元数据的做法；原有的 locale、icon 导出保留。
3. **技能注册核对**：对照当前安装的 `@deepseek-ai/dsh-skill` 0.4.0-rc.1 源码，现有 `ctx.skills.register(...)` 用到的字段（名称、描述、触发条件、来源、provider、路径、资源目录、正文、调用策略）都仍然有效，所以没有为了“显得改了很多”去重写能正常工作的代码。
4. **回归保护**：新增 `tests/plugin_contract_test.mjs`，用 Node 内置测试覆盖 Host 导出、注册字段、资源文件存在、版本与清单基线；GitHub Actions 的 `quality` 工作流会增加 Node 24 和这一步（与本次本地测试的 Node 24.22.3 对齐）。
5. **版本与说明**：版本 `0.1.1 → 0.2.0`；更新 README、CHANGELOG、SKILL 标题/最低需求、中英文插件页说明，并新增 v0.2.0 的审阅报告、Release 文案、验证记录与证据 JSON。

## 本地实跑结果

- DSH `set_bundle` 重新组合插件：`application: applied`，`warnings: []`。
- 插件列表出现 `include:pdf-pptx-reverser`：`enabled: true`、`fiberPhase: active`。
- bundle 列表报告版本 `0.2.0`，来源仍是本地链接目录 `D:/gongzuoqu2/projects/pdf-pptx-reverser`。
- 当前会话技能目录里出现 `pdf-pptx-reverser`，并且实际加载成功，正文第一行是 `# PDF → 可编辑 PPTX 逆转器（v0.2.0）`，资源目录指向仓库的 `skill/`。
- `selfcheck.py`、`smoke_test.py`、`quality_tools_test.py`、`plugin_contract_test.mjs` 全部通过；`quality_gate.py doctor` 显示 OK。

## 没有改、也没有宣称的部分

- 没有改 PDF 解析、SVG 重建、原生表、导出器包装、质量检查脚本或质量判定逻辑。
- 没有加 OCR，没有扩大适用范围，仍不建议用来处理扫描件、复杂图表/公式/多栏/复杂表格或大规模高保真生产。
- 本次没有重跑真实 PowerPoint 渲染、COM 行高、旧页回归和 `.ppt` 往返；这些仍引用 v0.1.x 的历史实机证据，不冒充本次重新验证。
- 只在 Windows 11 + DSH `0.4.0-rc.1` 上实跑；`^0.4.0-rc.1` 允许同一 0.4 系列，但其他 0.4 版本没有逐个测试。

## 请你审核的点

1. 版本号采用 **v0.2.0**（因为最低支持从 0.3 跳到 0.4，属于兼容基线变化），是否同意？
2. 只适配新的 0.4 系列、不再同时支持 0.3.x，是否同意？
3. 新增的 Node 契约测试与 CI 步骤、以及这一版更新文案，是否可以随仓库一起发布？

发布方案：本地提交 `main` → 建 tag `v0.2.0` → 推送到 GitHub `MisakiAkeno947/pdf-pptx-reverser` → 用 `docs/GITHUB_RELEASE_v0.2.0.md` 创建 GitHub Release，并在发布后补记结果。
