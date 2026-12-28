# PDF转PPT逆转器 v0.2.0 发布审阅报告

- **日期：** 2026-12-28
- **目标仓库：** <https://github.com/MisakiAkeno947/pdf-pptx-reverser>
- **基线版本：** v0.1.1（公开 main 当前版本）
- **目标版本：** v0.2.0
- **目标 DSH：** 0.4.0-rc.1（实际运行版本）
**当前状态：** 已通过用户审核并上传 GitHub；Release：<https://github.com/MisakiAkeno947/pdf-pptx-reverser/releases/tag/v0.2.0>

## 1. 一句话结论

v0.2.0 是一次 **DSH 兼容性更新**：把 `engines.dsh` 从 `^0.3.0-rc.2` 更新到 `^0.4.0-rc.1`，让插件重新在当前 DSH 中加载；并在运行中的 DSH `0.4.0-rc.1` 上验证插件行 active、skill 可发现且可加载。转换流程、简单/复杂边界、Python 依赖与既有质量工具规则不变。

## 2. 兼容问题定位与迁移判断

### 2.1 适配前状态

- 实际运行 DSH：`0.4.0-rc.1`（安装包 `@deepseek-ai/dsh` 与 `@deepseek-ai/dsh-skill` 均为 `0.4.0-rc.1`）。
- 旧 `package.json`：`version: 0.1.1`、`engines.dsh: ^0.3.0-rc.2`。
- 在 `plugin_manager list_bundles` 里，bundle `dsh-skill-pdf-pptx-reverser` 虽为 `enabled: true`、`installed: true`，但 `rows: []`；对应地在 `list_plugins` 的 276 行中找不到该插件行，当前会话技能目录也没有它。
- 这是版本范围不匹配导致的 bundle 被跳过：`^0.3.0-rc.2` 不匹配 `0.4.0-rc.1`。

### 2.2 使用的迁移指南与未套用项

- 起点按仓库历史验证记录取 DSH `0.3.0-rc.2`；目标为运行中的 `0.4.0-rc.1`。
- 已核对当前 DSH 安装包内 `docs/upgrade-guide/README.md` 中从 `v0.3.0-rc.2` 到 `v0.4.0-alpha.3` 的相邻版本条目（`v0.3.0-rc.2`、`v0.3.0-rc.3`、`v0.3.0-rc.4`、`v0.4.0-alpha.1`、`v0.4.0-alpha.2`、`v0.4.0-alpha.3`）；该索引没有 `v0.4.0-rc.1` 之后的章节。
- 本插件仅使用 Host 包清单、Node 标准库读文件，以及 `ctx.skills.register(...)` 注册内嵌 skill；不创建 agent、不监听生命周期事件、不使用 timer/forge/workspace 存储/Computer Use/compaction 等。索引中这些迁移项不触及本插件使用的接口，因此未套用；也没有条目改动 `ctx.skills.register(...)` 的注册契约。
- 直接核对当前 `@deepseek-ai/dsh-skill` `src/index.ts` 的 `SkillRegistration`、`SkillSummary` 等类型与 `validateRuntimeSkill`：`name`、`description`、`whenToUse`、`source`、`provider`、`path`、`resourceBase`、`content`、`invocation` 均有效，`source: 'bundled'` 与自定义 provider 字符串继续被接受。

### 2.3 采取的修复

- `engines.dsh` → `^0.4.0-rc.1`；不再声明支持 0.3.x。
- `exports` 增加 `./package.json`，保留 `./locale/*.json` 与 `./icon`。
- 未改写 `index.js`：现有注册方式和字段在当前版本仍然成立，避免为兼容而引入无依据的改动。

## 3. v0.2.0 的改动清单

### 3.1 运行与清单

- `package.json`：`version` 0.1.1 → 0.2.0；`engines.dsh` ^0.3.0-rc.2 → ^0.4.0-rc.1；补充 `./package.json` 导出；`files` 增加 `tests/*.mjs`。
- `tests/plugin_contract_test.mjs`：新增 3 个 Node 内置测试，覆盖 Cordis Host 导出（`apply`、`name`、`inject: ['skills']`）、`ctx.skills.register(...)` 提交的字段与资源存在性、清单基线与 `./package.json` 导出。
- `.github/workflows/quality.yml`：增加 `actions/setup-node@v4`（Node 24，与本地测试版本一致）与 `node --test tests/plugin_contract_test.mjs` 步骤。

### 3.2 说明与元数据

- `README.md`：当前版本号与 DSH 最低需求更新为 0.2.0 / `^0.4.0-rc.1`；新增 v0.2.0 更新说明、兼容范围提醒、当前验证摘要；标明 v0.1.1 章节为历史。
- `CHANGELOG.md`：新增 0.2.0 条目。
- `locale/zh.json`、`locale/en.json`：说明改为已适配 DSH 0.4.0-rc.1 并保留质量工具介绍；标题不变。
- `skill/SKILL.md`：标题改为 v0.2.0，最低需求写明 DSH `^0.4.0-rc.1`，将“本 v0.1.1”措辞改为“本技能”；其余流程与限制不变。
- `docs/INTRODUCTION_FOR_REVIEW.md` 的历史快照指向新版审阅稿；新增本报告、`docs/GITHUB_RELEASE_v0.2.0.md`、`docs/INTRODUCTION_FOR_REVIEW_v0.2.0.md`。
- `docs/VALIDATION.md` 顶部新增 v0.2.0 兼容性与回归记录；新增 `docs/evidence/dsh_v0_4_0_rc_1.json`。

## 4. 验证摘要

### 4.1 DSH 0.4.0-rc.1 实跑

- `plugin_manager set_bundle`（target `dsh-skill-pdf-pptx-reverser`, enabled true）→ `stage: enable`、`application: applied`、`warnings: []`。
- `list_bundles`：bundle 版本 `0.2.0`，`enabled: true`，`installed: true`，`rows` 含 `pdf-pptx-reverser` → `dsh-skill-pdf-pptx-reverser` → `include:pdf-pptx-reverser`。
- `list_plugins`：`include:pdf-pptx-reverser` 为 `enabled: true`、`fiberPhase: active`。
- 当前会话技能目录重新发布并包含 `pdf-pptx-reverser`；实际加载返回 provider `pdf-pptx-reverser`、资源目录 `<repo>/skill`、正文首行 `# PDF → 可编辑 PPTX 逆转器（v0.2.0）`。

### 4.2 本地自动化

- `python skill/scripts/selfcheck.py` → SELFCHECK PASS。
- `python tests/smoke_test.py` → SMOKE TEST PASS。
- `python tests/quality_tools_test.py` → QUALITY TOOLS TEST PASS（doctor、16:9/4:3 样例、证据目录复用、扫描预检、删字/占位/备注/非 2007 基线/缺导出器负例等全部通过）。
- `node --test tests/plugin_contract_test.mjs` → 3 tests / 3 pass / 0 fail。
- `python skill/scripts/quality_gate.py doctor` → OK（Windows 11 / Python 3.12.10；精确锁定依赖可见；导出器 6.10.0 与 PowerPoint COM ProgID 可见，未启动 PowerPoint）。

## 5. 未改动、未重跑与不宣称

- 未修改任何 PDF/PPTX 转换与质量检查脚本；仍只适用于简单 PDF 演示稿，不适用于扫描件、复杂图表/公式/多栏/复杂表格或大规模高保真生产。
- 本次未重跑真实 50 页工程的 PowerPoint 实渲染、COM 行高、逐页目视、旧页回归与 `.ppt` 往返，仍引用 v0.1.x 的历史实机证据。
- 仅在 Windows 11 + DSH `0.4.0-rc.1` 实跑；`^0.4.0-rc.1` 按 SemVer 接受同一 0.4 系列，但未逐个测试其他 0.4 版本，也未在旧版 DSH 0.3.x 上验证 v0.2.0（不宣称双版本兼容）。
- 未改动 README 中已有的适用边界与 PowerPoint 2007→Office 365 兼容性声明；这些属于历史工具链证据，与本次 DSH 兼容性适配分开看。

## 6. 审核与发布决定

- 用户已审核通过，同意以 `v0.2.0` 发布，并确认只适配 DSH 0.4 系列、不再声明支持 0.3.x。
- 发布方案：提交本次全部改动 → 创建 tag `v0.2.0` → 推送 `main` 与 tag 到 <https://github.com/MisakiAkeno947/pdf-pptx-reverser.git> → 用 `docs/GITHUB_RELEASE_v0.2.0.md` 创建 GitHub Release → 补充发布结果记录。
- 发布前已核对远端最新 `main` 与本地一致（`1e09d4c`），远端不存在 `v0.2.0` tag。
- 发布提交：`e2dc4b31a877867901d6822befdda6208fe7ed6b`（`release: v0.2.0 DSH 0.4.0-rc.1 compatibility`）。
- Git tag：`v0.2.0`（annotated tag 对象 `dbd596a1810f29143db5cc5c10947a584a26a2fd`，指向发布提交），已推送。
- GitHub Release：<https://github.com/MisakiAkeno947/pdf-pptx-reverser/releases/tag/v0.2.0>，名称《v0.2.0 — 适配 DSH 0.4.0-rc.1》，ID `500709132`，于 2026-12-28T10:44:03Z 发布（非 draft、非 prerelease）；正文使用 `docs/GITHUB_RELEASE_v0.2.0.md`。
- GitHub Actions `quality`：发布提交上的 `synthetic-quality` job 成功；`Static self-check`、`Existing smoke test`、`Public quality-tools regression`、`DSH plugin contract regression` 全部 success。Run：<https://github.com/MisakiAkeno947/pdf-pptx-reverser/actions/runs/52278253805>（main push；tag push 的 run 为 <https://github.com/MisakiAkeno947/pdf-pptx-reverser/actions/runs/52278247994>，同样成功）。
- 未上传二进制附件；发布内容为仓库文档、skill、测试和 CI 配置。
