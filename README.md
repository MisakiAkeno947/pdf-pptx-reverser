# PDF转PPT逆转器 · v0.2.0

> GitHub 仓库：<https://github.com/MisakiAkeno947/pdf-pptx-reverser>
>
> DeepSeek Harness（DSH）的 PDF → 可编辑 PowerPoint 工作流 skill 插件。
> 版本 **0.2.0** · MIT 许可 · DSH `^0.4.0-rc.1`

> **仅适用于简单转换，复杂稿不适用**
>
> 本插件只面向**简单的、带文本层的 PDF 演示稿**：页数少、主要是普通文字/列表、少量简单形状、独立照片或 Logo、少量结构清楚的表格，并接受 Agent 辅助重建加人工复核。
>
> **不适用的复杂稿包括：**扫描/图片型 PDF、复杂图表/流程图/关系图、密集公式、复杂多栏版面、复杂或超大表格、大量旋转/阴影/艺术字、动画音视频，以及要求严格像素级还原、批量化或无人值守交付的任务。遇到这些情况，请改用专业工具或人工制作。
>
> **开始前先做 1–5 页小样，并跑 `quality_gate.py preflight`。** 即使在制作过程中，只要发现某一页明显超出上述简单范围，也应停止并说明“不适用”，不要硬做或用整页截图冒充可编辑结果。

## 它是什么，不是什么

这是一个 **DSH 工作流 skill + 验收工具集**，不是一键转换器，也不是通用 PDF 重排引擎。

它做的事是：把简单演示稿里的标题、正文、列表等做成原生可编辑文字；把照片、Logo 等保留为独立图片；有简单表格时先做单页原生 `<a:tbl>` 小样；再用文本审计、对象审计、实际 PowerPoint 渲染、旧页回归等脚本验收。

它**不承诺**：

- 处理任意 PDF 或任意复杂版式；
- 对扫描件自动 OCR 并转换为可编辑文字；
- 把 PDF 重新构思成新的演示结构；
- 一键完成全部转换或无人值守产出；
- 达到像素级一致，或替代人工设计与终审。

## v0.2.0 更新：适配 DSH 0.4.0-rc.1

- `package.json` 的 `engines.dsh` 从 `^0.3.0-rc.2` 更新为 `^0.4.0-rc.1`。旧范围不接受 DSH 0.4，因而更新前 DSH 虽然记住了 bundle 的启用状态，却没有加载出可运行的插件行。
- 按当前 DSH 的 skill 注册契约核对并实跑通过：沿用 `ctx.skills.register(...)`，注册 `pdf-pptx-reverser`，资源目录继续指向本包的 `skill/`。
- 按最新插件清单规范补上 `./package.json` 导出；其他运行入口、主题、快捷键、网络或常驻服务均未改动。
- 新增 `tests/plugin_contract_test.mjs`（Node 内置测试）并在 CI 增加对应步骤；`selfcheck.py`、`smoke_test.py`、`quality_tools_test.py` 继续通过。
- 这是兼容性版本：**不改变** PDF→PPTX 的转换流程、简单稿/复杂稿边界、Python 依赖版本或质量工具行为。

升级提醒：请先把 DSH 升级到 `0.4.0-rc.1` 或兼容的 0.4.x。本版不再声明支持 0.3.x；仍在使用旧版 DSH 时请继续使用 v0.1.1。

## v0.1.1 更新：质量工具增强（历史）

新增统一入口 `skill/scripts/quality_gate.py`：

```powershell
python skill/scripts/quality_gate.py doctor
python skill/scripts/quality_gate.py preflight --pdf D:/in/deck.pdf
python skill/scripts/quality_gate.py audit --pdf D:/in/deck.pdf --pptx D:/out/final.pptx --out-dir D:/work/quality_gate
```

- `doctor`：检查 Python 3.12、锁定依赖、核心 helper、可选导出器与 PowerPoint/LibreOffice 可见性；不启动 PowerPoint。
- `preflight`：只检查 PDF 有没有可用文本层。发现扫描/无文本页会明确失败（`no_text_layer`），不调用 OCR，也不改文件；需要用户明确使用 `--allow-empty-text-pages`。
- `audit`：合并页数、扫描预检、文字覆盖、notes/占位、对象审计与 OOXML 2007 静态基线；`--out-dir` 留下 JSON/TXT 证据包。退出码 `0` 通过（可能是 `PASS_WITH_WARNINGS`），`1` 是硬失败，`2` 是用法/依赖错误。
- 依赖版本已锁定；缺少 `ppt-master-comfyui` 导出器时，`export_pptx_local.py` 会在导入前给出明确路径/安装提示。
- 新增纯合成的公开回归：16:9 四页、4:3 一页、扫描页一页；含删字、残留表占位、备注、非 2007 基线和损坏 PDF 等负例。测试过程不需要 PowerPoint，也不调用外部网络服务。

`quality_gate.py` 的详细用法、退出码和**未覆盖范围**见 `skill/references/QUALITY_TOOLS.md`。它是**静态检查入口**，不替代实际 PowerPoint 渲染、原生表 COM 行高、目视保真、旧页回归或 `.ppt` 往返。

## 安装与运行环境

1. 打开 DSH 的 **Plugins** 页面，用 **Add plugin** 选择本项目目录（含 `package.json`、`cordis.patch.yml`）。也可以让 Agent 调 `plugin_manager install_bundle`，target 指向这个目录。
2. 启用 **PDF转PPT逆转器**。它是 Host-only bundle：只注册一张 skill，不启动服务、不改主题或快捷键、不联网。
3. 新会话里明确从一小份简单稿开始：

```text
用 pdf-pptx-reverser 先试做这份简单 PDF 的前 3 页，给我逐页路线和样张；如果超出简单转换范围就停下来告诉我。
```

### 最低需求（按用途分层）

| 用途 | 需要什么 | 说明 |
|---|---|---|
| **基础：运行 Skill 的分析/路线及静态质检** | DSH `^0.4.0-rc.1`、Python 3.12、精确锁定的 `requirements.txt`（`pymupdf==2.2`、`Pillow==13.0.0`、`python-pptx==1.0.2`、`lxml==6.2.1`、`numpy==2.5.5`） | **不需要 PowerPoint，也不需要 `ppt-master-comfyui`** 即可运行 `doctor`、`preflight`、`audit`。本版只在 Windows 11 实测，其他系统未验证。 |
| **完整转换：重建并导出 PPTX** | 在上述基础上另需 `ppt-master-comfyui`（本版验证到 `6.10.0`，可用 `PPT_MASTER_SKILL_DIR` 指定目录）及其 `scripts/svg_to_pptx.py`、`scripts/attribution_guard.py` | 缺目录或关键脚本时 `export_pptx_local.py` 会直接报错。 |
| **高保真验收/完整交付** | 另需 Windows + Microsoft PowerPoint 桌面版 COM（本版实测 PowerPoint 16，16.0 build 4266） | 没有 PowerPoint 时只能做静态质检，不能宣称完成高保真渲染、COM 行高和完整交付验收；LibreOffice 只作为可选的查看/诊断工具，`quality_gate.py` 不执行渲染。 |

## 简单稿的推荐流程

0. 先跑 `quality_gate.py doctor`，再跑 `quality_gate.py preflight --pdf <输入>`；报告 `no_text_layer` 就停，不要按可编辑稿硬做。
1. 只取一小段（建议 1–5 页）简单样张；先写逐页路线（图文 / 关系形状 / 可视图 / 真实表格），确认这些页确实在简单范围内。
2. 用 `pdf_probe.py` 查看文本层、图片和绘图清单；看不够就停下来告诉用户不适用。
3. 逐页用 SVG 重建并导出 PPTX；跑 SVG 质量门和 `quality_gate.py audit`。
4. 有简单表格就老老实实先做单页小样：`native_tables.py insert` → `verify` → PowerPoint 实际渲染。
5. 最终做完整验收：PowerPoint 16 实际渲染、文本审计、旧页回归、兼容性审计和 `.ppt` 往返核对。具体命令见 `skill/SKILL.md` 与 `skill/references/`。

## 包里有什么

```text
package.json / cordis.patch.yml / index.js / icon.svg
locale/{zh,en}.json          插件页标题/说明（含适用范围）
skill/SKILL.md               技能主说明与简单/复杂边界
skill/references/            WORKFLOW / QUALITY_TOOLS / NATIVE-TABLES / PITFALLS / COMPATIBILITY
skill/templates/             PAGE_ROUTES / RESULT_REPORT / PILOT_REPORT 模板
skill/scripts/               quality_gate / pdf_probe / native_tables / audit_text / compat_audit / ...
tests/smoke_test.py          原有合成小样自测
tests/quality_tools_test.py  v0.1.1 公开回归（正常样例 + 故意失败样例，无 Office/网络）
tests/plugin_contract_test.mjs  DSH 宿主注册契约与清单回归（Node 内置测试）
tests/fixture_factory.py     16:9、4:3 与扫描页合成样例生成器
docs/INTRODUCTION_FOR_REVIEW_v0.2.0.md  v0.2.0 更新介绍审阅稿
docs/RELEASE_REPORT_v0.2.0.md          v0.2.0 发布审阅报告
docs/GITHUB_RELEASE_v0.2.0.md          v0.2.0 GitHub Release 文案
docs/VALIDATION.md           验证记录
docs/RELEASE_REPORT_v0.1.1.md  v0.1.1 历史发布审阅报告
docs/GITHUB_RELEASE_v0.1.1.md  v0.1.1 历史 GitHub Release 文案
```

## 验证摘要

当前 v0.2.0 本地验证（2026-12-28，DSH `0.4.0-rc.1`）：

- `plugin_manager set_bundle` → `application: applied`、`warnings: []`；插件行 `include:pdf-pptx-reverser` 为 `enabled: true` / `fiberPhase: active`；bundle 报告版本 `0.2.0`；
- 当前会话技能目录出现 `pdf-pptx-reverser`，加载返回 v0.2.0 正文及 `skill/` 资源目录；
- `selfcheck.py`、`smoke_test.py`、`quality_tools_test.py`、`plugin_contract_test.mjs` 全部通过；
- `quality_gate.py doctor` → OK。
- 发布提交 `e2dc4b3` 的 GitHub Actions `quality` 工作流成功（含新增的 DSH 插件契约测试）：<https://github.com/MisakiAkeno947/pdf-pptx-reverser/actions/runs/52278253805>。

v0.1.1 历史验证（转换与质量工具脚本在 v0.2.0 未改动）：

- `selfcheck.py` → PASS；`smoke_test.py` → PASS；`quality_tools_test.py` → PASS；`doctor` → OK；
- 公开合成样例：16:9 四页（含 1 张合并单元格的原生表）与 4:3 一页通过统一静态审核；扫描页被 `preflight` 拦下；
- 负例：删字、残留表占位、备注、非 2007 基线、页数不等、越界页码、损坏 PDF、缺少导出器均得到明确失败/错误；
- 手动实跑验证了中文/空格/相对路径、非连续页码和证据目录复用清理；

**历史记录不等于适用承诺：** 仓库 `docs/VALIDATION.md` 保留了 v0.1.0 的技术记录（其中有一份特定复杂工程）；那是一次大量人工/Agent 协作的历史案例，不代表本插件可以处理任意复杂演示稿，也不作为 v0.2.0 的推荐场景。

当前兼容性证据见 `docs/VALIDATION.md` 和 `docs/evidence/dsh_v0_4_0_rc_1.json`；v0.1.1 工具验证见 `docs/evidence/quality_tools_v0_1_1.json`。

## 已知限制

- 不是一键转换器；具体页面仍需要 Agent 按简单页面路线重建，超出范围就应停止。
- 没有 OCR；`preflight` 只做预检和明确报错，不会把扫描页变成可编辑文字。
- `quality_gate.py` 不替代 PowerPoint 实际渲染、COM 表行高、目视保真、旧页回归或 `.ppt` 往返。
- 本机没有 PowerPoint 2007/2010/2013/2016 每一代实机；兼容性只到 L0（OOXML 2007 静态基线）+ L1（Office 16 实机）+ L2（`.ppt` 往返）的历史验证，不宣称逐代实机通过。
- `ppt-master-comfyui` 导出器路径与版本不同可能影响导出；本版验证到 6.10.0，缺目录/关键脚本会明确报错。
- v0.2.0 只声明并实跑验证了 DSH `0.4.0-rc.1`（Windows 11）；兼容范围写成 `^0.4.0-rc.1` 允许同一 0.4 系列，但没有逐个测试其他 0.4 版本。需要 DSH 0.3.x 时请使用 v0.1.1。
- v0.2.0 不提供独立 UI 页面，只在 Plugins 里注册一项 skill；不收集、不上传任何文档数据。

## 自检

```powershell
python skill/scripts/selfcheck.py
python tests/smoke_test.py
python tests/quality_tools_test.py
node --test tests/plugin_contract_test.mjs
```

## License

MIT，见 [LICENSE](LICENSE)。
