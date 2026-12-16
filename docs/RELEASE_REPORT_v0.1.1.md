# PDF转PPT逆转器 v0.1.1 发布审阅报告

**日期：** 2026-12-16  
**目标仓库：** <https://github.com/MisakiAkeno947/pdf-pptx-reverser>  
**基线版本：** v0.1.0（公开 main 当前版本）  
**目标版本：** v0.1.1  
**当前状态：** 已上传 GitHub；Release：<https://github.com/MisakiAkeno947/pdf-pptx-reverser/releases/tag/v0.1.1>

## 1. 一句话结论

v0.1.1 是一次**质量工具增强和适用范围收紧**的补丁版本。它把已经做好的体检、扫描页预检和统一静态检查收成一个入口，同时把插件定位说清楚：

> **本 skill 插件仅适用于简单 PDF 演示稿的辅助转换；复杂演示稿不适用。**

这既是一个产品定位，也是使用前提：遇到扫描件、复杂图表、密集公式、复杂多栏/复杂表格或要求高保真批量交付的稿件，应停止并改用专业工具或人工。

## 2. 本版要明确的“简单 / 复杂”边界

### 可以考虑的简单稿

- PDF 有完整的真实文本层，页数较少（建议先用 1–5 页小样验证）；
- 页面以普通标题、正文、列表、少量简单形状、独立照片/Logo 为主；
- 有表格时，仅是少量结构清楚、能人工核对的小表（仍然要先做单页小样）；
- 用户接受“Agent 辅助重建 + 人工检查”，并愿意在 PowerPoint 中实际打开验收；
- 不要求像素级复刻或无人值守的大批量交付。

### 复杂稿不适用

- 扫描件、纯图片型 PDF、没有可用文本层的稿；
- 复杂关系图、流程图、组织架构图、大量矢量装饰、数据图/Excel 图表、3D/艺术字；
- 密集公式、化学式、特殊符号；
- 复杂多栏版面、杂志式排版、大量旋转/裁切/嵌套组合、阴影和特殊字体；
- 复杂合并表、超大表格或需要大量人工判断的表格；
- 动画、音视频、内嵌对象；
- 要求严格像素级还原、规模化批量生产、无人值守或高一致交付的稿件；
- 非演示稿：长报告、书刊、合同等（这不是“把长文档重排成幻灯片”的工具）。

**执行规则：** 即使初始预检通过，只要 Agent 读稿后发现某些页面明显超出简单范围，也要停止对应页或整个任务，向用户说明“不适用”，而不是硬做或用整页截图冒充可编辑结果。

上述边界已经写进：

- `README.md` 顶部；
- `skill/SKILL.md` 的“适用范围（硬限制，先读）”；
- `locale/zh.json`、`locale/en.json` 的插件页说明；
- `CHANGELOG.md` 的 0.1.1 条目。

## 3. v0.1.1 相对 v0.1.0 的改动

### 3.1 新增质量工具入口

`skill/scripts/quality_gate.py`：

| 子命令 | 作用 |
|---|---|
| `doctor` | 检查 Python 3.12、锁定依赖、核心脚本、导出器、PowerPoint COM/LibreOffice 可见性；不启动 PowerPoint |
| `preflight` | 逐页检查 PDF 文本层；遇到无文本页明确失败（`no_text_layer`），不调用 OCR，不改文件 |
| `audit` | 合并页数、扫描预检、文字覆盖、notes/占位检查、对象审计和 OOXML 2007 静态基线，可输出 JSON/TXT 证据包 |

退出码：`0` 通过（可能为 `PASS_WITH_WARNINGS`），`1` 硬失败，`2` 用法/依赖错误。`--out-dir` 作为本次运行的证据目录，复用时会清理本工具已知的旧报告，保留其他文件。

**边界：** 这是静态检查入口，不替代 PowerPoint 实际渲染、原生表 COM 行高、目视保真、旧页回归和 `.ppt` 往返。

### 3.2 依赖与导出器

- `requirements.txt` 锁定到本次通过测试的 Python 3.12 环境版本：PyMuPDF 2.2、Pillow 13.0.0、python-pptx 1.0.2、lxml 6.2.1、numpy 2.5.5；
- 新增 `skill/scripts/skill_env.py`；
- `export_pptx_local.py` 在缺 `ppt-master-comfyui`、缺关键脚本时会先给出目录和缺失文件提示，不再直接抛导入异常；本版验证到 `ppt-master-comfyui 6.10.0`；
- `package.json` 升到 `0.1.1`，分发白名单补上 `requirements.txt`、`docs` 与回归测试。
- **最低需求按用途分层（已确认）：** 基础使用和质量工具只需 DSH `^0.3.0-rc.2` + Python 3.12 + 锁定依赖，不需要 PowerPoint 或 `ppt-master-comfyui`；完整转换导出另需 `ppt-master-comfyui`；高保真验收另需 Windows + Microsoft PowerPoint 桌面版 COM（本版实测 PowerPoint 16，16.0 build 4266）。本版仅在 Windows 11 实测，其他系统未验证。

### 3.3 公开回归与说明

- `tests/fixture_factory.py`：生成完全合成的 16:9 四页、4:3 一页、扫描页一页样例；
- `tests/quality_tools_test.py`：不需要 PowerPoint，测试过程不调用外部网络服务；覆盖正常样例，以及删字、残留原生表占位、备注、非 2007 基线、页数不等、越界页码、损坏 PDF、缺少导出器等负例；
- 新增 `.github/workflows/quality.yml`；发布提交 `41ea43e` 的 `quality` 工作流已在 GitHub Actions 运行成功（<https://github.com/MisakiAkeno947/pdf-pptx-reverser/actions/runs/49825642045>）；
- 新增 `skill/references/QUALITY_TOOLS.md`、`docs/evidence/quality_tools_v0_1_1.json`，更新 `README.md`、`skill/SKILL.md`、`docs/VALIDATION.md`、`CHANGELOG.md` 与插件页 locale。

### 3.4 手动实跑发现并修复的问题

- **旧证据残留**：复用同一 `--out-dir` 做不同范围检查时，旧的 `text_audit.json`/`preflight.json` 还会留着；已修复为只清理本工具旧报告并保留其他文件，已补回归；
- **多页同类问题刷屏**：实测 6 页扫描样例时每个无文本页各打印一条相同提示；人读摘要现在按页码范围合并，如“第 1-6 页（共 6 条）”，JSON 仍保留逐页明细；
- **损坏 PDF 错误生硬**：现在给出“无法打开 PDF（文件可能损坏或不是 PDF）”并以退出码 2 结束，已补回归。

## 4. 验证摘要

- `python skill/scripts/selfcheck.py` → SELFCHECK PASS
- `python tests/smoke_test.py` → SMOKE TEST PASS
- `python tests/quality_tools_test.py` → QUALITY TOOLS TEST PASS
- `python skill/scripts/quality_gate.py doctor` → OK（Windows 11 / Python 3.12.10）
- 公开样例：16:9 四页（含 1 张合并单元格原生表）统一审计 PASS；4:3 一页 PASS；扫描页被预检拦下（FAIL）
- 手动实跑：中文、空格、相对路径通过；非连续页码通过；对真实第三方 6 页扫描演示稿正确报出无文本层和非 2007 基线，没有崩溃
- 对已有 50 页清理稿只做结构检查：`PASS_WITH_WARNINGS`（50 页、10 表、notes=0、占位=0、2007 基线通过，2 个渐变文字提醒），未做 PDF 文字比对

**没有据此扩大适用范围：** 上述结果只说明工具能检查和拦住问题，不表示复杂稿可以交付。

## 5. 未验证 / 不宣称

- 没有调用 OCR，没有实现扫描件的自动可编辑重建；
- 没有重跑真实 50 页工程的 PowerPoint 实渲染、COM 行高、旧页回归、`.ppt` 往返；这些仍引用 v0.1.0 的历史实机证据；
- 没有证明本插件能处理复杂图表、复杂多栏、公式、动画等；
- GitHub Actions 工作流已在上传后实际运行；发布提交 `41ea43e` 的 `quality` 成功（见第 6 节）；
- 已上传到 GitHub：`main` 含本版本改动，tag `v0.1.1` 和 GitHub Release 已创建；上传后若再补本文的发布结果记录，不改变已发布标签内容。

## 6. 上传结果（已执行）

- 发布提交：`41ea43e06ed3ff4142b8cbb362632b99bb197b9e`（`release: v0.1.1 quality tools and simple-deck scope boundary`）；
- Git tag：`v0.1.1`，指向上述提交；
- GitHub Release：<https://github.com/MisakiAkeno947/pdf-pptx-reverser/releases/tag/v0.1.1>，名称《v0.1.1 — 质量工具增强与“仅简单转换”边界》，已发布（非 draft、非 prerelease）；
- Release 正文使用 `docs/GITHUB_RELEASE_v0.1.1.md`，包含简单/复杂边界和分层最低需求；
- 未上传二进制附件；发布内容为仓库文档、skill、测试和 CI 配置；
- 已推送 `main` 与 tag 到 <https://github.com/MisakiAkeno947/pdf-pptx-reverser.git>。

## 7. 已确认的发布决定（2026-12-16）

1. 接受当前“简单/复杂”边界措辞与“建议先做 1–5 页小样”的示例；
2. 保留 v0.1.0 的历史 50 页证据，并继续注明它只是特定案例、不代表复杂稿适用承诺；
3. 按第 6 节方案推送 `main`、创建 `v0.1.1` tag 并创建 GitHub Release，Release 文案用中文；
4. 不额外加入简单样张截图、个人联系信息、安装截图或演示短片；
5. 最低需求采用**分层口径**：基础 Skill 使用与静态质检无需 PowerPoint/`ppt-master-comfyui`，完整转换导出与高保真验收再分别增加各自所需条件。
