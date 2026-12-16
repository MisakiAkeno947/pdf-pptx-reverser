# PDF转PPT逆转器 · v0.1.0

> GitHub 仓库：<https://github.com/MisakiAkeno947/pdf-pptx-reverser>

> DeepSeek Harness（DSH）的 PDF → 可编辑 PowerPoint 工作流 skill 插件。
> 一句话先放这儿：我们不是把每页拍成一张图再塞进 PPT，而是把文字、表格、图片重新做成**真能编辑**的 PowerPoint 对象。
> 版本 **0.1.0** · MIT 许可 · DSH `^0.3.0-rc.2`

## 它到底解决什么问题

很多 PDF→PPT 工具做出来的东西，只能算“有版式的幻灯片图片”：文件后缀是 `.pptx`，但文字选不动，表格改不了，照片也不是独立对象。这种活，交付时很容易被一句“那你现场改一下标题”问住。

本项目把一次真实转换里摸出来的纪律，整理成可以反复执行的 DSH skill：

- **先看再动**：逐页分析 PDF 的文本层、图片、绘图，先写逐页路线（A 图文 / B 关系形状 / C 可视图 / D 真实表格），再开始制作；
- **原生优先**：标题、正文、列表、图注、页眉、页脚、页码都用原生可编辑文本；照片、证书、Logo 各自独立；
- **真表不糊弄**：真实二维数据表先做单页原生表格小样，通过逐格验证、PowerPoint 实际渲染和 COM 行高实测后，才批量；
- **能验证**：文本召回、逐格核验、实际 PowerPoint 渲染、旧页回归、SHA-256 清单和 ZIP 完整性，都有脚本可复查；
- **跨版本可用**：对齐 OOXML 2007 基线，并做 `.pptx → .ppt → 重开 → .pptx` 往返验证，覆盖 PowerPoint 2007 到 Office 365 的 PPT/PPTX 使用场景（详见下文“兼容性”）。

## 兼容性：从 PowerPoint 2007 到 Office 365

这次把“兼容”落成了三层能拿证据说话的门槛，而不是一句口号。

### L0 · OOXML 2007 静态基线

交付 `.pptx` 只使用 ECMA-376 1st edition（Office 2007 已有）的命名空间和常见元素；`compat_audit.py` 会检查有没有混入 2010 年以后才有的 `p14` / `a14` / `p15` 之类扩展，同时检查 XML 是否良构、关系目标是否都在。

实测里，50 页原始成品一开始在 `ppt/presProps.xml` 带了 2 个 p14 元数据元素。用 `--fix` 精确移除那段 extLst 后，`baseline_2007_clean=true`；并且清理前后实际渲染的 50 页 PNG **50/50 哈希相同**——说明这次清理没改到任何观感。

### L1 · Office 16 实机

本机是 Microsoft PowerPoint **16.0 build 4266**。实际打开、逐页导出 1280×720 PNG、COM 读表行高、逐页目视，这些常规验收一律照做。

### L2 · `.ppt` ↔ `.pptx` 往返

用 PowerPoint 把 `.pptx` 另存为 PowerPoint 97–2003 `.ppt`，重新打开统计，再另存回 `.pptx`：

- 往返前后都是 **50 页、10 张表、312 个顶层 shape**，`status=ok`；
- `roundtrip_check.py` 结果为 `ok=true`：slide 尺寸一致，表数逐页一致，全部 **15,862 个文本字符逐页精确相同**；对象审计仍是 1043 个递归对象、notes=0、placeholders=0；
- 旧 `.ppt` 与 `.pptx` 各用 PowerPoint 实际渲染一次：50 页平均 MAE **0.748/255**、差值 >20 的像素占 **0.95%**，最大单页 MAE 5.854。并排看过最大差异页（page20），只是重存带来的抗锯齿差别，没有错位、缺字或表格/图片变化。

### 说句大实话

本机只装了 Office 16，**没有 PowerPoint 2007/2010/2013/2016 的每一代实机**，所以我们不会虚报“每代都打开测过”。能做到的最高本地级别是 **L0 + L1 + L2**：ECMA-376 2007 静态基线、Office 16 实际渲染、旧 `.ppt` 往返；`docs/VALIDATION.md` 里写明了没做的那一部分。

## 安装（DSH）

1. 打开 DSH 的 **Plugins** 页面，用 **Add plugin** 选择本项目目录（含 `package.json`、`cordis.patch.yml`）。也可以让 Agent 调 `plugin_manager install_bundle`，target 指向这个目录。
2. 启用 **PDF转PPT逆转器**。它是 Host-only bundle：只注册一张 skill，不启动服务、不改主题或快捷键、不联网。
3. 新会话里对 Agent 说：

```text
用 pdf-pptx-reverser 把 D:/path/to/deck.pdf 转成可编辑 PPTX，先逐页分析并列出路线。
```

也可以直接 `skill({ name: "pdf-pptx-reverser" })` 加载说明；关闭插件即移除该 skill。

环境：DSH `^0.3.0-rc.2`（已在 0.3.0-rc.2 安装并加载）；Python 依赖见 `requirements.txt`（`pymupdf`、`Pillow`、`python-pptx`、`lxml`、`numpy`）。导出引擎建议同时安装 `ppt-master-comfyui` skill。高保真验收需要 Windows + Microsoft PowerPoint 16。

## 包里有什么

```text
package.json / cordis.patch.yml / index.js / icon.svg
locale/{zh,en}.json          插件页标题/说明
skill/SKILL.md               技能主说明（模型加载）
skill/references/            WORKFLOW / NATIVE-TABLES / PITFALLS / COMPATIBILITY
skill/templates/             PAGE_ROUTES / RESULT_REPORT / PILOT_REPORT 模板
skill/scripts/               pdf_probe / native_tables / audit_text / compat_audit / ...
tests/smoke_test.py          合成小样自测
docs/VALIDATION.md           验证记录
```

## 首次使用怎么走

1. `pdf_probe.py` 渲染页面并列出文本、图片、绘图清单；逐页看 PNG 与文本层，先写 `PAGE_ROUTES_*.md`。
2. 用 SVG 逐页重建，跑 `svg_quality_checker.py` gate；用 `export_pptx_local.py` 导出 `--no-notes`。
3. 有真表就老老实实先做单页小样：`native_tables.py insert` → `verify` → PowerPoint 实际渲染 → COM 实量行高。
4. 合并全部表 → 最终 PPTX → PowerPoint 16 每页导出 PNG → 文本审计、旧页回归、manifest/ZIP。
5. 最后跑兼容三步：`compat_audit.py` 查 2007 基线；必要时 `--fix` 后重渲染比哈希；`save_legacy_ppt.ps1` + `roundtrip_check.py` 做 `.ppt` 往返。

每步命令、payload 结构、坐标单位（PDF pt 还是 SVG px）、裁图与 Pattern 裁剪等细节，都放在 `skill/references/`。

## v0.1.0 验证结果（摘要）

用一份真实的 50 页工程（10 张原生表、509 个原生文本框、228 个独立图片）回归：

- 原生表 10 张逐格 `errors=[]`，530 个有效格；COM 实测行高与设计一致；
- 新增 10 页文本审计 `missing=0 / extra=0`；
- PowerPoint 16 实际渲染 50 页 1280×720 PNG，旧 40 页 PNG 哈希 40/40 一致；
- 旧 225 个 ZIP 部件中 220 个 SHA-256 相同，仅 5 个包级部件因追加而变化；
- 兼容：2007 baseline clean（`--fix` 后）+ 50 页渲染哈希不变；`.ppt` 往返后 50 页/10 表/15,862 字符完全一致；往返渲染均值 MAE 0.748/255；
- `selfcheck.py` PASS，`smoke_test.py` PASS（含 PDF→probe→文本审计→原生表→行高→manifest 的合成端到端）。

详细证据：`docs/VALIDATION.md`。

## 已知限制

- 它是**工作流 skill + 取证工具**，不是一键转换器；具体页面的 SVG 仍需要 Agent 按源页重建（或复用已验证的 builder 模板）。
- 高保真验收依赖 Windows + PowerPoint COM；没有 PowerPoint 时只能用 LibreOffice 渲染并明确标注较低等级。
- 本机无 PowerPoint 2007–2016 每一代实机，只做到 L0+L1+L2，不冒充 L3（逐代历史实机）。
- 很复杂的可视图/图表，先和用户确认是重建还是允许位图保留；本 skill 不授权静默整页截图。
- `ppt-master-comfyui` 导出器在 Windows 上若因 `Path.mkdir(mode=0o700)` 报错，用包内 `export_pptx_local.py` 包装（需能定位到 ppt-master-comfyui 安装目录，可用 `PPT_MASTER_SKILL_DIR`）。
- v0.1.0 不提供 UI 页面，只在 Plugins 里注册一项 skill；不收集、不上传任何文档数据。

## 自检

```powershell
python skill/scripts/selfcheck.py
python tests/smoke_test.py
```

## License

MIT，见 [LICENSE](LICENSE)。
