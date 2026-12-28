# 项目介绍 · 审阅稿 v2（v0.1.0）

> 历史快照：本文记录 **v0.1.0** 的交付。v0.2.0 的 DSH 0.4.0-rc.1 适配见 `docs/INTRODUCTION_FOR_REVIEW_v0.2.0.md`；v0.3.0 的改名、PDF→Word 扩展与可选 RapidOCR tiny OCR 草稿见 `docs/INTRODUCTION_FOR_REVIEW_v0.3.0.md`；质量工具与适用边界见 `README.md` 和 `skill/references/QUALITY_TOOLS.md`。

## PDF转PPT逆转器 v0.1.0

**一句话：** 给 DeepSeek Harness 的 PDF → 可编辑 PPTX skill 插件。它不做“每页拍一张图”的伪转换，而是把文字、表格和图片重新做成真正能改的 PowerPoint。

**它做什么**

- 先逐页看清 PDF 再动手，先写路线（图文 / 关系形状 / 可视图 / 真实数据表）再制作；
- 标题、正文、列表、图注、页眉、页脚、页码全部原生可编辑；照片、证书、Logo 各自独立；
- 真实二维数据表先做单页原生表格小样，逐格核验并通过 PowerPoint 实际渲染与行高实测后才批量；
- 自带验收脚本：SVG 质量门、文本召回、原生表逐格验证、PowerPoint 实际渲染、旧页回归、SHA-256 清单 / ZIP 校验；
- 兼容性做到可复验：OOXML 2007 基线、Office 16 实机、`.pptx → .ppt → 重开 → .pptx` 往返都跑过。

**兼容性这块，说直白一点**

这次把“PowerPoint 2007 到 Office 365 都能用”落成了三层证据，而不是口头保证。

1. **OOXML 2007 静态基线**：交付 `.pptx` 只用 ECMA-376 1st edition 已有的命名空间和常见元素；`compat_audit.py` 检查是否混入 `p14`/`a14`/`p15` 等新扩展。实测 50 页原稿有 2 个 p14 元数据元素，用 `--fix` 精确清理后 `baseline_2007_clean=true`，清理前后 50 页渲染 PNG 哈希 50/50 相同。
2. **Office 16 实机**：PowerPoint 16.0（build 4266）实际打开、逐页导出 1280×720、COM 量行高、逐页目视。
3. **`.ppt` 往返**：PowerPoint SaveAs 成 PowerPoint 97–2003 `.ppt`，重新打开后统计，再另存回 `.pptx`。结果：50 页、10 张表、312 个顶层 shape 不变，15,862 个字符逐页精确相同，对象审计 1043 个递归对象一致，notes=0；旧 `.ppt` 与 `.pptx` 的渲染平均 MAE 0.748/255，差值 >20 的像素占 0.95%，看了最大差异页，只是重存的抗锯齿差。

当然，大实话也得说：本机没有装 PowerPoint 2007/2010/2013/2016 每一代实机。能做到的最高本地级别是 L0+L1+L2，不冒充逐代历史实机；没有做的部分已写在 `docs/VALIDATION.md`。

**这次修复/补上的东西**

- 版本号统一为 **v0.1.0**；
- 新增 `compat_audit.py`、`save_legacy_ppt.ps1`、`roundtrip_check.py`、`image_diff.py`，并把这套兼容性验收写进 SKILL、WORKFLOW、PITFALLS；
- 实测抓到了 50 页原稿里 `ppt/presProps.xml` 的 p14 扩展，`--fix` 清理后基线通过、渲染不变；
- `.ppt` 往返后逐页文本/表数/尺寸/对象审计都通过；roundtrip 渲染差异仅抗锯齿级；
- README、介绍稿按“约 70% 书面 + 30% 口语”的语气重写；
- 再次跑过 `selfcheck` 和合成 `smoke_test`（都 PASS）。

**怎么用**

在 DSH 的 Plugins 页面用 **Add plugin** 选这个项目目录；启用后对 Agent 说：

```text
用 pdf-pptx-reverser 把 D:/path/to/你的.pdf 转成可编辑 PPTX，先逐页分析并列出路线。
```

**现在的状态**

- 版本 **0.1.0**，DSH `^0.3.0-rc.2`，MIT 许可；
- 已在本机 DSH 安装并启用，Plugins → 已安装列表能看到中文标题和自绘 icon，`skill('pdf-pptx-reverser')` 可加载；
- 限制仍在：它不是一键转换器，具体页面仍由 Agent 按工作流重建；最高等级实机验收需要 Windows + Microsoft PowerPoint。

**已发布 GitHub**

- 仓库：<https://github.com/MisakiAkeno947/pdf-pptx-reverser>（公开）；
- GitHub 仓库名只接受 ASCII，所以 URL 里的名字是 `pdf-pptx-reverser`，README 展示标题仍是「PDF转PPT逆转器 · v0.1.0」；
- 版本 `v0.1.0`，tag `v0.1.0`，不加 release 附件；
- 仓库描述：「给 DeepSeek Harness 的 PDF → 可编辑 PPTX 工作流 skill：原生文字、原生表格、独立图片，含 2007→365 兼容与往返验收。」
- 备注：发布时浏览器实际登录账号是 `MisakiAkeno947`（新建页 Owner 只有它，不是先前页面看到的 `gci0189-svg`），仓库因此落在这个账号下。

—— 已上传，供验收。
