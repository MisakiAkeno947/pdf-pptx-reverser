# Changelog

## 0.1.0 — 2026-12-16

- 初始公开版本：DeepSeek Harness skill 插件，注册 `pdf-pptx-reverser` skill。
- 汇总 PDF→可编辑 PPTX 工作流：逐页路线、原生文字、独立图片、单页原生表小样、批量合并、文本/表格/渲染/旧页回归。
- **PowerPoint 2007→Office 365 / PPT+PPTX 兼容适配**：新增 `compat_audit.py`（ECMA-376 1st edition / 2007 基线检查与受控 --fix）、`save_legacy_ppt.ps1`（PowerPoint 实际 .ppt 另存/重开/回存）、`roundtrip_check.py`（逐页文本、表数、尺寸对比）、`image_diff.py`。
- 50 页真实工程兼容回归：2007 baseline clean；清理前后 50/50 渲染哈希相同；.ppt 往返后 50 页 / 10 表 / 15,862 字符逐页精确相同；往返渲染平均 MAE 0.748/255。
- 自带 helper：pdf_probe、pdf_image_extract、native_tables、audit_text、audit_deck、inspect_pptx、table_height_check、compare_pptx_parts、compare_renders、manifest、PowerPoint 渲染/COM 脚本、selfcheck。
- 补充 `references/COMPATIBILITY.md` 与 70/30 书面-口语风格的 README / 审阅介绍。
- 合成 fixture smoke test、selfcheck 与 50 页真实项目回归通过。
