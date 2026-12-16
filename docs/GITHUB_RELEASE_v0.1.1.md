# v0.1.1 — 质量工具增强与“仅简单转换”边界

> **本 skill 插件仅适用于简单 PDF 演示稿的辅助转换；复杂演示稿不适用。**
>
> 适用：带真实文本层、少量普通文字/简单形状/独立图片/简单表格的简单稿，建议先做 1–5 页小样并人工复核。
>
> 不适用：扫描/图片型 PDF、复杂图表/流程图、密集公式、复杂多栏版面、复杂或超大表格、动画音视频，以及要求严格像素级还原、大批量或无人值守交付的稿件。遇到这类稿件，请改用专业工具或人工。

## 本版重点

v0.1.1 是一次质量工具增强和适用边界收紧的补丁版本。

- 明确把插件定位为**简单转换工具**，README、SKILL、插件页说明与本日志同步；
- 新增 `skill/scripts/quality_gate.py`：`doctor` 体检、`preflight` 扫描页预检、`audit` 统一静态检查；
- `audit` 覆盖 PDF/PPTX 页数、扫描预检、文字覆盖、notes/占位、对象审计与 OOXML 2007 静态基线，可输出 JSON/TXT 证据包；
- 遇到无文本层页面会明确以 `no_text_layer` 拦下；**不调用 OCR，也不静默用整页图片替代**；
- 依赖锁定版本；缺少 `ppt-master-comfyui` 时导出器给出明确路径/安装提示；
- 新增不需要 Office、测试过程不调用外部网络服务的公开合成回归；CI 可在普通 Linux 环境运行静态测试。

## 实跑修复

- 复用同一 `--out-dir` 时，不再残留上次的文字/预检证据；只清理本工具已知旧报告，保留其他文件；
- 多页同类问题在人读摘要中按页码范围合并（JSON 保留逐页明细）；
- 损坏 PDF 给出中文错误并以退出码 2 结束；
- 导出器缺失或版本不符时给出明确诊断。

## 验证

- `selfcheck.py`、`smoke_test.py`、`quality_tools_test.py` 均通过；`doctor` 通过；
- 16:9 四页与 4:3 一页合成简单样例通过统一审核；扫描样例被 `preflight` 拦下；
- 删字、残留原生表占位、备注、非 2007 基线、页数不等、损坏 PDF、缺少导出器等负例均被拒绝或有明确错误；
- 对真实第三方 6 页扫描演示稿的实跑正确报告无文本层与非 2007 基线，没有崩溃。

## 升级提示

- **最低需求按用途分层：**
  - 基础：运行 Skill 的分析/路线及 `doctor`、`preflight`、`audit` 需要 DSH `^0.3.0-rc.2`、Python 3.12 和 `requirements.txt` 锁定依赖，**不需要 PowerPoint 或 `ppt-master-comfyui`**；
  - 完整转换：重建并导出 PPTX 另需 `ppt-master-comfyui`（本版验证到 6.10.0）；
  - 高保真验收：另需 Windows + Microsoft PowerPoint 桌面版 COM（本版实测 PowerPoint 16，16.0 build 4266）；没有 PowerPoint 只能做静态质检，不能宣称完成高保真验收；
  - 本版仅在 Windows 11 实测，其他系统未验证；LibreOffice 仅作为可选查看/诊断工具，不是验收替代证明。
- 建议先运行 `python skill/scripts/quality_gate.py doctor`；
- `quality_gate.py` 是静态检查入口，**不替代** Microsoft PowerPoint 实际渲染、COM 表行高、目视保真和旧页回归；
- 扫描件没有 OCR，复杂稿不适用；遇到超出简单范围的页面请停止，不要硬做。

详细审阅记录见 `docs/RELEASE_REPORT_v0.1.1.md`；验证记录见 `docs/VALIDATION.md`。
