# PITFALLS — 做 PDF→可编辑 PPTX 时最容易踩的坑

## 1. 图片：bbox 不是可见区

- `page.get_images(full=True)` 数到的图不一定可见，也不一定完整可见：可能有 alpha 全 0 的覆盖层、或只有一层可见。
  - 全部合成 RGBA 后检查 alpha 范围/目视；全透明的不要放。
  - 同一位置多层图时，只放可见层，或按顺序叠放（如 1 个阴影层 + 1 个主图）。
- `page.get_image_rects(xref)` 给出的 bbox 可能忽略 PDF 的 clip / **tiling Pattern**。
  - 例：某封底宽幅照片 get_image_rects 得到 624.46,193.53–975.8,412.63pt，但 PDF 内容流用 Pattern 实际只在 `644.26,266.05–960,355.10pt` 可见。
  - 直接放未裁原图：会盖住上方“谢谢！”、溢出右页边并盖住下排照片。
  - 检查方式：读 `page.get_contents()` 找 `/Pattern` / `W n` 裁剪矩形，或对 160dpi 渲染做像素边界扫描。
- 图片延伸到页脚（如 footer 从 504pt 开始）以下：
  - 证书底到 691pt、照片底到 519pt，页脚已遮盖；把原像素裁到可见区（例如 y=504pt 对应的像素），以相同宽度比例放置。
  - 如果不裁，内容组 bounds 要么和 footer group 相交（质量检查 error），要么图片越出页面。
  - 记录 crop，保留原始 xref 的信息在 manifest。
- 图片缩放用 `preserveAspectRatio='none'` 并严格按照 PDF 的 rect 放置；不要用 meet 让它内缩。
- 原始字节优先：非 smask 时直接写 xref 字节（jpeg 等），不要重编码。smask 才合成 RGBA PNG；有 crop 必须重存。
- 复用：比较 xref 原始字节 SHA-256 与已有 asset；若一样，直接复用，不重复添加文件。

## 2. SVG 页面与质量检查

- SVG 用 1280×720；PDF 是 960×540 pt；所有 pt→px 乘 4/3。`data-pptx-bounds` 用 **px**，不是 pt！
- 根级 group 的 bounds 不能相交（header-title、内容组、footer group 等）。内容组的 y 通常 86–671px，footer 在 672–720px。
- 若内容稍微超出 bounds：扩大 bounds（但别碰 footer）。检查 checker 的 overflow 百分比：≤5% 通常只是 warning，>5% 会 error。不要直接忽略 error。
- 不要在 SVG 里用无法导出的滤镜/复杂结构假装阴影文字；已知 `filter_id='footerShadow'`（feDropShadow）是可导出的原生文字效果。
- 中文标点/西文空格按源文本层；构建器用 `escape()`，别把 & < > 丢进 XML。
- 同一个文本段落用 tspan，不要为了质量检查提示的 paragraph-like warning 把不同语义的文本合并。
- 改 SVG 后必须重跑最终 gate；`--quick-generate` 会拒绝使用 stale report 导出。
- 常见 gate 错误：`data-pptx-bounds overlaps`（根组重叠）、`without explicit data-pptx-bounds`、`no manifest/wrong viewBox`。

## 3. 文本

- PDF 文本层不是人类的“语义正确版”：有全半角混用、`4*13`、`╳`、尾点、双空格等。照录，不做纠错；原换行也保留（用 tspan）。
- 文本以 span 的 origin 为基线；同 block 多行之间的 baseline 差就是 line_dy。不一定等于 font-size*1.2。
- 同一 block 里可能有多个不同 x origin（栏/行顺序乱）：按 origin 分组，不要盲目用 block 顺序。
- 不要用普通的 `
` 在单个 `<text>` 里换行（SVG 不认）；用 tspan。
- 不要给原生文字加语义错误的 `xml:space` 影响其他空格；需要保留首尾空格时才用 `xml:space="preserve"`。
- 文本审计 `audit_text.py` 是 NFKC + 忽略空白的字符多重集。是必要非充分条件；还要目视位置/换行/上下标。
- 上下标：若 PDF 文本层是 Unicode 上下标/普通字符，照留；不要臆造下标。

## 4. 原生表格

- `python-pptx` 读出的 `row.height` 是“写入值”，不是 PowerPoint 的实际布局高度。**必须 COM 量测**。
- 最小行高原因：空单元格默认 endParaRPr 18pt 撑高 → 写短 run + endParaRPr；margins 太大/line_spacing>1 也会撑高；word_wrap 在窄格也会 bump。
- 列宽/行高和 bbox 要精确到 0.01pt；`bbox_pt` 不能只写一个大概值。
- PowerPoint table 默认样式会改填充/字体：设 `tableStyleId`（No Style No Grid）+ 所有 fill 显式 + `first_row=false` 等所有 banding off。
- 合并与覆盖：先 merge，再写 origin；被覆盖格不写文本；verify 检查 `is_spanned`。
- 不要用 text box 拼表；不要用原表的图片当表格。
- 所有表 payload 必须一次传全（旧+新）；只传新表会把旧占位留下。
- 插入后重新导出/打开检查：不要只验证表，还要确认页脚没有被挤/覆盖。

## 5. 导出与 PowerPoint

- 从 ppt-master-comfyui 的 `svg_to_pptx` / 本机 `tools/export_pptx_local.py` 导出，不要自己发明另一种 SVG 解析。`--no-notes` 一定要有。
- Windows 上原版 `svg_to_pptx.py` 可能 `Path.mkdir(mode=0o700)` PermissionError：换本项目 wrapper（只丢 mode 参数）。
- PowerPoint COM：建议 32 位 PowerShell `C:/Windows/SysWOW64/WindowsPowerShell/v1.0/powershell.exe`；sandbox 下可能 80080005 Server execution failed。需要完整权限环境；先确认无残留 POWERPNT，再重试。
- PowerPoint COM 输出是 UTF-16 LE（Tee-Object）；Python 读取用 `utf-16`（或本项目的自动识别）。
- PowerPoint 16 实际渲染导出 1280×720 PNG，逐页 `slideNN.png`。之后复核旧页 PNG 的 SHA-256 完全一致；只用 LibreOffice/截图工具不能冒充。
- `inspect_pptx.py` / `audit_deck.py` 递归对象统计：注意 PICTURE 包含 header logo、地图等；图片增加不是“整页截图”。

## 6. 回归与完整性

- ZIP 旧部件对比只允许 5 个包级部件变：`[Content_Types].xml`、`docProps/app.xml`、`docProps/core.xml`、`ppt/presentation.xml`、`ppt/_rels/presentation.xml.rels`。
- 不允许改变旧 slide XML/旧 media/旧 layout/master。任何 old slide XML 变化都要回退或解释+重审。
- 逐页对象审计与旧基线逐字段相等；旧 40 页 PowerPoint 渲染 PNG 哈希 40/40 相同。
- manifest 排除自身、`__pycache__`、`.pptx-build-*`；ZIP 不含顶层目录；ZIP 必须包含 manifest 自身。
- 生成 ZIP 前清掉 `__pycache__`，否则 zip 里会有未列清单条目。
- 最终文件先算 SHA-256 后写入报告；此后若再改一个文件，必须重生成 manifest/zip 和 SHA。
- 报告/记录千万不要写进 PPT 备注；`notes=0`、`placeholders=[]`。

## 7. 证据与诚实性

- 不能只凭 QA 的 exit code 声称视觉成功：还要逐页看实际 PowerPoint 渲染。
- 保真度 MAE 只是辅助；不要把“MAE 低”当“完全一致”。
- 未测/不可测（没有 PowerPoint、只有 LibreOffice）要明确说明；不要编造 COM 行高。
- 不要在报告里写“成功”但没文件/哈希/日志支撑。

## 8. 本技能包含的真实避坑案例（脱敏）

- 50 页项目封底：宽幅照片被 Pattern 裁剪，修掉后 MAE 从 10.62 降到 6.21。
- 3+4 张证书与 1 张阴影层：按 y=504pt 裁可见区后，内容 bounds 与 footer 不重叠。
- P47 表格：Microsoft YaHei 12pt，54 格逐格验证，COM 行高 33.79/27.33/88.88/27.33/46.02/57.77/41.49/40.94/55.61 pt，与设计一致。
- 50 页合并后旧 40 页 PNG 哈希 40/40 相同，旧 225 个 ZIP 部件 220 个相同、5 个包级变化；10 原生表 530 有效格 errors=[]。
- 一次 41–50 的失败尝试：将宽幅照片按未裁 bbox 放置时，盖住“谢谢！”并超出右边界；已修正。这里提醒：先做像素边界/内容流检查再做图。
## 9. 兼容性（PowerPoint 2007→365；.ppt 与 .pptx）

- **只做 Office 16 实测不够**：还要 `compat_audit.py` 查是否混入 2010+ 扩展命名空间（p14/a14/p15…）。我们的 50 页示例初检就有 `ppt/presProps.xml` 的两个 p14 元素；`--fix` 只移除含非 2007 namespace 的 extLst，随后 cleanup 副本重渲染哈希 50/50 与原来一致。
- `--fix` 不要手改其他 XML，也不要把清理结果直接当交付：audit -> PowerPoint 渲染比对 -> 才能替换。
- `.pptx` 用 python-pptx 可以读，`.ppt` 不行；`.ppt` 往返必须用 PowerPoint COM（`SaveAs(...,1)` → reopen → `SaveAs(...,24)` 回 .pptx），再用 `roundtrip_check.py` 比对逐页文本/表数/slide 尺寸。
- PowerPoint 重存后 PNG 哈希通常不会 100% 一致（抗锯齿差别）；用 `image_diff.py` 的 MAE 与差异像素比例 + 目视。示例：50 页往返平均 MAE 0.748/255，差异>20 像素 0.95%，最大单页 5.85/5.21%（目视为抗锯齿差异）。
- 不要写“2007 实测通过”如果没安装 2007；正确表述：ECMA-376 1st edition 静态 2007 基线 + Office 16 实际 + .ppt/.pptx 往返，最高本地级别 L0+L1+L2。
- `.ppt` 全部适配时注意：旧格式表可能仍计 HasTable=-1；用 COM 计数以及 roundtrip 后 python-pptx 的表数一起核对。
- 从 `.pptx` 经由 `.ppt` 回 `.pptx` 后，不要只验证文件能打开；还要验证 text 每个 `a:t` 拼接完全相同、table 数/Slide尺寸不变、对象计数和 notes/placeholders 一致。
