# COMPATIBILITY — PowerPoint 2007 → Office 365 / PPT + PPTX

本文件定义「兼容」的可验证含义，以及 v0.1.0 的实测结果。目标不是只让当前 Office 365 打开，而是让同一份交付在 2007 及以后版本的 PowerPoint 里尽量保持可打开、可编辑、可阅读。

## 1. 兼容级别

| 级别 | 含义 | 怎么做 |
|---|---|---|
| **L0 OOXML 2007 基线** | 只使用 ECMA-376 1st edition 的命名空间与元素布局 | `compat_audit.py`：检查非 2006/标准命名空间、XML 良构、关系目标可解析；`baseline_2007_clean=true` |
| **L1 Office 365 实机** | Office 16 实际可打开并渲染 | `render_powerpoint_slides.ps1` 导出 1280×720 PNG |
| **L2 旧 .ppt 往返** | 用 PowerPoint 另存为 PowerPoint 97–2003 `.ppt`，重开 .ppt，再另存回 .pptx | `save_legacy_ppt.ps1` → `roundtrip_check.py` |
| L3 历史版本逐代实机 | PowerPoint 2007/2010/2013/2016 每代实际打开 | 本环境**无法**执行（只装了 Office 16）— 不虚报 |

v0.1.0 做到 L0 + L1 + L2；L3 作为未验证项明确写在 `docs/VALIDATION.md`。

## 2. L0：OOXML 2007 基线

```powershell
& $py -X utf8 "$SKILL_DIR/scripts/compat_audit.py" "$final_pptx" --out "$work/compat_audit.json"
```

检查内容：
- ZIP `testzip`；全部 `.xml` 可解析；内部 `.rels` 目标可解析。
- 统计元素 namespace；`baseline_2007_clean` 要求只出现 2006/标准名称（DrawingML 2006、PresentationML 2006、relation、package、docProps 等）。
- 统计 `prstGeom/@prst` 等使用；本技能示例只出现 2007 就有的 `rect`/`roundRect`/`ellipse`，`solidFill`、`gradFill`、`outerShdw`、`tbl`、`fade` 等。

### 2.1 清理可能由导出器留下的 2010 扩展

导出器/模板可能保留 `ppt/presProps.xml` 的 `p14:discardImageEditData` 与 `p14:defaultImageDpi`（属于 `http://schemas.microsoft.com/office/powerpoint/2010/main`）。它们通常不是关键内容，但为了严格 2007 静态基线：

```powershell
& $py -X utf8 "$SKILL_DIR/scripts/compat_audit.py" "$final_pptx" --fix "$compat_pptx" --out "$work\compat_audit_fix.json"
```

`--fix` 只做一件事：删除包含非 2007 namespace 的 `p:extLst`/`a:extLst`（典型是 `ppt/presProps.xml` 的 1 个 extLst）；其它内容逐字节复制。**清理后必须**：
1. `compat_audit.py` 再验 `baseline_2007_clean=true`；
2. PowerPoint 重新打开渲染，全页 PNG 与清理前逐页哈希相同（`compare_renders.py`）才可用；
3. 把 `--fix` 后的文件作为正式交付副本，记得再算哈希。

## 3. L2：.pptx → .ppt → 重开 → .pptx 往返

```powershell
& 'C:/Windows/SysWOW64/WindowsPowerShell/v1.0/powershell.exe' -NoProfile -ExecutionPolicy Bypass `
  -File "$SKILL_DIR/scripts/save_legacy_ppt.ps1" -PptxPath $compat_pptx -OutDir $compat_dir
```

该脚本用 PowerPoint COM：打开 .pptx → `SaveAs .ppt`（`ppSaveAsPresentation=1`）→ 重开 .ppt 统计 slides/shapes/tables/pictures → `SaveAs .pptx`（`ppSaveAsOpenXMLPresentation=24`）→ 输出 `legacy_roundtrip.json`。

然后：
```powershell
& $py -X utf8 "$SKILL_DIR/scripts/roundtrip_check.py" $compat_pptx $compat_dir\*_roundtrip.pptx --out $compat_dir\roundtrip_check.json
& $py -X utf8 "$SKILL_DIR/scripts/image_diff.py" $clean_render_dir $legacy_render_dir --pages 1-50 --out $compat_dir\legacy_render_diff.tsv
```

通过标准（v0.1.0 实测为标准）：
- `save_legacy_ppt.ps1`：`status=ok`，`ppt_slides == source_slides`，`ppt_tables` == 原表数，`roundtrip_slides` == 原页数，`roundtrip_tables` == 原表数；
- `roundtrip_check.py`：`ok=true`：slide 数、slide 尺寸、表数逐页相同，所有 slide 的 `a:t` 拼接**完全相同**（不忽略空白）；
- `audit_deck.py`：roundtrip 的总对象计数/逐页计数/notes/placeholders 与原一致或差异可解释；
- PowerPoint 16 实际渲染 .ppt 与 .pptx 两次，逐页用 `image_diff.py` 计量。

### 3.1 v0.1.0 实测（50 页、10 原生表、完整转换）

- 原始成品 L0：有 2 个 p14 元素（`ppt/presProps.xml` 的 `discardImageEditData`、`defaultImageDpi`）。`--fix` 移除该 extLst 后：`baseline_2007_clean=true`，slides 50、tables 10、text_runs 1223。
- 清理后重新 PowerPoint 渲染 50 页：与清理前 PNG **50/50 哈希相同** → 清理没有改观感。
- .ppt 往返：`status=ok`；`source_slides=ppt_slides=roundtrip_slides=50`；`ppt_tables=roundtrip_tables=10`；顶层 shape 312；`roundtrip_check ok=true`；文本 15,862 字符逐页完全相同；`audit_deck` 对象计数 1043 与逐页相等；notes=0/placeholders=0。
- .ppt 与 .pptx 的 PowerPoint 渲染比较：50 页平均 MAE 0.748/255，>20 差异像素 0.95%；最大单页 MAE 5.854（page20），>20 5.21%。对照原图/旧 .ppt 目视，只是重存的抗锯齿程度差异，没有错位、缺字、表格或图片变化。
- **没做的**：没有 PowerPoint 2007/2010/2013/2016 每代实机（本机仅 Office 16 build 4266）。因此称为“L0+L1+L2 达标的最高本地兼容基线”，不是“每代都实测”。

## 4. 常见兼容坑

- 导出器中残留 `p14:`、`a14:`、`p15:` 等命名空间：先 `compat_audit` 检查，再用 --fix 的受控清理；不要盲目删任意 `extLst`。
- `.ppt` 是旧二进制格式，不能用 python-pptx 读；用 PowerPoint COM 统计并通过 SaveAs(24) 回 .pptx 后验证。
- 旧版/重存后，**像素哈希不必完全一样**（抗锯齿和缓存会变）；用 `image_diff` + 目视判断。但文本、表数、尺寸、对象计数必须一致。
- 旧 `.ppt` 不是主交付格式；主交付永远是 `.pptx`。如果用户要 `.ppt`，给另存副本并说明 roundtrip 验证结果。
- 不要声称“在 PowerPoint 2007 上实测通过”，除非你真的跑了。能说：OOXML 2007 基线（ECMA-376 1st edition）+ Office 16 实际 + .ppt 往返。
