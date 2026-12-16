# 公开回归样例（v0.1.1）

这里的样例**全部是合成内容**，不含真实公司资料；由 [`tests/fixture_factory.py`](../fixture_factory.py) 在临时目录中生成，因此仓库不需要提交二进制文件。

运行：

```powershell
python tests/fixture_factory.py --out tests/_public_fixture
```

| 样例 | 页数 | 覆盖内容 | `quality_gate.py` 预期 |
|---|---:|---|---|
| `editable_16x9` | 4 | 原生文字、圆角形状、独立图片、带横向/纵向合并的原生表格、箭头形状 | `audit` PASS |
| `editable_4x3` | 1 | 4:3 页面、原生文字与形状 | `audit` PASS |
| `scanned` | 1 | 只有扫描图片、没有文本层的页面 | `preflight` FAIL（除非显式接受无文本页） |

自动回归还会故意制造失败：删字、残留 `p1-native-table-slot` 占位、加入备注、保留 python-pptx 的 2007 非基线元数据，确认统一入口不会错误放行。

```powershell
python tests/quality_tools_test.py
```

这套测试不需要 Microsoft PowerPoint，运行测试本身不调用外部网络服务，也不调用 OCR（依赖安装另计）。PowerPoint 实渲染、COM 行高和旧页回归仍按 `skill/SKILL.md` 的完整流程单独验收。
