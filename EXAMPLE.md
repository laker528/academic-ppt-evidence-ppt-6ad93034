# 最小调用示例

这是合成示例。准备一个可编辑的 `template.pptx` 和一份 UTF-8 文本 `summary.txt`，其第一行是「本次演示记录包含一个观测时点」。实际科学汇报使用案例提供的材料和页面定位。

```sh
python slide_ops.py inspect template.pptx --json template-inventory.json
```

假设清单中母版 0 的版式 0 有标题占位符 0。将以下内容保存为 `plan.json`，实际项目根据清单调整索引和槽位。

```json
{
  "mode": "generate",
  "expected_slide_count": 1,
  "slides": [{
    "master_index": 0, "layout_index": 0,
    "role": "report scope",
    "claim": "演示记录包含一个观测时点",
    "seconds": 15,
    "notes": "说明此次合成示例的记录范围。",
    "evidence": [{"file": "summary.txt", "locator": "第 1 行", "supports": "观测时点数"}],
    "actions": [{"type": "text", "slot": 0, "paragraphs": ["演示记录包含一个观测时点"]}]
  }]
}
```

```sh
python slide_ops.py build --base template.pptx --plan plan.json --out presentation.pptx --report build-report.json
```

示意输出为 `structural-pass: 1 slide(s) -> presentation.pptx`。打开输出检查标题和演讲备注，按 [AUTHORING.md](AUTHORING.md) 导出 PDF，核对页数并审看渲染。正式案例按其原始契约填写 `result.json`。
