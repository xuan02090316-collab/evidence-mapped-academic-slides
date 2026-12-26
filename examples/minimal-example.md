# 最小合成调用示例

本例仅演示接口，所有内容均为合成数据，不是组织方正式案例、科研结论或测评结果。示例输入位于 `examples/minimal/`。

```bash
python "$SKILL_DIR/scripts/bootstrap_case.py" \
  --case "$SKILL_DIR/examples/minimal/case.json" \
  --task "$SKILL_DIR/examples/minimal/task.md" \
  --input-root "$SKILL_DIR/examples/minimal" \
  --work ./example-work --output ./example-output

python "$SKILL_DIR/scripts/build_deck.py" \
  --plan "$SKILL_DIR/examples/minimal/deck_plan.json" \
  --output ./example-output/presentation.pptx \
  --report ./example-work/build.json

python "$SKILL_DIR/scripts/finalize_case.py" \
  --output ./example-output \
  --case "$SKILL_DIR/examples/minimal/case.json" \
  --status partial \
  --deck ./example-output/presentation.pptx \
  --uncertainty "合成示例未提供真实论文和渲染验收。"
```

构建后应出现两页可编辑 PPTX；第一页为标题页，第二页包含一条明确标为合成示例的方法和限制。示意结构化结果如下：

```json
{
  "case_id": "synthetic-demo-001",
  "status": "partial",
  "presentation": "example-output/presentation.pptx",
  "pdf": "",
  "previews": [],
  "evidence_map": "example-output/evidence_map.json",
  "uncertainty": ["合成示例未提供真实论文和 Office 渲染器，未进行科学内容或视觉验收。"]
}
```

该示例不声称已经生成上述文件；实际文件仅以脚本成功执行后的状态为准。
