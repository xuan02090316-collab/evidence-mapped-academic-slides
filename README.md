# Evidence-Mapped Academic Slides

面向真实论文、研究材料和既有演示稿的可编辑学术 PPT 生成与编辑 Skill。它将页序组织、科学主张、图表来源、模板约束、实际渲染和版本审计组织为一个可执行流程。

## 能力

- 依据实际材料规划中文或英文学术汇报，保留数值、单位、适用范围和不确定性。
- 使用现有 PPTX 模板或起始稿，生成可编辑标题、正文、图片、原生表格与演讲备注。
- 支持追加、文本/备注/图片局部替换、页面删除与重排，并保留语义 diff 和回退版本。
- 自动同步逐页主张、多个来源、图片/表格 shape ID 与内容哈希。
- 导出同源 PDF/PNG，生成逐页联系表，执行严格审计与原始输出契约校验。

## 入口

- [SKILL.md](SKILL.md)：触发条件、执行流程、时间预算和失败处理。
- [USAGE.md](USAGE.md)：调用参数、编辑操作、渲染与定稿。
- [references/output-contract.md](references/output-contract.md)：页级计划、证据和结果结构。
- [references/quality-gates.md](references/quality-gates.md)：科学、叙事、模板和渲染验收标准。
- [TESTING.md](TESTING.md)：合成、对抗和公开论文单案例对照记录。

## 快速调用

在标准评测环境中，Skill 位于 `/skills/weekly-skill`，案例位于 `/input/case.json`：

```bash
python /skills/weekly-skill/scripts/bootstrap_case.py \
  --case /input/case.json --task /input/task.md \
  --input-root /input --work /app/work --output /app/output
```

随后依据实际材料建立 `source_evidence.jsonl` 与 `deck_plan.json`，再按 `SKILL.md` 执行构建、同步、渲染、逐页检查和定稿。缺少关键输入或渲染失败时输出带具体限制的 partial 结果，不将未完成的检查声明为通过。

## 验证范围

合成测试覆盖契约、局部编辑、图片与原生表格、多证据主张、哈希绑定和拒绝路径。另以开放论文 *Attention Is All You Need* 完成一次同模型、同输入对照；最终 Skill 条件在 900 秒预算内完成，但基础组在视觉、叙事和科学覆盖方面仍有优势。单例耗时差异不构成稳定增益结论，平台固定案例未在本地运行。完整正负结果见 [TESTING.md](TESTING.md)。

## 依赖与边界

Python 3.10+、`python-pptx` 和 Pillow；渲染使用 LibreOffice/`pdftoppm` 或 Windows PowerPoint。无需 API Key，不向外部服务发送论文材料。复杂商用母版、扫描 OCR、大型图组和其他学科适用性仍需按实际案例验证。
