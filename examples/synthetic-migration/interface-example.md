# Synthetic template-migration example

此目录只提供一个**模板迁移接口示例**。`source.md` 顶部已明确它是非实证合成 fixture；
`deck-model.json` 的五个段落与三个数值全部来自本目录的合成输入，不代表实验发现、
正式固定案例、对照白板或平台评分。

它演示本 Skill 的核心新场景：把一份已按普通模板生成的起始演示，**重新套进目标机构模板**，
并核对母版/版式/主题继承、字号阶梯、图表等比与批量一致性。`deck-model.json` 是迁移后的
页面模型，`template_path:null` 表示由运行时注入真实目标模板路径。

文件：

- `source.md`：合成输入，明示问题、方法、表格数据、结论边界；
- `deck-model.json`：迁移后的五页模型，逐页主张、证据、原生表格、非重复讲稿。

最小执行（在 Skill 安装到 `/skills/weekly-skill` 后）：

```bash
export SKILL=/skills/weekly-skill
export PYTHONUTF8=1
python "$SKILL/scripts/check_deck.py" "$SKILL/examples/synthetic-migration/deck-model.json" \
  --out /app/work/example-check.json
python "$SKILL/scripts/make_deck.py" "$SKILL/examples/synthetic-migration/deck-model.json" \
  --out /app/work/example.pptx --report /app/work/example-build.json
python "$SKILL/scripts/verify_deck.py" "$SKILL/examples/synthetic-migration/deck-model.json" \
  /app/work/example.pptx --out /app/work/example-verify.json
```

模板迁移与一致性核验的完整回归由 `scripts/smoke_template.py` 执行：它先合成起始 deck 与目标
机构模板，运行 `extract_deck_content.py` 提取起始内容，再用目标模板重建，最后
`verify_template.py` 逐项核对继承与批量一致性。生成的 PPTX 只在运行时产生，不进入提交包。
