# 模板与格式适配规则

本文档补充 `SKILL.md` 的细则：页模型 schema、版式规则资产、校验错误码与模板读回检查项。
脚本是这些规则的唯一可执行实现；本文只作字段与语义索引。

## 页模型 schema（source-bound-academic-presentation/1.0）

顶层：

| 字段 | 含义 |
|---|---|
| `schema` | 固定 `source-bound-academic-presentation/1.0` |
| `title` / `audience` / `duration_minutes` | 汇报标题、听众、时长（来自 case） |
| `paper_citation` / `paper_citation_evidence` | 材料引文及其 quote/locator/source |
| `template_path` | 目标模板；为 null 时用默认/运行时发现模板 |
| `base_deck_path` | 可选；起始 deck（走编辑路径时） |
| `constraints.max_slides` | 页数上限 |
| `slides[]` | 页模型 |

每页 `slides[]`：

| 字段 | 含义 |
|---|---|
| `id` | 稳定页 id，如 `s01` |
| `role` | title/problem/method/results/conclusion/limitations（或备份） |
| `template_layout` | 目标 layout 的真实索引或名称 |
| `title` / `claim` | 节页名与唯一主主张；claim 不得重复 title |
| `evidence_id` / `claim_evidence` | 主主张的证据 id 与 `{quote, locator, source}` |
| `acceptable_range` | 该页主观判断的可接受范围（content 页必填），如「图号对不上可写占位」；多种读法不自行选定一种 |
| `claims[]` | 0–4 条支撑主张；qualitative 写 `text`，quantitative 写 `label/value/display/unit`，均含 `evidence` 与可选 `asset_refs` |
| `assets[]` | 1–2 个同页图；`id/source_pdf|path/page/crop/kind/evidence` |
| `table` | 可选原生表格；`columns` 1–4 列、`rows` 1–6 行，每行 `eid/cells/evidence` |
| `notes` | `transition/emphasis/backup/limits`，不得复述页面整句 |

关键约束：主主张数字必须出现在其 source quote；定量 claim 的 `display` 必须与 `value`
一致且逐字出现在该条 quote；表格数值同理。资产图必须被同页至少一条 claim 的 `asset_refs`
引用。roles 需覆盖 title/problem/method/results/conclusion，且要有独立 limitations 页或
有来源的 `notes.limits`。

`result.json.uncertainty` 每项带 `category`，按题面三类**分别**说明：`material_missing`
（材料缺失）/ `cannot_judge`（无法判断）/ `run_failed`（运行失败）；同一问题不得混为一条
笼统的"不确定"。

## 版式规则资产

`assets/layout-policy.json`（version 1.0）字段与语义同
`scripts/template_lib.py` 的 `DEFAULT_POLICY`：`font_ladder_pt`、`hard_min_body_pt=14`、
`hard_min_caption_pt=10`、`title_max_lines=2`、`spacing_pt`、`contrast_min_ratio=4.5`、
`figure_min_short_side_pt=144`、`width_model`、`font_pairing`。

宽度模型与 `make_deck.required_lines` 完全一致：CJK/宽字符计 2 单位、ASCII 大写 0.94、
其他 1；每行容量 `int(width_pt/font_size_pt*1.75)`（`width_pt` 先减 14pt 边距，下限 20pt，
容量下限 8）。`verify_template.py` 复用同一估算，保证校验不会与生成器分歧。

## 画前校验错误码（check_deck.py / deck_lib.py）

结构类：`model_not_object`、`title_missing`、`slides_missing`、`slide_id_missing`、
`page_claim_missing`、`claim_repeats_title`、`core_role_missing`、`limitations_missing`、
`page_limit_exceeded`。

证据类：`evidence_quote_missing`、`evidence_locator_missing`、`evidence_source_missing`、
`primary_evidence_id_missing`、`duplicate_eid`、`primary_number_not_in_source`、
`numeric_not_verbatim`、`numeric_display_mismatch`、`table_number_not_verbatim`、
`dangling_asset_reference`、`asset_not_cited`、`asset_path_missing`、`schematic_not_data`。

讲稿/密度类：`speaker_notes_empty`、`notes_repeat_slide`、`notes_backup_repeats_page`、
`message_too_dense`、`bullet_length`、`dense_table_cell`。

模板类：`template_missing`、`base_deck_missing`。出现错误先修模型，不要删检查项凑过。

## 模板读回检查项（verify_template.py）

- `template_parts_identical`：master/layout/theme/notesMaster 与目标模板字节一致；
- `sNN_layout_from_template`：每页 layout part 属于目标模板；
- `sNN_title_fits`：标题估算行数不超过 `title_max_lines`；
- `sNN_font_floor`：正文占位符最小 run 不小于 `hard_min_body_pt`；
- `sNN_picture_*_aspect`：图片放置宽高比与源像素比一致（容差 3%）；
- `batch_footer_present` / `batch_footer_rect_uniform`：正文页来源页脚齐备且几何一致；
- `batch_title_rect_uniform`：正文页标题位置一致（封面除外）；
- `theme_scheme_present`：主题色方案已提取。

技术检查不认证科学正确性、同行评审或跨机器视觉验收；官方三案例结果与对照以平台为准。
