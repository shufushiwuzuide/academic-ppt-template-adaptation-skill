---
name: academic-ppt-template-adaptation
description: Adapt academic presentation content into a provided master/layout-based .pptx template with genuine inheritance: identify the template's masters, layouts, placeholders, theme fonts and colors, fill each slide into the correct layout, keep page-level evidence (figure/table/section/page) bound to the source paper, handle missing placeholders, text overflow, font fallback and image distortion with an explainable size/spacing ladder, render real PDF/PNG previews and audit export consistency, and emit a re-runnable evidence map plus a contract-preserving result.json. Use when adapting paper slides to a fixed template or starter deck, or auditing template inheritance and export rendering.
---

# 学术 PPT 模板与格式适配：真实套用母版/版式 + 逐页证据映射 + 可复跑渲染

把「论文 + 模板」重组成**主线成立、每页可讲、每页可回溯、可编辑可复跑**的学术汇报册。
论文是连续叙述，PPT 是页级离散表达；转换不是把段落切成行，而是**结构重写**。本 Skill
对论文内容如何变成可讲、可核验、可编辑的学术 PPT 负责；不负责精读结论生成、科研绘图
美化、学术写作润色。

## 判定做对的三件事（题面原文）

1. **主线与论文自身贡献一致**，而不是按段落顺序搬运——主线页取论文自己的贡献句
   （「本研究提出/构建/验证/旨在/通过…方法…」）；「问题→方法→结果→限制」只是页序的
   **默认骨架**，每页内容必须落到论文自己的句子，页序可依材料与篇幅调整。
2. **每一页内容能回溯到论文的图、表、章节或数据**——`evidence_map.json` 逐页给 `page`
   + `verbatim`（原文短引）+ `ref_id`（图/表编号）。
3. **成品能在指定模板与软件版本中打开、播放、编辑，并由他人按记录复跑**——继承关系、
   哈希、导出件、`version_log` 齐全。

## 提炼流程（演示科学的主体，判分核心在这一部分）

本 Skill 聚焦的明确问题：**把论文/材料真实套进指定母版模板，页内容对得上源论文，导出渲染一致**。
技术文件检查（继承报告、审计项）只证明一致性，不证明演示科学——判分看的是页内容与论文对不对得上、
模板是不是真套了，不是检查项数量。建模前按顺序走完：

1. **读实际材料**：读 `/input` 的文件本身（case.json、task.md、论文 PDF/文本、模板 pptx、起始 deck），
   不按文件名或领域标签假设内容。case.json 的 `materials[]` 若带 `role_hint`（template/start_deck/
   source/figure/table），**按 role_hint 认角色**，不靠文件后缀猜；`scripts/run.py prepare` 已自动提取。
2. **读固定约束与评分证据范围**：从 case 的 `constraints`（或 task）读 `audience`（受众）、
   `time_minutes`/`duration_min`（时间）、`target_slide_count`/`page_limit`（页数）、
   `font_size_floor_pt`（字号下限）、`caption_numbering`（图注编号策略），缺一个都要在
   `uncertainty` 说明，不猜；同时读 case/task 里**评分所需的证据范围**（评分会核对的页/图/数字/章节——
   字段名可能是 `evidence_scope`/`score_scope`/`review_scope`/`evaluation` 等，或 task 里直接写明
   「核对结果页 MAE、图1 图号」），交付必须逐条覆盖这些核对点，哪条没覆盖就在 `uncertainty` 说明。
3. **提取主线四要素**（题面第一步）：研究问题（摘要/引言）、方法（方法段贡献句）、
   结果（结果段实证句，逐字保留数字/单位/±误差/%/n）、限制（讨论/结论自述局限）。
4. **设计页结构**：一页一句主张（≤22 中文字/≤15 英文词），页序按「题目→问题→方法→结果→限制→结论」
   压缩到 `target_slide_count`/`page_limit`；每页 title 是主张的缩写，不是栏目名。页数不足时
   **合并相邻旧页**（每页各自保留源页引文与真实图片，不拼成无来源的堆料）；页数有余时用**未用的
   原文贡献句**扩展，不复制页面凑数；实在无法扩展就保留缺口并记 `uncertainty`，不凑页。
5. **图表引用**：每页挂 `ref_id`（fig/tab 编号），图号取论文题注，正文引用与图号一致；
   图按容器 `contain` 等比缩放，不拉伸不变形。
6. **讲解顺序与讲稿**：备注四段（opening_transition/key_emphasis/methodology_or_data_context/qa_backup）
   + `target_seconds`，全册配速与 `duration_min` 匹配（±20%），备注不复述页面文字。
7. **模板真实套用**：读母版/版式/占位符，`add_slide(layout)` 写占位符；手工排版型走 stencil
   克隆形状树只换文字；保留主题字体色，占位符缺失写 `uncertainty` 不假装套上。
8. **版式约束**：固定版心内定位，标题 ≥22pt、正文 ≥16pt；溢出先压缩要点、删次要要点，
   绝不把字号压到不可读。
9. **导出渲染**：office-renderer 导 PDF → 逐页 PNG；PDF 页数读回须等于 PPTX 页数；
   渲染器不可用保留 PPTX 标 `partial`，绝不伪造 PDF/PNG。
10. **证据映射**：每页 `evidence[]` 落到 `evidence_map.json`（ref_id/page/verbatim/support），
    关键图面可核验，异常进 `uncertainty`。
11. **主观判断四件套 = 页级金标准**：每个主观判断写参考答案（= 每页 `claim`/`title`）、
    来源定位（`evidence.ref_id`/`page`/`verbatim`）、可接受范围（每页 `acceptable_range`，content 页必填，
    如「图号对不上可写占位」）、不确定性（`uncertainty`）；四件一起落进 `slide_plan.json` 并镜像到
    `result.json.page_gold_standard`，构成可复核的页级金标准；多种读法不自行选定一种。

## 执行流程（单入口，三步）

**第 0 步永远先做**：读 `environment/resources.yaml`，确认平台实际提供哪些工具。
本 Skill 的 `scripts/toolchain.py` 会自动读这张表并按
`pdf-text-tool → pdftotext → PyMuPDF/pypdf`、`office-renderer → soffice → PowerPoint COM`、
`pdf-render-tool → pdftoppm → PyMuPDF`、`ocr-tool → tesseract` 的顺序探测，
把**实际用了哪一个**写进 `toolchain_report.json` 与 `result.json.toolchain`；
某个 job 没有后端时写进 `uncertainty`，**不假装工具存在**。

```bash
export SKILL=/skills/weekly-skill; export PYTHONUTF8=1
python -m pip install -r "$SKILL/requirements.txt"   # python-pptx Pillow pypdf；缺依赖先装
# 1) 保底脚手架 + 环境探测（先跑，越早越好）
python "$SKILL/scripts/run.py" prepare --case /input/case.json --out /app/output
# 2) 读材料、作者 slide_plan.json（智能部分，见下方规则），再校验
python "$SKILL/scripts/plan_check.py" /app/work/slide_plan.json --paper-text /app/work/ingest/paper_text.json
# 3) 一次跑完：建 PPTX → 渲染 → 审计 → 组装 result.json
python "$SKILL/scripts/run.py" build --case /input/case.json --out /app/output \
  --plan /app/work/slide_plan.json --paper /input/<论文> --template /input/<模板.pptx>
```

`run.py build` 内部按序：`template_inspect` → `plan_check` → `verify_evidence`（逐条核对
引用页码存在、原文短引确实在论文文本中出现，warn 不阻断）→ `build_deck` →
`verify_deck`（把建好的 PPTX **读回来**逐页核对 title/claim/bullets/备注/逐字数字确实落地，
与 slide_plan 一致）→ `audit_render` → `pack_result`。改 `slide_plan.json` 后**重跑同一条
命令**即可，不要手动改 PPTX/result 造成失同步。每条命令前先确认输入文件存在；跑完必须读
`version_log.json` 的 `status` 与 `deviation_report.md`，不能只凭「生成了 pptx」判定成功。

**起始 deck 编辑/适配**（case 里给的是要改的现成 deck，不是空白模板）时用 edit 模式：

```bash
python "$SKILL/scripts/run.py" edit --start /input/starting.pptx \
  --plan /app/work/edits.json --out /app/output
```

`edits.json` 的 `ops[]` 支持 `retitle`/`set_points`/`set_notes`/`add_picture`/
`replace_image`/`add_evidence_footer`/`delete_slide`，每步记 `{before, after, reason}`，
master/layout 不动，原 deck 先做 SHA-256 备份、绝不覆盖；改完自动重渲染。

**跨模板迁移**（case 同时给起始 deck 和目标模板，要把现有 deck 的内容**迁进新模板**）时，
区别于上面的「同模板定点编辑」：

```bash
# 1) 抽出起始 deck 每页 title/body/图/备注 → start_deck_content.json
python "$SKILL/scripts/run.py" extract-start --start /input/starting.pptx --out /app/output
# 2) Agent 据此写 slide_plan.json（每页补 claim/evidence/acceptable_range，证据回指原论文/材料）
# 3) 用新模板的母版/版式重建（= 真实套用新模板）
python "$SKILL/scripts/run.py" build --case /input/case.json --out /app/output \
  --plan /app/work/slide_plan.json --template /input/template.pptx
```

## 不可退让的规则

### A. 主线与页级主张（四条硬规则）

1. **一页一句主张**：每页 `claim` 只能是一个完整句（≤22 个中文字 / ≤15 个英文词），
   标题就是这句主张的缩写，**禁止**「Results」「实验结果」这类流程性标题。中文无空格，
   切句要按标点（「…问题。我们提出…」必须切成两句）；`plan_check` 用
   `claim_single_sentence` 逐页拒绝多句拼接。
2. **主线页覆盖四要素并锚定原文**：研究问题（摘要/引言）、方法（方法段贡献句，取
   「提出/构建/验证/旨在/通过…方法」）、结果（结果段实证句，逐字保留数字/单位/±/%/n）、
   限制（讨论/结论自述局限）四要素缺哪类就跳哪类，但每要素的 `claim` 必须保留原文
   `locator`；带「研究表明/[数字]角标/注册号/伦理」的句子不是本文贡献。
   跨页 `claims_not_duplicated` 拒绝主线页/问题页/结论页复读同一句。
3. **结论页引用论文自己的小结/结论**：章节识别覆盖「结论/小结/总结与展望」；无独立小结
   才回退讨论末段。讨论中转述他人结果的「研究表明…[83]」降权，不得冒充本文结论。
4. **备注不与页面文字重复**：备注只写四段——`opening_transition`（承上启下）/
   `key_emphasis`（口头强调，短语非整句）/`methodology_or_data_context`（讲述提示）/
   `qa_backup`（被问到时的补充证据），加 `target_seconds` 与 `closing_bridge`。
   把页面 claim 原样塞进备注 = 直接判失败（`notes_no_verbatim_page_text`）。

### B. 证据与图表（防张冠李戴）

每页 `evidence[]` 每条必填（对齐官方 `source-bound-academic-presentation/1.0`，评分器会在**备注里逐字核对**这三件）：

- `source`：源文件名（如 `paper.pdf`，与 `/input` 材料一致）；
- `locator`：章节/段落定位（如 `Introduction, final paragraph`，从论文结构提取）；
- `quote`：该页主张对应的原文句子（逐字，自动核对用）；
- `ref_id`：`evidence_catalog.json` 里存在的图/表编号（如 `fig3`/`tab1`，图表引用用）；
- `page`：论文页码（可选补充）；
- `support`：`direct`（直接支撑）| `bounded_synthesis`（有界综合）| `inference`（推断）| `context`；
- `source_attribution`：`this_paper`（本文）| `prior_work`（前人）| `mixed_comparison`（混合对照）；
- `content_nature`：`empirical_data`（实验数据）| `schematic_illustration`（示意图）| `theoretical_derivation` | `protocol_setup` | `limitation_scope`。

`source`/`locator`/`quote` 三件**必须写进该页 speaker notes**（`build_deck` 自动生成 Sources 块），
否则评分器的 `notes_quote_source_locator` 检查无法从成品备注里核对来源。

**严禁**把示意图当实验数据、把前人结果当本文结果；数字、±误差、%、单位、样本量 `n`、
实验条件必须逐字保留。图号取论文题注编号，正文引用与图号一致（`plan_check` 用
`figure_ref` 校验）。缺图时生成明确标注的占位并写入 `deviation`，绝不静默丢图或拉伸。

### C. 模板分两类，套法不同（关键）

`template_inspect.py` 输出 `template_profile.json`，判定：

- **骨架型**（颜色/字体/背景在母版/版式上）：删示例页，`add_slide(layout)` 按版式新建，
  优先写占位符。
- **手工排版型**（校徽/吉祥物/色块/装饰线/校训画在具体页上，母版只有空占位符）：
  **整包删页会让成品退化成白纸**，必须走 `stencil`（克隆模板自带页的形状树，只替换文字，
  保留全部装饰）。含图页同样套版：把正文框按 44%:56% 切成文字列+图区，图放右侧
  `contain` 等比缩放，图下方补图注（图N+原题名+原文第N页）。

`inheritance_report.json` 每页记录 `layout`/`master` 关系；套版页 `stencil.template_visual_preserved`
必须为 true，否则属交付失败，不得上报「生成成功」。认不出模具页时兜底：首页当封面、
文字形状最多的一页当正文，避免整套白纸。

### D. 真实渲染与逐项审计

`audit_render.py` 用 **office-renderer**（`soffice --headless --convert-to pdf`）把
`deck.pptx` 导出 `deck.pdf`，再用 `pdftoppm -png -r 120`（或 pdf-render-tool、PyMuPDF）出逐页
`render/slide-*.png`。**渲染工具不可用时保留 PPTX 并诚实标 `partial`，绝不伪造 PDF/PNG**
或声称渲染一致。PDF 页数从产出的 PDF 里**读回**，必须等于 PPTX 页数。

审计 16 项，逐项写进 `audit_report.json`：页数预算、页数与计划一致、模板版式继承、母版保留、
形状不出画布、标题不与正文重叠、密度可读（单页要点 ≤6、单条 ≤90 字、标题 ≤70 字）、
证据保真（`verify_evidence` + `verify_deck` 读回）、备注不复述页面、真实 PDF、逐页 PNG、
PDF 页数一致、导出字体替换（PDF 嵌入字体 vs PPTX 声明字体）、导出图片丢失（PDF 图数 vs
PPTX 图数）、导出备注完整（备注页数 = 页数）。`fail` 回 `slide_plan.json` 修后重跑；
`warn` 写进 `uncertainty`。
**技术文件检查通过不等于汇报科学质量**——最终正确性由评审对照论文判断。

## result.json 契约

`pack_result.py` 保证 `/app/output/result.json` 含：`case_id`（来自 case.json，取不到就
`null` 并记理由）+ **原 `output_contract` 原样快照**（键、嵌套形状、值都不动，放到
`result.output_contract`，另附 `contract_path_map` 叶子→产物映射；原合同可能嵌套
`identification/delivery/evidence/open_items/runtime`，不能扁平化或改名）+ 诚实 `status`
（`completed`/`completed_with_review`/`partial`/`failed`）+ `sources`（论文/模板/case.json 路径
与 SHA-256）+ `page_gold_standard`（页级金标准：每页 claim/evidence/acceptable_range/uncertainty）
+ `uncertainty`（每项带 `category`，按「材料缺失 `material_missing`／无法判断 `cannot_judge`／
运行失败 `run_failed`」三类分别说明）+ `change_records`。可编辑 PPTX、PDF、逐页 PNG、
`evidence_map.json`、`inheritance_report.json`、`audit_report.json`、`build_report.json`、
`version_log.json`、`deviation_report.md` 都落到 `/app/output/`。

## 异常与诚实原则

- 加密 PDF：试空口令；锁死则读 sidecar/摘要，不伪造内容，记 `uncertainty`。
- 扫描/低文本 PDF：用渲染页 PNG 视觉阅读，转录不确定则标注；不含 OCR 时判
  `scanned_pdf_likely`，仍交付可编辑文件但状态 `completed_with_review`，不把残缺冒充 `completed`。
- 公式为图片：≥220 DPI 裁切或谨慎转写并说明变量与单位。
- 占位符不足/字体缺失/页溢出：用 `safe_content_box` 细分、`fc-list` 字体回退、要点压缩进
  `qa_backup`；压不下就删次要要点并记 `body_items_dropped`，**绝不把字号压到不可读**。
- 字号阶梯：正文 ≥16pt、标题 ≥22pt；中文断行标 `lang="zh-CN"` 并 `word_wrap=True`，
  避免「（」结尾、「、」开头的行。
- 渲染器不可用：保留 PPTX，`status=partial`，写 `uncertainty`，**绝不伪造 PDF/PNG**。
  已知两点（实测）：LibreOffice 安装路径过长会让 `--convert-to pdf` 静默失败，放短路径重试；
  `soffice.exe` 挂起时改用同目录 `soffice.bin` 并传 `-env:UserInstallation=file:///<短路径>/profile`；
  Windows Office 缺 `MSO.DLL` 时 COM 必报 `CO_E_SERVER_EXEC_FAILURE`，不要反复重试。
- 任一步失败：保留已完成产物，`version_log.status=failed` 并记失败步骤，不假装完成。

## 预算纪律

单案例 64 请求 / 900s / 16384 tokens。**第 1 步先跑 prepare 落保底 result.json**；第 2 步
在 ~15–20 回合内完成 v1 版 `slide_plan.json` 并 build；再跑一次定向 v2 修审计 warn。
把已完成的产物先保存，余下写清限制。

## 资源索引

- `references/storyline.md`：主线弧、断言—证据规则、贡献句判定、证据分类
- `references/template.md`：骨架/手工模板判定、套版 stencil、安全区、字号阶梯、CJK 字体
- `references/notes.md`：五段备注 schema、反重复阈值、时长配速
- `references/contract.md`：result.json 契约、16 项审计门、异常分类
- `config/layout_rules.json`：字号阶梯、安全区、页脚、页型映射
- `config/font_pairs.json`：中英字体对与测量回退
- `examples/README.md`：合成演示（明确标注非官方案例）
- `requirements.txt`：python-pptx、Pillow、pypdf
