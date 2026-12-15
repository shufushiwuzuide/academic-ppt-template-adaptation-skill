---
name: template-format-adaptation
description: Migrate or adapt an existing academic slide deck into a real master/layout-based PowerPoint template, preserving genuine master/layout/theme inheritance, enforcing an explicit font/spacing/contrast ladder, keeping figure aspect ratios and numbering, checking batch consistency across slides, and producing editable PPTX plus real PDF/PNG export checks. Use when asked to re-theme, migrate or re-layout an academic presentation, apply a template to slides, fix overflow/font/color/figure problems across a whole deck, or verify that a template was really applied. Requires source reading and native Office outputs, not decorative slide generation or from-scratch scientific figure creation.
---

# 学术 PPT 模板与格式适配

本 Skill 负责把**已有学术演示或研究材料 → 真正套用目标模板的可编辑演示**，聚焦
模板套用、版式约束、字体颜色、图表适配与批量一致性，并保留每页的证据/来源定位。
它不负责从数据推导新科学结论、重写论文或重新绘制论文图；原图作为等比可替换对象保留，
不代表图中每个科研图形元素都被重建为独立 Office 图层。

最邻近的非触发请求：只做无演示文件的科研绘图、装饰性海报、通用营销幻灯片，或只生成
论文正文——这些不应把本 Skill 的可溯源模板流程当作替代。

运行位置：`/input/case.json` 与 task.md 是实际输入；工作目录 `/app/work`；最终源文件、
预览和结构化结果在 `/app/output`。平台将本 Skill 安装到 `/skills/weekly-skill`。
单案例预算 64 requests / 900 s / 16384 tokens。尽早写保底 `result.json`，不要把预制的
正式案例内容或结论放进资源。

```bash
export SKILL=/skills/weekly-skill
export PYTHONUTF8=1
mkdir -p /app/work /app/output
find /input -maxdepth 3 -type f -print
cat environment/resources.yaml
```

## 1. 读取真实任务与材料，分辨三类对象

先读 case、task.md、`environment/resources.yaml` 和所有原始文件。必须区分：

- **源论文／研究材料**：内容事实的唯一来源；
- **起始演示（starting deck）**：已有页、图形、备注与关系，不能当作空白模板删除；
- **目标模板（target template）**：母版、layout、主题字体/主题色、版式、页脚规则。

多个 PPTX/图片同时存在时，按任务说明与文件实际内容辨别角色，不从文件名猜。
本课题的核心场景是「把已有 deck 迁移/适配到新模板」；若 case 只给论文+模板而没有
起始 deck，则按模板直接生成。渲染/Office 后端以 resources.yaml 与运行时**实际可执行**
工具为准。

```bash
python "$SKILL/scripts/init_result.py" --case /input/case.json --work /app/work --output /app/output
python "$SKILL/scripts/parse_sources.py" --input /input --out /app/work/sources/inventory.json
```

`init_result.py` 镜像 case 原始 `output_contract`，不以后来的默认键替换原契约；只认可
实际 `case_id/caseId/id/caseID`（含 `case` 对象内字段），缺失则 `case_id:null` 并写理由。
模板与起始 deck 的原路径与哈希另行登记。材料提取是定位帮助，不是自动科研判断。

## 2. 盘点目标模板与起始 deck

```bash
python "$SKILL/scripts/inspect_template.py" "$TARGET_TEMPLATE" --out /app/work/template-inventory.json
python "$SKILL/scripts/extract_deck_content.py" "$STARTING_DECK" --out /app/work/starting-deck.json \
  --asset-dir /app/work/deck-images
```

`inspect_template.py` 输出：母版/layout 数量、每版式的占位符类型与矩形、画布尺寸、
主题字体声明与**主题色方案**（dk1/lt1/dk2/lt2/accent1-6/hlink/folHlink）、起始页清单。
`extract_deck_content.py` 输出起始 deck 的逐页结构：layout 名称与 relId、形状（文字、
几何、表格）、备注与主题；加 `--asset-dir` 时把嵌入图片 blob **原样写出**并在每条形状的
`image.path` 登记（sha256 不变），供迁移时重新放置，不丢图。两个脚本只读，绝不改写源文件。

依赖 `python-pptx==1.0.2`（含 Pillow，本 Skill 配套合成样例已验证）。平台未预装且允许时
`python -m pip install python-pptx==1.0.2`。**缺失依赖、加密 PDF、字体缺失、模板无可编辑
正文布局、占位符不足、公式为图片、页数超限，均明确记录，不得生成无依据的完成结论。**

## 3. 版式规则：显式、可解释、有下限

`assets/layout-policy.json` 是版本化规则（字号阶梯、间距、对比度、宽度模型、字体配对）。
Agent 可按机构模板**收紧**具体字号/间距，但不得降低 `hard_min_*` 下限。关键规则：

- 字号阶梯：封面 32 / 标题 28 / 节 24 / 正文 18 / 要点 16 / 表格与图注 12 / 页脚 10（pt）；
  正文下限 14pt，图注下限 10pt，不得靠自动缩小把溢出硬塞进去。
- 标题最多 2 行；正文按 `make_deck.required_lines` 的同一宽度模型保守估算行数。
- 中英文：继承主题 major/minor 的 latin 与 east-asian 字体；缺字必须记入导出报告，
  不得静默重排。正文/标题文字与底色对比度不低于 4.5:1（`template_lib.contrast_ratio`）。
- 图表：按容器等比缩放/裁切，不得拉伸变形；保留坐标轴与图例可读（短边 ≥144pt，回读时
  不达标记 warning 而非放大硬塞）；图号与正文引用、图注一一对应。
- 批量一致性：整册正文页的标题位置、来源页脚几何、页码位置、留白与字号层级统一。

详细字段与检查项见 [references/template-format-rules.md](references/template-format-rules.md)。

## 4. 先重组主线，再逐页映射到目标版式

按问题—方法—核心结果—结论与限制组织，不照论文目录机械切块。每页一个来源支持的主要
主张，选择听众听懂该结论所需证据；支撑细节放 backup 页，受页数上限约束。通常至少含
title、problem、method、results、conclusion；limits 可独立页或写入 `notes.limits`。

对每个起始 deck 页面决定去向：**保留并 re-type 到目标 layout、合并、拆页、或按任务
删除（删除必须显式记录理由）**。每页写 `template_layout`（inspect 返回的真实索引或名称），
并把数字/单位/图号/表格行逐条绑定源 quote 与 locator。Schema 与页级 JSON 见
[references/template-format-rules.md](references/template-format-rules.md)。

生成 `/app/work/deck-model.json` 后先校验：

```bash
python "$SKILL/scripts/check_deck.py" /app/work/deck-model.json --out /app/work/model-check.json
```

`dangling_asset_reference`、`numeric_not_verbatim`、`table_number_not_verbatim`、
`template_missing` 等错误先修模型的源判断与页结构。pass 仅表示输入契约通过，不等于论文
提取已经科学复核。

## 5. 抽取真实图表，不从图片造数

asset 绑定真实 PDF 页号与归一化 crop，或真实提供的 PNG/JPEG；保留页号、crop、源 PDF 哈希、
PNG 哈希与尺寸。示意机画标 `kind:"schematic"` 并注明非实验数据。每条 supporting claim 用
`asset_refs` 显式链接同页图。

迁移/适配场景里，起始 deck 已嵌入的图片直接用 `starting-deck.json` 中对应形状的
`image.path` 作 asset 的 `path`（不填 source_pdf/crop）；`extract_asset.py` 原样保留并
核对 sha256，再由 `make_deck` 重新放置，不因「换模板」丢原图。

```bash
python "$SKILL/scripts/extract_asset.py" /app/work/deck-model.json \
  --work /app/work/assets --out /app/work/deck-model-with-assets.json \
  --manifest /app/work/assets/manifest.json --dpi 240
```

## 6. 在不改动母版的前提下生成/迁移 PPTX

```bash
python "$SKILL/scripts/make_deck.py" /app/work/deck-model-with-assets.json \
  --out /app/output/presentation.pptx \
  --report /app/work/build.json \
  --layout-preview /app/work/layout-preview.svg
```

`template_path` 指向目标模板时，生成器以模板为基底新增 slide，保留 master/layout/theme/
notesMaster 原字节；仅允许新增 notesMaster 及其独立 theme 引用（PowerPoint 备注所需），
写入报告，其他部件变化一律拒绝。标题/正文只读继承 layout/master 字号，正文按 18pt 阶梯
（≥ hard_min 14pt）、标题按 28pt 阶梯；禁用文本框自动缩小，溢出即要求精简/拆页。
`layout-preview.svg` 只是布局示意，不是 Office 导出。**模板已有起始 slide 时不允许
make_deck 静默删掉；走编辑路径。**

## 7. 独立回读：模板继承 + 版式一致性 + 实际导出

```bash
python "$SKILL/scripts/verify_deck.py" /app/work/deck-model-with-assets.json \
  /app/output/presentation.pptx --out /app/output/verification.json
python "$SKILL/scripts/verify_template.py" --template "$TARGET_TEMPLATE" \
  --deck /app/output/presentation.pptx --model /app/work/deck-model-with-assets.json \
  --policy "$SKILL/assets/layout-policy.json" --out /app/output/template-verification.json
python "$SKILL/scripts/render_office.py" /app/output/presentation.pptx \
  --model /app/work/deck-model-with-assets.json \
  --outdir /app/output/rendered --report /app/output/office-render.json
```

`verify_deck.py` 重新打开真实 PPTX 读标题、主张、数值、表格、图片哈希与宽高比、notes。
`verify_template.py` 额外核对：master/layout/theme/notesMaster 与模板**字节一致**、每页
layout 来自模板、正文字号不低于下限、标题不溢出、图片未拉伸、来源页脚/标题位置批量一致。
`render_office.py` 用真实后端导出 PDF 与逐页 PNG，记录版本、页数、pdf 文本可检索性与
`pdffonts`（可用时）字体嵌入；缺后端返回 2，SVG 不冒充渲染。打开 PNG 至少逐页检查长标题、
主要结果页、最密图注页与含中文/公式的页面；问题修复后完整重跑。技术检查通过不证明
页面主张或证据选择科学上正确。

## 8. 导出证据与结构化结果

```bash
python "$SKILL/scripts/export_evidence.py" /app/work/deck-model-with-assets.json --outdir /app/output
python "$SKILL/scripts/check_result.py" --case /input/case.json --result /app/output/result.json
```

最终交付真实源 `.pptx`、`rendered/` 下实际 PDF/逐页 PNG、`presentation_model.json`、
`evidence-map.{json,md}`、`speaker-notes.md`、`verification.json`、`template-verification.json`、
`office-render.json` 与 `result.json`。模板、依赖、后端、字体、源版本、变更与未执行检查
分别记录。`result.json` 含 `case_id`、真实状态、全套原 `output_contract` 字段加
sources/uncertainty/change_records；`completed` 要有相应产物与验证支持，材料缺失/流程故障/
导出未完成分列 partial 或失败状态，不用保守声明冒充已交付。

`uncertainty` 每条必须带 `category`，按题面三类**分别**说明，不得混为一条笼统的「不确定」：

| category | 适用 |
|-|-|
| `material_missing` | 输入 case/材料/模板/起始 deck 缺失或不可读（`init_result.py` 已自动填入 case 不可读与无 case_id） |
| `cannot_judge` | 模板缺版式、占位符不足、字体缺失、公式为图片、图表源失效等可降级但无法完全判定，或科学判断暂无法确认 |
| `run_failed` | 依赖缺失、脚本报错、Office 导出失败、渲染后端缺失导致对应产物未产出 |

`init_result.py` 只负责 `material_missing` 的保底；`cannot_judge` 与 `run_failed` 由各步按
真实运行结果追加到 `result.json` 的 `uncertainty`：脚本报错/依赖缺失/Office 导出失败写
`run_failed`；模板缺版式/占位符不足/字体缺失/公式为图片等可降级问题写 `cannot_judge`。
不因保守声明把失败写成「已完成」。

## 可接受范围与金标准（对应题面「参考答案/可接受范围/不确定性」与「金标准/日志/版本记录」）

- **主观判断的可接受范围**：标题 ≤2 行、正文 ≥14pt、图注 ≥10pt、对比度 ≥4.5:1、图短边
  ≥144pt；超出即要求精简/拆页，不靠自动缩小硬塞。每一项判断 = 阈值（参考答案）+ 页级
  quote/locator/source（来源定位）+ `uncertainty` 三类（不确定性）。
- **数值/结构/操作的金标准**：数值逐字（`numeric_not_verbatim`，display 必须出现在 source
  quote）、母版/版式/主题字节一致（`template_parts_identical`）、图片等比（容差 3%）、
  页脚/标题几何统一（batch 检查）。每项对应一份可复核日志（各步 report）+ 版本记录
  （`layout-policy.json` version、源版本、`pptx_sha256`、`pdf_byte_sha256`）。

## 修改给定 PPTX

先备份并 inspect，记录 before hash、布局与形状清单。编辑操作写 `ops[]`，原稿从不覆盖；
失败操作原子回退，非目标形状 XML 逐一比较。`retitle`/`set_text`/`set_notes`/`replace_image`/
`set_style`/`add_evidence_footer` 的语义同原生基础层；图片替换核对实际新图字节与宽高比。
超出该最小编辑能力的结构变化诚实标出，不伪造 applied。

```bash
python "$SKILL/scripts/edit_deck.py" /app/work/original-before.pptx /app/work/edits.json \
  --out /app/output/presentation-edited.pptx --report /app/output/edit-report.json
```

## 最小调用示例与边界

`examples/synthetic-migration/` 是显式合成的模板迁移 fixture（source、迁移后 deck model、
说明），`examples/synthetic-interface/` 是原生页级接口 fixture。二者均不是官方案例、白板或
平台得分；其中数值只与各自 source 文件内部绑定。

```bash
python "$SKILL/scripts/check_deck.py" "$SKILL/examples/synthetic-migration/deck-model.json" --out /app/work/ex-check.json
python "$SKILL/scripts/make_deck.py" "$SKILL/examples/synthetic-migration/deck-model.json" --out /app/work/ex.pptx --report /app/work/ex-build.json
python "$SKILL/scripts/smoke_test.py" --work /app/work/smoke-native
python "$SKILL/scripts/smoke_template.py" --work /app/work/smoke-template
```

smoke 测试覆盖：原生生成与重复构建哈希一致、模板部件保留、起始 deck 内容提取、目标模板
迁移、主题色提取、母版/版式继承、字号下限、图片等比、批量一致性，以及篡改版式被检出。
适用范围、依赖与限制见 [references/limitations.md](references/limitations.md)。
