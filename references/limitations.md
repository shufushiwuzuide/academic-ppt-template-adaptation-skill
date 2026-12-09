# 适用范围与限制

## 适用场景

- 把一份已有学术演示迁移/适配到新的 master/layout-based 模板，并保留证据映射；
- 只给论文材料 + 目标模板时，按模板生成可编辑、可核验的学术 PPT；
- 需要整册统一处理字体/字号/颜色、图表等比、页脚/页码/标题位置时；
- 需要证明「模板真的被套用」与「导出一致」的复核场景。

## 不适用场景

- 从零重绘论文图或生产新的科研图像/数据；
- 重写论文或推导新的科学结论；
- 装饰性海报、通用营销幻灯片；
- 超出最小编辑能力的结构重排、动画、视频/OLE、公式排版重做（应诚实标出，不伪造 applied）。

## 依赖与版本

- `python-pptx==1.0.2`（含 Pillow；本 Skill 配套合成样例已验证），
  `lxml`（edit_deck.py 的 C14N 签名比较需要）。
- PDF 文本/渲染：`pdftotext`、`pdftoppm`、`pdfinfo`/PyMuPDF、`pdffonts`（可用时）。
- 真实 Office 导出：LibreOffice headless 或平台提供的等价后端（`SOFFICE_PATH` 可指定）。
- 依赖与工具以 `environment/resources.yaml` 与运行时实际可执行为准；缺什么记什么。

## 失败与不确定处理

- 缺 python-pptx/Office/PDF 工具：返回非零或 `render_status: unavailable`，保留 PPTX 与
  partial 状态，不冒名成功。
- 加密 PDF、扫描件无 OCR、字体缺失、公式为图片、模板无可编辑正文布局、占位符不足、
  页数超限：逐项写入 uncertainty 与 change_records。
- 起始 deck 存在时禁止 make_deck 静默删页；编辑路径原稿从不覆盖，失败操作原子回退。
- 字节级母版/版式/主题一致、字号/溢出估算、图片等比与读回属于**技术检查**，不构成
  科学正确性、同行评审、实测时长/听众效果或官方基线提升的证据。

## 已知边界

- 本机（开发环境）未安装可用 Office/LibreOffice 后端，本地回归只能报告
  `office_render: unavailable_not_tested`；真实 PDF/PNG 验收由平台运行时后端完成。
- 合成示例 `examples/synthetic-*` 仅用于接口与回归，不是官方案例答案、白板或对照结果。
- 官方三案例、三重复的实际表现与质量/效率增益以平台评分为准，不能以文字自述替代。
