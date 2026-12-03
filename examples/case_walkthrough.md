# 端到端自测案例实录（示例，非正式案例结果）

> 本文是开发侧的**自测实录**，输入为公开论文 Vaswani et al. 2017
> 《Attention Is All You Need》（arXiv:1706.03762v7，15 页）与一份真实
> PowerPoint 模板（11 版式，含 10 页既有幻灯片，用于验证模板保真）。
> 所有数字为本次自测真实观察值；与平台正式案例无关，不冒充评测结果。

## 流程与观察值

| 步骤 | 命令（摘要） | 真实观察 |
|---|---|---|
| 提取 | `pdf_extract.py paper.pdf --out work/extract` | `pages=15 text_layer=True captions=9 images=6 previews=6`；captions 覆盖 Figure 1–5、Table 1–4，页码与原文一致 |
| 定位 | 读 `digest.md` + `captions.json` | 章节索引正确给出 1 Introduction(p2)、3 Model Architecture(p2)、6 Results(p8)、7 Conclusion(p10) |
| 计划 | 编写 `page_plan.json`（5 页） | 主线：问题→方法→结果→结论与限制；S03 挂 `images/p03-001.png`（Figure 1 架构图，1520×2239） |
| 构建 | `pptx_build.py --template tpl.pptx` | 15 页（模板既有 10 页 + 新增 5 页），5 页备注；模板母版/版式/主题逐字节未动 |
| 核验 | `deck_check.py` | 0 errors；证据闭合通过（Figure 1/Table 1/2/4 均在题注清单） |
| 交叉验证 | python-pptx 打开成品 | 页数/标题/要点/挂图/备注全部可读，既有 10 页内容无变化 |
| 门禁有效性 | 故意把 brief 页数上限设为 12 | 正确拦截：`slide_limit: 成品 15 页 > 上限 12` |

## 关键决策示例

1. **挂图选择**：论文 Figure 1 为矢量图，但 `pdfimages` 成功提取到
   嵌入位图（p03-001.png）；若提取为空，按计划改用整页预览裁剪，
   并在图注注明来源页。
2. **数值保真**：S04 的 "28.4 BLEU""超最优 2.0""41.8 BLEU" 逐字取自
   Table 2 题注与正文，`quote` 字段通过全文检索核验。
3. **示意图标注**：Figure 1 的 evidence `note` 标 `示意图`——只用于
   方法讲解，其中的数值不作为实验证据引用。
4. **模板既有页处理**：本自测用 new 模式追加是为了验证保真比对；
   真实任务中模板若自带占位页，应按 SKILL.md 第 0 步用 edit 模式
   replace/drop。

## 复跑方式

自测产物不进提交包；任何人可用一篇公开论文与任意模板按
examples/minimal_example.md 的 5 步复跑同一管线，并用
`scripts/selfcheck.py`（18 用例）验证脚本行为一致。
