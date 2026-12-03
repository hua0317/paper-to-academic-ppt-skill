# paper-to-academic-ppt — 论文转学术 PPT Skill

把真实科研论文重组为**主线成立、页页有证据、模板不破、可讲可复核**的学术汇报
演示文件。入口为 [SKILL.md](SKILL.md)（含触发条件与运行时约定），方法细则见
[references/](references/)，最小示例见 [examples/minimal_example.md](examples/minimal_example.md)。

## 它解决什么（对应题目指出的真实失败模式）

| 常见失败 | 本 Skill 的机制 |
|---|---|
| 段落直贴、主线丢失 | 页级计划 schema：一页一主张，标题即结论，密度硬约束 |
| 图表编号张冠李戴 | 题注清单驱动：引用必须在 captions.json 中存在（门禁核验） |
| 数值/单位被改写 | 保真红线 + `quote` 逐字片段门禁检索 |
| 示意图当实验数据 | 证据 `note` 分类（示意图/他人结果/补充材料），页面降级使用 |
| 长句溢出、自动缩字 | 占位符继承 + 溢出估计门禁（>110% 报错） |
| 模板被覆盖 | 只追加部件，母版/版式/主题逐字节比对 |
| 备注缺失或复读 | 备注三段式规则 + 相似度 > 0.9 检出 |
| 导出/换机崩版 | 真实渲染 PDF/PNG 预览 + 页数一致性核验 + 字体检查 |

## 依赖与运行条件

- Python 3 标准库；poppler（pdftotext/pdfimages/pdfinfo/pdftoppm）为首选后端，
  缺失时回退 PyMuPDF；渲染用 LibreOffice（soffice headless）。
- 全部离线运行，不联网安装依赖；工具缺失时按 references/exceptions.md 降级并
  如实记录。

## 适用范围与限制

- 适用：单篇论文（或论文+补充材料）→ 限定页数/受众/时长的中文学术汇报；
  支持组织方模板新建与起始 deck 改写两种模式。
- 限制：不做科研绘图美化与图形设计；不生成论文精读结论（主线提取以论文自述
  贡献为准）；扫描件依赖环境 OCR 能力；大图美化排版（多图拼版）从简。
- 维护：修改 `scripts/` 后必须先跑 `python3 scripts/selfcheck.py`
  （20 个回归用例：11 正向 + 9 检出），全绿方可交付。

## 文件清单

```
SKILL.md                     Skill 本体（触发、流水线、异常处理）
README.md                    本说明
GITHUB_URL.txt               作品公开链接（附加分用；第一行仓库链接，
                             第二行注明本题作品入口文件 SKILL.md）
scripts/pdf_extract.py       论文确定性提取（文本/题注/位图/预览）
scripts/pptx_build.py        纯标准库 PPTX 构建/编辑（模板保真）
scripts/pptx_render.py       LibreOffice 渲染 PDF+PNG
scripts/deck_check.py        十项机器门禁
scripts/build_result.py      交付组装 + result.json + 证据映射
scripts/selfcheck.py         回归题集（20 用例）
references/storyline.md      主线提取与页级主张设计
references/evidence_rules.md 证据映射规则
references/layout_rules.md   模板约束与版面适配
references/notes_rules.md    讲解备注规则
references/exceptions.md     异常处理细目
references/result_contract.md result.json 契约
references/evaluation_design.md 增益设计、创新边界与失效模式档案
assets/*.schema.json         page_plan / evidence_map / result 结构
examples/                    最小调用示例、示例 page_plan、示例
                             evidence_map 与端到端自测实录
                             case_walkthrough（均已标明示例）
```
