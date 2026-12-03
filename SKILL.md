---
name: paper-to-academic-ppt
description: 把科研论文/研究材料重组为可讲、可核验、可编辑的学术汇报 PPT 的结构化工作流。当任务要求将论文转成学术幻灯片、组织页级汇报主线、为每页挂接论文图表/章节证据定位、按给定模板（母版/版式）生成可编辑演示文件、改写起始 deck、生成讲解备注、或导出 PDF/PNG 渲染预览并复核版面时使用；典型触发语包括"论文转 PPT"、"学术汇报"、"组会幻灯片"、"把这篇论文做成汇报"、"按模板生成演示"、"保留证据映射"。不负责科研绘图美化、论文精读结论生成与写作润色。
---

# 论文转学术 PPT 工作流（主线重写 + 页级证据 + 模板保真 + 渲染核验）

## 目标

把一篇真实论文从"连续叙述"重写为"页级离散表达"的学术汇报，并保证四个性质：

1. **主线真**：页序按论文自身贡献组织（问题→方法→证据→结论与限制），一页一个主张，不按段落顺序搬运。
2. **页页有证据**：每页主张都挂着论文中的具体图、表、章节或页码，数字、单位、方法名逐字一致，示意图不被当作实验数据。
3. **模板不破**：在模板的母版/版式/占位符规则内排版，不覆盖标题样式、页脚与配色；长文本不溢出。
4. **可讲可复核**：每页有与页面文字不重复的讲解备注；成品可打开、可放映、可逐页编辑，并有真实渲染的 PDF/PNG 预览供复核。

## 快速开始（5 步，先跑通再按后文细则打磨）

```bash
SK=/skills/weekly-skill
# 1. 提取（写 stub result.json 保底）
python3 $SK/scripts/pdf_extract.py /input/<论文>.pdf \
    --out /app/work/extract --output /app/output --case /input/case.json
# 2. 读 extract/digest.md 与 captions.json，按第 2 步规则写
#    /app/work/page_plan.json 与 /app/work/brief.json
# 3. 构建
python3 $SK/scripts/pptx_build.py --plan /app/work/page_plan.json \
    --template /input/<模板>.pptx \
    --out /app/output/deck.pptx --report /app/work/build_log.json
# 4. 渲染 + 门禁（渲染器缺失不影响其余核验）
python3 $SK/scripts/pptx_render.py --deck /app/output/deck.pptx \
    --outdir /app/output/render --report /app/work/render_report.json
python3 $SK/scripts/deck_check.py --deck /app/output/deck.pptx \
    --plan /app/work/page_plan.json \
    --captions /app/work/extract/captions.json \
    --fulltext /app/work/extract/fulltext.md \
    --brief /app/work/brief.json --template /input/<模板>.pptx \
    --render-report /app/work/render_report.json \
    --meta /app/work/extract/meta.json \
    --out /app/work/check_report.json
# 5. 组装（含 output_contract 字段自动填充）
python3 $SK/scripts/build_result.py --case /input/case.json \
    --brief /app/work/brief.json --plan /app/work/page_plan.json \
    --check /app/work/check_report.json \
    --build-log /app/work/build_log.json \
    --render-report /app/work/render_report.json --outdir /app/output \
    --include /app/output/deck.pptx --include /app/output/render \
    --include /app/work/page_plan.json --include /app/work/check_report.json
```

## 运行时约定（Harbor 评测环境）

- 输入：`/input/case.json` 与 `/input/task.md`；论文 PDF、模板、起始 deck 的路径以这两个文件的实际内容为准，**必须读实际文件**，不得凭题名或领域标签臆测内容。
- 工作目录：`/app/work`；最终交付：`/app/output/`，其中必须包含 `result.json`，且带有 `case.json` 中 `output_contract` 声明的全部字段和 `case_id`。
- 预算：约 64 次模型请求、900 秒、单次响应 16384 tokens。**早保存、增量改进**：第 1 步脚本会自动写入 stub `result.json`；此后每完成一步立即落盘，中断也保留部分结果并如实标注 `partial`。参考节奏：第 0–1 步 ≤ 90 秒（脚本为主），第 2 步计划 ≤ 400 秒（模型精读四处关键位置即可，不全文逐字读），第 3–4 步构建+渲染+门禁 ≤ 240 秒，第 5 步组装 ≤ 90 秒，余量用于修复门禁报错后重建。
- 本 Skill 安装于 `/skills/weekly-skill`；下文 `<SKILL_DIR>` 指本文件所在目录。脚本仅依赖 Python 3 标准库与系统 poppler（pdftotext/pdfimages/pdfinfo/pdftoppm）；PyMuPDF、LibreOffice 存在时自动利用，缺失时按"异常处理"降级，**禁止联网安装依赖**。

## 标准流水线

### 第 0 步：读任务，定约束（不用模型生成，只做读取）

1. 读 `/input/task.md`，确定：汇报受众、时长、**页数上限**、模板/起始 deck 要求、`output_contract` 字段、全源与不确定性规则。
2. 读 `/input/case.json`，取 `case_id`、`output_contract`、材料清单，在 `/input` 下定位真实 PDF 与 `.pptx/.potx`。
3. 读 `environment/resources.yaml`（若存在），确认可用的 OCR、office-renderer、font-discovery 等环境工具的确切命令名；渲染器命令也可经环境变量 `OFFICE_RENDERER` 传给 pptx_render.py。
4. 写 `/app/work/brief.json`：

```json
{"case_id": "…", "slide_limit": 12, "audience": "…", "duration_min": 10,
 "mode": "new|edit", "template": "/input/…/template.pptx",
 "start_deck": null, "paper_pdf": "/input/…/paper.pdf",
 "sources": ["…", "…"]}
```

- 任务给的是**起始 deck**（要求改写已有演示）时 `mode=edit`；给的是空白/母版模板时 `mode=new`；两者都给时以 task.md 的明确要求为准。
- 模板/起始 deck **自带占位页**（示例页、"点击添加"页）时：用 edit 模式逐页 `replace`/`drop`，不要让成品里新旧页混杂——第 4 步门禁会核对页数与证据映射，但不会替你删多余旧页。

### 第 1 步：确定性提取（脚本，约 10–30 秒）

```bash
python3 <SKILL_DIR>/scripts/pdf_extract.py /input/…/paper.pdf \
    --out /app/work/extract --output /app/output --case /input/case.json
```

产物：`digest.md`（启发式速览：首页摘要 + 章节索引 + 结论段，**先读它定位**，再按页码回 `fulltext.md` 精读，节省预算）、`fulltext.md`（含 `<!-- pN -->` 页码锚点）、`captions.json`（全部图/表题注及页码）、`images/`（内嵌位图 p{页}-{序号}.png）、`pages/`（整页 PNG 预览）、`meta.json`（加密/文字层标志），并在 `/app/output` 写入 stub `result.json`（预算安全网，绝不覆盖已有结果）。

- **先看 `captions.json` 建立论文图表清单**，再用 `pages/` 预览目视核对每张图的内容与类型（实验数据图 vs 示意图）；纯矢量图的论文 `images/` 可能为空，挂图改用整页预览裁剪区域（见第 2 步）。
- 案例含多份 PDF（主文 + 补充材料）时：每份各跑一次提取到独立子目录（`extract/main`、`extract/supp`），证据 `ref` 用论文真实编号（主文 Figure 2 与补充 Figure S1 不混淆），`note` 标 `补充材料`。

### 第 2 步：主线提取与页级计划（模型的核心工作）

先读 `fulltext.md` 的题目、摘要、引言末段与结论，按 `references/storyline.md` 提取主线，再逐页设计 `/app/work/page_plan.json`（结构见 `<SKILL_DIR>/assets/page_plan.schema.json`）：

```json
{"case_id": "…", "mode": "new",
 "slides": [
  {"id": "S01", "layout": "title", "title": "…", "subtitle": "…",
   "notes": "…", "evidence": []},
  {"id": "S03", "layout": "content", "title": "结果：XX 指标达到 92.3%",
   "bullets": [{"text": "…", "level": 0}],
   "images": [{"file": "/app/work/extract/images/p05-001.png",
               "box": "right", "caption": "Figure 2 …（论文第 5 页）"}],
   "notes": "…",
   "evidence": [{"type": "figure", "ref": "Figure 2", "page": 5,
                 "quote": "Figure 2: Overall architecture."}]}
 ]}
```

**页级设计硬规则**（违反将被第 4 步门禁检出）：

1. 一页一个主张：标题即该页结论句（≤ 30 字），正文 3–5 条短语要点（每条 ≤ 25 字、层级 ≤ 2），长段落一律改写为短语；论文完整题名、作者、单位放标题页副标题或备注。
2. 每页（标题页除外）`evidence` 至少一条：`type ∈ figure|table|section|quote|data`，`ref` 必须是 `captions.json` 中真实存在的编号或正文章节，`page` 必填；关键数字页给 `quote`（原文逐字片段）。
3. 数字、单位、方法名、结论表述与论文逐字一致；区分"本文结果"与"他人结果"（综述引用的数据不得作为本文贡献讲）；示意图只做原理讲解、不当实验证据，并在备注注明。
4. 挂图只用第 1 步真实提取的位图或整页预览；文件不存在宁可不挂并在 `uncertainty` 说明，禁止伪造图像路径。
5. 页数 ≤ `slide_limit`；主线必需页（标题/问题/方法/结果/结论与限制）齐全；结果页数量与论文证据组数匹配，不为凑页数拆细。
6. 备注按 `references/notes_rules.md` 写：过渡句 + 强调点 + 预计提问的补充证据，60–150 字，**不得复读页面文字**。

edit 模式追加规则：逐页给出 `action ∈ replace|keep|drop|new` 与 `target_slide`；保留原 deck 中仍正确的页（keep），不重写全部。

### 第 3 步：构建可编辑 PPTX（脚本，确定性）

```bash
python3 <SKILL_DIR>/scripts/pptx_build.py --plan /app/work/page_plan.json \
    --out /app/output/deck.pptx --report /app/work/build_log.json \
    [--template /input/…/template.pptx] [--deck /input/…/start.pptx]
```

- 纯标准库实现：保留模板全部母版、版式、主题、页脚；新页文字走占位符继承版式位置与字体，图片显式定位等比缩放，备注写入 notesSlide（模板无 notesMaster 时自动补最小母版）。
- 版式选择按 `layout` 提示：`title|content|two_content|section|blank`；版式无标题占位符时自动改显式文本框并记录警告。
- 读 `build_log.json` 的 `warnings`（标题超长、图片缺失、占位符不足等），回到第 2 步修订计划后重建，不要手改 PPTX。

### 第 4 步：真实渲染 + 机器门禁（脚本）

```bash
python3 <SKILL_DIR>/scripts/pptx_render.py --deck /app/output/deck.pptx \
    --outdir /app/output/render --report /app/work/render_report.json

python3 <SKILL_DIR>/scripts/deck_check.py --deck /app/output/deck.pptx \
    --plan /app/work/page_plan.json --captions /app/work/extract/captions.json \
    --fulltext /app/work/extract/fulltext.md --brief /app/work/brief.json \
    --template /input/…/template.pptx \
    --render-report /app/work/render_report.json \
    --meta /app/work/extract/meta.json \
    --out /app/work/check_report.json
```

门禁项：包结构与关系闭合、页数上限、备注存在且不与页面重复、**数值保真**（页面上带小数或 ≥4 位的数值必须能在论文全文中检索到，含千分位与 .0 等价写法；找不到即报错——直接封堵"数值与单位在搬运中被改写"）、文本溢出估计（>110% 报错）、图片完整性、**证据闭合**（引用的图表编号必须存在于论文题注、quote 必须能在原文检索到、页码不超论文总页数）、模板母版逐字节未动、渲染 PDF 页数与 deck 一致、显式字体本机可查。

- 逐条修复 `errors` 后**重建并复跑**；只剩 `warnings` 时逐条判断是否可解释，可解释项写入 `result.json` 的 `uncertainty`，禁止默默略过。
- 渲染器不可用（退出码 3）时：结构与证据核验照常，在 `uncertainty` 如实记录"未经真实渲染核验"，`status` 至多 `partial`——不得伪造预览。

### 第 5 步：组装交付

```bash
python3 <SKILL_DIR>/scripts/build_result.py --case /input/case.json \
    --brief /app/work/brief.json --plan /app/work/page_plan.json \
    --check /app/work/check_report.json --build-log /app/work/build_log.json \
    --render-report /app/work/render_report.json --outdir /app/output \
    --include /app/output/deck.pptx --include /app/output/render \
    --include /app/work/page_plan.json --include /app/work/check_report.json \
    --note "<一句话说明本次构建的关键决策>"
```

- 生成 `result.json`（含 `output_contract` 全部字段、`case_id`、`status ∈ success|partial|failed|undetermined|refused`、`sources`、`uncertainty`、`change_records`）与页级证据映射 `evidence_map.json/md`。
- **脚本无法填写的 contract 字段会置 null 并列入 uncertainty**：落盘前由你按任务要求补齐（如演示文件相对路径、备注说明等），每个字段都必须有值或显式说明无法填写的原因。
- 最后自查：`result.json` 可被 `json.load` 解析；deck.pptx 能重新打开（可用 `python3 -c "import zipfile; zipfile.ZipFile('/app/output/deck.pptx').testzip()"`）；证据映射页数与 deck 页数一致；状态如实。

## 异常处理

| 情况 | 处置 |
|---|---|
| PDF 加密/无文字层 | 脚本自动先 poppler 后 PyMuPDF 空密码两阶段尝试；仍失败则用环境 OCR 工具逐页识别后重跑提取；相关页 `uncertainty` 标 `ocr-low-confidence`；`status` 至少 `partial` |
| 公式/表格为图片 | 引用其编号与题注，正文要点不写无法核验的数值；列入 `uncertainty` |
| 内嵌位图为空（纯矢量图论文） | 首选：Pillow 可用时按目视比例从 `pages/` 整页预览裁剪目标图区域（如 `Image.open(p).crop((左,上,右,下))`，坐标按预览像素估计），图注注明"自第 N 页整页预览裁剪"；否则直接用整页预览挂图（图注注明"整页截图，论文第 N 页 Figure X 所在页"），或引用题注不挂图 |
| 图片无法提取 | 不挂图，保留证据文字定位，`uncertainty` 说明 |
| 模板占位符不足 | 脚本自动改显式文本框并记警告；仍不足时减少单页内容或换 `blank` 版式手工布局，记录处置 |
| 模板/起始 deck 缺失或损坏 | `status=failed`，`uncertainty` 说明缺什么；禁止无模板凭空伪造母版 |
| 字体缺失 | 门禁会列出；改用模板主题字体（不显式指定字体），仍缺失的记录 `uncertainty` |
| 页数超限 | 合并次要结果页、细节移入备注；宁可压缩页数不可超上限，超限门禁报错 |
| 渲染器不可用 | 见第 4 步；`status` 至多 `partial` |
| 预算将尽 | 立即跳到第 5 步对已构建部分组装，`status=partial` 并注明未完成的页 |
| 材料与任务说明冲突 | 以实际材料内容为准，冲突点写入 `uncertainty` |

## 资源清单

- `scripts/pdf_extract.py`：论文文本/题注/位图/页面预览提取（poppler 优先，PyMuPDF 回退）。
- `scripts/pptx_build.py`：纯标准库 PPTX 构建/编辑器（new/edit 两模式，模板保真，备注分离）。
- `scripts/pptx_render.py`：LibreOffice headless 渲染 PDF + 逐页 PNG。
- `scripts/deck_check.py`：十项机器门禁（结构/页数/备注/数值/溢出/图片/证据/模板/渲染/字体）。
- `scripts/build_result.py`：交付组装与 `result.json`/证据映射生成。
- `scripts/selfcheck.py`：内置回归题集（18 用例），修改脚本后先复跑。
- `references/`：主线提取、证据规则、版面规则、备注规则、异常细目、result 契约、增益设计与创新证据（evaluation_design.md）。
- `assets/`：page_plan / evidence_map / result 三个 JSON Schema。
- `examples/minimal_example.md`：最小调用示例（示意输出已标明为示例）。
