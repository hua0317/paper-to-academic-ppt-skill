# 最小调用示例（示意输出，非正式案例结果）

> 说明：本示例仅展示接口与完整流程，输入为公开论文 Vaswani et al. 2017
> 《Attention Is All You Need》与任意标准 16:9 模板；所示输出为**示例**，
> 不代表平台正式案例，也不冒充评测结果。

## 输入

- `/input/case.json`：`{"case_id": "demo-01", "materials": [...],
  "constraints": {"slide_limit": 12, "audience": "课题组",
  "duration_min": 10}, "output_contract": {"fields": [...]}}`
- `/input/attention.pdf`：论文 PDF（15 页）
- `/input/template.pptx`：组织方模板（母版 + 11 个版式）

## 调用（5 步，脚本均可独立重跑）

```bash
SK=/skills/weekly-skill
# 0. 读 case/task 后写 /app/work/brief.json（约束与模式）
# 1. 提取
python3 $SK/scripts/pdf_extract.py /input/attention.pdf \
    --out /app/work/extract --output /app/output --case /input/case.json
#    → OK: pages=15 text_layer=True captions=9 images=6 previews=12
# 2. Agent 据 fulltext.md + captions.json 编写 page_plan.json（见同目录
#    example_page_plan.json，为示例片段）
# 3. 构建
python3 $SK/scripts/pptx_build.py --plan /app/work/page_plan.json \
    --template /input/template.pptx \
    --out /app/output/deck.pptx --report /app/work/build_log.json
#    → OK: deck.pptx (6 slides, 6 notes)
# 4. 渲染 + 门禁
python3 $SK/scripts/pptx_render.py --deck /app/output/deck.pptx \
    --outdir /app/output/render --report /app/work/render_report.json
python3 $SK/scripts/deck_check.py --deck /app/output/deck.pptx \
    --plan /app/work/page_plan.json \
    --captions /app/work/extract/captions.json \
    --fulltext /app/work/extract/fulltext.md \
    --brief /app/work/brief.json --template /input/template.pptx \
    --render-report /app/work/render_report.json \
    --meta /app/work/extract/meta.json \
    --out /app/work/check_report.json
#    → PASS: 6 slides, 0 errors, 0 warnings
# 5. 组装
python3 $SK/scripts/build_result.py --case /input/case.json \
    --brief /app/work/brief.json --plan /app/work/page_plan.json \
    --check /app/work/check_report.json \
    --build-log /app/work/build_log.json \
    --render-report /app/work/render_report.json --outdir /app/output \
    --include /app/output/deck.pptx --include /app/output/render \
    --include /app/work/page_plan.json --include /app/work/check_report.json \
    --note "示例：6 页组会版，主结果挂 Table 2"
#    → OK: result.json status=success ...
```

## 示意输出（示例，非正式结果）

- `deck.pptx`：6 页（标题/问题/方法/结果/结论与限制/致谢），第 3 页挂
  提取位图 `images/p03-001.png`（Figure 1 架构图），全部页含备注。
- `evidence_map.md` 片段：

| 页 | 主张 | 挂图 | 证据定位 | 原文摘录 |
|---|---|---|---|---|
| S04 | 结果：WMT14 英德 28.4 BLEU | — | table Table 2 p.8 | Table 2: The Transformer achieves… |

- `result.json` 片段：`{"case_id": "demo-01", "status": "success",
  "result": {"presentation": "deck.pptx", "check_pass": true, ...}}`

## 验证本 Skill 自身（开发侧）

```bash
python3 /skills/weekly-skill/scripts/selfcheck.py
# → selfcheck: 20/20 expectations met
```
