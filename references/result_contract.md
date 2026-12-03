# result.json 契约与填写规则

## 一、字段总览

`build_result.py` 生成的 `result.json` 固定包含：

| 字段 | 内容 |
|---|---|
| `case_id` | 与 /input/case.json 一致 |
| `status` | success / partial / failed / undetermined / refused |
| `result` | 主结果：`presentation`（deck 文件名）、`evidence_map`、`render`（PDF/预览数）、`slides`、`slide_limit`、`check_pass` |
| `artifacts` | /app/output 下的交付文件清单 |
| `sources` | 输入材料标识（论文、模板/deck 路径） |
| `uncertainty` | 逐条不确定性：门禁 warnings、渲染缺失、OCR 低置信、无法核验项 |
| `change_records` | 逐步记录：build（生成/改写页数与模式）→ check（errors/warnings）→ render（页数）→ contract（契约字段自动填充）→ agent 备注 |
| `version_record` | 题面"渲染与版本记录"要求：工具链（Python 版本、脚本清单）、模板/起始 deck、渲染器、字体清单与本机缺失字体（来自 check_report）、源文件指纹（sha256 前 10 位 + 字节数） |

此外，`case.json` 的 `output_contract` 声明的**每一个字段都必须出现在 result.json 顶层**：脚本只能按已知映射填写，无法填写的置 null 并在 uncertainty 说明；**落盘前由 Agent 逐字段补齐**（例如演示文件相对路径、讲稿说明、页级金标准说明等），不允许留无说明的 null。

## 二、status 判定

| status | 条件 |
|---|---|
| success | deck 生成、门禁 0 errors、真实渲染 PDF 页数一致、contract 字段全部有值 |
| partial | 有部分交付但：门禁仅余可解释 warnings、渲染缺失、OCR 低置信、部分页未完成 |
| failed | 无 deck（材料缺失/模板损坏/解析链全断） |
| undetermined | 材料存在但无法判断其内容（加密且 OCR 失败等） |
| refused | 任务超出 Skill 范围（说明原因） |

诚实性要求：status 与 uncertainty 必须能被 change_records 与 check_report.json 佐证；不得把 partial 写成 success。

## 三、交付目录（/app/output）标准布局

```
result.json
deck.pptx              # 可编辑演示文件（源文件）
render/deck.pdf        # 真实渲染导出件
render/slide-01.png …  # 逐页 PNG 预览
evidence_map.json      # 页级证据映射（机器可读 = 页级金标准）
evidence_map.md        # 页级证据映射（人读）
page_plan.json         # 页级计划（可复跑同一版式）
check_report.json      # 机器门禁报告
```

复跑同一版式的方法：保留 page_plan.json 与模板，重跑 pptx_build → deck_check 即得同一 deck；change_records 中有全部中间产物版本说明。
