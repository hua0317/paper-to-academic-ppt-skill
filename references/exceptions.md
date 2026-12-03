# 异常处理细目（识别 → 处置 → 记录）

总原则：任何异常都走"识别 → 降级处置 → 写入 uncertainty/change_records"三步；
允许 partial，禁止编造。status 五值：success / partial / failed / undetermined / refused。

## 输入类

| 异常 | 识别信号 | 处置 | status |
|---|---|---|---|
| PDF 加密 | pdfinfo `Encrypted: yes`；pdftotext 报 Incorrect password | pdf_extract 自动两阶段：poppler 失败后 PyMuPDF 空密码回退（`authenticate("")`）；仍失败则 OCR 路径；最终失败记录无法读取原因且 meta.encrypted=true | partial/failed |
| 扫描件无文字层 | meta.json `has_text_layer=false` | 环境 OCR 工具识别 `pages/` 预览后再提取；题注清单靠 OCR 文本重建，标 `ocr-low-confidence` | partial |
| 论文文件缺失 | case.json 指向的路径不存在 | 全盘在 /input 下找 .pdf；找不到则记录"材料缺失" | failed |
| 模板/deck 缺失或损坏 | pptx_build 退出码 2 | 记录缺什么；无模板不伪造母版 | failed |
| 材料与任务说明冲突 | 如 task.md 说"数据集论文"实为方法论文 | 以实际材料为准，冲突点写 uncertainty | 按完成度 |

## 内容类

| 异常 | 处置 |
|---|---|
| 内嵌位图为空（纯矢量论文） | Pillow 可用时从整页预览按目视比例裁剪目标图区域；否则挂整页预览截图（图注注明所在页与图号），或只引用题注不挂图 |
| 公式为图片 | 引用编号，不转写；uncertainty 记录 |
| 表格过大无法搬页 | 按 layout_rules.md 第四节提炼；完整表引用编号 |
| 论文语言非中英 | 页面文字用任务要求语言；术语保留原文并附通用译名，note 说明 |
| 补充材料被引用但未提供 | 不得引用；uncertainty 记录"任务提及补充材料但未随案提供" |

## 排版类

| 异常 | 处置 |
|---|---|
| 模板占位符不足 | 脚本自动改显式文本框（记 build_log 警告）；仍不足换 blank 版式手工布局 |
| 页数超限 | 按 storyline.md 裁撤顺序压缩；门禁报错前主动处理 |
| 字体缺失 | 不显式指定字体（继承主题）；门禁列出的缺失字体写 uncertainty |
| 长标题溢出 | 精简为结论短句，完整题名进标题页/备注 |

## 运行类

| 异常 | 处置 |
|---|---|
| 渲染器不可用（pptx_render 退出码 3） | 结构与证据核验照常；uncertainty 记录"未经真实渲染核验"；status 至多 partial |
| poppler 与 PyMuPDF 均缺（pdf_extract 退出码 3） | 记录缺失依赖；status=failed，不臆造论文内容 |
| 预算将尽（剩余 < 1/4） | 立即跳到第 5 步组装已完成部分；status=partial，注明未完成页 |
| 重复运行 | page_plan/build_log/check_report 全部落盘，幂等重跑；不改输入材料 |

## 拒答（refused）

仅当任务要求超出 Skill 范围（如要求生成科研插图、润色论文正文、对未提供的论文做汇报）时使用：result.json 写明 `status=refused`、拒绝原因、可替代交付（如已完成的证据提取产物）。
