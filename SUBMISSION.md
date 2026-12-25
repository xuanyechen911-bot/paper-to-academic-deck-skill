# 论文转学术 PPT：交付说明

## 好任务

真实科研汇报中，论文是连续叙述，而学术 PPT 是离散的页级表达。把 PDF/DOCX 直接“切段贴进幻灯片”通常会丢掉主线、把图号与正文引用错位、把示意图当实验数据、让长句溢出模板，最后得到一份看起来像 PPT、却无法进入真实组会/会议汇报流程的产物。

本题要求把论文转成**可编辑、可讲、可核验、符合模板**的学术演示，并保留每页的证据定位。它值得做，因为科研人员真正需要的不是“更多页”，而是：每页有一个明确主张，主张能回到原文的图、表、章节或页码；讲稿能帮助讲解而不是复读页面；模板的母版、版式、配色和页脚不被覆盖；换机器打开和导出后仍然可用。

本作品聚焦“论文内容 → 学术演示”的转换链路，不替代论文精读、科研绘图或学术写作润色。

## 好作品

### 用法

运行时输入通常为 `/input/case.json`（以及 `task.md`），输出到 `/app/output`。Skill 安装在 `/skills/weekly-skill`，入口：

```bash
python /skills/weekly-skill/scripts/paper_to_ppt.py \
  --case /input/case.json \
  --out /app/output
```

也支持显式覆盖：

```bash
python scripts/paper_to_ppt.py --paper paper.pdf --template template.pptx \
  --out output --slides 10 --language zh
```

`SKILL.md` 写明了触发/非触发场景、输入输出、流程、异常处理和校验清单；`references/` 记录契约字段、质量清单与模板适配；`examples/` 提供合成示例（均明确标注 illustrative，不冒充正式案例）。

### 关键流程

1. **输入发现**：递归读取 `case.json`，兼容 `paper_path`/`paper`、`template_path`/`template`、`output_contract`/`required_fields` 等别名；不根据错误的领域标签补造数据，也不把输入目录里任意 `.pptx` 误当模板。
2. **论文抽取**：`pdf_extract.py` 依次尝试 `pdftotext`、PyMuPDF、pdfplumber/pypdf，支持 PDF/DOCX/Markdown/TXT；对 PDF 硬换行做段落重排，识别 Abstract/Introduction/Methods/Results/Discussion/Conclusion/Limitations 与图表题注。图像优先取嵌入图；无 PyMuPDF 时用 `pdftoppm` 生成含图页快照，并明确标记 `figure_page_snapshot_fallback`。
3. **主线与页计划**：`outline_planner.py` 按“题目 → 问题/动机 → 方法 → 关键结果 → 图表证据 → 局限 → 结论 → Q&A”组织；标题写主张句，正文尽量来自原文句子/题注。结果页优先匹配正文明确引用的 `Figure/Table N`；没有明确引用时，只有题注与结果句共享足够主题词才配图，避免图不对题。论文没有明确局限时不外推。
4. **可编辑 PPTX**：`pptx_writer.py` 是纯标准库 OOXML 写入器，不依赖 `python-pptx`。模板存在时保留母版、版式、主题、媒体；模板已有幻灯片时保留第一页作为封面骨架并替换文本，其余内容页按模板版式新建。模板损坏/缺失时回退干净学术主题，并记录实际原因。
5. **预览与审计**：`render_preview.py` 优先用 LibreOffice/office-renderer 导出 PDF，再转 PNG；没有 Office 渲染器时用 Pillow 生成**明确标注的布局预览**（`pillow_fallback` / `layout_preview_not_office_render`），不冒充真实 Office 渲染。`audit_deck.py` 检查 zip/XML/关系、页数与 notes、标题/正文、数字在原文中的可追溯性、逐页证据、备注非逐字复读、占位符、渲染页数、模板与契约字段。
6. **结构化结果**：`result.json` 保留 `case_id` 和全部原始 `output_contract` 字段（顶层原键名 + `contract_values`/`contract_fields`），并输出 `status`、`main_result`、`evidence_map`、`speaker_notes`、`sources`、`uncertainty`、`limitations`、`change_log` 与 `provenance`。

### 输出

`deck.pptx`、`deck.pdf`、`previews/slide_*.png`、`slide_plan.json`、`evidence_map.json`、`speaker_notes.json`/`.md`、`audit.json`、`paper_extract.json`、`result.json`。

### 适用条件与限制

- 适用于有论文原文的学术汇报；不适用于从零写论文或纯数据分析。
- 图表引用依赖 PDF/DOCX 的可提取题注与图像；扫描/加密 PDF 无文本层时不会编造结果，会标记 `no_extractable_text`/`pdf_encrypted` 并请求 OCR/解密。
- 模板的复杂动画、SmartArt 或幻灯片级装饰不保证保留；母版/版式/主题/封面骨架优先保留。
- 没有 Office 渲染器时只能提供布局预览；最终像素级版式仍应在 PowerPoint/LibreOffice 中打开并导出 PDF 检查。

## 好效果

以下均为本地**合成/边界用例**的实际运行记录，不是平台正式评分，也不是三个固定案例的隐藏测试结果。

| 用例 | 状态 | 页数 | 审计 | 说明 |
|---|---|---|---|---|
| Markdown 论文（固定 9 页） | `success` | 9 | 通过 | 精确页数、数字可回溯、逐页证据、notes 完整 |
| PDF 含图 | `success` | 9 | 通过 | 抽取图片并上版；无 Office 渲染器时 fallback 已标注 |
| 中文论文 | `success` | 9 | 通过 | 中文标题/作者/结果/局限/备注 |
| 显式大纲 | `success` | 6 | 通过 | 保留用户标题与顺序，自动补证据与 notes |
| 契约别名 | `success` | 7 | 通过 | `presentation_path`、`preview_pngs` 等原键名保留 |
| 长标题 | `success` | 7 | 通过 | 字号分级、换行与证据检查 |
| DOCX | `success` | 7 | 通过 | DOCX 标题/正文抽取 |
| 模板复用 | `success` | 9 | 通过 | 复用母版/版式、封面骨架与内容 skeleton |
| 无 notes master 模板 | `success` | 9 | 通过 | 自动补 notes master 与 notes |
| 图形化空封面模板 | `success` | 9 | 通过 | 保留封面图形并补文本 |
| 固定 10 页起始 deck | `success` | 10 | 通过 | 10 页精确、克隆 9 个内容 skeleton、保留 4 个起始页 variants 与自定义装饰 |
| 固定 5/6/8 页 | `success` | 5/6/8 | 通过 | 裁剪保留封面/问题/方法/结果/局限/结论主线的组合 |
| 表题证据 | `success` | 7 | 通过 | 结果配图后仍保留 `Table 1` 题注页与定位，不伪造单元格 |
| DOCX 可编辑表格 | `success` | 7 | 通过 | 解析 `w:tbl`，`Table 1` 渲染为可编辑表格（Method/Dice、LiteSeg/0.87） |
| 缺失模板路径 | `partial` | 9 | 模板检查失败 | 明确记录 `template_not_applied`，干净主题回退 |
| 损坏模板 | `partial` | 9 | 模板检查失败 | 明确记录模板加载错误与回退 |
| 空白/扫描 PDF | `partial` | 8 | 源文本检查失败 | `no_extractable_text`，不编造结果 |
| 缺失论文 | `partial` | 8 | 源文本检查失败 | 透明占位，明确说明 |

补充验证：在本地将 `python-pptx` 作为可选只读回读器时，默认主题、模板复用、固定 10 页起始 deck、图片页均可打开，标题与 notes 可读回；`audit` 中有 `python_pptx_readback`、`slide_count_exact`、`starting_deck_adaptation` 通过记录。没有 `python-pptx` 时，zip/XML/关系检查仍独立运行。

### 红蓝对抗记录

本地进行了多轮“蓝方找运行错误 → 红方修复 → 回归”的迭代，主要问题与修复见 `references/red_blue_log.md`。已修复的典型问题包括：

- PDF 临时文件放在系统临时目录/长路径导致权限/路径失败；
- PDF 硬换行把方法/结果句子切断；
- 中文“作者/单位”行被误判；
- 结果页配图与正文主张不一致；
- 输入目录任意 `.pptx` 被误当模板；
- 模板无 notes master、图形化空封面、损坏模板时的回退；
- 标题含 “Placeholder” 被审计误报；
- 模板封面占位符的版式继承；
- 重复运行可能把旧 PDF 误当新渲染结果；
- `slide_count` 被当成上限，固定页数少一页；听众/时长未进入 plan/result/notes；
- 起始 deck 只保留封面，内容页背景/装饰丢失；审计硬编码 `slide1..N` 顺序；
- 结果配图后表题被静默丢弃；`table` 契约只返回空数组。

### 可核验性

- 输入文件 hash、抽取后端、页数、图数写入 `sources` 与 `paper_extract.json`。
- 每个 slide 的 `evidence` 保存 `locator`、`page`、`section`/`label`、原文 `quote`、`confidence`。
- `audit.json` 保存逐项通过/警告/失败；`score_estimate` 仅作内部结构启发式，不是平台评分。
- `result.json` 的 `change_log` 与 `provenance` 记录版本、运行时间、Python/平台与输出 hash。
