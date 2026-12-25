---
name: paper-to-academic-deck
description: 将研究论文（PDF/DOCX/Markdown/TXT）转成可编辑的学术汇报 PPT，并生成页级主张、图表/章节/页码证据映射、逐页讲稿备注、PDF/PNG 渲染预览与结构化 result.json。适用于组会/会议/答辩/项目汇报，以及需要按给定起始 deck、固定页数、听众/时长、模板和 output_contract 交付的场景；不用于从零撰写论文、文献综述或纯数据分析。
---

# Paper to Academic Deck

把论文原文转成可编辑、可核验、可直接讲解的学术演示文稿。核心原则是**每个页级主张都能回到原文定位**，而不是生成一套泛泛的摘要。

## 适用与不适用

适用：用户提供论文 PDF/DOCX/Markdown/TXT，要求做学术汇报、组会 slides、会议报告、答辩 PPT；或提供模板、页数/听众/语言约束、`case.json` 中的 `output_contract`。

不适用：没有论文原文的“帮我编一个 PPT”；论文写作/润色；只做数据可视化；需要伪造实验数据或伪造软件渲染状态的请求。

## 运行入口

运行时输入通常为 `/input/case.json`（以及 `task.md`），工作目录 `/app/work`，输出 `/app/output`。Skill 安装在 `/skills/weekly-skill`。

```bash
python /skills/weekly-skill/scripts/paper_to_ppt.py \
  --case /input/case.json \
  --out /app/output
```

常用覆盖参数（仅当 manifest 字段缺失或需要重跑时）：

```bash
python scripts/paper_to_ppt.py --paper paper.pdf --template template.pptx \
  --out output --slides 10 --language zh
python scripts/paper_to_ppt.py --case case.json --out output --no-render
```

脚本返回 `0` 表示已产出演示文件（`success` 或 `partial`），返回 `1` 表示没有产出（`failed`），并在 `result.json` 写入失败契约。**不要因为 status 为 `partial` 就伪造成功**；按 `uncertainty` 如实汇报。

## 流程

1. **读取 case 与输入定位**
   - 读取 `case.json`，保留 `case_id`；递归查找论文、模板、输出目录、听众/时长/页数与 `output_contract`。
   - 不要假定键名固定；`scripts/ppt_common.py` 支持 `paper_path`/`paper`/`manuscript`、`template_path`/`template`/`master` 等别名，也会在 case 目录做扩展名发现。
   - 页数语义：`slide_count`/`num_slides`/`target_slides`/`slides` 为**精确目标**；`max_slides`/`slide_limit` 为**上限**。精确目标不足时补有原文证据的附录页（图表索引、方法细节、讨论/补充结果），不补空白页；上限过小时优先保留封面、问题、方法、结果、局限、结论。
   - 听众/时长：`audience` 写入 `plan.brief` 与封面 notes；没有显式页数时，`duration_min` 用于估算页数（约 0.8 页/分钟 + 2），并在 `result.brief` 中记录。
   - 找不到模板时不要停止：用干净学术主题生成，并在 `result.json.template` 与 `uncertainty` 中记录 `template_not_applied`。
   - 找不到论文时，不要编造内容；让脚本输出最小透明结果并标记 `failed`/`partial`。

2. **抽取论文证据**
   - `scripts/pdf_extract.py` 用 `pdftotext -layout`（或 PyMuPDF）抽取页面文本；对 PDF 硬换行做重排，识别 Abstract/Introduction/Methods/Results/Discussion/Conclusion/Limitations/References 与 `Figure/Table/图/表` 题注。
   - 图表优先提取嵌入图片（PyMuPDF）；没有嵌入图片提取能力时，用 `pdftoppm` 渲染含图页作为页面快照，并在 `uncertainty` 中标记 `figure_page_snapshot_fallback`，不得把快照说成原始独立图。表题即使未被逐格解析也会保留为表题证据页；DOCX 的 `w:tbl` 或 PyMuPDF `find_tables` 可用时，生成最多 8 行的可编辑表格并在 notes 中提示回原页核对。
   - 扫描版 PDF 无文本层时明确记录 `no_extractable_text`；没有 OCR 工具就提示人工转写/OCR，不要凭空补实验数字。

3. **生成主线与页计划**
   - `scripts/outline_planner.py` 按“题目 → 研究问题/动机 → 方法 → 关键结果（1–3 页）→ 图表/表题证据 → 局限/边界 → 结论 → Q&A”组织；精确页数不足时在 closing 前补证据型附录页；页数上限过小时保留主线而不是机械截断。
   - 标题写**主张句**，不要只写“Results”。正文每条来自原文句子或题注，默认 2–4 条；过长时优先保留完整分句而不是截断到半个词（英文约 130 字符、中文约 76 字）。
   - 每个结果页优先匹配正文中明确引用的 `Figure N`/`Table N`；没有明确引用时，只有题注与结果句共享足够主题词才配图，避免“图不对题”。
   - 有图表但未匹配到结果页时，增加一页题注驱动的“图表证据”页，而不是丢弃图表。
   - 论文没有明确局限段时，不要替作者外推；标注 `no_explicit_limitations`，并只呈现原文的边界表述。
   - 若 case 已提供 `slide_plan`/`outline`/`slides`，保留用户给定的标题与顺序，同时照常补充证据、备注与校验。

4. **生成可编辑 PPTX**
   - `scripts/pptx_writer.py` 是纯标准库 OOXML 写入器，**不依赖 python-pptx**；同时优先复用 `.pptx/.potx` 模板：
     - 保留模板的母版、版式、主题、媒体；
     - 若模板是实际起始 deck，保留第一页作为封面骨架；从其余页中选一个不含照片的文本内容页作为 skeleton，克隆并替换占位符，保留逐页背景/装饰/占位符几何；图表页按模板版式新建；其余旧页移除；
     - 模板损坏或无法解析时回退到干净主题，并记录实际回退原因。
   - 输出页包含标题、正文/图表、页脚与页码；讲稿写入 PowerPoint notes（`notes_slides`），不是只写进旁注文件。
   - 图片按原比例缩放居中，不拉伸；示意图/流程图在页面上标注“schematic, not measured data/示意图，非测量数据”。
   - 字体优先使用模板主题字体；默认 Arial + Microsoft YaHei（缺字体时渲染预览可能回退，记录在审计中）。

5. **渲染预览**
   - `scripts/render_preview.py` 优先调用 LibreOffice/`office-renderer` 转 PDF，再用 `pdftoppm` 转 PNG。
   - 没有 Office 渲染器时，用 Pillow 生成**明确标注的布局预览**（`render_backend=pillow_fallback`, `fidelity=layout_preview_not_office_render`），不能声称这是真实 Office 渲染。不要把 fallback 预览当作最终像素级验收。
   - 校验 PDF/PNG 页数等于幻灯片页数；如果不一致，在 `audit` 与 `uncertainty` 中记录。

6. **审计与返回**
   - `scripts/audit_deck.py` 检查：zip 完整性、XML 可解析、关系目标存在、content types 覆盖、slide/notes 数量、标题/正文存在、数字在原文中可找到、每页证据定位、备注非逐字重复、占位符残留、渲染页数、模板与契约覆盖。
   - `result.json` 必须包含 `case_id` 和全部原始 `output_contract` 字段（顶层保留原键名；同时提供 `contract_values` 与 `contract_fields` 便于核对）。详细映射与状态语义见 `references/output_contract.md`。
   - 不要把审计自己的 `score_estimate` 当作平台评分；它只是内部结构启发式。

## 输出文件

`/app/output` 下至少包含：

- `deck.pptx`：可编辑演示文件；
- `deck.pdf`：渲染/预览 PDF（无法真实 Office 渲染时明确为 fallback）；
- `previews/slide_*.png`：逐页预览；
- `slide_plan.json`：完整页计划（标题、正文、视觉、证据、备注）；
- `evidence_map.json`：页级证据映射（slide_id → 主张/证据/定位/引文）；
- `speaker_notes.json` 与 `speaker_notes.md`：逐页讲稿；
- `audit.json`：结构、证据、渲染与契约审计；
- `paper_extract.json`：抽取文本/章节/题注/图表路径，便于复核；
- `result.json`：**最终结构化结果**，保留 `case_id`、原始 `output_contract` 字段、状态、主结果、`brief`（听众/时长/精确页数）、证据、不确定性、限制、版本/变更记录与 provenance。

## 结果状态

- `success`：PPTX、预览、证据映射与契约字段齐全，审计无硬失败（允许 `office_render_unavailable` 等警告，需在 uncertainty 中说明）。
- `partial`：已产出演示文件，但存在模板回退、渲染 fallback、扫描 PDF、缺页/缺字段等；必须逐项列出影响与补救。
- `failed`：没有产出可用演示文件；`result.json` 说明缺失输入/运行错误，不得伪造 `pptx_path`。

## 失败与边界处理

- **PDF 无文本层/扫描件**：记录 `no_extractable_text`；不要猜测标题、结果或数字。
- **模板缺失/损坏**：记录请求路径与 fallback；生成干净主题；若模板只是路径写错，报告实际查找路径。
- **无渲染器**：使用 Pillow fallback；明确 `fidelity`；建议用户在 PowerPoint/LibreOffice 打开并导出 PDF 做最终视觉检查。
- **图未找到/仅页面快照**：标注来源与不确定性；不要把整页快照当作精确裁剪图。
- **长标题/长文本**：按长度降字号并在审计中报告；不要删除关键限定词。
- **数字核验失败**：不要偷偷改成原文数字后继续；先修正摘录，再重跑审计。
- **缺字段**：不要编造字段值；写入 `missing_contract_fields` 并将状态降为 `partial`。

## 依赖与环境

必需：Python 3.9+ 标准库、`zipfile`、`xml.etree.ElementTree`。可选增强：

- `PyMuPDF`/`fitz`：更精确的 PDF 文本与嵌入图提取；
- `pdftotext`/`pdftoppm`（Poppler）：无 PyMuPDF 时使用；
- `Pillow`：图片比例计算、fallback 预览；
- LibreOffice/`soffice`：真实 PDF 渲染；
- 模板 `.pptx/.potx`：任何可被 zip/XML 读取的合法 OOXML 演示文件。

无需 `python-pptx`、无需 Node、无需网络。脚本在 Windows 非 ASCII 用户名/长路径下也要工作：不要把临时文件写到系统临时目录；论文文本临时文件放在输出目录并使用短文件名，渲染图片用短前缀。

## 校验清单

- [ ] `result.json` 有 `case_id` 与全部 `output_contract` 字段；
- [ ] `deck.pptx` 可被 `zipfile` 读取且所有 XML 可解析、关系无悬空；
- [ ] 幻灯片数 ≤ 上限；有精确 `slide_count` 时页数精确相等；每页有标题、正文/图表与 notes；
- [ ] `brief` 记录听众、时长与目标页数；封面 notes 在提供时明确听众/计划时长；
- [ ] 每个结论页至少 1 条证据定位（页码/章节/图/表 + 引文）；
- [ ] 幻灯片中出现的数字都能在论文文本或题注中找到；
- [ ] 图表有来源定位；示意图未被说成测量数据；
- [ ] 预览 PDF/PNG 页数等于幻灯片数；fallback 已明确标注；
- [ ] 缺失、回退、无法判断分别写入 `uncertainty`/`limitations`，不是空话。

## 参考

- `references/output_contract.md`：契约别名、`result.json` 字段、状态与异常处理。
- `references/quality_checklist.md`：按交付维度自检与常见失败。
- `references/template_adaptation.md`：模板复用/回退与版式选择。
- `references/red_blue_log.md`：本地红蓝对抗发现的问题与修复记录（合成用例，不是平台评分）。
- `examples/`：合成的示例论文、case 与期望结构，均为 illustrative，不代表真实论文数据。
