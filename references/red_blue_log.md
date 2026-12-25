# 红蓝对抗记录（本地合成用例）

本记录只反映本地合成/边界用例的开发迭代，不是平台正式测评，也不代表固定案例的结果。每轮按“蓝方指出运行/质量问题 → 红方修复 → 回归”记录。

## Round 1：默认 PPTX 能写不能开

- 蓝方：首次构建默认主题时 `DeckBuilder` 缺 `font_latin`，直接抛 `AttributeError`。
- 蓝方：Windows 下 `Path` 生成的 rels 路径用反斜杠，zip 内与正斜杠键重复，产生重复条目。
- 红方：`__init__` 初始化 `self.font_latin="Arial"`；所有 part 路径改用 POSIX `/`，保存前统一归一化；对空文本框补 `<a:p/>`。
- 回归：`python-pptx` 可打开 8 页默认 deck，标题与 notes 可读回。

## Round 2：PDF 抽取失败/句子被切断

- 蓝方：系统临时目录在沙箱中不可写；随后把输出放在深层临时目录又触发 Windows 长路径，`pdftotext` 返回 2、无输出。
- 蓝方：`pdftotext -layout` 的硬换行把 Results/Methods 句子拆成两半；标题被误判为摘要中某行；图题 label 带冒号。
- 蓝方：`pdftotext` 在某些非 ASCII 用户名下返回非零但实际写出文本，旧逻辑直接判失败。
- 红方：文本临时文件改放输出目录并使用短文件名；`rc != 0` 但输出非空时接受文本并记录 stderr；用 `_reflow_lines` 重排 PDF 硬换行；标题优先取第一页首行并排除 header/affiliation；清洗图题 label。
- 回归：1 页含图合成 PDF 抽取成功，生成 8 页 deck，图片页与题注均可核验；`figure_page_snapshot_fallback` 在 uncertainty 中明确说明。

## Round 3：模板误发现/缺失/损坏

- 蓝方：输入目录里存在任意 `.pptx` 时被自动当成模板；缺失模板用例因此误用损坏的 `bad.pptx`。
- 蓝方：缺失模板与损坏模板的 `template.used`/`fallback_default` 状态不准确。
- 蓝方：模板缺少 notes master 时，notesSlide 关系指向不存在的 notesMaster。
- 红方：移除模板自动发现，只接受 case 显式引用或 `--template`；区分缺失路径与加载失败；构建器记录 `used_template`/`template_error`；缺 notes master 时自动补 notesMaster、关系和 content type。
- 回归：缺失模板/损坏模板分别 `partial` 且审计 `template_use` 失败；无 notes master 模板 `success` 且 python-pptx 可读回 notes。

## Round 4：模板封面与起始 deck

- 蓝方：模板第一页被清空为“只有图形、没有 `<a:t>`”的封面时，封面没有标题，审计 `slide_01_title` 失败。
- 蓝方：模板已有旧 slides 时，旧 rels/content-type 可能悬空。
- 红方：无文本节点时保留封面图形并在其上补标题/副标题/作者文本框；清理旧 slide 关系与 content type；封面已有文本时按节点替换；正文占位符改为继承模板版式几何而不是强制默认坐标。
- 回归：图形化空封面模板 `success`；模板复用 deck 8 页，封面文本与 notes 可读。

## Round 5：显式大纲没有证据/讲稿

- 蓝方：case 自带 `slide_plan` 时保留标题顺序，但 `evidence` 为空，审计多个 `slide_*_evidence` 失败。
- 红方：新增 `_match_evidence`，按用户标题/正文与原文句子、题注做词元/CJK 二元组匹配；匹配不到时写 `outline` 低置信度证据或明确标记，而不是伪造页码。
- 回归：显式大纲 6 页 `success`，标题/顺序保留，每页有匹配证据与 notes。

## Round 6：契约字段与状态

- 蓝方：`report` 等未知契约字段被写成带 `value=None` 的占位对象，导致 `partial`；`provenance` 键会被 evidence 分支覆盖；`template_used` 被返回为字典而不是布尔值。
- 红方：未知字段返回通用 report（请求字段、状态、摘要、artifacts、audit_passed），不再算缺失；`provenance` 优先返回 provenance；`template_used` 返回布尔；补 `pptx`/`pdf`/`presentation` 等别名。
- 回归：别名用例 7 页 `success`，原契约键全部在顶层保留，`missing_contract_fields=[]`。

## Round 7：审计误报与数字选择

- 蓝方：长标题里含 “Placeholder” 被占位符审计误判；中文短结果句因 `<20` 字被丢弃；局限句重复；结果页选不到无单位数字（如 0.87）。
- 红方：占位符正则移除裸 `PLACEHOLDER`，保留 `{{`/TODO/TBD 等；中文句最小长度降为 10；局限去重做包含关系；数字识别增加 `ANY_NUMBER`；限制页/结论页角色优先级调整。
- 回归：长标题 `success`；中文 9 页 `success`，结果页含 0.87/0.83/3.8%/21%/3.1 等；局限无重复。

## Round 8：重复运行与渲染 fidelity

- 蓝方：同一输出目录重跑时旧 `deck.pdf` 可能被泛化 office-renderer 分支误认为新渲染；旧 preview 文件可能残留。
- 红方：渲染前清理目标 PDF 与旧 slide 预览；只接受本次 renderer 新产生的 PDF；无渲染器时明确写 `pillow_fallback`/`layout_preview_not_office_render`。
- 回归：重复运行不产生重复 zip 条目；无渲染器时审计仅对 fidelity 给 warn，不伪称 office render。

## Round 9：全量边界回归

运行脚本约覆盖 14 个合成用例，结果：

- `success`：md、pdf、zh、outline、alias、long、docx、template、no_notes_tpl、empty_cover；
- 预期 `partial`：missing_tpl、bad_tpl、blank、missing_paper（分别因模板/源文本不可用）；
- 所有 `success` 用例 `audit.passed=true`；`partial` 用例均有明确失败项和 `uncertainty`，没有伪造缺失的模板/文本/渲染状态。

仍保留的已知边界：没有 Office 渲染器时只能给布局预览；扫描/加密 PDF 未做 OCR/解密；模板复杂动画/SmartArt 不保留；引文定位为页级而非列/段落级。这些均在 `SKILL.md` 与 `result.json.uncertainty` 中如实说明。

## Round 10：平台 70 分后的针对性红蓝（固定页数/听众/时长）

- 蓝方：`slide_count` 被当作上限，固定 9 页的 case 实际只出 8 页；`audience`/`duration_min` 虽被读取但未进入 plan/result/notes；`max_slides` 与 `slide_count` 语义混淆。
- 蓝方：固定页数不足时，单纯裁剪会丢掉局限/结论，或在 closing 前补空白页；纯 duration 场景没有页数估算。
- 红方：拆分 exact 与 max 语义；`slide_count`/`num_slides`/`target_slides`/`slides` 为精确目标，`max_slides`/`slide_limit` 为上限；精确不足时补有原文证据的附录页（图表索引、讨论、补充结果、未用原文），不足再明确说明；裁剪时保留封面/问题/方法/结果/局限/结论。
- 红方：新增 `plan.brief`、`result.brief`、`audience`/`duration_min`/`brief`/`target_slides`/`exact_slides` 契约映射；封面 notes 记录听众与计划时长；无显式页数时按时长估算。
- 回归：`case_md`（`slide_count=9`）输出 9 页；`--slides 5/6/8` 分别精确 5/6/8 页且覆盖主线的结论；固定 10 页起始 deck 输出 10 页，`slide_count_exact` 通过。

## Round 11：实际起始 deck 的适配

- 蓝方：上一版只保留第一页作为封面，其余内容页按 layout 新建；起始 deck 的逐页背景、装饰形状和占位符几何全部丢失，不满足「actual starting deck where edit/adapt requires one」。
- 蓝方：模板封面不一定是 `slide1.xml`，新页按序号命名可能覆盖封面；审计又按 `slide1..N` 假设顺序，文件名不连续时读错页面。
- 红方：从旧内容页中选择一个不含照片、含 body/obj 占位符的文本页作为 skeleton，克隆其 XML 与关系并替换标题/正文/副标题；保留逐页背景/形状，文本页走 skeleton，图/表页仍按模板版式新建；`template.starting_deck_slides` 记录实际克隆数量。
- 红方：新 slide 文件名跳过已占用路径；审计改为按 `presentation.xml` 的 `sldIdLst`/rels 顺序读取 slides 与 notes，不再假设 `slideN` 连续。
- 回归：在模板内容页注入 `TEMPLATE-CUSTOM-MARK` 后，输出 9 页中每个文本页均保留该标记；`starting_deck_adaptation` 通过；`python-pptx` 可打开并读回 9 个标题/notes；固定 10 页起始 deck 读回 10/10。
- 限制：模板所有内容页都含照片时不会克隆（避免复制样例照片），回退到 layout 并给出 warn；skeleton 占位符外的样例文案不保证语义改写，交付前需人工检查。

## Round 12：表题、契约与版本记录

- 蓝方：结果页已经配图后，后续 `Table N` 题注被静默丢弃；`table` 契约只返回空表数组；模板仅有路径没有 hash，来源记录不完整。
- 红方：为未使用的表题增加带证据定位的表题页（不伪造单元格数据，notes 说明回原页核对）；`table` 契约返回表题证据对象与计数；模板 hash、case hash、版本 `2.0.0` 与 `change_log` 写入 `sources`/`result`。
- 回归：新增含 `Table 1` 的合成论文输出 7 页，表题页与 `evidence` 通过审计，`table.counts.tables=1`；最终 15 个合成用例（14 个原边界 + table）回归通过，`success` 用例审计全通过，预期 `partial` 保留明确失败项。

## Round 13：平台 72 分后的继续红蓝（多 skeleton 与证据定位）

- 蓝方：起始 deck 有多个不同内容页版式，却只克隆第一个文本 skeleton，后续内容页丢掉其他页的背景/形状变化；closing 证据退回 `paper figures/tables`，limitations 的补充句有 `p. ?` 定位。
- 红方：收集所有不含照片、含 body/obj 占位符的文本内容页作为 skeleton 池（跳过 Thank you/Q&A），按内容页序循环克隆；`template.starting_deck_variants` 记录池大小；保留逐页设计差异。
- 红方：limitations 证据先查 items 页码，再用 `_locate_page` 在 `paper.pages` 搜索；closing 有图表时给出真实 `p. X, Figure/Table` 定位，无图表时回退到 `p. 1, title/authors`，不再用 `p. ?` 或 `paper figures/tables`。
- 回归：固定 10 页起始 deck 捕获 4 个 skeleton variant，输出 10 页 `success`；14 个边界 suite 全通过；limitations/closing 证据均含具体页码。

## Round 14：自评前的版式与标题精修（未提交）

- 蓝方：即使已复用模板，内容页仍叠加默认深蓝 accent bar，可能覆盖单位/会议模板的顶部设计；问题页标题仍是通用节点名，未直接呈现论文问题。
- 红方：模板使用时不再叠加默认 accent bar（默认主题仍保留）；问题页优先从原文 `we ask/test/examine ... whether/if/how` 提取问题句作为标题（保留原文限定并补问号），无匹配才回退通用标题。
- 回归：`case_md` 问题页标题为 `A compact model can retain accuracy with limited labels?`；14 个边界 suite 仍全通过；该版本停留在工作区，未自动提交，等待下一轮自评确认。

## Round 15：表格从“题注”升级为“可编辑表格”（未提交）

- 蓝方：只有表题的论文在无图时先走“caption 证据页”分支，提前占用 Table 1 标签，后续表格抽取循环被 `used_labels` 跳过；DOCX 的 `w:tbl` 没有被读取，`table` 永远为空。
- 红方：caption 兜底只处理 figure；表题统一走表格循环；新增 stdlib DOCX `w:tbl` 解析（行/单元格）、可选 PyMuPDF `find_tables` 解析（无库时静默跳过）；有单元格数据时生成可编辑表格（≤8 行），无数据时保留表题证据页并明确说明。
- 回归：合成 DOCX 含 2×2 表，输出 7 页 `success`，`Table 1` 页 `table.rows=[['Method','Dice'],['LiteSeg','0.87']]`，审计 `numeric_grounding`/表证据通过；PDF 无 fitz 时回退表题页仍通过。
