# Output contract and result.json

## 原则

`case.json` 中的 `output_contract` 是外部验收接口，不是建议。脚本会：

1. 递归读取 `output_contract`（也识别 `output_contract_fields`/`contract`/`required_fields`）；
2. 保留每个键的原始拼写，在 `result.json` 顶层写入同名键；
3. 同时写入 `contract_fields`、`contract_values`、`missing_contract_fields`，便于核对；
4. 若某个键没有直接映射，写入通用 report（请求字段、状态、摘要、artifacts、audit_passed）而不是 `value=None`；只有确实无法给出的字段才列入 `missing_contract_fields`，同时把 `status` 降为 `partial`；
5. 无论契约如何，始终输出 canonical 字段（见下）。`provenance` 键优先返回运行 provenance，而不是证据映射。

不要把 `output_contract` 的字段名改写成 snake_case；验收方可能按原键名读取。

## 常见字段别名

| 契约键示例 | result.json 值 |
|---|---|
| `case_id` / `id` / `task_id` | 输入 case 的标识（字符串） |
| `status` / `run_status` | `success` / `partial` / `failed` |
| `pptx_path` / `presentation_path` / `deck` / `editable_file` | `deck.pptx` 的绝对或可解析路径 |
| `pdf_path` / `preview_pdf` / `rendered_pdf` | `deck.pdf` 路径 |
| `preview_images` / `rendered_images` / `preview_pngs` | 逐页 PNG 路径列表 |
| `preview_dir` / `render_dir` | 预览目录 |
| `slide_plan` / `outline` / `deck_plan` / `storyline` | 完整 plan（或摘要 outline，取决于键名） |
| `slides` / `pages` / `slide_outline` | 逐页摘要列表（slide_id、layout、title、key_message、evidence_count、has_visual） |
| `evidence_map` / `evidence` / `citations` / `sources` | 页级证据映射（含 `by_slide` 与 `deck`） |
| `speaker_notes` / `notes` / `script` | `{slide_id: notes}` 字典 |
| `audit` / `validation` / `qa` / `checks` | 审计对象（checks、errors、warnings、passed、summary） |
| `limitations` / `caveats` / `scope` | 论文局限/边界列表 |
| `uncertainty` / `uncertainties` / `unknowns` | 不确定性对象列表（issue、impact、evidence、mitigation） |
| `main_result` / `key_result` / `findings` / `summary` | 主结果摘要对象 |
| `sources` / `input_files` / `paper` / `material` | 输入来源、hash、元数据与抽取后端 |
| `change_log` / `version` / `history` | 生成版本与变更记录 |
| `template` / `template_used` / `starting_deck_adapted` | 模板请求/实际使用/回退信息、起始 deck skeleton 页数 |
| `render` / `render_log` / `office_render` | 渲染后端、fidelity、warnings、页数 |
| `audience` / `target_audience` | 从 case 读取并规范化后的听众描述 |
| `duration` / `duration_min` / `talk_minutes` | 计划汇报时长（分钟，整数） |
| `brief` / `talk_brief` | 上述约束和 `target_slides`/`exact_slides` 的结构化摘要 |
| `slide_count` / `target_slides` / `exact_slides` | 实际页数、精确目标页数、是否精确 |
| `title` / `author` / `language` | 演示标题、作者、语言 |

## result.json canonical 字段

```json
{
  "case_id": "string",
  "status": "success | partial | failed",
  "pptx_path": "path or null",
  "pdf_path": "path or null",
  "preview_dir": "path",
  "preview_images": ["path"],
  "slide_plan": {
    "language": "en | zh",
    "title": "...",
    "authors": "...",
    "venue": "...",
    "year": "...",
    "slide_count": 8,
    "max_slides": 10,
    "target_slide_count": 8,
    "exact_slides": true,
    "brief": {"audience": "...", "duration_min": 10, "target_slides": 8, "max_slides": 8, "exact_slides": true},
    "narrative": "claim 1 → claim 2 → ...",
    "limitations": ["..."],
    "slides": [
      {
        "slide_id": "S01",
        "layout": "title | content | figure | table | closing",
        "title": "claim sentence",
        "subtitle": "",
        "bullets": ["..."],
        "visual": {"path": "...", "label": "Figure 1", "caption": "...", "page": 3, "schematic": false, "source": "..."},
        "table": null,
        "evidence": [
          {"kind": "sentence | figure | table | front_matter | references",
           "locator": "p. 3, Results · Figure 2",
           "page": 3, "section": "Results", "label": "Figure 2",
           "quote": "verbatim extracted source text",
           "confidence": 0.8}
        ],
        "notes": "speaker notes",
        "speaker_notes": "same as notes",
        "key_message": "...",
        "limitations": ["..."]
      }
    ]
  },
  "outline": [/* per-slide summary */],
  "evidence_map": {"deck": {}, "by_slide": {}, "locator_convention": "...", "limits": "..."},
  "speaker_notes": {"S01": "..."},
  "audit": {"passed": true, "checks": [], "errors": [], "warnings": [], "summary": {}, "score_estimate": 98.0},
  "sources": {"paper": {}, "template": {}, "input_files": [], "outputs": {}},
  "uncertainty": [{"issue": "...", "impact": "...", "evidence": "...", "mitigation": "..."}],
  "limitations": ["..."],
  "change_log": [{"version": "1.0.0", "change": "initial generation", "slide_count": 8}],
  "provenance": {"runner": "paper_to_ppt.py", "version": "1.0.0", "started_utc": "...", "finished_utc": "...", "python": "...", "platform": "..."},
  "main_result": {"title": "...", "thesis": "...", "key_findings": ["..."], "evidence_locator_example": "..."},
  "template": {"requested": true, "used": true, "path": "...", "error": "", "fallback_default": false},
  "render": {"render_backend": "libreoffice | pillow_fallback", "fidelity": "office_render | layout_preview_not_office_render", "warnings": []},
  "contract_fields": ["..."],
  "contract_values": {"...": "..."},
  "missing_contract_fields": [],
  "warnings": ["..."],
  "output_contract_original": {}
}
```

## 状态判定

- `success`：PPTX 存在；审计无 `fail`；有 PDF/PNG 预览（允许 `office_render_unavailable` 警告）；契约字段齐全。
- `partial`：PPTX 存在，但审计有硬失败、渲染失败、缺契约字段、模板回退、扫描 PDF 或图表快照 fallback 等。
- `failed`：没有可用的 `pptx_path`；`result.json` 仍需尽量保留 `case_id` 与错误信息。

## 数字与引文的证据规则

- `slide_plan.slides[].bullets` 与 `title` 中的数字必须能在 `paper_extract.full_text`（或题注）中找到；审计会逐页检查。
- `evidence[].quote` 是抽取文本原句或题注，不写成“作者认为”的转述。
- 页面定位约定：`p. N` 是抽取 PDF 的 1-based 页码；`section` 是原文标题；`label` 是 `Figure 1`/`Table 1`/`图 1`。
- 对双栏/公式/上标导致的抽取误差，`uncertainty` 中提示人工核对原 PDF 页。

## 缺失/回退/失败的区别

| 情形 | 记录位置 | 处理 |
|---|---|---|
| 模板路径缺失 | `template.error`、`uncertainty[template_not_applied]` | 用干净主题，状态 `partial` 或 `success`（取决于是否有硬失败） |
| 模板损坏 | `template.error`、`template.fallback_default=true` | 回退干净主题，明确说明 |
| 无 Office 渲染器 | `render.render_backend=pillow_fallback`、`render.fidelity=layout_preview_not_office_render` | 仍给 PDF/PNG，但提示非像素级 Office 渲染 |
| 扫描 PDF 无文本 | `uncertainty[no_extractable_text]` | 不编造结果；输出透明占位/元数据并请求 OCR |
| 图仅页面快照 | `uncertainty[figure_page_snapshot_fallback]` | 保留可见证据，提示可能含页内其他元素 |
| 契约字段无映射 | `missing_contract_fields`、`status=partial` | 不伪造值 |
