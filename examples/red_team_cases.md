# Red-team boundary fixtures

These are synthetic/illustrative cases used to exercise error handling. Do not submit their outputs as real results.

| Case | Fixture | Expected behavior |
|---|---|---|
| Normal Markdown paper | `sample_paper.md` | 8–9 slides, numeric grounding pass, no visual because no image file |
| PDF with text and figure | synthetic 1-page PDF with caption | PDF text extraction, figure page snapshot fallback, `uncertainty[figure_page_snapshot_fallback]` |
| Missing template path | `template_path: missing.pptx` | clean theme, `template.used=false`, `partial`, explicit error |
| Corrupt template | random bytes renamed `.pptx` | fallback default, `template.fallback_default=true`, audit still passes |
| Template with slides | generated deck used as template | first slide skeleton preserved, old slides removed, no dangling rels |
| Explicit outline | `case.json` with `slide_plan` | preserve user titles/order, fill evidence/notes/audit |
| Scanned/empty PDF | PDF with no text layer | `no_extractable_text`, no invented numbers, `partial` |
| No renderer | force `--no-render` or no LibreOffice | Pillow fallback, explicit fidelity, audit warns not fails |
| Long title | 180-char title | title size reduced, no truncation of core claim in plan; audit title presence |
| Chinese paper | 中文 Markdown with 摘要/方法/结果/局限/结论 | Chinese slides, Chinese notes, `language=zh` |
| Contract aliases | `presentation_path`, `preview_pngs`, `speaker_notes` | each original key present at top level of result.json |
| Unsupported input | `.xlsx` or missing paper | `failed`/`partial`, explicit uncertainty, no fabricated deck claims |
