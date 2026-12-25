# Quality and rubric checklist

这份清单用于交付前自检。`score_estimate` 只是内部结构启发式，**不是平台评分**；最终以平台 rubric 为准。

## 1. 实际效果（任务完成度、正确性、完整性、可核验性）

- [ ] 页数满足 `case` 约束：`slide_count`/`num_slides` 为精确目标，`max_slides`/`slide_limit` 为上限；精确目标不足时补有证据的附录页，不放空白页。
- [ ] 每页标题是主张句或明确的叙事节点，不是模板占位词。
- [ ] 每个结果/结论页至少有 1 条 `evidence`，包含 `locator`、`page`、`quote`。
- [ ] 正文数字可在原文/题注中找到；没有“提升显著”这类无来源的量化表述。
- [ ] 图表与正文主张匹配；示意图/流程图明确标注，未当作实验数据；有表题时保留表题/定位，不因已有结果配图而丢弃表格引用。
- [ ] 讲稿备注能解释“为什么这一页在主线中”“证据在哪里”“边界是什么”，不是页面文字朗读；封面 notes 记录听众与计划时长（若 case 提供）。
- [ ] 模板是起始 deck 时，至少一个文本内容 skeleton 被克隆适配（保留逐页背景/形状/占位符），并在 `result.template` 中记录 `starting_deck_slides`。
- [ ] 缺失/不确定/运行失败分别说明，不用泛泛的“仅供参考”代替。

## 2. 使用增益（质量与效率）

- [ ] 相比临时手搓 PPT，能直接得到可编辑 PPTX、模板复用、页码/页脚、notes、证据映射与预览。
- [ ] 单条命令从 case 生成全套输出；失败时仍有 `result.json`。
- [ ] 模板存在时实际复用母版/版式/主题；模板缺失时有合理 fallback。
- [ ] 结果可复核：`sources` 记录输入 hash 与抽取后端，`paper_extract.json` 保留原文证据。

## 3. 创新增益

- [ ] 不是简单的“PDF 总结 + 文本转 PPT”；实现页级主张-证据绑定、图表匹配、模板适配、渲染 fidelity 声明与契约自检。
- [ ] 对无渲染器/无 python-pptx 的环境有真实可用的 fallback，并在输出中诚实标注。
- [ ] 对模板已有封面骨架的复用与对损坏模板的回退都有可验证行为。

## 4. 可靠体验

- [ ] `python scripts/paper_to_ppt.py --case ... --out ...` 在干净目录可运行；无网络依赖。
- [ ] 重复运行不会依赖上一次的临时文件；输出覆盖是幂等的。
- [ ] 非 ASCII 用户名/Windows 长路径下不因系统 temp 权限失败（临时文本放输出目录，短文件名）。
- [ ] 错误输入不会抛出未捕获 traceback 到用户；失败契约可读。
- [ ] `python-pptx`（若环境存在）能打开生成的 PPTX，并读回标题与 notes。

## 5. 生态贡献

- [ ] `SKILL.md` 的 frontmatter 只有 `name` 和 `description`，触发/非触发清楚。
- [ ] 关键契约、模板适配、故障处理有 reference，不把大段细节塞进 SKILL.md。
- [ ] 示例为合成 fixture，明确标注 illustrative；不冒充真实论文或真实测评输出。
- [ ] Skill 包只包含文本文件，≤50 个文件、单文件 ≤500KB、总计 ≤2MB，无 symlink；不写入凭证/API Key。

## 6. 常见失败模式（红队优先攻击）

1. **数字幻觉**：结果页出现原文没有的数字；审计 `numeric_grounding` 必须 fail。
2. **图不对题**：结果页配了不讨论该结果的图；题注/句子的主题词不足时宁可不配图，或改用“图表证据”页。
3. **伪渲染**：无 LibreOffice 时声称 PDF 是真实 Office 渲染；必须写 `pillow_fallback` / `layout_preview_not_office_render`。
4. **伪模板**：模板读失败却写 `template_used=true`；必须依据 builder 的 `used_template`。
5. **扫描 PDF 编造**：没有文本层却生成“结果”；必须 `no_extractable_text` 并请求 OCR。
6. **契约缺字段**：`output_contract` 键名被改写或丢失；必须原样保留顶层键。
7. **备注复读**：notes 只是 bullet 原文；审计检查逐字复制。
8. **计划与输出不一致**：`slide_plan` 页数与 PPTX/notes/预览不一致；审计硬失败。
9. **长路径/权限**：系统 temp 不可写导致 PDF 抽取失败；临时文件改放输出目录并保持短路径。
10. **坏模板遗留关系**：删除模板旧 slide 后残留 rels/content-type 指向不存在部件；审计 `relationship_targets` 必须通过。
11. **固定页数不符**：`slide_count` 被当作上限，输出少页；审计 `slide_count_exact` 必须检查。
12. **起始 deck 覆盖**：只保留封面、丢弃内容页背景/形状；`starting_deck_adaptation` 必须通过（至少克隆一个文本 skeleton）。
13. **表格静默丢失**：结果配图占满页面后表题未上版；应有表题页或明确不确定说明。
