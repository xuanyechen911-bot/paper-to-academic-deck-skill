# Template adaptation

## 支持的模板

`.pptx` 或 `.potx`，只要是可被 `zipfile` 读取的 OOXML 包。模板可以包含：

- 自定义母版/版式/主题颜色与字体；
- 品牌封面（第一页有标题/副标题文本框、装饰图形或图片）；
- 已有的起始 deck 内容页（会选取一个不含照片的文本内容页作为 skeleton，克隆并替换占位符文本；其余旧页移除）；
- notes master、媒体文件。

## 构建策略

1. 读取 `ppt/presentation.xml`、`ppt/_rels/presentation.xml.rels`、母版关系与版式 XML。
2. 从主题读取主色（`dk1/lt1/accent1/...`）与西文字体；保留模板的 theme/master/layout parts。
3. 版式选择：
   - 封面：名称/路径包含 `title`、`cover`、`封面`，且不是 content 版式；优先带 `subTitle` 占位符的版式；
   - 内容：名称/路径包含 `content`、`正文`、`Title and Content`，且有 body/obj 占位符。
4. 模板已有幻灯片时：
   - 保留第一张作为封面骨架（保留其图形/图片/版式关系），替换前几个 `<a:t>` 为标题、副标题、作者行；若封面文本节点不足，补 subtitle/author 文本框；
   - 从起始 deck 的其余页中收集所有不含照片、带 body/obj 占位符且非 Thank you/Q&A 的文本页作为 `content skeleton` 池；文本型内容页按页序循环克隆并替换标题/正文/副标题，保留逐页背景、装饰和占位符几何；图/表页仍按模板版式新建，避免与样例图片冲突；
   - 其余旧 slide/notesSlide 从包与 presentation 关系中移除，清理悬空 content-type；
   - 新内容页按所选版式新建或克隆 skeleton，带标题/正文占位符、页脚、页码与 notes；
   - `template.starting_deck_slides` 记录实际克隆的 skeleton 页数，`starting_deck_variants` 记录 pool 大小，`audit` 给出 `starting_deck_adaptation` 提示。
5. 模板没有幻灯片、没有可用文本 skeleton 或读取失败：新建干净学术主题（16:9、深蓝强调色、Arial/YaHei），并记录 fallback。`slide_count` 为精确目标时补足有证据的附录页，不补空白页。

## 重要限制

- 不保证模板的自定义动画、切换、复杂 SmartArt 或嵌入对象能被保留/复用；这些不属于本 Skill 的契约。
- 模板封面文本替换按 `<a:t>` 节点顺序进行；若模板把标题拆成很多小 run，可能只替换前几个 run，需在输出中人工检查标题是否完整。审计会检查标题是否出现在第一页。
- skeleton 只选不含照片的文本内容页；若起始 deck 的所有内容页都带照片，则回退到版式新建并记录 `starting_deck_adaptation` 警告，不复制样例照片。
- skeleton 保留已有装饰/背景，但占位符外的样例文字不会被语义改写；交付前应人工检查起始 deck 是否含示例文案。
- 模板版式若没有 `title`/`body` 占位符，脚本回退为显式文本框定位；这保证可见，但可能不遵循模板的所有占位符样式。
- 模板损坏/加密/非 OOXML 时，`template.used=false`、`template.fallback_default=true`，状态可能降为 `partial`。

## 兼容性检查

生成后可用任意 OOXML 工具验证：

```python
import zipfile
from pptx import Presentation  # 可选；Skill 不依赖它
z = zipfile.ZipFile("deck.pptx")
print(z.testzip())
prs = Presentation("deck.pptx")
print(len(prs.slides), prs.slide_width, prs.slide_height)
for s in prs.slides:
    print(s.shapes.title.text if s.shapes.title else None, s.has_notes_slide)
```

无 `python-pptx` 时，`scripts/audit_deck.py` 的 zip/XML/rels 检查仍可运行。
