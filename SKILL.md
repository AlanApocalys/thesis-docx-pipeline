---
name: thesis-docx-pipeline
description: Run a thesis DOCX restructuring workflow from a source thesis .docx and a commented format-template .docx. Use when Codex needs to 1) extract every formatting requirement from template comments without omission, 2) extract thesis body resources into Markdown, figures, tables, and equations including Word OMML and third-party equation objects such as AxMath, 3) read the extracted text bundle end-to-end and use agent reasoning to repair obvious structural mistakes before rebuild, and 4) rebuild the final thesis body Word document with preserved assets and school-specific formatting fully applied.
---

# Thesis Docx Pipeline

Use this skill when the user has:
- a source thesis `.docx`
- a format-template `.docx` whose requirements live in comments
- a goal of producing a final thesis body `.docx`

This skill is not just a thin wrapper around Python scripts. The scripts perform the heavy extraction and rebuild work, but the agent must read, reason about, and correct the extracted intermediate results before the final `.docx` is delivered.

## Core Principle

Prefer a staged workflow over a blind one-shot run:

1. Extract format requirements from template comments into `格式要求说明.md`.
2. Extract thesis resources into `文稿_extracted/`.
3. Read `thesis_content.md` end-to-end and perform an agent review pass.
4. List suspicious structure issues in the terminal and explicitly ask the user which ones should be changed.
5. After the user answers, write the confirmed corrections back into the extracted text resource files.
6. After hierarchy corrections are applied, run a second, title-only numbering review across all headings.
7. Rebuild the final body `.docx`.
8. Inspect the output in Word-oriented terms: outline levels, titles, equations, figures, tables, captions, headers, footers, margins, and spacing.

The `run_pipeline.py` script is only a convenience smoke-test entrypoint. For a final deliverable, the preferred path is extraction -> agent review -> user confirmation -> rewrite extracted text resources -> rebuild.

## Workflow

### Stage 1: Extract all format requirements

Read every comment from the template and write them into `格式要求说明.md`.

Requirements for this stage:
- Do not summarize away details.
- Do not drop any comment-derived rule.
- Preserve distinctions such as font, size, bold, alignment, line spacing, paragraph spacing, indentation, outline level, page numbering, captions, and page layout.
- If the template uses comments to define style behavior, treat the comments as the authoritative source.
- The agent must also read the template body's visible heading examples and extract the numbering style for each heading level, because comments may omit numbering-form rules.
- For heading levels, the final `格式要求说明.md` must include both the comment-derived format rules and the template-derived numbering examples.
- When a heading-format comment is anchored to a sample heading in the template, the anchored sample must be treated as the primary source for that level's numbering form.
- Only fall back to broader template scanning if the relevant heading comment has no usable anchor text.

Command:

```bash
python3 scripts/extract_format_comments.py \
  --template /path/to/template.docx \
  --output /path/to/workdir/格式要求说明.md
```

### Stage 2: Extract thesis resources

Extract the thesis body into:
- `thesis_content.md`
- `thesis_structure.json`
- `assets/figures/`
- `assets/tables/`
- `assets/equations/`

Equation-handling requirements for this stage:
- detect not only Word native OMML equations but also other embedded equation objects used in the source document, including common third-party editors such as AxMath
- preserve the original equation object payload whenever possible instead of rasterizing it
- if the source equation is an embedded object, record enough metadata to reinsert the same object type during rebuild
- do not silently convert unsupported equation objects into images unless the user explicitly accepts that fallback
- if a non-OMML equation object cannot yet be preserved, stop and surface that limitation clearly rather than degrading it to a picture
- do not classify non-equation OLE objects such as `Visio.Drawing.15` as equations; those should go through the figure/object path instead

Command:

```bash
python3 scripts/extract_thesis_resources.py \
  --input /path/to/thesis.docx \
  --output /path/to/workdir/文稿_extracted \
  --force
```

### Stage 3: Agent review of extracted text

This stage is mandatory for robustness. The agent must read `thesis_content.md` from top to bottom and identify obvious extraction mistakes before rebuild.

This stage must not silently rewrite the text resource bundle. The agent must:
- inspect the extracted text end-to-end
- collect suspicious items, especially headings that were not extracted into standard heading form
- print the issue list in the terminal
- ask the user which items should be changed
- wait for the user's response
- only then rewrite the extracted text resources and continue

Focus on mistakes that scripts often miss:
- duplicated heading numbers, such as a generated heading that repeats an original number
- marker-only pseudo headings, such as a bare `(1)` or `（1）` line incorrectly promoted to a heading
- missing fourth- or fifth-level headings where the text clearly introduces a structured list or subsection
- wrongly promoted fourth-level headings where the line is actually a lead-in sentence, not a heading
- inline formulas mis-extracted as independent display equations
- third-party equation objects mis-extracted as plain images or dropped from the resource bundle
- Visio or other non-equation OLE objects misclassified as equations instead of figures
- inconsistent heading depth across parallel structures
- figure/table/equation placeholders drifting away from the text they belong to
- heading text whose numbering form does not match the template examples recorded in `格式要求说明.md`
- small headings that were left as plain body text instead of standardized heading markup
- repeated local patterns in sibling sections where one section was fixed but structurally identical sections were not reviewed

Examples of situations that should be fixed during this review:
- `#### (4)  4 池化层` should be normalized instead of keeping both numbers
- a line like `(1)` by itself should stay body text, not become a heading
- a sequence like `外观特征匹配的具体步骤如下：` followed by `1.外观特征提取与匹配` and `2.门控 IoU 限制` usually indicates missing lower-level headings
- a very short symbol such as `Δt` should usually stay inline unless the surrounding context clearly treats it as a numbered display equation
- an AxMath or other embedded equation object should remain an equation object during extraction and rebuild, not be flattened into a bitmap just because it is not OMML
- a `Visio.Drawing.15` object should be treated as a figure object with a figure caption, not as an equation

Recommended review behavior:
- read the whole extracted Markdown, not just local fragments
- compare sibling structures across the same chapter to infer the intended pattern
- when one subsection is confirmed to contain list-like small headings, proactively scan neighboring sibling subsections for the same rhetorical pattern
- if one place contains a standardized list pattern such as `1/2/3/4 + short noun phrase + colon/body`, search the current chapter for other occurrences of the same pattern before asking the user
- compare every inferred heading level against the numbering examples extracted from the template
- prioritize heading normalization issues that the scripts failed to standardize
- prefer conservative corrections: only fix cases that are textually obvious
- present the candidate fixes to the user before patching the extracted Markdown
- patch the extracted Markdown directly only after the user confirms
- if the issue is caused by extraction logic rather than one-off content, patch the scripts too

## Review Guardrails

The review pass must avoid narrow, one-location-only fixes.

When the agent finds one confirmed heading-normalization problem, it must also:
- inspect the immediately adjacent sibling subsections under the same parent heading
- inspect later subsections in the same chapter that use parallel explanatory structures such as “包括以下几个步骤”, “包括以下几个参数”, “主要分为以下几点”, or numbered short items followed by explanatory body text
- add those parallel candidates to the same issue list instead of waiting for the user to point them out one by one

Minimum expectation for heading review:
- do not stop after the first matched issue
- do a second pass focused only on missed small-heading candidates
- explicitly compare sections with the same discourse role, for example two neighboring `5.3.x` implementation subsections

## Heading-Example Guardrails

To avoid misreading template examples:
- do not infer heading numbering from the first matching text pattern in the document
- first inspect the comment anchor for `一级标题` through `六级标题`
- record the source of each numbering example in `格式要求说明.md`, for example `批注锚点` or `正文回退识别`
- if a global scan result conflicts with a heading comment anchor, trust the anchor and treat the scan result as a false positive

Useful file to review:
- `/path/to/workdir/文稿_extracted/thesis_content.md`

Recommended terminal interaction format:

```text
发现以下可能需要修正的问题：
1. 第 X 章某处的小标题未被提取为标准四级标题：……
2. 两个并列小标题被误判成上下级：……
3. 某个编号样式与模板示例不一致：……

请回复需要修改的编号，例如：1 3
如果都要改，回复：all
如果都不改，回复：none
```

After the user replies, update `thesis_content.md` first, then continue to rebuild.

### Stage 3.5: Global heading-numbering review

This stage is also mandatory. After heading hierarchy has been corrected, the agent must run a second review pass whose only goal is to verify that every extracted heading uses the numbering form required by the template examples in `格式要求说明.md`.

Requirements for this stage:
- review all headings, not just the ones touched in the first pass
- focus only on numbering form fidelity, not heading depth
- verify that every fourth-level heading matches `(X) 标题`
- verify that every fifth-level heading matches `X) 标题`
- verify that every sixth-level heading matches `① 标题` when such headings exist
- also verify that second- and third-level headings still match `X.X` and `X.X.X`
- if a heading has the right level but the wrong numbering form, list it for user confirmation before rebuild
- do not start rebuild until this numbering review has been shown to the user and incorporated

Examples:
- `#### 容器` is not sufficient once it has been confirmed to be a fourth-level heading; it should become `#### (1) 容器`
- `##### （1） 最大池化` does not match the template if the fifth-level example is `1) 标题`
- `##### 1. 外观特征提取与匹配` has the wrong numbering family for either fourth- or fifth-level use

### Stage 4: Rebuild the final body DOCX

Rebuild only after the extracted bundle has been reviewed and corrected.

Equation-handling requirements for rebuild:
- preserve editable Word equations when the source uses OMML
- preserve third-party embedded equation objects, such as AxMath, as embedded objects whenever the extracted bundle contains the necessary object payload
- prefer object-preserving reinsertion over visual approximation
- do not replace a source equation object with a screenshot or ordinary picture unless the user explicitly allows that fallback and understands the editability loss

Command:

```bash
python3 scripts/rebuild_thesis_docx.py \
  /path/to/workdir \
  --format /path/to/workdir/格式要求说明.md \
  --output /path/to/final.docx
```

## Main Command

For a quick end-to-end smoke test only:

```bash
python3 scripts/run_pipeline.py \
  --source /path/to/thesis.docx \
  --template /path/to/template.docx \
  --workdir /path/to/workdir \
  --output /path/to/final.docx
```

This creates:
- `/path/to/workdir/格式要求说明.md`
- `/path/to/workdir/文稿_extracted/`
- `/path/to/final.docx`

Do not treat this one-shot command as the required workflow when the result must be publication-quality, because it skips the mandatory human-confirmed AI review gate.

## Coupling Rules

- The pipeline working directory is the contract between stages.
- The rebuild stage expects `格式要求说明.md` and `文稿_extracted/` to live under the same working directory unless `--format` overrides the format file path.
- The resource extraction stage writes to `文稿_extracted/` exactly because the rebuild stage looks for that directory by default.
- If the user only supplies an already-extracted directory, `scripts/rebuild_thesis_docx.py` can also accept that directory directly.
- The agent review stage sits between extraction and rebuild, and it may modify `thesis_content.md` when the extracted hierarchy is obviously wrong.
- The rebuild stage should not start until the agent has shown the issue list to the user and incorporated the user's confirmation into the extracted text bundle.

## Format-Fidelity Rules

The rebuild stage must enforce the extracted format requirements rather than only approximating them.

At minimum, verify that the generated body document correctly applies:
- A4 page size and margins
- header/footer distance
- odd/even headers and centered page numbers
- body-page numbering starts at 1 in Chapter 1 and stays continuous across later chapters; do not restart page numbers at each new chapter section
- chapter titles on their own page
- heading typography and outline levels
- body text font, size, first-line indent, and fixed 20pt line spacing
- figure captions and table captions
- editable Word equations rather than image substitutions
- preserved third-party equation objects rather than picture fallbacks when the source document used such objects

If the template clearly specifies an outline level, the final Word paragraphs should carry the corresponding outline level in the `.docx`, not merely look visually similar.

## Validation Checklist

After running the workflow, verify:
- all template comments were extracted into `格式要求说明.md`
- each heading level has a numbering-style example extracted from the template body whenever the template provides one
- `thesis_content.md` contains resource placeholders
- figures, tables, and equations exist in `assets/`
- suspicious heading cases were reviewed manually by the agent
- the user was shown the suspicious-heading issue list and confirmed which changes to apply
- the final `.docx` opens correctly in Word
- equations remain editable Word equations
- non-OMML equation objects such as AxMath remain preserved as objects when present in the source
- figure/table captions and chapter headings look reasonable
- heading outline levels are correct in Word's outline/navigation view

## Notes

- This workflow currently targets thesis body reconstruction, not cover pages, abstracts, acknowledgements, or other front/back matter that were not part of the extracted-body workflow.
- The bundled extraction script is expected to be maintained as edge cases are discovered. When the same mistake appears repeatedly, patch the script instead of repeatedly hand-fixing outputs.
- If the user asks only for one stage, run the relevant stage script instead of the full pipeline.
