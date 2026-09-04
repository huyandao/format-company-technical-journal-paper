# Company Technical Journal format specification

## Contents

1. Interpretation rules
2. Page and column geometry
3. Chinese front matter
4. English front matter
5. Body and headings
6. Tables, figures, and equations
7. References and author information
8. Confidentiality and unresolved source requirements

## 1. Interpretation rules

Apply the explicit company requirement over Word defaults. Preserve the manuscript's content and ordering unless layout requires a section break or object relocation. Chinese Word font-size names map to points as follows:

| Chinese size | Points |
|---|---:|
| 二号 | 22 pt |
| 四号 | 14 pt |
| 五号 | 10.5 pt |
| 小五 | 9 pt |
| 六号 | 7.5 pt |

Use these font substitutions only when the exact Windows font is unavailable during rendering:

- 宋体 → SimSun if installed; otherwise Songti SC for visual QA.
- 黑体 → SimHei if installed; otherwise Heiti SC for visual QA.
- 楷体 → KaiTi if installed; otherwise Kaiti SC for visual QA.
- Latin text → Times New Roman. Do not silently substitute the declared DOCX font even if the renderer uses a fallback.

One `行` of paragraph spacing is interpreted as one line at that paragraph's font size. For example, three lines before a 22 pt title is 66 pt; half a line around 10.5 pt author text is 5.25 pt.

## 2. Page and column geometry

- Paper: A4 portrait, 210 × 297 mm.
- Margins: top 25 mm, bottom 10 mm, left 14.5 mm, right 14.5 mm.
- Header distance: 15 mm from top edge.
- Footer distance: 15 mm from bottom edge.
- Front matter through English keywords: one column.
- Leave one blank body-sized line after the English keywords, then switch continuously to a two-column body.
- Body target: approximately 22 Chinese characters per line in each column and 44 lines per page/column.
- Use a line-and-character document grid where supported. With the specified vertical text area, use a line pitch of about 337–338 twips for 44 lines. Treat exact line/character counts as a rendered-layout target, not a reason to distort words or add manual line breaks.
- Keep at least two useful text lines in each page/column when feasible. Avoid large blank areas.

## 3. Chinese front matter

| Role | Font | Size | Alignment | Spacing and line rule |
|---|---|---:|---|---|
| Chinese title | 黑体, bold | 22 pt | centered | ≤20 Chinese characters; 66 pt before, 22 pt after; single |
| Chinese author names | 楷体 | 10.5 pt | centered | 5.25 pt before/after; single |
| Chinese affiliations | 楷体 | 7.5 pt | centered | 0 pt before/after; single |
| `摘要：` label | 黑体, bold | 9 pt | justified | 1.25 multiple |
| Chinese abstract content | 宋体 | 9 pt | justified | first-line indent 2 characters; 1.25 multiple |
| `关键词：` label | 黑体, bold | 10.5 pt | justified | first-line indent 2 characters; 1.25 multiple |
| Chinese keyword content | 宋体 | 10.5 pt | justified | 1.25 multiple |

If all authors share one department, omit affiliation superscripts and give one full department/section name. Do not invent numbering or department details.

When a label and content share one paragraph, apply label and content fonts to separate runs. The paragraph's first-line indent applies to the whole line.

## 4. English front matter

Use Times New Roman for every English run and English punctuation. Insert one space after English punctuation where grammar requires it.

| Role | Font | Size | Alignment | Spacing and line rule |
|---|---|---:|---|---|
| English title | Times New Roman | 14 pt | centered | sentence-style capitalization; 42 pt before, 14 pt after; single |
| Author Name | Times New Roman, bold | 10.5 pt | centered | 5.25 pt before/after; single |
| Author department | Times New Roman, italic | 7.5 pt | centered | 0 pt before/after; single |
| `Abstract:` label | Times New Roman, bold | 10.5 pt | justified | 1.25 multiple |
| English abstract content | Times New Roman | 10.5 pt | justified | 1.25 multiple |
| `Key words:` label | Times New Roman, bold | 10.5 pt | justified | 1.25 multiple |
| English keyword content | Times New Roman | 10.5 pt | justified | 0 pt before/after; 1.25 multiple; initial word capitalized |

Do not mechanically lowercase acronyms, proper nouns, chemical formulas, or established technical symbols when normalizing the English title.

## 5. Body and headings

- Front matter is single-column; body is two-column.
- `0 前言` is a level-1 heading, not an unnumbered decorative title.
- Level 1: 14 pt 宋体, regular, 0.5 line before/after, single, keep with next.
- Level 2: 10.5 pt 黑体, bold, 0.2 line before/after, single, keep with next.
- Level 3: 10.5 pt 宋体, regular, 0 pt before/after, single, keep with next.
- Body: 10.5 pt 宋体, justified, 0 pt before/after, single, first-line indent 2 Chinese characters unless the paragraph is a list, caption, equation, or other exception.
- First-level in-text points: Arabic digit plus closing parenthesis, e.g. `1)`.
- Nested points: lowercase Latin letter plus closing parenthesis, e.g. `a)`.
- Use real Word numbering when changing list structure. Do not insert fake bullet glyphs.
- Enable widow/orphan control and keep headings with following text. Visual QA decides whether a manual page/column break is needed.

## 6. Tables, figures, and equations

### Tables

- Table text: 7.5 pt; Chinese in 宋体, Latin in Times New Roman.
- Center the table with zero paragraph/table indent.
- Keep within the available column width. If meaning would suffer, place the complete table in a full-width one-column section, maximum 160 mm.
- Prefer editable three-line tables: top rule, header-bottom rule, bottom rule; no vertical rules or internal body grid unless meaning requires one.
- Repeat header rows across pages. Let rows expand; never use fixed heights that clip content.
- Table title: 9 pt 宋体, 0.5 line before, single, keep with table. Number sequentially as `表1`, `表2`, ...
- Never substitute a screenshot for an editable table.

### Figures

- Center figures with no paragraph indent.
- Half-column maximum width: 77 mm.
- Full-width maximum width: 160 mm.
- Figure lettering target: 7.5 pt and legible in the rendered output.
- Encode categories by markers, line styles, labels, or patterns as well as color so grayscale printing remains clear.
- Set the paragraph immediately above a figure to 0.5 line after when it is ordinary body text.
- Figure caption: 9 pt 宋体, centered, single, 0.5 line after, keep with the figure where practical. Number sequentially as `图1`, `图2`, ...

### Equations

- Equation body centered; equation number right-aligned on the same line.
- Use 10.5 pt for surrounding equation text and number.
- Prefer tab stops or native equation layout. Avoid rasterizing equations.

## 7. References and author information

- Reference heading `参考文献`: 10.5 pt 黑体, bold, centered, 1 line before/after, single.
- Reference entries: 7.5 pt 宋体, single, 0 pt before/after, hanging indent 6 mm.
- Put two spaces between the reference number and entry text, e.g. `[1]  Author...`.
- Do not invent, complete, or "correct" bibliographic fields without a source. Preserve unresolved DOI, page, year, or author issues as checks.
- If an author-information table is present, use 9 pt for names and 7.5 pt for personal information; 0 pt before/after and single spacing. Keep one blank line between author tables.
- The supplied rule refers to column proportions from an unavailable example table. Preserve supplied proportions or ask for the example; do not invent ratios.

## 8. Confidentiality and unresolved source requirements

- The manuscript must not expose a vehicle model. Replace an identified model with `某车型` after user authorization.
- Check text, headers, footers, drawings, alternative text, metadata, filenames, and embedded object labels.
- Confirm permission to publish company geometry, simulation images, Pareto data, test photos, author affiliations, and project identifiers.
- The source requirements do not state a precise gutter width, header/footer content, author-table proportions, or bibliographic style beyond typography. Preserve a supplied example/template or record these as author checks.

