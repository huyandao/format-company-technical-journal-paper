---
name: format-company-technical-journal-paper
description: Format an existing Chinese or bilingual research-paper DOCX for the company Technical Journal submission standard, including A4 geometry, Chinese and English front matter, two-column body text, heading hierarchy, editable three-line tables, figures, captions, equations, references, confidentiality checks, structural audits, and mandatory full-page render QA. Use when Codex is asked to typeset, reformat, normalize, or verify a manuscript against the company's 技术学报论文排版要求. Do not use to create the scientific content from a postdoctoral report; use the report-to-paper skill first.
---

# Format Company Technical Journal Paper

Apply the company Technical Journal layout to an existing manuscript without changing its scientific claims. Preserve a separate source file and deliver a new DOCX.

## Required companion skill

Use the `documents` skill for every DOCX operation. Read its complete `SKILL.md` before editing. Follow its artifact-operation marker, bundled runtime, `render_docx.py`, full-page PNG inspection, and final-delivery rules exactly.

The company specification overrides generic document design presets. Do not open a template picker: the user-provided journal rules are the visual authority.

## Environment gate

Before running any bundled script, prefer the configured Codex workspace Python and run:

```bash
python scripts/check_environment.py
python scripts/check_environment.py --require-render
```

Require Python 3.10 or newer. If the current interpreter is incompatible, look for a compatible configured or already-installed interpreter and rerun the check. If none exists, stop and report the required version; do not install or replace Python without explicit user approval.

If packages are missing, first try the configured workspace runtime. Otherwise report the missing packages and request approval before installation. After approval, create a task-local virtual environment outside the Skill directory and install from `requirements.txt`, or `requirements-render.txt` when standalone render dependencies are needed. Never install globally or modify the user's system Python. Rerun the environment check after installation.

`soffice` and `pdftoppm` are external render tools and cannot be installed by pip. If `--require-render` reports either missing, use the bundled document runtime when available; otherwise report the missing tool and request approval before any system package installation.

## Load the references

- Read [references/format-spec.md](references/format-spec.md) before mapping or formatting.
- Read [references/mapping-schema.md](references/mapping-schema.md) before creating the role map.
- Read [references/qa-checklist.md](references/qa-checklist.md) before structural and visual QA.

## Workflow

### 1. Preserve and inspect

1. Run `scripts/check_environment.py --require-render` and resolve failures according to the environment gate.
2. Copy the source manuscript to a task-local working directory; never overwrite the source.
3. Run `scripts/inspect_manuscript.py SOURCE.docx --out inventory.json`.
4. Inspect the inventory and the source render. Identify front matter, body start, heading levels, captions, figures, tables, equations, references, author-information tables, and existing section breaks.
5. Check for missing title/author/affiliation/abstract/keywords fields. Use visible placeholders or an author-query list; never invent personal or experimental information.

### 2. Create an explicit role map

Create `mapping.json` using `references/mapping-schema.md`. Use zero-based indices from the inventory. Confirm ambiguous roles by context rather than typography alone.

Do not apply formatting until the map covers every relevant object. Keep unclassified prose as body text. If title, body start, or reference boundaries remain genuinely ambiguous, ask the user before proceeding.

### 3. Format deterministically

Immediately before the first edit command, run the `documents` artifact-operation marker exactly once with operation kind `edit`, expected output count `1`, and format `docx`.

Run:

```bash
python scripts/format_manuscript.py SOURCE.docx OUTPUT.docx --mapping mapping.json
```

The script applies the stable base rules. Use targeted `python-docx` or OOXML edits afterward for document-specific issues such as:

- full-width figures or tables that need continuous one-column sections;
- equations whose source representation cannot support centered bodies and right-aligned numbers;
- author-information tables whose column proportions depend on a supplied journal example;
- complex captions, cross-references, or floating drawings.

After a targeted edit, rerun all audits and render QA.

### 4. Protect content and confidentiality

- Do not rewrite, shorten, translate, or "improve" scientific content unless separately requested.
- Do not fabricate authors, affiliations, funding, references, values, units, figure labels, or experimental details.
- Replace model identifiers only when the user has identified them or authorizes a supplied replacement list. The allowed neutral expression is `某车型`.
- Search body text, captions, drawings, headers, footers, metadata, and filenames for model names and confidential identifiers. Report unresolved risks.
- Keep tables editable. Do not convert a table into an image.
- Preserve figure meaning in grayscale; use markers, line types, labels, or patterns in addition to color.

### 5. Audit structure

Run:

```bash
python scripts/audit_manuscript.py OUTPUT.docx --mapping mapping.json --out audit.json
```

Treat every `error` as blocking. Review each `warning`; fix it or record a precise author-check item. Also inspect page/section XML, styles, drawing sizes, table editability, numbering order, and metadata when the script cannot establish intent.

### 6. Render and inspect every page

Generate a task-local fontconfig file before rendering so the isolated renderer can display Chinese fonts without changing the DOCX declarations:

```bash
python scripts/make_fontconfig.py --output qa-fonts.conf --cache-dir fontconfig-cache
FONTCONFIG_FILE=/absolute/path/qa-fonts.conf python /path/to/documents/render_docx.py OUTPUT.docx --output_dir rendered
```

Use the canonical `documents/render_docx.py` with the bundled Python runtime. Inspect every `page-<N>.png` at 100% zoom, including unchanged pages after the final edit. The fontconfig file is a QA-only renderer aid; do not ship it or use it to rewrite the requested Word font names.

Repeat edit → audit → render → full-page inspection until all pages pass. Do not deliver a DOCX with:

- orphaned headings or captions;
- clipped or overlapping content;
- large avoidable blank areas;
- broken two-column flow;
- figures or tables exceeding 77 mm in a half column or 160 mm full width;
- unreadable grayscale figures;
- missing Chinese glyphs or incorrect Latin fonts;
- a final column/page with less than two lines of usable text when the layout can be corrected.

If LibreOffice is unavailable, follow the `documents` fallback and disclose that visual QA was not completed. Any other render failure must be fixed before delivery.

## Output contract

Return only the final formatted DOCX unless the user asks for the inventory, map, audit JSON, rendered pages, or change report. State unresolved author checks concisely. Do not claim compliance with ambiguous or missing requirements.
