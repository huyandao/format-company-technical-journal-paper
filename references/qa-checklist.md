# Structural and visual QA checklist

## Structural audit

- A4 page size and all six page-position measurements match the specification.
- Front matter is one column; the body starts in a continuous two-column section after one blank line.
- Required roles are present or explicitly marked for author confirmation.
- Chinese and English runs use the required declared fonts and sizes.
- Title is no longer than 20 Chinese characters, excluding punctuation only if the journal editor confirms that convention.
- Heading levels, list markers, figure numbers, table numbers, and equation numbers are ordered and non-duplicated.
- Tables remain native editable tables and use explicit widths.
- Half-width figures/tables are no wider than 77 mm; full-width objects are no wider than 160 mm.
- Reference entries use 6 mm hanging indents and two spaces after the bracketed number.
- No unauthorized model identifier remains in body text, headers, footers, alt text, metadata, filenames, drawings, or embedded-object labels.

## Full-page visual inspection

Inspect every rendered PNG at 100% zoom. Check:

- title block balance and the exact transition from front matter to two columns;
- about 22 Chinese characters per body line and 44 lines per full body column without forced manual line endings;
- no missing glyphs, font substitution surprises, line collisions, clipping, or overlap;
- no heading, caption, table header, or equation number stranded at a page/column bottom;
- no avoidable blank area larger than two body lines;
- stable two-column reading order and consistent gutter;
- tables centered, editable, readable, and not wider than their section;
- captions visibly paired with their figure/table and numbered in order;
- figures legible in grayscale and figure labels approximately 7.5 pt;
- formulas centered with numbers right-aligned;
- references compact but readable, with correct hanging indents;
- headers and footers within the requested distances and not colliding with text.

## Blocking failures

Do not deliver when any page has clipped content, overlapping objects, a broken table, an unreadable figure, a missing required block without a visible author query, an unresolved unauthorized model identifier, or an uninspected page after the latest change.

## Non-blocking author checks

Record a concise check when the source lacks author details, affiliations, an English title/abstract, exact author-table proportions, publication permission, bibliographic fields, or a clear classification for a visual. Do not silently invent a value.

