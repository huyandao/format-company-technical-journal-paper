# Manuscript role-map schema

Use zero-based indices from `inspect_manuscript.py`. Paragraph indices refer to `Document.paragraphs`; table indices refer to `Document.tables`.

## Minimal example

```json
{
  "paragraph_roles": {
    "title_zh": [0],
    "authors_zh": [1],
    "affiliations_zh": [2],
    "abstract_zh": [3],
    "keywords_zh": [4],
    "title_en": [5],
    "authors_en": [6],
    "affiliations_en": [7],
    "abstract_en": [8],
    "keywords_en": [9],
    "heading_1": [10, 18, 31],
    "heading_2": [11, 14, 19],
    "heading_3": [],
    "body": [12, 13, 15, 16, 17],
    "figure_caption": [22],
    "table_caption": [27],
    "equation": [29],
    "references_heading": [40],
    "reference_entry": [41, 42, 43],
    "numbered_point": [],
    "lettered_point": []
  },
  "body_start": 10,
  "figures": [
    {"paragraph": 21, "layout": "half", "number": 1}
  ],
  "tables": [
    {"table": 0, "layout": "half", "number": 1, "three_line": true}
  ],
  "author_info_tables": [],
  "model_names": []
}
```

## Rules

- Every role value is an array, even when it contains one index.
- A paragraph may have only one primary role. Combined label-and-content paragraphs use the abstract or keyword role; the formatter styles the label separately.
- `body_start` is required and identifies the first two-column paragraph.
- `body` may be omitted. Unmapped paragraphs at or after `body_start` are treated as body unless they are empty, contain a section break, or are listed under another role.
- `figures[].paragraph` identifies the paragraph that contains the inline drawing, not its caption.
- `figures[].layout` and `tables[].layout` are `half` or `full`. The base formatter sizes both, but the agent must add continuous one-column sections around full-width objects when necessary.
- `number` is used for sequence auditing; it does not rewrite caption text.
- `model_names` contains exact confidential strings authorized for replacement with `某车型`. Leave it empty if authorization is absent.
- Use `author_info_tables` only for biography/contact tables, not normal data tables.
- Do not map a raster image as a table. Report the table as non-editable.

## Mapping method

1. Locate the Chinese title and front matter by meaning and order.
2. Locate the English block after Chinese keywords.
3. Set `body_start` to `0 前言` or the first actual body heading.
4. Use heading text, numbering, and surrounding paragraphs together to distinguish levels.
5. Pair each drawing paragraph with the nearest correct figure caption; pair each data table with its table title.
6. Locate `参考文献` and map each bibliography paragraph through the end of the list.
7. Keep author-query pages, appendices, acknowledgments, and biography tables explicit rather than treating them as body by accident.

