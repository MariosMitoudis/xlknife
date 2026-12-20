# Word-exported test PDFs

Real PDFs written by Microsoft Word 16 (File > Save as PDF), used by
`tests/test_pdf.py`. Generated PDFs from reportlab do not reproduce how Word
lays out tables, so these catch problems the generated ones miss.

Every table has its header row(s) set to repeat on each page.

| File | Case |
|---|---|
| `repeat.pdf` | 90 rows over four pages |
| `empty_dup_header.pdf` | Header with an empty cell and a repeated name |
| `two_header_rows.pdf` | Two header rows, both repeated |
| `new_table_same_width.pdf` | A different table, same column count, at the top of page 2 |
| `row_breaks.pdf` | Tall rows that Word breaks across pages |
| `merged_empty_multiline.pdf` | A merged cell, an empty cell and a line break in a cell |

Rebuild them with `scripts/make_word_fixtures.ps1` (needs Word on Windows).
