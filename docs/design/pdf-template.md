# PDF template tool: pick the fields once, extract them from every PDF

Status: built on branch `feat/pdf-template`, tested on one PDF (see the end).

## Goal

Many folders hold PDFs with **one fixed layout**: invoices from one supplier, certificates,
forms. The user opens the first PDF, draws a box around each value they want, names each
box, and xlknife reads the same boxes from every PDF in the folder. Each box is a column;
each PDF is a row.

## Prior art

| Tool | How it works | What we take |
|---|---|---|
| [Tabula](https://github.com/tabulapdf/tabula-java) (MIT) | Draw an area over a table in a browser UI; the area is saved as page coordinates and reused in batch (`--area top,left,bottom,right`) | Boxes stored as plain PDF coordinates, applied to a whole folder |
| [invoice2data](https://github.com/invoice-x/invoice2data) (MIT) | No drawing: a YAML template per supplier, one regex per field over the page text | Later: anchor a field to a label, so a value that moves still matches |
| OpenPDH ([author's post](https://ee.linkedin.com/in/alarpari)) | Draw labelled rectangles, match characters by coordinates, batch to JSON/CSV | Same idea as ours; no source or licence found, so nothing reused |
| Commercial zonal OCR (Docparser, Parseur) | Draw zones on a sample, name them, apply to similar documents | Confirms the workflow users expect |

The known weakness of all of them is the same: a box reads whatever sits inside it, so a
layout change gives a wrong value rather than an error. We show what each box reads while
drawing, and flag empty boxes in the output.

## How it works

1. **Pick.** In PDF to Excel, choose the new mode **Template** and click *Pick fields*. A
   window shows page 1 of the first PDF in the folder (other pages via Next/Previous).
2. **Draw.** Drag a box over a value. It appears in a side list as `Field 1` with a live
   preview of the text it reads. Rename it (the column name) or delete it and draw it
   again. Any number of boxes, on any page. The selected box shows its name on the page.
3. **Save.** The boxes are saved as a small JSON template, so the same folder, or next
   month's, can be extracted again without drawing. A saved template can be loaded.
4. **Extract.** Every PDF is read with the template: the `PDFs` sheet gets one row per PDF
   (`PDF ID`, `Source File`, `Pages`, `Signatures`) plus one column per box, in the order
   drawn.

## Reading a box

- A word belongs to a box when its **centre** is inside it, so a box drawn slightly too
  small or large still reads whole words, and never half of a neighbouring one.
- Words are grouped into lines; lines are joined with a line break (an address keeps
  its lines). Text is never changed otherwise: `021` stays `021`.
- **Rotated text is ignored**: watermarks like the diagonal "Paid" on the test invoice are
  real text in the PDF and would otherwise leak letters into the boxes they cross. A
  character counts as rotated when its text matrix is turned (its middle two values are
  not zero); pdfplumber's `upright` flag misses 45° text, as on this invoice.
- **Scanned pages**: the box is cut out of the page image and read with OCR (the `[ocr]`
  extra). The cell gets OCR confidence and the usual review highlight.
- A box on a page the PDF does not have, or that reads nothing, gives an empty cell.

## Template file

```json
{"xlknife_template": 1, "fields": [
  {"name": "Invoice Number", "page": 1, "box": [395.4, 112.0, 553.0, 124.5]}
]}
```

`box` is `[x0, top, x1, bottom]` in PDF points from the top-left, the units pdfplumber
uses, so it does not depend on screen size or zoom.

## Out of scope for the first version

Anchoring a box to a nearby label, boxes that grow with a table, rows per line item (the
Tables mode does that), a command-line run (comes with the CLI).

## Test on one PDF (definition of done for this branch)

With `wordpress-pdf-invoice-plugin-sample.pdf`, draw boxes for Invoice Number, Invoice
Date, Total Due and the To address. The output row must read `INV-3337`,
`January 25, 2016`, `$93.50` and the four address lines, with no watermark letters.
Automated tests use a generated invoice (the sample's licence is unknown, so it is not
committed): core reading, rotated text, page out of range, template save and load, and
the window drawing a box through pytest-qt.

**Result:** met. Drawn in the window by mouse events on the sample invoice, the four
boxes read exactly the values above; the saved template reloads with the same values.

Known limits of this version: OCR for a scanned page runs when the picker first shows
that page, so the window pauses for about 3 s; boxes cannot be moved or resized (delete
and draw again); clicking a box on the page does not select its row.
