# Targeted Word report revisions

Use when editing an existing DOCX. Start from the latest file the user named, inspect the actual content and formatting, and write a separate copy. Use an older report as a style example only within the current request. Render a baseline when the user expects the rest of the report to stay visually identical.

## Data tables

1. List the target tables by caption or location. Apply three-rule styling only to the specified body data tables. Preserve cover information tables, layout tables, and grid lines visible inside evidence images. Retain cell text, merged cells, column widths, font sizes, and caption position unless the request covers those properties.
2. If the course gives no other values, use 1.5 pt for the top and bottom rules and 0.75 pt below the header (OOXML `w:sz` 12 and 6 in eighths of a point). Clear or explicitly suppress side, inside vertical, and data-row borders. For an existing table, inspect inherited table styles, row-level exceptions and direct cell borders. Remove conflicting overrides in the selected table and set the header rule without introducing doubled lines on the following row. For a multi-row header put the rule below its last row.
3. Keep the caption with the table and its header with the first data row. Mark the header rows as repeating if a data table may span pages. Avoid keeping all data rows together when a long table must split. Inspect the first row and actual border rendering at each page break.

## Numeric citations

1. Identify the paragraph roles and source mapping before formatting. Include body, captions, table cells, and any citations embedded in reference descriptions. Exclude bibliography entry labels, array indices, equation/table/figure labels and bracketed program text. The entry label `[4]` at the start of a bibliography entry stays on the baseline even if the description cites `[3]`. Follow the course's punctuation, bracket and citation order rules.
2. Search each paragraph's visible text, including full-width `［1］` or split brackets and digits, and map each confirmed match back to its character offsets in the Word runs. Split only at the match boundaries, preserve run properties and container structure (including hyperlinks), and apply native superscript to the whole marker. Leave adjacent punctuation and prose on their original baseline. Normalize the bracket style only if requested or required by the course. Do not rewrite the paragraph through its plain-text property or apply a global bracket regex. Treat field-generated citations as fields.
3. Check each marker against its source list and first-use sequence where required. Inspect the count and full marker spans, not just individual runs. Check reference labels, surrounding formatting and PDF glyphs. The bundled `report.py audit` reports complete bracket runs and selected structural issues, so manually verify cases split across runs or inheriting styles.

## Pagination and contents

1. Inspect every physical page for unintended blanks, images orphaned from their explanation or caption, table headers left behind, and excessive spill from the references. Put evidence beside its discussion and group related plots if legible. Fix paragraph/table page controls and redundant spacing before changing required margins or fonts. Move a short table and its introduction as a unit if that prevents a stranded header.
2. Once the layout is stable, update the entire TOC in Word, repaginate, refresh page numbers, and compare every affected entry with the displayed page number in its section. A physical page index and a printed page number may differ after unnumbered front matter or a section restart. Record both in checks as needed. Inspect the resulting pages because updating the TOC can move body content.

## Cover changes

| User request | Scope |
|---|---|
| Replace with template exactly; user will fill it | Bring over the specified cover with its original title, logo, labels, placeholders, prefilled fields and prompts. Preserve separate fields and line breaks. |
| Use the template and fill it | Use the original template cover. Fill the confirmed values in their original slots, then center each entered value within its own field or underline unless the course or user specifies different alignment. Verify the center against the field itself. Keep the labels, logo, title, date placement, and section layout. Leave unknown values blank and follow the requested treatment of prompts. |
| Align or remove prompts on the filled cover | Work on the exact filled file named. Change only the selected value cells or fields. Align each value on its own line; use paragraph alignment, tabs or a border as appropriate to the existing template, avoiding space padding. Remove only identified instructional prompts when requested; if none are present, record that observation. |

For a template transplant, find the true cover boundary in the rendered document and identify the section break. If copying nodes between DOCX packages, verify relationship targets for logo and header/footer parts, plus styles and numbering references. Preserve page setup, section linkage, and numbering restart. Local alignment generally needs a change to the existing cover paragraphs only.

Render before and after with the same Word settings, fonts, DPI and field-update policy. For a cover-only edit, compare every non-cover page (PNG hashes or decoded pixels), then check that logo, title, labels, date and the rest of the cover remain correctly positioned against the baseline. If the body changed, inspect section setup, header/footer links, accidental broad edits and field refresh. The render script supports `-PreserveFields` for both comparison copies when a field refresh is outside the change. Deliver the exact checked file.

## Worked example from a robotics report

Three body data tables received the three rules, and the cover table and task-list image retained their layouts. Eleven citation markers used superscript, including a citation inside one bibliography description. Grouping the result figures with their analysis and correcting table and reference breaks produced a nine-page report. The final reflection was on physical page 9 and printed page 6; the TOC used 6. The filled-cover revision changed only six value fields and their underline lengths. Before/after rendered pages 2–9 matched. The counts, labels and pagination in this example describe that report.
