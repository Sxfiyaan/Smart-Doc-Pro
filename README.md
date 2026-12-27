# SmartDoc

SmartDoc is a FastAPI application for editing working copies of Excel and Word files. Start the server from the project root with Python 3.11 or later.

~~~powershell
python -m venv .venv
.\.venv\Scripts\python -m pip install -r requirements.txt
Copy-Item .env.example .env
.\.venv\Scripts\python -m uvicorn backend.main:app
~~~

Set the model credentials in .env before starting the server. Open http://127.0.0.1:8000 for the browser UI. Use the same virtual environment to run python -m pytest -q.

## Excel milestones

1. Workbook lifecycle, worksheet management, cross-sheet data, comparison, grid and layout.
2. Batch edits, formula authoring/conversion, formula auditing, cleaning, sorting and querying.
3. Pivots/aggregations, charting, conditional formatting/validation, scenarios, comments/protection.

## Milestone 1 tools

| Tool | Operation |
| --- | --- |
| workbook_export | Byte-for-byte duplicate, CSV/XLSX conversion, selected worksheet to tabular PDF. CSV import preserves text. Export includes formula expressions. PDF is a data listing rather than a reproduction of Excel print layout. |
| manage_sheet | Create, switch active worksheet, duplicate, hide, unhide, reorder. The existing rename_sheet, delete_sheet and list_sheets tools cover the other worksheet actions. Duplication supports standard worksheets with tables. Sheets containing drawings require another copy method. |
| transfer_range | Copy a range with styles and comments, translate relative formulas on copy, link destination cells to source cells, compare values/formulas/styles, or accept selected differences by copying the selected cells. Comparison returns a count and up to 100 differences. Use the existing add_formula tool to author cross-sheet lookups. |
| consolidate_sheets | Stack sheets with matching headers into a new master sheet, using formulas that link back to source cells. Existing rows refresh when opened in Excel; newly added source rows require a new consolidation. |
| grid_layout | Move a cell range, set row height or column width, estimate width from cell contents, group/hide/show rows or columns, merge/unmerge cells, freeze or unfreeze panes. Freeze A3 keeps the first two rows visible. Excel recalculates formulas on open; moving cells does not rewrite all dependent expressions elsewhere. Autofit estimates width from stored cell text, so it measures formulas by their formula text. |
| table_contents | Duplicate headers and table style into an empty destination, or remove a table and clear its headers and values. The existing delete_table operation removes the definition and retains the cells. |

## Confirmation and Undo

The backend resolves scope and routes the prompt to a group of typed tools. Python runs the tool sequence on session-local working copies. For workflows requiring approval, the UI lists the staged operations together. Approval publishes the prepared copies. Cancel discards the command. Undo restores the prior file versions for the whole command.

For example, ask “Duplicate table X with empty rows at G1 as BlankX, then remove X and Y including their values.” The preview identifies the source and destination and lists both deletions. The original upload remains available after approval.

## Excel milestone 2 tools

| Tool | Operations |
| --- | --- |
| batch_cells | Fill a numeric series, replace literal text, or update matching values across a bounded range. A null replacement clears matching cells. |
| edit_formulas | Write or repair a formula across a range with translated relative references, inspect its functions and references for explanation, or convert it to a saved value. Conversion requires usable cached results from a calculated workbook. SmartDoc does not calculate Excel formulas. |
| audit_formulas | Inspect stored Excel errors, missing worksheets, unresolved names, external workbook references, and cycles among formulas within the selected range on one sheet. External links are flagged for inspection; SmartDoc does not contact their targets. |
| clean_data | Trim and standardize casing, fill blanks, parse dates with an explicit input format, normalize currency, split/merge selected columns, or parse pasted CSV into cells and optionally a named table. |
| query_table | Apply AND/OR conditions and stable multi-key ordering to a headered table. Read-only queries return up to 100 matching rows and the total count. In-place sort rewrites the selected rectangle. Saved filters use Excel filter criteria and update row visibility, requiring at least worksheet scope. |

These tools accept XLSX files. For CSV input use workbook export to create XLSX first. Mutations stage on the working copy for combined review. The preview includes before/after samples. Audits, queries and formula explanations do not create edited files.

## Excel milestone 3

| Tool | Supported commands |
| --- | --- |
| pivot_summary | Group one column by another using sum, count, average, minimum or maximum. Generate a static summary or a native PivotTable with an embedded cache and a grand total. Reconfigure a SmartDoc pivot by name on its output sheet. Use nonempty text/numeric source data and distinct headers. |
| edit_chart | Create, replace, restyle or delete bar, line, pie, scatter, combo and waterfall charts. Restyling keeps the existing anchor and references. Combo uses a bar and a line. Waterfalls use floating stacked columns and a hidden data sheet with a snapshot of numeric deltas; the running total must stay nonnegative. |
| range_rule | Add color scales, icon sets, numeric highlight rules, dropdowns and whole-number or decimal constraints. |
| what_if | Write Base/Bull/Bear scenarios, one-variable sensitivity results or a bracketed goal-seek result on a fresh worksheet. The evaluator supports numeric constants, same-sheet references, parentheses and the four basic arithmetic operators. Results are snapshots. Baseline cells stay untouched. |
| cell_thread | Add, reply to and resolve a native Excel threaded comment. Thread operations update the relevant package relationships, person list and comment XML. Workbook rewrites that would discard native threads are restricted. |
| cell_note | Add or annotate a classic Excel note. For an actual discussion thread use cell_thread. |
| sheet_protection | Enable/disable passwordless sheet protection, lock/unlock selected cells and mark formula cells locked. Unlock designated input ranges before enabling sheet protection. Password-protected sheets must be unlocked by their owner in Excel. |

A combined workflow can freeze rows, sort the data, add a chart and set an input constraint with one approval. Download the result and use **Undo** to return to the earlier versions. Native-thread encoding follows the [Microsoft threaded comment specification](https://learn.microsoft.com/en-us/openspecs/office_standards/ms-xlsx/42f9b03d-9662-4204-9783-dbeb324a691c).

## Word milestone 1: structure and formatting

Upload a DOCX, Markdown file, or text-bearing PDF in the edit workflow. To start without an upload, choose Word and ask for a blank document. User commands can use ordinary numbering ("section 2"); the tool schemas use zero-based indexes. A DOCX edit operates on the session working copy. Review the combined changes before publishing, download the result, or Undo the entire command. The activity log associates W1 operations and their targets with the initiating command.

| Tool | Supported commands | Limitations |
| --- | --- | --- |
| word_file | Create a blank DOCX, duplicate a DOCX template byte for byte, import Markdown or PDF text, export DOCX, Markdown, or PDF. Use the existing draft_from_template tool for replacements in a template. | Text conversions cover paragraphs and H1-H6 Markdown headings. PDF import requires extractable text on every page. Images, styling, tables, comments and revisions require DOCX for fidelity. Markdown export rejects tables. PDF export requires LibreOffice on PATH or in its standard Windows/macOS location. |
| word_metadata | Read or set title, author, subject, keywords and description. Clear a property with an empty string. | Whole-file scope. Reading generates no edited copy. |
| word_structure | Inspect sections, navigate to a section or explicit page block, add page and section breaks, append/reorder/delete sections, remove a break while keeping text, set orientation and equal-width columns. Move/delete an explicit page block in a single-section document. | Navigation returns a location and excerpt. Page blocks use explicit paragraph page-break-before boundaries. Word determines physical pages. Inline page breaks cannot be used for page-block edits. Section deletion and break removal have different previews. |
| word_running_content | Replace or clear a section's default, first-page or even-page header or footer. Add literal labels and dynamic PAGE, DATE or TITLE fields. | Replaces the selected running content in full. First-page settings affect both the header and footer. Odd/even mode applies to the whole document and requires whole-file scope. The preview identifies these changes. |
| word_outline | Set a paragraph to H1-H6, promote/demote a heading, move a paragraph within its section. Use the existing Word paragraph tools to create, edit, delete or apply a named style. | Heading levels range from 1 to 6. A paragraph move cannot cross a section boundary. |
| word_toc | Insert a clickable TOC before a body paragraph or at the start. Update a SmartDoc TOC after renaming headings or changing levels. | Uses built-in H1-H6 body headings and a single SmartDoc TOC. Word refreshes the field result, including physical page numbers. |
| word_format | Change bold, italic, underline, font, point size, RGB color or highlight. Set paragraph alignment or line spacing, or update a named paragraph style throughout a document. | For a text selection, specify one exact occurrence in one body paragraph. A selection can span formatted runs; splitting a field or drawing is rejected. Global style changes require whole-file scope. |

For example, ask "Make section 2 landscape with two columns", "Set the default footer in section 2 to Confidential followed by the page number", or "Make the Heading 2 style navy and set Normal line spacing to 1.15". Word recalculates dynamic fields. SmartDoc requests an update on open when it inserts a field or refreshes the TOC, so Word may ask permission. SmartDoc does not calculate a physical page count.

Word milestone checks run with `python -m pytest -q tests/test_word_milestone1.py`. They reopen the saved DOCX, inspect package relationships and XML, compare untouched content, and exercise approval, cancellation, and Undo. Where LibreOffice is installed the validity helper also renders outputs to PDF.

## Word milestone 2: content and graphics

PNG, JPG and JPEG files can be uploaded alongside a DOCX in the same session. Word changes still use working copies and the existing combined review, publish and Undo flow. The language model drafts or rewrites prose; the content tool applies the supplied text and does not independently generate writing.

| Tool | Supported commands | Limitations |
| --- | --- | --- |
| word_content | Insert or replace paragraph text, remove one exact sentence, delete a heading section with its subordinate paragraphs, or move that section. | Section targets must be unique exact built-in H1-H6 headings. Sentence deletion requires an exact unique phrase. SmartDoc does not infer page-based boundaries. |
| word_list | Convert a paragraph to a bullet, numbered item, checklist glyph, shaded callout, blockquote, or normal paragraph. | Uses built-in single-level Word list styles. Checklist marks are text glyphs, not interactive form controls. |
| word_table | Apply a built-in table style, sort data rows by one column, set a row height or column width, or merge a rectangular cell range. Existing row/column tools add or remove table dimensions. | Sorting compares cell text case-insensitively and treats the first row as a header. Advanced border presets and multi-level sorting are not supported. |
| word_graphic | Insert, resize, align, caption or delete uploaded PNG/JPEG images. Insert, resize, align or delete a plain-text equation. Insert, resize, align or delete a rectangle, circle, ellipse, arrow or line. | Equations remain editable text, not Office Math. Shapes use basic VML and have no text/fill customization. Unsupported/complex equation and graphic formats return an error. Word controls final layout and pagination. |

W2 checks run with `python -m pytest -q tests/test_word_milestone2.py`. They reopen each changed DOCX, parse package XML and verify internal relationship targets; when LibreOffice is available, the shared validity check also converts each output to PDF.
## Word milestone 3: references, review, audit and cross-file work

W3 uses the same session working copies and review/Undo flow. Read-only audits and revision/comment listings do not publish edits. Word recalculates footnote/endnote and cross-reference fields when opened; SmartDoc does not paginate or refresh fields itself.

| Tool | Supported commands | Limitations |
| --- | --- | --- |
| word_reference | Add, edit or remove footnotes/endnotes; insert inline citation text, a numbered references list, or a clickable REF field to a paragraph bookmark. | Bibliography sources are supplied as text. Word updates reference fields on open. |
| word_revision | Create tracked paragraph replacements tagged as spelling, grammar, clarity, tone or other; list revisions and accept/reject by ID or category. | Replacement is limited to a unique text occurrence in a paragraph and rejects ranges crossing comments or drawings. SmartDoc category labels are stored in the Word revision author field. |
| word_comment | Add an anchored comment, reply in a comment thread, list comments or resolve a thread. | Comment anchors target body paragraph runs. |
| word_audit | Report heading-level skips, empty headings, unmarked table header rows and images missing alt text; extract body paragraphs for LLM proofreading suggestions. | Audit is read-only. Custom brand/legal rules, contrast and physical page layout are not checked; proofreading extraction is bounded by the tool response. |
| word_crossfile | Insert a selected XLSX/CSV range as a Word table and explicitly refresh its snapshot from the source later. | Values are snapshots. SmartDoc does not maintain an automatic live Word/Excel link or insert linked Excel charts. Refresh requires the source file in the same session and unchanged range dimensions. |
| word_mail_merge | Replace `{{Header}}` placeholders in a DOCX template for each CSV/XLSX row and generate one DOCX containing the resulting letters. | Output is a combined DOCX of up to 500 recipients. Header/footer paragraphs and body/table placeholders are supported; images, conditional rules and separate per-recipient files are not. |

W3 checks run with `python -m pytest -q tests/test_word_milestone3.py`. The checks reopen DOCX outputs, parse package XML and validate internal relationship targets; PDF rendering is skipped automatically when LibreOffice is unavailable.