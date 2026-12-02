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
| grid_layout | Move a cell range, set row height or column width, estimate width from cell contents, group/hide/show rows or columns, merge/unmerge cells, freeze or unfreeze panes. Freeze A3 keeps the first two rows visible. Excel recalculates formulas on open; moving cells does not rewrite all dependent expressions elsewhere. |
| table_contents | Duplicate headers and table style into an empty destination, or remove a table and clear its headers and values. The existing delete_table operation removes the definition and retains the cells. |

## Confirmation and Undo

The backend resolves scope and routes the prompt to a group of typed tools. Python runs the tool sequence on session-local working copies. For workflows requiring approval, the UI lists the staged operations together. Approval publishes the prepared copies. Cancel discards the command. Undo restores the prior file versions for the whole command.

For example, ask “Duplicate table X with empty rows at G1 as BlankX, then remove X and Y including their values.” The preview identifies the source and destination and lists both deletions. The original upload remains available after approval.
