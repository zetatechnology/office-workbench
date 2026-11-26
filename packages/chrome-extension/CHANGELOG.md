# Changelog

## 0.1.0

First release of Office Workbench for Chrome.

- Open Word (.docx/.docm), Excel (.xlsx/.xlsm), PowerPoint (.pptx/.pptm), PDF and CSV/TSV files from the launcher (toolbar button): choose files or drop them anywhere on the page. Recent files can be reopened from the launcher; opening a file that is already open switches to its tab.
- Edit Excel and CSV cells, Word paragraphs and PowerPoint text as in the VS Code extension, with undo and redo. Save back to the original file (Ctrl+S) or save as a new file (Ctrl+Shift+S). PDF files are view-only.
- Unsaved changes are marked in the tab title and confirmed before closing. A file changed by another program is reloaded when the tab regains focus (or, with unsaved changes, saving asks before overwriting it).
- Large workbooks are processed in a background worker, so the page stays responsive.
- English and Japanese, following the browser's language.
- No permissions; files are read and written on your computer only.
