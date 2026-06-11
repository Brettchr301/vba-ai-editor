# VBA AI Editor

An AI-assisted code editor that lives **inside Excel**. The entire IDE — editor surface, syntax highlighting, parser/linter, file manager, diff viewer, undo/redo, and AI integration — is implemented in VBA and rendered on worksheets. No external dependencies, no add-ins to buy, no API key.

> **Status: prototype.** This was built as an experiment in how far a worksheet-based IDE can be pushed. It works, but the AI integration automates the Microsoft 365 Copilot pane via SendKeys/clipboard, which is inherently fragile and may break when the Copilot UI changes. Expect rough edges.

## What it does

- **Worksheet-based code editor** — code is rendered one line per row on an `Editor` sheet with line numbers and per-token syntax highlighting (keywords, strings, comments, numbers, operators).
- **VBA parser/linter** — a hand-rolled tokenizer plus 30+ lint rules (undeclared/unused variables, missing `Set`, unbalanced blocks, `If`/`End If` matching, suspicious patterns). It is a heuristic linter, not a compiler.
- **AI integration (no API key)** — automates Excel's built-in **Microsoft 365 Copilot** sidebar: opens the pane (`ExecuteMso "CopilotTaskPane"`), types your prompt via SendKeys, then polls the clipboard until the response stabilizes and extracts the code block. A browser fallback opens copilot.microsoft.com with your prompt on the clipboard if desktop Copilot isn't available.
- **Dashboard control panel** — a cell-based dashboard sheet whose cells trigger VBA actions when edited, which means Copilot itself (or any automation) can drive the editor by writing into cells.
- **File manager** — FileSystemObject-based directory tree rendered on a `Files` sheet: browse, open, create, delete, rename.
- **Diff viewer** — LCS-based line diff of two files, rendered side-by-side with add/delete/change coloring.
- **Code deployment** — pushes editor contents into a real VBA module in a workbook (with backup of the previous code). Requires "Trust access to the VBA project object model".
- **Undo/redo** — in-memory undo stack (100 levels) tracking cell-level edits on the editor sheet.
- **Keyboard shortcuts** — `Ctrl+Shift+E` sidebar, `Ctrl+Shift+P` parse, `Ctrl+Shift+D` deploy, `Ctrl+Shift+O` open, `Ctrl+Shift+S` save, `Ctrl+Shift+G` ask Copilot.

## Two variants in this repo

1. **Single-module variant** — `VBAIEditor.bas` (~4,800 lines, fully self-contained: Win32 declarations, parser, editor, dashboard, file manager, deployment, Copilot bridge, diff, undo/redo, and an in-module parser test suite). Import this one file into any workbook and run `StartVBAIEditor`.
2. **Modular variant** — `mod*.bas` standard modules, `cls*.cls` class modules (`clsToken`, `clsParserError`, `clsBlockStack`, `clsEditorState`, `clsFileNode`, `clsUndoAction`), and `frm*.frm` userforms (`frmSidebar` with Copilot/Files/Deploy tabs, `frmFileDialog`). Cleaner architecture, installed as an add-in.

## Building

A built `.xlsm` is intentionally not committed — build it yourself with either script (both finish in seconds):

**Option A — PowerShell (single-module .xlsm):**
```powershell
.\build_xlsm.ps1
```
Creates `VBAIEditor.xlsm` next to the script with the module imported and `ThisWorkbook` events wired for auto-start. Open it, enable macros, and the editor starts itself.

**Option B — VBScript (single-module .xlsm):**
```
cscript CreateEditorWorkbook.vbs
```

**Option C — VBScript (modular .xlam add-in):**
```
cscript INSTALL.vbs
```
Imports all `mod*/cls*/frm*` modules and saves `VBAIEditor.xlam`.

### One-time Excel setting required by all build scripts

File → Options → Trust Center → Trust Center Settings → Macro Settings → check **"Trust access to the VBA project object model"**. The build scripts import code programmatically and will fail with a clear message if this is off.

## AI setup (no API key needed)

There is **no hardcoded API key and none to configure**. The AI features drive the Microsoft 365 Copilot pane already in your Excel:

- Requires a Microsoft 365 subscription with Copilot available in desktop Excel for the in-app flow.
- Without Copilot, `Ctrl+Shift+G` offers a browser fallback (opens copilot.microsoft.com and copies your prompt to the clipboard for manual paste).

Because the bridge works via window-finding, SendKeys, and clipboard polling, keep Excel in the foreground while a prompt is running, and expect occasional misses.

## Tests

- `test_parser.vbs` — standalone parser test harness (cscript).
- `test_full.ps1`, `test_edge_cases.ps1` — open the built `VBAIEditor.xlsm` and exercise the parser end-to-end (build first).
- `test_complex.ps1`, `test_parser_bad.ps1` — attach to a running Excel instance and push known-good/known-bad code through the Dashboard/Editor sheets.
- `test_buggy_code.bas` — a deliberately broken VBA module used as a lint fixture.

## Requirements

- Windows with desktop Microsoft Excel (Microsoft 365; VBA7 and legacy declares both supported)
- Macros enabled + VBA project object model trust (see above)
- Microsoft 365 Copilot in Excel for the AI features (optional otherwise)

## Limitations (honest list)

- Copilot automation is screen-scraping by nature: UI changes, focus loss, or slow responses can break a round trip.
- The parser is a linter, not a compiler — it catches common mistakes, not everything.
- Editing in cells means worksheet limits apply (255-char highlight limit per line in some paths).
- Built and tested on one machine; treat as a prototype.

## License

MIT
