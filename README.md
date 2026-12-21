# simpleOffice

A lightweight office suite **for Windows** with only the essentials of each program:
the options you use every day, in fast, native apps.

| App | Status | What it is | Guide |
|---|---|---|---|
| **simpleSheet** | v0.1 | Spreadsheet: open, edit and save CSV and XLSX | [docs/simpleSheet.md](docs/simpleSheet.md) |
| **simpleDocs** | v0.1 | Word processor: open, edit and save DOCX, ODT, RTF and TXT (and open DOC) | [docs/simpleDocs.md](docs/simpleDocs.md) |
| simpleSlides | Planned | Presentations | – |

## Install

Run the single installer (`simpleOffice-<version>-setup-x64.exe`) and pick the apps you want.

- Installs per user, no administrator rights needed (or for all users if you choose).
- Each app gets its own Start menu entry and appears in **Open with**:
  - simpleSheet: `.csv`, `.xlsx`
  - simpleDocs: `.docx`, `.odt`, `.doc`, `.rtf`
- Run the installer again to add or remove apps.
- Nothing else to install: the .NET runtime and Windows App SDK are bundled.

Requires Windows 10 (version 2004) or later.

## Common features

- Open a file by dragging it onto the window, or with **Open with**.
- Light and dark theme follow Windows.
- Standard shortcuts: `Ctrl+N` new, `Ctrl+O` open, `Ctrl+S` save, `Ctrl+Shift+S` save as,
  `Ctrl+Z` / `Ctrl+Y` undo / redo.

## Build from source

See [docs/building.md](docs/building.md).
