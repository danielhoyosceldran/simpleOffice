# simpleDocs

A simple word processor for everyday documents.

## Open and save

| | Formats |
|---|---|
| **Open** | `.docx`, `.odt`, `.rtf`, `.txt`, `.doc` (Word 97-2003) |
| **Save** | `.docx`, `.odt`, `.rtf`, `.txt` |

Open a file with **Open** (`Ctrl+O`), by dragging it onto the window, or with **Open with**.
Old `.doc` files are saved as `.docx`.

## Formatting

**Text**: font, size, bold, italic, underline, strikethrough, text color, highlight, and **Clear formatting**.

**Paragraph**:

- Styles: Normal, Heading 1–3.
- Alignment: left, center, right, justify.
- Bullets and numbering (multiple levels), increase/decrease indent.
- Line spacing: 1.0, 1.15, 1.5 or 2.0.
- **Space after paragraph** and **Page break before** (in the line spacing menu).

## Pictures

Use **Picture → Insert picture…**, or drag image files onto the window, to insert them at the cursor.
Supported files: `.png`, `.jpg`, `.gif`, `.bmp`, `.tif`, `.webp`.

- Pictures sit in line with the text, like a large character: align the paragraph to place them (for example, center).
- A new picture keeps its natural size but never gets wider than the page. Very large photos are reduced to 2400 pixels on the longest side, and phone photos are rotated the right way up.
- To resize, select the picture and choose **Picture → Size of the selected picture**: small, medium, large (¼, ½, ¾ of the page width) or page width.
- Pictures are kept when you save as `.docx`, `.odt` or `.rtf`, and they are printed and exported to PDF. `.txt` files keep only the text.
- Pictures in Word and LibreOffice documents are opened. Floating pictures are shown in line with the text, and you are warned.

## Find and replace

Press `Ctrl+F` to find or `Ctrl+H` to replace.

- **Next** finds the next match; **Replace** replaces the current one.
- **Replace all** replaces everything and can be undone in a single step.
- Check **Match case** for case-sensitive search.
- `Esc` closes the bar.

## Print and export to PDF

- **Print** (`Ctrl+P`) opens the standard Windows print dialog.
- **PDF** exports the document directly, using Windows' *Microsoft Print to PDF* printer.
- Pages are A4 with margins of 3 cm (left/right) and 2.5 cm (top/bottom), and a "Page N of M" footer. Page breaks are respected.

### Command line

```powershell
simpleDocs.exe document.docx --pdf output.pdf
```

Exports to PDF and exits without opening a window.

## Other features

- Undo/redo, cut/copy/paste (with formatting), spell checker.
- **Zoom**: `Ctrl` + mouse wheel, or the zoom buttons in the status bar. Click the percentage to reset to 100 %.
- Word and character count in the status bar.
- The page is always white A4, even when Windows uses the dark theme.

## Keyboard shortcuts

| Shortcut | Action |
|---|---|
| `Ctrl+N` / `Ctrl+O` / `Ctrl+S` / `Ctrl+Shift+S` | New / Open / Save / Save as |
| `Ctrl+P` | Print |
| `Ctrl+Z` / `Ctrl+Y` | Undo / Redo |
| `Ctrl+B` / `Ctrl+I` / `Ctrl+U` | Bold / Italic / Underline |
| `Ctrl+L` / `Ctrl+E` / `Ctrl+R` / `Ctrl+J` | Align left / Center / Right / Justify |
| `Ctrl+F` / `Ctrl+H` | Find / Replace |
| `Ctrl` + mouse wheel | Zoom |

## Known limitations

- Old `.doc` files import **text only** (no formatting). Password-protected `.doc` files cannot be opened.
- Tables become tab-separated text, and shapes and charts become `[image]` (you are warned when opening).
- Pictures cannot be cropped or rotated, and floating pictures (text wrapped around them) are not supported.
- Images in old `.doc` files are not imported.
- The editor is one continuous document: page breaks, headers and footers are not shown while editing.
- PDF export needs the *Microsoft Print to PDF* printer. If it was removed, re-enable it in Windows **Optional features**.
- Margins and footer cannot be changed yet.
