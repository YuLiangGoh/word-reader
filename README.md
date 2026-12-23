# Word Reader

View and edit Word documents inside VS Code. Pages look the way they do in Word, and saving keeps everything in the file, including the parts Word Reader can't show.

| Format | View | Edit |
|---|---|---|
| `.docx` | ✓ | ✓ |
| `.docm` | ✓ | ✓ (macros preserved) |
| `.dotx`, `.dotm` | ✓ | ✓ |

Create an empty file called `something.docx` in the Explorer and open it to start a new document.

## Viewing
- Styles, theme fonts and colours, lists and multi-level numbering, tab stops, borders and shading
- Tables with table styles, merged cells, banding and column widths
- Pictures (inline and floating), text boxes, equations, links, footnotes and endnotes
- Headers and footers, comments (side panel), tracked changes (coloured), tables of contents with working links
- Outline of the headings, find, word count, and zoom (Ctrl/Cmd + scroll or pinch); wide pages shrink to fit a narrow editor
- **Paper mode** shows pages on white. Switch it off with the page button to get dark pages in a dark theme

## Editing
| Action | How |
|---|---|
| Bold, italic, underline, strikethrough | Ctrl/Cmd+B, I, U, Ctrl/Cmd+Shift+X |
| Style, font, size, text colour, highlight | Toolbar. Ctrl/Cmd+Alt+1–6 for headings, Ctrl/Cmd+Alt+0 for normal text |
| Alignment, spacing, indent | Toolbar |
| Lists | Toolbar, or type `* ` or `1. ` at the start of a paragraph. Tab and Shift+Tab change the level, Enter on an empty item ends the list |
| Tables | Toolbar to insert. Right-click for rows, columns, merging and cell colour; drag a column edge to resize; Tab moves between cells and adds a row at the end |
| Pictures | Toolbar, paste, or drag in while holding Shift. Click one and drag its corner to resize |
| Links | Ctrl/Cmd+K. Ctrl/Cmd+click opens a link |
| Check boxes | Click |
| Find and replace | Ctrl/Cmd+F |
| Page break, line break | Ctrl/Cmd+Enter, Shift+Enter |
| Save | Ctrl/Cmd+S or the **Save** button |

**Saving is manual.** VS Code's Auto Save is switched off for Word documents, so a file is never overwritten until you save it. To allow Auto Save, add this to your settings:

```json
"[word-document]": { "files.autoSave": "afterDelay" }
```

## What happens to the file
Only what you change is rewritten: other paragraphs go back exactly as they were, and styles, headers, comments, macros, charts and settings aren't touched.

## Limitations
- **No page layout.** Text flows continuously; only page breaks set in the document are shown, so page numbers and "keep with next" have no effect here. Sections all use the page size of the last one.
- **Headers, footers, footnotes, comments, text boxes and equations** are shown but can't be edited.
- **Edits aren't tracked** when Track Changes is on (a banner says so). Existing tracked changes are kept, but can't be accepted or rejected here.
- **Fields** such as tables of contents and cross-references show their last result. Update them in Word (F9).
- Charts, SmartArt and EMF/WMF pictures show as placeholders, and are kept in the file.
- Fonts that aren't installed are replaced on screen; the document keeps the original font name.
- Old `.doc` files and password-protected documents can't be opened.

## Settings
- `wordReader.paperMode` (default true): show pages on white, whatever the theme
- `wordReader.spellCheck` (default false): underline spelling mistakes while editing
- `wordReader.maxFileSizeMB` (default 50): ask before opening larger files

## Development
```sh
npm install
npm run build        # bundles dist/extension.js and dist/webview.js
npm test             # unit tests (vitest)
npm run test:e2e     # drives the extension in a real VS Code
npm run dev          # browser harness on http://localhost:5318/?file=sample.docx (add &light or &dark)
npm run fixtures     # regenerate test/fixtures
npm run package      # word-reader-<version>.vsix
```
