# Simple PDF

A local-first PDF reader and editor. It is the PDF module of the Simple desktop app and runs on Linux and Windows. Nothing is uploaded; there is no account and no cloud service.

## What it does

### Read

- Continuous view that renders only the pages near the screen, so long documents stay light. Fit page, fit width, actual size or any zoom; full-screen reading; hand tool.
- Thumbnails, nested bookmarks and search in a sidebar. Search finds words across the whole document and moves between matches.
- Selectable text, links, form fields (text, check box, radio button, list, dropdown) and hidden layers as the document sets them. Fields on turned pages are filled in along the page.
- Every further document opens in its own window; a file that is already open comes to the front instead.

### Edit

- Click text and type on the page. The source font, baseline, spacing and colour are kept where the PDF gives them. Text can wrap in its box or fit on one line.
- Move, resize, turn, flip, replace, copy or delete pictures and captured artwork regions; add text and pictures; drop a picture on a page.
- Links: drag an area to add one to a web address or a page, click a link to change or remove it.
- Page marks: header, footer, page and Bates numbers, watermark, crop by dragging or by margins. Each can be removed again; crop only hides the margins.

### Comment and measure

- Highlight, underline, strike out, notes, freehand drawing, rectangles and stamps, saved as standard PDF comments that other readers list too.
- A comments panel with replies, status (accepted, rejected, completed …), author name and deletion, also for comments made in other programs.
- Distance and area with a unit and a drawing scale.

### Organize

- A page grid and the thumbnails: reorder by dragging one or several pages, turn, duplicate, delete, insert blank pages or files at a chosen place.
- Extract the selected pages, or split into files by page count, page ranges or top-level bookmarks. 
- Drag pages from anywhere: a thumbnail, a card in Organize, or the page itself. Inside the window they move; dropped outside (a folder, a mail, another window) they are saved as a PDF. Over text, hold still for a moment first, because a plain drag selects the text. The document's name in the title bar drags out the whole document.
- Drop files anywhere in the window to add them as pages. Other formats are converted to PDF, folders give their files, and a message names what became part of the document, with Undo. A single picture dropped in the middle of a page is placed on that page. On the home screen, several files dropped together become one new document.
- Page changes keep form fields, comments with their replies, links and bookmarks. Fields that would clash with a name in the open document are renamed, and the app says so.
- Bookmarks can be added, renamed (`F2`), nested, dragged or moved with `Alt`+arrow keys, and deleted.

### Fill, sign and protect

- **Forms**: put text fields, check boxes, option buttons, dropdowns and lists on a page; click one to change it, drag to move, pull its corner to resize. Forms made with Adobe LiveCycle can be filled in but not changed.
- Fill in forms; place a drawn, typed or imported signature picture. Simple then asks once whether to certify the document too; Enter and Escape mean no.
- **Certify**: save a copy signed with a digital certificate (.p12 or .pfx with an RSA key), your own or one made here. Readers can then check that nothing was changed. The copy is locked only if you tick that box. A certificate made here is self-signed, so other programs call the signer unknown. PDFs that are signed already are not signed again.
- Redact: mark areas or text, then remove what is under them from the file: text, picture pixels, form values and comments. Drawings that a mark touches are removed as well unless you choose otherwise. The document title and bookmarks are not checked for you.
- Remove hidden information: properties, attachments and scripts.
- **Protect** sets, changes or removes the password of the open document (AES-256), with restrictions on printing, copying and changing if you want them. It takes effect when you save; a protected copy can be made instead.
- Save a smaller copy: large pictures are resampled and stored as JPEG in their own colour space. Pictures with a palette, spot or Lab colours, and black-and-white scans are left alone.

### Convert, compare and print

- Open PDF, Word, OpenDocument, RTF, spreadsheets, Markdown, HTML, text and pictures (PNG, JPEG, WebP, GIF, BMP, TIFF, SVG, AVIF, HEIC photos). An installed LibreOffice or Microsoft Office gives closer results for office files and is needed for presentations and old `.doc` files. The source file is never changed.
- Export as PDF, PNG, JPEG, WebP, Word, text, Markdown or HTML, for all or chosen pages.
- Scan & OCR recognises text in scanned pages on this computer, in English, Russian, Ukrainian, Kazakh, Uzbek (Latin and Cyrillic), Turkish, Spanish, French, German, Italian, Portuguese and Polish, or two of them together, makes it searchable and lets you correct words in the picture.
- Compare two PDFs side by side, with removed and added words marked.
- Print with a preview: printer, pages, paper, orientation, margins, colour, both sides, copies and scaling. Unsaved edits are printed too.

### Safety

- Undo and redo cover every change and still work after saving.
- Unsaved work is kept in a recovery copy and offered after a crash. Choosing Don't Save deletes it.
- Saving reports anything it could not write instead of dropping it.

## Limits

- PDF text is positioned drawing, not paragraphs: editing a box does not push other text along. Word, Markdown and HTML exports are readable, not exact copies of the layout.
- A password-protected PDF opens with its password and is saved with it: both passwords, the restrictions and the kind of encryption stay as they were, and its recovery copy is encrypted too. If the author restricted changes, **Save** makes a copy with the same protection; changing or removing restrictions needs the password for them.
- Protected PDF, Word (.docx), Excel and OpenDocument files can be added to a document; their password is asked for. The result is as protected as the document they are added to. PDFs made for a certificate, or managed by an organisation's rights server, cannot be opened.
- Changes to a digitally signed PDF are saved as a copy, because they would make its signature invalid. The signed original is kept.
- No accessibility tagging; no text recognition for Arabic, Chinese, Japanese or Korean.

`ACROBAT_COMPARISON.md` is a dated comparison from before many of these functions existed.

## Shortcuts

| Action | Shortcut |
| --- | --- |
| Open / Save / Save As | `Ctrl+O` / `Ctrl+S` / `Ctrl+Shift+S` |
| Undo / Redo | `Ctrl+Z` / `Ctrl+Y` |
| Find a word or sentence | `Ctrl+F`; `Enter` / `Shift+Enter` for next / previous |
| Print | `Ctrl+P` |
| Export As | `Ctrl+Shift+E` |
| Previous / next screen | `Page Up` / `Page Down` |
| First / last page | `Ctrl+Home` / `Ctrl+End` |
| Hand / Select / Edit / Add text / Crop | `H` / `V` / `E` / `T` / `C` |
| Fit page / Actual size / Fit width | `Ctrl+0` / `Ctrl+1` / `Ctrl+2` |
| Apply inline text edit | `Ctrl+Enter` |
| Nudge selected content (outside text/format fields) | Arrow keys; `Shift` for 10 pt |
| Duplicate selected content (outside text/format fields) | `Ctrl+D` |
| Rename / move a bookmark | `F2` / `Alt`+arrow keys |
| Toggle sidebar | `F4` |

## Development

```sh
npm install
npm run dev
node --test tests/*.test.cjs
```

The tests that need a real Electron window use `xvfb-run` on Linux. The `test:*:ui` scripts in `package.json` drive the built interface.

The desktop app is built from `../simple` (`npm run install:linux` there updates the installed app on Linux). `npm run build` here creates a stand-alone portable Windows executable of this module in `release/`.

| Path | Contents |
| --- | --- |
| `src/` | Interface (React). `App.tsx` holds the document state; edits are kept as overlays and written on save |
| `electron/main.cjs` | Windows, file access, saving and page operations |
| `electron/document-tools.cjs` | Redaction, protection, compression, splitting |
| `electron/page-copy.cjs`, `pdf-compact.cjs`, `pdf-outlines.cjs` | What must survive when pages move: fields, layers, links, bookmarks |
| `electron/office-import.cjs` | Conversion of other formats to PDF |
| `src/simple-io/`, `electron/simple-io/` | Copies of the shared code in `../simple/shared`; change it there |

Text edits remove the selected source glyphs instead of painting over them; pictures, backgrounds, links and existing comments stay. The editor preview, save, print and exports share this path.

## Licence note

Text removal, redaction, protection and compression use the pinned `mupdf` package, licensed **AGPL-3.0-or-later** by Artifex. Its licence is included with the dependency and in the desktop app's `modules/pdf/vendor/mupdf/LICENSE`. Simple's own code is MIT, but the app that contains MuPDF is passed on under AGPL-3.0-or-later as a whole; see `../simple/LICENSES.md`.
