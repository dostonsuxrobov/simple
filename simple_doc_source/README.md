# Simple Docs

Simple Docs is a local-first word processor for Windows and Linux. Files stay on the computer; nothing is uploaded or downloaded.

## Files it opens and writes

| | Formats |
|---|---|
| Open | Word `.docx`, `.docm`, `.dotx`, `.dotm`, `.doc`; OpenDocument `.odt`; `.rtf`; `.html`/`.htm`; `.md`/`.markdown`; `.txt` |
| Save | `.docx`, and `.doc` when LibreOffice is available |
| Export | Word, PDF, OpenDocument, RTF, web page, Markdown, plain text |

Every format that Simple cannot write back (macro files, templates, ODT, RTF, web pages, Markdown, text) opens as a copy: Save asks to create a `.docx` next to the original, and the original stays as it is. A bar above the page says so, and names what the editor does not keep.

A local LibreOffice converts legacy `.doc` files with tables, pictures and formatting. These files, and DOCX files with floating objects, also have a **Page view**, a reading view rendered by LibreOffice that supplies printing and PDF export while the document is unchanged. It can differ from Word on complex formatting. After an edit, printing uses the editor's own pages. Without LibreOffice the text of a `.doc` is recovered and a notice explains the loss of formatting.

## What a save keeps

An unchanged document is saved byte for byte. After an edit, Simple puts the edits into the package as it was opened (`src/docx-keep.ts`, `src/docx-merge.ts`): it compares what the editor would write before and after, and changes only that in the original XML.

- Paragraphs, tables and parts that were not edited stay as they were. That includes what the editor does not know or show: charts, SmartArt, embedded objects, text boxes, fields (tables of contents, cross-references, dates, mail merge, conditions, form fields), content controls, tracked changes of paragraph, table and section formatting, section settings, theme fonts and colours, numbering, styles and document settings.
- Inside an edited paragraph or table the same holds for everything beside the edit: a field, control, chart or bookmark stays where it is, and is gone only when it is deleted. Moved and copied text is written from the editor's model.
- Fields are not calculated again. A table of contents or a cross-reference shows its old text until Word updates it.
- Comments and tracked changes (`src/docx-review.ts`): comments with their answers, authors, dates and resolved state, and inserted, deleted, moved and restyled text, paragraph marks, pictures and table rows. They open in the **Review** pane (the button is in the tools ribbon), and what is written, answered, accepted, rejected or deleted there is in the saved file.
- What the editor cannot show is named in the notice and stays in the file. Tracked changes of paragraph, table and section formatting, of table columns, and inside tables in tables are shown as accepted, but stay in the file too.

Not kept:

- Macros and digital signatures. The notice names them, and Save asks before it replaces the original.
- Details of a picture or table that was changed so much that it had to be written again; the message after the save says so.
- The link between a content control and the document's data, when the text in the control was changed; a field or a tracked move that lost its beginning or end to a deletion, which becomes ordinary text.

If the edits cannot be put into the original, for example because the file is damaged, Simple writes a new package from the editor's model, with the document properties, custom XML and notes copied over (`src/docx-package.ts`, `electron/docx-repair.cjs`). Then charts, SmartArt, embedded objects and most fields and controls are lost. When the scan found any of them, Save names them and asks first.

`tests/docx-keep.test.cjs` checks this on documents made in code, and `tests/docx-keep-smoke.mjs` in the real window.

Before Simple replaces such an original it copies it beside the file as `name.before-simple-edit.docx` (then `-2`, `-3`; identical copies are kept once). The same happens when Save as or an export is pointed at the opened file; a Word export onto it counts as a save, so the next Save goes on from there. If the backup cannot be written, nothing is saved. A file that another program changed in the meantime is never overwritten by Save, saves of two windows run one after the other, and every write goes to a temporary file first, so a full disk or a read-only folder leaves the original intact.

Unsaved work is copied to a local recovery folder 12 seconds after the last change (at the latest every minute). After a crash the start page lists it under **Recovered work** and opens it as a new copy. Work that is open in another window is not listed. The newest 50 copies are kept.

## Comments and suggestions

In **Suggesting** what is typed is added as an insertion and what is deleted stays, struck through, until the deletion is accepted. Deleting an own insertion just removes it. PDF, print and every export except Word show the document with all suggestions accepted and without comments; the message says so. Word has no comments in headers and footers, so a comment made there is saved at the start of the text. Changes to table columns are saved without being tracked.

## Password-protected documents

A DOCX with a password (Office's agile and standard encryption, through `officecrypto-tool`; `electron/docx-password.cjs`) asks for it when it opens. The decrypted document and the password stay in memory: they are not written to the disk, to logs or to the list of recent files, and Page view, which needs LibreOffice, is left out. Save, Save as and an exported Word copy keep the same password, always written as AES-256; an unchanged document is saved byte for byte. If a file could not be protected, Simple asks before it writes one without a password. Every other export asks first, because the copy has none. Recovery copies have the same password as the document and ask for it. Printing hands the finished pages to the system as a temporary PDF, which is removed afterwards.

**More › Protect with password** (also in the command search) sets, changes or removes the password of the open document. The password is typed twice, and removing it asks first. The document is saved right away; if that save is cancelled, the change waits as unsaved work, and the recovery copy, the name's tooltip and dragging out already follow it. A forgotten password cannot be recovered. A new password also clears the copies LibreOffice made of opened text documents (the conversion cache). A `.doc` file cannot have a password here, so it is saved as a `.docx` next to the original. A backup kept from before the first password has none, and the app says so.

Two more formats open with their password and are saved as a `.docx` with the same password next to the original, which stays as it is:

- **OpenDocument text** (AES and Blowfish of ODF 1.2 and older, and LibreOffice's Argon2id encryption; `electron/simple-io/odf-password.cjs`).
- **Word 97–2003 `.doc`** (XOR, RC4 and RC4 CryptoAPI; `electron/doc-password.cjs`). It is decrypted in memory and never handed to LibreOffice, so only its text opens, without formatting, pictures and tables. These old formats have no integrity check: damage inside the text cannot be noticed. An XOR password counts to its 15th letter.

**Editing restrictions** are not encryption. A Word file that asks others not to change it, to only comment or fill in forms, or to be opened for reading only (`documentProtection` and `writeProtection`) opens and can be edited; a notice says what the file asks, and the setting stays in the saved file. **More › Remove editing restriction** takes it out with the next save. When the restriction has a password of its own, Simple keeps it and leaves removing it to Word.

Page view and dragging out stay off for documents with a password: LibreOffice and the system's drag both need a readable file on the disk.

Not supported: Word 95 and older files, files encrypted for a certificate, and files protected by an organization's rights management. A forgotten password cannot be found out.

## Exports

ODT and RTF keep paragraphs, lists, right-to-left text, table spans, shading, borders and repeated header rows, links, bookmarks, notes and page headers, and Simple reads all of these back. Cropped and rotated pictures are drawn as the page shows them, so cut-off parts do not reappear. PDF export and printing also embed only the visible part of a cropped picture; only DOCX keeps the whole picture inside the file. Picture descriptions are kept in DOCX, ODT, RTF, web page and Markdown files, but not in PDF, because the PDF writer makes untagged files. The message after an export names what the format could not hold: shapes, equations, text around pictures, tables inside table cells (RTF), pictures that could not be embedded, and comments. When an ODT or RTF file changes its page headers between sections, Simple uses those of the first section and says so.

## Dragging

Dragging the document's name out of the title bar gives a PDF of the document as it is now, to drop in a folder, a mail or another program. The copy is made in the temporary folder while the pointer leaves the window and is removed when Simple closes. A document with a password is not dragged out, because its PDF would have none.

Documents dropped on the start page open there, several at once each in a window of its own (up to ten); on an open document they open in a new window. Pictures and text go where they are dropped, or start a new document on the start page. What Simple cannot take is named in a message.

## Editing

Undo keeps the latest 300 steps. Spelling uses the installed Aspell or Hunspell dictionaries on Linux and the Windows spell checker on Windows; after an edit only the changed paragraphs are checked again.

The editor and its PDF exporter use installed font faces and their actual vertical metrics when supported, with bundled fallbacks otherwise. A reproducible adapter to the pinned WordCanvas version prevents behind-text header watermarks from reserving body space, preserves centered anchors/luminance on DOCX export and keeps backgrounds behind readable text. Repeated print/PDF exports reuse a cached render until the document model or review changes. Office conversions share an in-memory content-hash cache bounded to eight results / 64 MB and a validated per-user disk cache bounded to 128 results / 256 MB. The optional engine is discovered from `SIMPLE_LIBREOFFICE_PATH`, the per-user `simple/office-runtime` folder, a companion `tools/libreoffice` folder or a normal LibreOffice installation; each conversion has a separate profile and a timeout. Cached legacy DATE/TIME results are locked in temporary conversion copies so viewing and printing do not silently replace a historical date with today; original files remain unchanged.

## Printing

Printing opens an in-app two-pane setup: controls on the left and the actual composed, paginated PDF on the right. It supports the system default or a named printer, copies, color, duplex, collating, all pages or validated ranges, document/Letter/A4/Legal/A5/Tabloid paper, portrait or landscape orientation, margin presets and custom margins, fit/actual/custom scaling, centering, an optional document-title header, and optional page numbering. “Document size” preserves every selected page’s own size and orientation, including mixed documents. The vector PDF shown in the preview is the same payload sent silently to the selected printer; no second system dialog opens, and existing document colors, images, headers, and footers remain intact. Electron exposes only one native paper choice per print job, so mixed-size document jobs use the printer’s default paper and may be fitted by the driver; the in-app preview and composed PDF still preserve every page exactly.

## Development

- `npm run dev` starts the Vite renderer and Electron shell.
- `npm run typecheck` validates the renderer types.
- `npm test` runs the type check, the regression tests in `tests/` and the check of the WordCanvas patch. Tests that load TypeScript need a Node version that strips types; Electron's own Node does: `ELECTRON_RUN_AS_NODE=1 electron --test tests/*.test.cjs`.
- `npm run test:print:ui` opens the multi-page fixture and verifies the split live-preview workflow over Electron.
- `npm run test:fidelity` checks real opening, byte-preserving Save, original-layout rendering and repeated print preview. `SIMPLE_DOCS_QA_INPUT` selects a private test source; `SIMPLE_DOCS_QA_EDIT=1` also checks edited DOC saving, its original backup and an external-change conflict, using temporary copies only.
- `npm run test:editor:stress` creates a synthetic six-page document through the actual Electron editor, fills two tables, uses lists, mixed scripts/fonts, a landscape section, wrapped image and footnote, and checks DOCX save/reopen plus PDF/HTML/Markdown/text exports. Run `npm run build:web` first. Artifacts stay in ignored `tmp/editor-stress`; native file pickers are stubbed only in the test host.
- `npm run test:drag` drags the document out of the window and files into it with real mouse input on a hidden X display (Linux, needs `xvfb-run` and Python). Run `npm run build:web` first; `ELECTRON_BIN` selects another Electron.
- `npm run build` creates the single-file portable Windows executable.

The editor engine is `@forevka/wordcanvas`, used under its MIT license.

Creation and export now retain square image wrapping and manual line breaks. Newly inserted tables place the caret in the first cell; notes beside wrapped pictures stay in PDF output. Web and Markdown exports embed local images, and all text exports retain section header variants and footnotes/endnotes. Installed Malgun Gothic supplements the bundled CJK subset only for missing glyphs, using measured coverage for both canvas and PDF. No Windows fonts are redistributed. The detailed stress results and remaining authoring limits are in `RELIABILITY_NOTES.md`.
