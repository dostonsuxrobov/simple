# simple

`simple` is one local desktop app for Linux and Windows that contains five sibling applications:

- `simple_doc_source` for editable `.docx` files and safe legacy `.doc` imports
- `simple_calc_source` for spreadsheets and tabular formats
- `simple_pdf_source` for PDF (editing, comments, forms and signatures, redaction, page organizing, protection, OCR, compare) and text/Markdown
- `simple_image_source` for viewing and quick edits, and for layered editing (**Edit layers**): drop pictures in as layers, masks, adjustments, retouching, PSD
- `simple_video_source` for local video playback, subtitles, frame export and current-frame printing

Choose **Combine files** on the home screen to arrange PDFs, Word documents, Excel/OpenDocument workbooks, CSV files, PNGs, and JPEGs into one PDF. Reorder files, select page ranges, and save once; the result opens in PDF for review. Links inside each PDF keep working, PDFs that carry only a permissions password are combined like any other, protected PDF, Word, .xlsx and OpenDocument files ask for their password (the combined PDF has none), and source files stay intact. See [the reliability review](RELIABILITY_REVIEW.md) for tested improvements and remaining priorities.

**⋯ › Change many files at once** does one thing to a whole list (files, or everything in a folder, up to 2,000): turn Word, Excel, OpenDocument, RTF, text, Markdown and pictures into PDF; turn PDF pages and pictures into JPEG, PNG or WebP; make PDFs smaller; take their text out; add or remove a password; or rename by a pattern with a preview and Undo. Everything except renaming makes new files and never replaces one. A file that cannot be used is named with the reason, and the others go on. Signed PDFs are not changed. Restrictions in a PDF are removed only with the password that set them. The work runs in a background thread (`launcher/batch-*.cjs`), one file at a time.

**⋯ › Mail merge** fills a Word document or a PDF form with each row of a spreadsheet. Use Word's own merge fields, or type `{{Name}}` where a value should go; fields find their columns by name, and each match can be changed. Step through the records to check them, then make a Word file or a PDF for each one, or a single PDF with all of them. Dates, amounts and percentages appear as the spreadsheet shows them. Separate files never replace existing ones. PDFs made from Word documents use Simple's own layout, which can differ from Word: text colours and fonts are not kept. Label templates ("Next Record"), Address Block and Greeting Line are not filled in.

The launcher, Documents, Spreadsheets and PDF share one main process, so another window opens in a fraction of a second and costs little memory; a workspace's code is released when its last window closes. Images and Video each run in their own process with the graphics card. Each workspace keeps its own renderer, preload bridge, IPC handlers, save behavior, and tests (`electron/host.cjs`). The bootstrap selects a mode from the file extension before that mode starts. Mixed command-line file lists are split and opened in the correct modes.

## Look

All workspaces use one black-and-white theme with the shadcn/ui neutral tokens and component shapes, written as plain CSS in `shared/renderer/shadcn.css`. There is no Tailwind or component package to load. `npm run sync:shared` copies the file into the workspaces that are wired to the shared layer; Video and the launcher read it from `shared` directly.

## Printing

Every workspace uses an in-app two-pane print setup: layout and output options stay on the left while a live physical-paper preview stays on the right. Documents and PDFs compose vector PDF output; spreadsheets paginate their actual cell layout; images and the current video frame use exact paper-aware image placement. Letter, A4, and Legal paper, portrait/landscape orientation, margins, and scaling are available across the applicable workspaces, with format-specific controls such as page ranges, gridlines, crop/fill positioning, color, and print metadata.

The preview and final print route share the same layout model in each workspace. Pressing **Print** submits that prepared layout directly to the printer chosen in the print window (the system default, or an available printer when there is no default) without opening a second system dialog. Printer hardware and drivers can still impose a non-printable edge or reject paper settings they do not support; those failures are reported inside Simple.

## Build on Linux

```bash
npm install
npm run install:linux
```

This builds the workspaces and updates the installed app. Close simple first: the installer stops if it is running. It keeps a backup, tests the new version, and puts the old one back if that test fails. File types that are new in this version are added to the desktop entry (`simple.desktop`), so they appear under "Open with"; chosen default apps stay as they are.

Simple has its own black and white file icons in `assets/file-icons`. `node scripts/file-icons.cjs --install` adds them to the icon theme your Linux desktop uses, when that theme is in `~/.local/share/icons`. An update then keeps them current. Run the script without `--install` to draw them again after adding a file type.

The tests need Node's TypeScript support from the bundled Electron, and a hidden display for the few that open windows:

```bash
xvfb-run -a env -u WAYLAND_DISPLAY ELECTRON_RUN_AS_NODE=1 node_modules/electron/dist/electron --test tests/*.test.cjs tests/*.test.mjs
```

## Build on Windows

```powershell
npm install
npm run build
```

The result is `release/simple.exe`. Every build reads and rebuilds the current sibling sources, bundles each backend and the Combine worker, stages each renderer, generates `modules/manifest.json` with source hashes, and packages everything into the standalone executable. The finished EXE does not need Node.js, the source folders, or any of the original EXEs. Nothing else is needed on the PC; an office engine that is already there is used as described below.

`npm run watch` watches all five sibling source trees. When one changes, it rebuilds that module and then refreshes the portable EXE. `npm test` verifies routing coverage, staged modules, package associations, source icon integrity, and shared icons.

## Routing policy

- Word files (`.docx`, `.docm`, `.dotx`, `.dotm` and legacy `.doc`), `.odt` and `.rtf` always open Documents, even though the PDF source can import Word files for explicit PDF-conversion workflows.
- Images open the dedicated Images workspace; the PDF source can still import them when that workflow is chosen explicitly.
- Common video formats open the dedicated Video workspace.
- `.txt` and `.md` open Read & edit; spreadsheet text formats use `.csv`, `.tsv`, or `.tab`.
- All workbook formats claimed by Calc route to Spreadsheets, except the intentionally reassigned `.txt` collision.
- Matching is case-insensitive.

## Shared icon and Windows defaults

The supplied PNG is copied unchanged to `assets/icon-source.png`, padded transparently to a square (never stretched), and converted into a multi-resolution ICO. That ICO is used by the EXE, every internal window, drag icons, packaging associations, and optional Windows registration.

A portable application cannot silently take over Windows defaults. On Windows, open the launcher's **⋯** menu, choose **Add simple to "Open with"**, then **Choose default apps…** and select `simple` for the formats you want. Registration is per-user and does not require administrator rights. If the portable EXE is moved, open it and register again so Windows points to the new location. **Remove from "Open with"** deletes only `simple`'s own registration. On Linux, choose `simple` in the file manager's **Open With** settings instead.

## Portable behavior

The single EXE contains Electron and all five built modules. Like the original apps, it stores recents/recovery state under the current user's application-data folder. For fast, concurrent workspace launches, the portable wrapper keeps a build-specific extracted runtime under `%LOCALAPPDATA%\\simple\\cache`; a new build gets a new cache key, so updated code cannot reuse a stale runtime. No separate application installation is required.

### Optional office engine

Simple never needs LibreOffice and never fetches or sets one up. Every format offered in a file picker works without it: older `.doc` files open as text and are saved as `.docx` next to the original, older and OpenDocument workbooks are saved as `.xlsx` next to the original, and Combine lays out Word, Excel, OpenDocument and CSV files itself (an older `.doc` or `.xls` is saved as `.docx` or `.xlsx` in Simple first).

When LibreOffice is already on the PC (a normal installation, `soffice` on the `PATH` on Linux, a `tools/libreoffice/program/soffice.exe` folder next to the portable EXE, `SIMPLE_LIBREOFFICE_PATH`, or a prepared folder in `%LOCALAPPDATA%\simple\office-runtime`), Simple uses it for original-layout previews and conversions. `SIMPLE_FORCE_NO_OFFICE=1` makes Simple behave as if there were none. `scripts/setup-office-runtime.ps1` is a developer tool for preparing a test PC; the app never runs or mentions it.

## Licence

Simple's own code is MIT. The finished app contains MuPDF and is therefore under AGPL-3.0-or-later as a whole; [LICENSES.md](LICENSES.md) has the details.
