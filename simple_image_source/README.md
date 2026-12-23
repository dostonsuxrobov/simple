# Simple Image

Simple Image is the image-viewing and editing component for the unified **simple** app (Windows and Linux). It is local-first: images are decoded, edited, printed, and saved on the same computer, with no network service or account.

## Supported input formats

| Extension | Viewing | Editing and save behavior |
| --- | --- | --- |
| `.png`, `.apng` | Yes | Saves in place as PNG; an animated PNG opens its first frame and Save creates a still copy |
| `.jpg`, `.jpeg`, `.jfif`, `.jpe`, `.jif` | Yes | Saves in place as JPEG |
| `.webp` | Yes | Saves in place as WebP (animated files save a still copy) |
| `.gif` | Yes, editable first frame | Save opens a PNG dialog |
| `.bmp` | Yes | Save opens a PNG dialog |
| `.svg`, `.svgz` | Yes, rasterized for editing | Save opens a PNG dialog |
| `.avif` | Yes | Save opens a PNG dialog |
| `.heic`, `.heif`, `.hif` | Yes | Save opens a PNG dialog |
| `.tif`, `.tiff` | Yes, one page at a time | Save opens a PNG dialog |
| `.ico` | Yes, largest icon | Save opens a PNG dialog |
| `.psd` | Yes, with layers and layer groups in the layer editor | Saves in place as a layered PSD; an unchanged document saves its original bytes |

The main process identifies every file by its content (magic bytes), not its name, and checks the pixel size before anything reaches the editor: a single image is limited to 512 MB, 50 megapixels and 20,000 pixels per side. PNG, JPEG, and WebP are the flat output formats; the layer editor (**Edit layers**) also saves and exports layered Photoshop documents (PSD).

### HEIC and TIFF

Chromium cannot read these two, so the main process decodes them in a worker and hands the window a plain sRGB bitmap. The original file is never written over, and a JPEG or PNG saved from it keeps the camera notes (date, camera, place).

- **HEIC** (iPhone photos): HEVC pictures, single or in tiles, 8 to 12 bits, with rotation, mirroring, transparency, and Display P3 or HDR colours turned into sRGB. A HEIC holding AV1 or VVC data is refused with a message. A 12-megapixel photo takes about 1 to 3 seconds; the neighbours in the folder are read ahead.
- **TIFF:** black and white, grey, palette, RGB and CMYK with 1 to 16 bits per colour, in strips or tiles, either byte order, BigTIFF; uncompressed, LZW, Deflate, PackBits, fax (group 3 and 4) and JPEG. A file with several pages opens on the first one, and the status bar chooses another. CMYK is converted without its colour profile, so its colours are approximate. Floating-point and Lab pictures, the old JPEG kind, and JPEG 2000, WebP or Zstandard data are refused with a message.
- Code: `electron/heic-decode.cjs` (also used on its own by other modules), `electron/tiff-decode.cjs`, `electron/decoded-image.cjs`. Libraries: [libheif-js](https://github.com/catdad-experiments/libheif-js) 1.23.7 (LGPL-3.0; libheif and libde265) and [jpeg-js](https://github.com/jpeg-js/jpeg-js) 0.4.4 (BSD-3-Clause).

## Features

- Open from the picker, Windows file association, command line, or drag and drop.
- Inspect format, exact pixel dimensions, megapixels, aspect ratio, transparency, file size, and zoom.
- Fit-to-window, 1:1, and 5–800% zoom.
- Adjustable crop rectangle with eight resize handles, free placement, and exact live dimensions.
- Rotate left or right.
- Basic painting with brush color and 1–120 px size, plus a transparency eraser.
- Memory-bounded undo and redo.
- Atomic Save and Save As to PNG, JPEG, or WebP.
- Drag the file name in the title bar out of the window to give the picture to another program: an unchanged picture leaves as a copy of its file, an edited one as a PNG (a JPEG if it was one, with its camera notes).
- Drop a file on the open picture: the left half opens it, the right half adds it as a layer.
- One-click conversion of the current edited image to a one-page PDF.
- Two-pane print setup for the current edited canvas: live Letter/A4/Legal paper preview, portrait or landscape orientation, preset/custom margins, fit/fill/actual/custom scaling, five placement anchors, transparency background color, whole-composition grayscale, and 1–99 copies. The preview and the hidden print renderer share the same physical layout calculations. The print window lists the printers of the computer (paused ones are marked). It starts on the system default, or when that is missing or paused on the printer used last, then on any that takes jobs; where the printers cannot be listed, the system default prints. Print sends directly to the chosen printer without opening the native print dialog. Background editing, shortcuts, and drops are isolated while the dialog is open; submitted controls freeze until the job is handed over; focus returns to the invoking control; and owned temporary print folders are never swept from another live process.
- Save / Don't save / Cancel protection before close or replacement.
- **Edit layers** opens the layer editor described below; **Done** goes back to the simple view.
- Paste support in the bridge: `readClipboardImage()` returns the system clipboard image as validated PNG bytes (or `null`), and `clipboardHasImage()` reports whether one is available. Clipboard images get the same signature and size checks as files.
- Sandboxed renderer, isolated preload bridge, blocked navigation, and no Node.js access in the page.

## Edit layers

The layer editor works the way GIMP and Photoshop do, with Photoshop's shortcuts. `/` or `Ctrl+K` finds any command by name.

- **Drag and drop:** pictures and PDF files (the first 10 pages) dropped on the canvas become layers where they are dropped, scaled down only when larger than the canvas; dropped on the Layers panel they go in at the insertion line. All files of one drop are one undo step. Files that cannot be read are named and the rest are added.
- **Smart layers:** with the Move tool, pressing on a picture picks its layer, dragging moves it and the handles scale and turn it, with guides that snap to the canvas, other layers and ruler guides. Painting while a text, shape, adjustment or pixel-locked layer is active goes to a new layer above it (with an open group active, to one in the group), and the editor says so.
- **Layer groups:** `Ctrl+click` and `Shift+click` choose several rows, `Ctrl+G` groups them, `Ctrl+Shift+G` ungroups. Groups nest up to 10 deep and open and close in the panel. Drag rows onto a group or between its layers to put them in; under the last layer of a group the indented line shows whether they land inside or outside (move sideways to choose). A group has its own visibility, opacity, blend mode, mask and position lock, and is moved, transformed, duplicated, merged and deleted as one. New groups are *Pass Through* (blend modes and adjustment layers inside reach what is below the group); any other mode composites the group by itself first.
- **Tools:** selections (rectangle, ellipse, lassos, wand, by colour), crop, brush, eraser, gradient, bucket, clone, heal, smudge, blur, sharpen, dodge, burn, text, shapes, free transform, perspective, shear, align and distribute, rulers and guides, adjustment layers, layer masks, clipping masks, filters, history with snapshots.
- **Limits:** 50 megapixels, 200 layers (groups count), 50 undo steps, and memory budgets for the document and its history.
- **Brushes:** 28 brushes (basic, ink, dry and wet, effects) for the brush, eraser and clone stamp. Pick one from the options bar or with a right-click on the picture; right-drag sideways changes the size, up and down the hardness; `,` and `.` step through the list. The Brush panel (F5) has every setting: tip, spacing, smoothing or pulling on a string, airbrush, wet edges, pencil edge, variation, scatter, texture, colour variation and symmetry.
- **Own brushes:** save the current settings, make a brush from the selection or layer (Edit > New Brush from Picture), or import Photoshop `.abr` and GIMP `.gbr`, `.gih` and `.vbr` files. From `.abr` files only the tips are read, not their other settings. Own brushes are stored on this computer.
- Brush code: `src/imaging/brush*.ts` (engine, tips, dynamics, presets, file import), `src/advanced/brushLibrary.ts`, `panels/BrushPanel.tsx`. UI check: `electron qa/brush-smoke.cjs` after `npm run build:web`.
- Code: `src/advanced/`: `document.ts` (store and undo), `groups.ts` (the order of grouped layers), `composite.ts` (exact pixels), `compositor.ts` (what the screen shows), `commands.ts`, `tools/`, `panels/`.

## Photoshop documents (PSD)

A `.psd` opens directly in the layer editor, parsed in the renderer before anything else changes, so a file that cannot be read leaves the current image open. Photoshop documents are read and written with [ag-psd](https://github.com/Agamnentzar/ag-psd) 31.0.2 (MIT; it uses pako 2.1.0, MIT and Zlib, and base64-js 1.5.1, MIT). The library is loaded only when a PSD is opened or saved, as its own chunk, so Simple mode does not pay for it.

- **Kept editable:** pixel layers (including pixels outside the canvas), the Background layer, layer order and names, opacity, all 27 blend modes, visibility, clipping masks, lock flags, layer masks (default color, pixels, disabled state), layer groups (nested, open or closed, pass-through or with their own blend mode, opacity, mask, clipping), text layers (text, font, size, color, alignment, leading, tracking, point or paragraph box, transform) and the 13 adjustment layers Simple supports (Brightness/Contrast, Levels, Curves, Exposure, Vibrance, Hue/Saturation including Colorize, Color Balance, Black & White, Photo Filter, Invert, Posterize, Threshold, Gradient Map), plus the document resolution.
- **Converted, and listed when the file opens:** layer styles are left out; smart objects become their pixels; vector masks become pixel masks; groups nested more than 10 deep are merged into one layer; channel mixer, selective color, color lookup and gradient or pattern fill layers are left out; fill opacity is combined with layer opacity; Blend If and knockout settings are dropped; 16- and 32-bit documents are edited with 8 bits per channel; a non-sRGB color profile is shown as sRGB. In a document with more than 200 layers, plain pass-through groups are taken apart first, then the bottom layers are merged into one (the look is exact). Text keeps Photoshop's own pixels until it is edited.
- **Refused with the Photoshop steps to fix it:** CMYK, Lab, Duotone and Multichannel documents ("Image > Mode > RGB Color, then save a copy"), large documents (`.psb`), more than 16 channels, and documents beyond the size limits. Opening a document whose layers need more than 1.5 GB is refused with a clear message.
- **Saving:** a PSD saves as an 8-bit RGB layered document with the merged image embedded, so every reader shows the exact look. Text layers are re-rendered by Photoshop when it opens the file, using the font's PostScript name (exact names come from the installed fonts when Chromium's local-font access is available, otherwise from a built-in table of Windows and Adobe fonts). Shape layers are saved as pixels. An adjustment that Photoshop cannot store is saved as a pixel layer that keeps the exact look. Saving over the original PSD when it used features Simple could not keep asks first.
- Code: `src/advanced/psd.ts` (import/export), `src/advanced/psdMapping.ts` (pure mapping, tested in Node), `src/advanced/fonts.ts` (PostScript and CSS font names).

## Development

```powershell
npm install
npm run dev
```

## Verification and builds

```powershell
npm test
npm run build:web
npm run smoke:print
npm run smoke:print-render
npm run smoke:psd
npm run smoke:formats
npm run smoke:drag-out
npm run build:dir
npm run smoke:packaged-print
npm run build
```

`npm test` runs TypeScript checking plus focused file-contract, atomic-save, PDF-export, print-layout, silent-default-printer, PSD import/export round-trip (`tests/psd.test.cjs`) and PSD mapping (`tests/psd-mapping.test.cjs`) tests. `npm run smoke:psd` (after `npm run build:web`) runs the real backend and renderer in a hidden window with an isolated profile: a generated layered PSD opens from the command line into the layer editor, an unchanged Save writes the original bytes, and the renderer's PSD code edits, saves and re-reads a copy; set `SIMPLE_IMAGE_QA_DIR` to choose the folder for its files. `npm run smoke:print` drives the two-pane Electron interface, responsive layout, modal keyboard isolation, and the final IPC print payload without sending a real job. `npm run smoke:print-render` runs the same generated page through Chromium's PDF renderer and verifies a single, correctly oriented physical sheet. The portable build is emitted to `release/` and uses the same shared `simple` icon as the other components.

## Integration contract

The Electron entry point is `electron/main.cjs`. A file path supplied at startup is dispatched only when its lowercase extension is included in `SUPPORTED_EXTENSIONS` in `electron/image-files.cjs`. That exported list is the canonical routing contract for the unified launcher; `build.fileAssociations` in `package.json` lists the same extensions.
