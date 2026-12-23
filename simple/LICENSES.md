# Licences

Simple's own code is under the MIT License (`LICENSE` at the top of the repository).

**The finished app as a whole is under the GNU Affero General Public License, version 3 or later (AGPL-3.0-or-later).** Its PDF workspace and Combine include MuPDF, which has that licence, so whoever passes the app on has to follow it: give the complete source code to the people who get the app, or who use a changed version over a network, under the same licence. This repository is that source code.

Parts that are not under a permissive licence (MIT, ISC, BSD, Apache-2.0) only:

| Part | Used for | Licence | Text in the app |
|---|---|---|---|
| `mupdf` (Artifex) | Editing text, redaction, protection, compression and rendering in PDF; unlocking PDFs in Combine | AGPL-3.0-or-later | `modules/pdf/vendor/mupdf/LICENSE` |
| `libheif-js` (libheif, libde265) | HEIC photos in Images and PDF | LGPL-3.0 | `modules/image/vendor/libheif/LICENSE`, `modules/pdf/vendor/libheif/LICENSE` |
| `jszip` | Reading and writing Office files | MIT or GPL-3.0-or-later; used under MIT | in the package |
| `node-forge` | Certificates for signed PDFs | BSD-3-Clause or GPL-2.0; used under BSD-3-Clause | in the package |

MuPDF and libheif are shipped as files of their own, unchanged, so they can be replaced. Everything else keeps the licence named in its package; the packages of each workspace are listed in its `package.json` and `package-lock.json`.

Using MuPDF under other terms needs a commercial licence from Artifex.
