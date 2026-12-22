'use strict'

// The Electron program the QA scripts start. Outside Electron, require('electron') unpacks or
// downloads a missing binary into node_modules, which a test must not do: this only looks. The
// suite's other workspaces carry the same version, so theirs serves as well.
const fs = require('node:fs')
const path = require('node:path')

const PROGRAM = { win32: 'electron.exe', darwin: 'Electron.app/Contents/MacOS/Electron' }[process.platform] || 'electron'
const suite = path.resolve(__dirname, '..', '..')

// A copy in node_modules has no root-owned sandbox helper, without which Electron does not
// start on Linux. The programs these scripts start inherit this; the installed app is not affected.
if (process.platform === 'linux') process.env.ELECTRON_DISABLE_SANDBOX ||= '1'

function electronBinary() {
  const folders = [
    process.env.ELECTRON_OVERRIDE_DIST_PATH,
    path.resolve(__dirname, '..', 'node_modules', 'electron', 'dist'),
    ...['simple', 'simple_pdf_source', 'simple_image_source'].map((name) => path.join(suite, name, 'node_modules', 'electron', 'dist')),
  ]
  const found = folders.filter(Boolean).map((folder) => path.join(folder, PROGRAM)).find((program) => fs.existsSync(program))
  if (!found) throw new Error('No Electron program was found. Run "npx install-electron" in this folder, or set ELECTRON_OVERRIDE_DIST_PATH.')
  return found
}

module.exports = { electronBinary }
