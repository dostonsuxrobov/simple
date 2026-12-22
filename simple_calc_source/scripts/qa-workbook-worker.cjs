'use strict'

// Workbooks are read and written on a worker thread, from source and from the single-file bundle
// the packaged app runs. Nothing here needs Electron.

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const { spawnSync } = require('node:child_process')
const root = path.resolve(__dirname, '..')
const bundled = process.argv[2]
const worker = require(bundled || '../electron/workbook-worker.cjs')

const model = {
  version: 1, name: 'worker.xlsx', activeSheetId: 's1',
  sheets: [{ id: 's1', name: 'Data', state: 'visible', rowCount: 100, colCount: 10, merges: [], colWidths: {}, rowHeights: {}, cells: { A1: { value: 'Total' }, B1: { value: 12.5, type: 'number' }, B2: { formula: 'B1*2', result: 25, type: 'formula' } } }],
  definedNames: [], metadata: {},
}
const loadedLibraries = () => Object.keys(require.cache).filter((file) => /node_modules[\\/](exceljs|xlsx)[\\/]/.test(file))

async function main() {
  const folder = path.join(root, 'tmp', `qa-worker-${process.pid}`)
  fs.mkdirSync(folder, { recursive: true })
  try {
    const notes = []
    let ticks = 0
    const timer = setInterval(() => { ticks += 1 }, 5)
    const bytes = await worker.serializeWorkbook(model, 'xlsx', { warnings: notes, officeEngine: false })
    clearInterval(timer)
    assert.ok(Buffer.isBuffer(bytes) && bytes.subarray(0, 2).toString() === 'PK')
    assert.ok(ticks > 2, `the main thread kept running (${ticks} ticks)`)
    const file = path.join(folder, 'worker.xlsx')
    fs.writeFileSync(file, bytes)

    const opened = await worker.importWorkbookPath(file)
    assert.equal(opened.payload.workbook.sheets[0].cells.B2.formula, 'B1*2')
    assert.ok(Buffer.isBuffer(opened.mergeBase) && opened.mergeBase.equals(bytes), 'the merge base stays a Buffer')
    assert.equal(opened.stat.size, bytes.length)
    const again = await worker.serializeWorkbook(opened.payload.workbook, 'xlsx', { baseBytes: opened.mergeBase, sourceFormat: 'xlsx' })
    assert.equal((await worker.importWorkbookBytes('again.xlsx', again)).payload.workbook.sheets[0].cells.A1.value, 'Total')

    const printed = await worker.createSpreadsheetPrintDocument({ workbook: model, displayValues: {}, options: {} })
    assert.match(printed.html, /Total/)

    // Errors arrive with their message and code, and the next job still works.
    await assert.rejects(worker.serializeWorkbook(model, 'xls', { officeEngine: false }), (error) => error.code === 'LOSSY_CONFIRM_REQUIRED' && Array.isArray(error.losses))
    await assert.rejects(worker.importWorkbookPath(path.join(folder, 'missing.xlsx')), /Unable to access spreadsheet/)
    const lossy = await worker.serializeWorkbook(model, 'xls', { officeEngine: false, acceptLoss: true, warnings: notes })
    assert.ok(lossy.length > 0)
    assert.ok(notes.some((note) => /values only/.test(note)), 'notes come back to the caller')

    // A worker that dies fails its jobs, and the next job starts a new one.
    const pending = assert.rejects(worker.importWorkbookPath(file), /stopped unexpectedly/)
    await worker.stopWorkbookWorker()
    await pending
    assert.equal((await worker.importWorkbookPath(file)).payload.name, 'worker.xlsx')
    if (!bundled) assert.deepEqual(loadedLibraries(), [], 'ExcelJS and SheetJS are not loaded on the main thread')
  } finally {
    fs.rmSync(folder, { recursive: true, force: true })
  }
}

function checkBundle() {
  // As simple/scripts/sync-build.cjs bundles the backend: the worker re-enters main.cjs itself.
  const folder = path.join(root, 'tmp', `qa-worker-bundle-${process.pid}`)
  const entry = path.join(folder, 'entry.cjs')
  const outfile = path.join(folder, 'main.cjs')
  fs.mkdirSync(folder, { recursive: true })
  try {
    // main.cjs up to the point where Electron is needed.
    const source = fs.readFileSync(path.join(root, 'electron', 'main.cjs'), 'utf8')
    const guard = source.slice(0, source.indexOf("require('electron')"))
    assert.match(guard, /if \(workbookWorker\.isWorkbookWorker\) return/, 'main.cjs hands over to the worker before it loads Electron')
    fs.writeFileSync(entry, source.slice(0, guard.lastIndexOf('const ')).replace("'./workbook-worker.cjs'", JSON.stringify(path.join(root, 'electron', 'workbook-worker.cjs'))) + '\nmodule.exports = workbookWorker\n')
    require('esbuild').buildSync({ entryPoints: [entry], outfile, bundle: true, platform: 'node', format: 'cjs', target: 'node22', external: ['electron'], legalComments: 'none', logLevel: 'warning' })
    const run = spawnSync(process.execPath, [__filename, outfile], { encoding: 'utf8', env: process.env })
    assert.equal(run.status, 0, run.stderr || run.stdout)
  } finally {
    fs.rmSync(folder, { recursive: true, force: true })
  }
}

main().then(() => {
  if (bundled) return
  checkBundle()
  process.stdout.write('Workbook worker QA passed: open, save, export notes, print layout, errors and recovery off the main thread, from source and from the bundle.\n')
}).catch((error) => { console.error(error); process.exitCode = 1 })
