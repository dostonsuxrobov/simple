'use strict'

// Crash recovery: the copy format, when copies are written and dropped, and the original
// package that travels with a copy. Runs on the real recovery store in a temporary folder.
const assert = require('node:assert/strict')
const fs = require('node:fs')
const Module = require('node:module')
const os = require('node:os')
const path = require('node:path')
const { randomUUID } = require('node:crypto')

const load = Module._load
Module._load = function patched(request, ...rest) { return request === 'electron' ? {} : load.call(this, request, ...rest) }

const root = path.join(__dirname, '..')
const bundle = path.join(root, 'tmp', 'qa-recovery-lib.cjs')
require('esbuild').buildSync({ entryPoints: [path.join(root, 'src/lib/workbook-recovery.ts')], bundle: true, platform: 'node', format: 'cjs', outfile: bundle })
const { createWorkbookPacker, unpackWorkbook, trackWorkbook, restoreWorkbook } = require(bundle)
const stores = require('../electron/simple-io/stores.cjs')
const { BASE_PART, recoveryStoresWithBase } = require('../electron/recovery-base.cjs')

const temporary = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-calc-recovery-'))
const tick = (ms = 0) => new Promise((resolve) => setTimeout(resolve, ms))

function sheet(id, rows, columns = 4) {
  const cells = {}
  for (let row = 1; row <= rows; row += 1) {
    for (let column = 0; column < columns; column += 1) {
      const address = String.fromCharCode(65 + column) + row
      cells[address] = column === 3 ? { value: null, formula: `SUM(A${row}:C${row})`, result: row } : { value: column ? row * column : `Ünïcode "${row}"\nline`, style: { font: { bold: row === 1 } } }
    }
  }
  return { id, name: id, state: 'visible', rowCount: rows, colCount: columns, cells, merges: ['A1:B1'], colWidths: { 1: 90 }, rowHeights: {} }
}
const model = (...sheets) => ({ name: 'Budget.xlsx', activeSheetId: sheets[0].id, sheets, definedNames: [], metadata: { dialect: { delimiter: ';' } } })

/** The bridge main would offer, over one store. `token` stands for one run of the app. */
function bridge(directory, token, bases = new Map(), options) {
  const store = stores.createRecoveryStore({ root: directory, processToken: token })
  const wrapped = recoveryStoresWithBase({ recoveryStore: () => store }, (documentId) => bases.get(documentId) || null, options)
  const recovery = wrapped.stores.recoveryStore()
  const writes = []
  return {
    store,
    writes,
    takeBase: wrapped.takeBase,
    lostBase: wrapped.lostBase,
    recovery,
    io: {
      module: 'calc',
      recovery: {
        write: async (snapshot) => { const result = await recovery.write(snapshot); writes.push(result); return result },
        list: () => recovery.list(),
        read: async (id) => { const { extra, ...result } = await recovery.read(id); return { ...result, docId: id, meta: extra } },
        adopt: async (id) => { await recovery.claim(id); return { ok: true, docId: id } },
        discard: (id, revision) => recovery.discard(id, revision),
      },
      onRequest: () => () => {},
    },
  }
}

const tests = []
const test = (name, run) => tests.push([name, run])
const cadence = { debounceMs: 20, minGapMs: 0, maxDelayMs: 200 }

test('a copy holds the whole workbook, and only changed sheets are packed again', async () => {
  const pack = createWorkbookPacker()
  const first = model(sheet('One', 700), sheet('Two', 3))
  const parts = await pack(first)
  assert.deepEqual(await unpackWorkbook({ entry: {}, parts }), first)
  const edited = { ...first, sheets: [first.sheets[0], { ...first.sheets[1], cells: { ...first.sheets[1].cells, A1: { value: 'edited' } } }] }
  const next = await pack(edited)
  assert.equal(next[1].data, parts[1].data, 'the untouched sheet keeps its bytes')
  assert.notEqual(next[2].data, parts[2].data)
  assert.deepEqual(await unpackWorkbook({ entry: {}, parts: next }), edited)
  await assert.rejects(unpackWorkbook({ entry: {}, parts: next.slice(0, 2) }), /incomplete/)
})

test('packing a large sheet leaves the page responsive', async () => {
  const large = model(sheet('Large', 40000))
  let last = performance.now()
  let longest = 0
  let running = true
  const probe = (async () => {
    while (running) {
      await new Promise((resolve) => setImmediate(resolve))
      const now = performance.now()
      longest = Math.max(longest, now - last)
      last = now
    }
  })()
  const started = performance.now()
  await createWorkbookPacker()(large)
  const total = performance.now() - started
  running = false
  await probe
  console.log(`  160,000 cells: ${total.toFixed(0)} ms in all, longest stretch ${longest.toFixed(0)} ms`)
  assert.ok(longest < Math.max(120, total / 2), `blocked for ${longest.toFixed(0)} ms`)
})

test('edits are copied when idle; saving, undoing everything or discarding drops the copy', async () => {
  const directory = path.join(temporary, 'life')
  const { io, store, writes } = bridge(directory, 'run-1')
  let workbook = model(sheet('One', 5))
  let dirty = false
  const listed = async () => (await store.list({ includeLive: true, markOffered: false })).length
  const recovery = trackWorkbook(io, randomUUID(), {
    dirty: () => dirty,
    source: () => ({ workbook, name: 'Budget.xlsx', details: { sourceFormat: 'xlsx', warnings: [], selection: null } }),
    options: { recovery: cadence, windowEvents: false },
  })
  recovery.changed()
  await tick(80)
  assert.equal(writes.length, 0, 'an unchanged workbook is never copied')
  const edit = () => { workbook = { ...workbook }; dirty = true; recovery.changed() }
  for (let index = 0; index < 5; index += 1) edit()
  await tick(600)
  assert.equal(writes.length, 1, 'a burst of edits makes one copy')
  assert.equal(await listed(), 1)
  dirty = false
  await recovery.saved('Budget.xlsx', '/x/Budget.xlsx', 'xlsx')
  await tick(60)
  assert.equal(await listed(), 0, 'saved')
  edit()
  await tick(600)
  assert.equal(await listed(), 1, 'edits after a save are copied again')
  dirty = false
  recovery.changed()
  await tick(600)
  assert.equal(await listed(), 0, 'undone to the saved state')
  edit()
  await recovery.flush('test')
  assert.equal(await listed(), 1, 'flush writes at once')
  await recovery.close()
  assert.equal(await listed(), 0, 'not wanted')
})

test('after a crash the copy is offered, restored with its original package, and dropped by the save', async () => {
  const directory = path.join(temporary, 'crash')
  const documentId = randomUUID()
  const base = Buffer.from('original package')
  const before = bridge(directory, 'run-1', new Map([[documentId, base]]))
  const workbook = model(sheet('One', 5), sheet('Two', 5))
  const selection = { anchor: { row: 2, col: 1 }, focus: { row: 4, col: 2 } }
  const crashed = trackWorkbook(before.io, documentId, {
    dirty: () => true,
    source: () => ({ workbook, name: 'Budget.xlsm', details: { sourceFormat: 'xlsm', warnings: ['Macros are kept'], selection } }),
    options: { recovery: cadence, windowEvents: false },
  })
  for (let index = 0; index < 7; index += 1) crashed.changed()
  await crashed.flush('test')
  assert.equal((await before.io.recovery.list()).length, 0, 'the running app does not offer its own copy')
  crashed.dispose()

  const after = bridge(directory, 'run-2')
  const [entry] = await after.io.recovery.list()
  assert.equal(entry.title, 'Budget.xlsm')
  assert.ok(!(await after.io.recovery.read(entry.id)).parts.some((part) => part.name === BASE_PART), 'the package stays in the main process')
  let current = null
  let dirty = true
  const restored = await restoreWorkbook(after.io, entry, {
    dirty: () => dirty,
    source: () => ({ workbook: current, name: 'Budget.xlsm', details: { sourceFormat: 'xlsm', warnings: [], selection: null } }),
    options: { recovery: cadence, windowEvents: false },
  })
  assert.deepEqual(restored.workbook, workbook)
  assert.deepEqual(restored.details, { version: 1, sourceFormat: 'xlsm', warnings: ['Macros are kept'], selection })
  assert.equal(restored.recovery.documentId, documentId)
  assert.deepEqual(after.takeBase(documentId), base)
  assert.equal(after.takeBase(documentId), null)
  current = { ...restored.workbook, name: 'edited' }
  restored.recovery.changed()
  await restored.recovery.flush('test')
  assert.equal(after.writes.at(-1).ok, true, 'later edits go on in the same copy')
  dirty = false
  await restored.recovery.saved('Budget.xlsm', '/x/Budget.xlsm', 'xlsm')
  await tick(60)
  restored.recovery.changed()
  await tick(600)
  assert.equal((await after.store.list({ includeLive: true, markOffered: false })).length, 0)
  restored.recovery.dispose()
})

test('a large original package is kept once beside the copy; one that is lost is reported', async () => {
  const directory = path.join(temporary, 'large')
  const documentId = randomUUID()
  const base = Buffer.alloc(5000, 'original package ')
  const options = { maxPartBytes: 1000 }
  const { recovery, store } = bridge(directory, 'run-1', new Map([[documentId, base]]), options)
  const file = path.join(directory, documentId, BASE_PART)
  const snapshot = (revision) => ({ docId: documentId, revision, parts: [{ name: 'workbook.json', data: `{"revision":${revision}}` }] })
  assert.equal((await recovery.write(snapshot(1))).ok, true)
  const written = fs.statSync(file)
  assert.equal((await recovery.write(snapshot(2))).ok, true)
  assert.equal(fs.statSync(file).ino, written.ino, 'the package is not written again')

  const next = bridge(directory, 'run-2', new Map(), options)
  assert.equal((await next.recovery.list()).length, 1)
  assert.deepEqual((await next.recovery.read(documentId)).parts.map((part) => part.name), ['workbook.json'])
  assert.equal(next.lostBase(documentId), false)
  assert.deepEqual(next.takeBase(documentId), base)

  for (const damage of [() => fs.writeFileSync(file, Buffer.alloc(5000, 'x')), () => fs.rmSync(file)]) {
    damage()
    assert.equal((await next.recovery.read(documentId)).ok, true, 'the cells still restore')
    assert.equal(next.takeBase(documentId), null)
    assert.equal(next.lostBase(documentId), true)
  }

  // A copy of edits that were saved meanwhile is dropped, and its package with it.
  assert.equal((await recovery.write(snapshot(3))).ok, true)
  assert.deepEqual(fs.readFileSync(file), base, 'written again after it went missing')
  await store.discard(documentId, 5)
  assert.equal((await recovery.write(snapshot(4))).dropped, 'discarded')
  assert.equal(fs.existsSync(path.join(directory, documentId)), false)
  assert.equal((await recovery.write(snapshot(6))).ok, true)
  assert.deepEqual(fs.readFileSync(file), base)
})

test('a damaged copy is refused', async () => {
  const directory = path.join(temporary, 'damaged')
  const { io } = bridge(directory, 'run-1')
  const recovery = trackWorkbook(io, 'doc', { dirty: () => true, source: () => ({ workbook: model(sheet('One', 5)), name: 'A.xlsx', details: { sourceFormat: 'xlsx', warnings: [], selection: null } }), options: { recovery: cadence, windowEvents: false } })
  recovery.changed()
  await recovery.flush('test')
  recovery.dispose()
  fs.writeFileSync(path.join(directory, 'doc', 'sheet-1.gz.1'), 'x')
  const next = bridge(directory, 'run-2')
  const [entry] = await next.io.recovery.list()
  assert.equal(await restoreWorkbook(next.io, entry, { dirty: () => false, source: () => null, options: { windowEvents: false, log: () => {} } }), null)
})

;(async () => {
  try {
    for (const [name, run] of tests) { await run(); console.log(`OK   ${name}`) }
    console.log(`Recovery QA passed: ${tests.length} checks.`)
  } finally {
    fs.rmSync(temporary, { recursive: true, force: true })
  }
})().catch((error) => { console.error(error); process.exit(1) })
