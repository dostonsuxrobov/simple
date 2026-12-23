'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const test = require('node:test')
const vm = require('node:vm')
const ts = require('typescript')

const compile = (relative) => ts.transpileModule(fs.readFileSync(path.join(__dirname, '..', relative), 'utf8'), { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText

/** The journal with a clock the test moves by hand. */
function setup() {
  const clock = { now: 1_000_000, timers: new Map(), next: 1 }
  const window = {
    setTimeout: (run, delay) => { clock.timers.set(clock.next, { run, at: clock.now + delay }); return clock.next++ },
    clearTimeout: (id) => clock.timers.delete(id),
  }
  class FakeDate extends Date { static now() { return clock.now } }
  const client = {}
  vm.runInNewContext(compile('src/simple-io/io-client.ts'), { exports: client, require: () => ({}), TextDecoder, TextEncoder, window: {}, Uint8Array })
  const exports = {}
  vm.runInNewContext(compile('src/lib/recovery.ts'), { exports, require: () => client, window, Date: FakeDate, console, Uint8Array, TextDecoder, TextEncoder })
  const calls = []
  const io = { recovery: {
    write: async (snapshot) => { calls.push(['write', snapshot]); return { ok: true } },
    discard: async (id, revision) => { calls.push(['discard', id, revision]) },
  } }
  async function advance(ms) {
    clock.now += ms
    for (const [id, timer] of [...clock.timers]) if (timer.at <= clock.now) { clock.timers.delete(id); timer.run() }
    await new Promise((resolve) => setImmediate(resolve))
  }
  return { ...exports, io, calls, advance }
}

/** The document's bytes as the app holds them. */
const held = (data) => ({ byteLength: data.byteLength, read: async () => data })

const edits = { overlays: [{ id: 'a', type: 'note' }], formValues: { name: 'x' }, bookmarks: [], bookmarksDirty: false, pageRotations: { 0: 90 }, pageIndex: 2 }

test('unsaved work is copied after a pause, or after half a minute of steady editing', async () => {
  const { RecoveryJournal, io, calls, advance } = setup()
  const journal = new RecoveryJournal(io, 'pdf-1', () => ({ title: 'A.pdf', base: held(new Uint8Array([1, 2])), baseIsFile: true, edits }))
  journal.changed()
  await advance(2000)
  journal.changed()
  await advance(2000)
  assert.equal(calls.length, 0)
  await advance(1000)
  assert.equal(calls.length, 1)
  await advance(60000)
  assert.equal(calls.length, 1, 'nothing is written while nothing changes')
  for (let step = 0; step < 16; step += 1) { journal.changed(); await advance(2000) }
  assert.equal(calls.length, 2)
  assert.ok(calls[1][1].revision > calls[0][1].revision)
})

test('a protected document is only copied encrypted, and asks for its password again', async () => {
  const { RecoveryJournal, readRecovered, io, calls } = setup()
  const flip = (bytes) => Uint8Array.from(bytes, (byte) => byte ^ 255)
  const seal = async (parts) => ({ envelope: new Uint8Array([9]), parts: parts.map(flip) })
  const journal = new RecoveryJournal(io, 'pdf-1', () => ({ title: 'A.pdf', base: held(new Uint8Array([1, 2])), baseIsFile: false, edits, seal }))
  journal.changed()
  await journal.flush()
  const { parts } = calls[0][1]
  assert.deepEqual([...parts].map((part) => part.name), ['base.sealed', 'edits.sealed', 'protection.pdf'])
  assert.equal(new TextDecoder().decode(parts[1].data).includes('overlays'), false)
  const protection = { id: 'p', needsPassword: true, mayEdit: true, locked: false }
  const restored = await readRecovered({ parts }, async () => null, async (envelope, sealed) => ({ parts: sealed.map(flip), protection }))
  assert.deepEqual([...restored.base], [1, 2])
  assert.equal(restored.edits.pageIndex, 2)
  assert.equal(restored.protection, protection)
  assert.equal(await readRecovered({ parts }, async () => null, async () => null), null, 'cancelled')
})

test('a copy is removed after a save, and its revision keeps late writes out', async () => {
  const { RecoveryJournal, io, calls } = setup()
  const journal = new RecoveryJournal(io, 'pdf-1', () => ({ title: 'A.pdf', base: held(new Uint8Array([1])), baseIsFile: false, edits }))
  await journal.clear()
  assert.equal(calls.length, 0, 'an unchanged document has no copy to remove')
  journal.changed()
  await journal.flush()
  await journal.clear()
  assert.deepEqual(calls.map((call) => call[0]), ['write', 'discard'])
  assert.equal(calls[1][2], calls[0][1].revision)
  await journal.close()
  journal.changed()
  await journal.flush()
  assert.equal(calls.length, 2)
})

test('a large unchanged file is referred to instead of copied, a changed one is copied', async () => {
  const { RecoveryJournal, io, calls } = setup()
  const base = new Uint8Array(21 * 1024 * 1024)
  let baseIsFile = true
  const journal = new RecoveryJournal(io, 'pdf-1', () => ({ title: 'A.pdf', base: held(base), baseIsFile, edits }))
  journal.changed(); await journal.flush()
  assert.equal(calls[0][1].parts[0].ref, 'source')
  assert.equal(calls[0][1].parts[0].data, undefined)
  baseIsFile = false
  journal.changed(); await journal.flush()
  assert.equal(calls[1][1].parts[0].data, base)
})

test('a copy gives back the document and its edits, and refuses a file that changed', async () => {
  const { readRecovered } = setup()
  const part = { name: 'edits.json', data: JSON.stringify(edits) }
  const own = await readRecovered({ ok: true, entry: {}, parts: [{ name: 'base.pdf', data: new Uint8Array([7]) }, part] }, async () => null)
  assert.equal(own.base[0], 7)
  assert.equal(JSON.stringify(own.edits), JSON.stringify(edits))
  const referred = await readRecovered({ ok: true, entry: {}, parts: [{ name: 'base.pdf', ref: { path: '/a.pdf', matches: true } }, part] }, async (file) => (file === '/a.pdf' ? new Uint8Array([9]) : null))
  assert.equal(referred.base[0], 9)
  await assert.rejects(readRecovered({ ok: true, entry: {}, parts: [{ name: 'base.pdf', ref: { path: '/a.pdf', matches: false } }, part] }, async () => new Uint8Array([9])), /changed by another program/)
})
