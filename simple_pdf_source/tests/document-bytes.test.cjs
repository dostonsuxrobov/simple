'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const test = require('node:test')
const ts = require('typescript')

function load(file, globals = {}) {
  const source = fs.readFileSync(path.resolve(__dirname, '..', 'src', 'lib', file), 'utf8')
  const exports = {}
  new Function('exports', ...Object.keys(globals), ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText)(exports, ...Object.values(globals))
  return exports
}

const { DocumentBytes, closePdf } = load('documentBytes.ts')

/** An open document whose worker holds the bytes, as pdf.js does. */
function openDocument(data) {
  const pdf = {
    closed: false,
    reads: 0,
    getData: async () => {
      pdf.reads += 1
      if (pdf.closed) throw new Error('Worker was destroyed')
      await new Promise((resolve) => setImmediate(resolve))
      return data.slice()
    },
    destroy: async () => { pdf.closed = true },
  }
  return pdf
}

test('the bytes of an open document are read back from its worker and survive closing it', async () => {
  const original = new Uint8Array([37, 80, 68, 70, 1, 2, 3])
  const bytes = new DocumentBytes(original)
  assert.equal(await bytes.read(), original)
  const copy = await bytes.copy()
  assert.notEqual(copy, original, 'the worker takes a copy, so a failed opening loses nothing')
  const pdf = openDocument(copy)
  bytes.lendTo(pdf)
  assert.equal(bytes.byteLength, 7)
  assert.deepEqual(await bytes.read(), original)
  // Undo asks for the bytes while the document that has them is being closed.
  const [, during, forWorker] = await Promise.all([closePdf(pdf), bytes.read(), bytes.copy()])
  assert.ok(pdf.closed)
  assert.deepEqual(during, original)
  assert.deepEqual(forWorker, original)
  assert.notEqual(forWorker.buffer, (await bytes.read()).buffer)
  assert.deepEqual(await bytes.read(), original)
  const again = openDocument(await bytes.copy())
  bytes.lendTo(again)
  await closePdf(pdf)
  assert.deepEqual(await bytes.read(), original, 'closing an older document leaves the new one in charge')
  assert.equal(again.closed, false)
})

test('incomplete bytes are an error, never a damaged file', async () => {
  const bytes = new DocumentBytes(new Uint8Array(10))
  bytes.lendTo(openDocument(new Uint8Array(4)))
  await assert.rejects(bytes.read(), /read back completely/)
})

test('a page gives up its drawing data when nobody shows it; the last few stay ready', async () => {
  const timers = []
  const { holdPage } = load('pageMemory.ts', { setTimeout: (run) => timers.push(run), clearTimeout: (id) => { if (id) timers[id - 1] = null } })
  const cleaned = []
  const pdf = { getPage: async (number) => ({ cleanup: () => cleaned.push(number - 1) }) }
  const settle = () => new Promise((resolve) => setImmediate(resolve))
  const releases = Array.from({ length: 7 }, (_, index) => holdPage(pdf, index))
  const thumbnail = holdPage(pdf, 0)
  releases.forEach((release) => { release(); release() })
  await settle()
  assert.deepEqual(cleaned, [1, 2], 'page 0 is still shown by its thumbnail; four pages stay ready')
  const back = holdPage(pdf, 4)
  thumbnail()
  timers.filter(Boolean).forEach((run) => run())
  await settle()
  assert.deepEqual(cleaned, [1, 2, 3, 5, 6, 0], 'after a rest only the page that came back is kept')
  back()
  // A closed document throws at once instead of rejecting.
  const closed = { getPage: () => { throw new TypeError('closed') } }
  holdPage(closed, 0)()
  assert.doesNotThrow(() => timers.filter(Boolean).at(-1)())
  await settle()
})

test('the instructions of a drawn page are used again instead of reading the page twice', async () => {
  const { drawnOperatorList } = load('pdf.ts', { require: (name) => (name === 'pdfjs-dist' ? { GlobalWorkerOptions: {} } : {}) })
  let reads = 0
  const full = { fnArray: [1, 2], argsArray: [null, null], lastChunk: true }
  const page = (states) => ({ _intentStates: states, getOperatorList: async () => { reads += 1; return full } })
  const drawn = { fnArray: [1], argsArray: [null], lastChunk: true }
  assert.equal(await drawnOperatorList(page(new Map([['a', { displayReadyCapability: {}, operatorList: drawn }]]))), drawn)
  assert.equal(reads, 0)
  // Not complete yet, never drawn, or another version of pdf.js: read it.
  assert.equal(await drawnOperatorList(page(new Map([['a', { displayReadyCapability: {}, operatorList: { ...drawn, lastChunk: false } }]]))), full)
  assert.equal(await drawnOperatorList(page(new Map())), full)
  assert.equal(await drawnOperatorList(page(undefined)), full)
  assert.equal(reads, 3)
})
