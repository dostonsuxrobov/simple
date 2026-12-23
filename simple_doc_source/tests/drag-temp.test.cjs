'use strict'
const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { createDragTemp, sweepStale } = require('../electron/drag-temp.cjs')

test('copies for dragging stay in their own folder and are removed with it', () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-drag-temp-'))
  const temp = createDragTemp({ root })
  const [first, second] = [temp.next(), temp.next()]
  assert.notEqual(first, second)
  assert.ok(temp.holds(path.join(first, 'report.pdf')))
  for (const other of [path.join(root, 'report.pdf'), path.join(first, '..', '..', 'report.pdf'), null]) assert.equal(temp.holds(other), false)
  temp.removeAll()
  assert.deepEqual(fs.readdirSync(root), [])
  fs.rmdirSync(root)
})

test('what a crash left behind goes after a day, and nothing else does', async () => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-drag-temp-'))
  for (const name of ['simple-doc-drag-old', 'simple-doc-drag-new', 'someone-else']) fs.mkdirSync(path.join(root, name))
  const old = new Date(Date.now() - 2 * 24 * 60 * 60 * 1000)
  for (const name of ['simple-doc-drag-old', 'someone-else']) fs.utimesSync(path.join(root, name), old, old)
  assert.deepEqual(await sweepStale({ root }), ['simple-doc-drag-old'])
  assert.deepEqual(fs.readdirSync(root).sort(), ['simple-doc-drag-new', 'someone-else'])
  fs.rmSync(root, { recursive: true, force: true })
})
