'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const test = require('node:test')
const { createDragTemp, sweepStale } = require('../electron/drag-temp.cjs')

function fakeTemp(t) {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-drag-test-'))
  t.after(() => fs.rmSync(root, { recursive: true, force: true }))
  return root
}

test('dragged pages are gone as soon as the app quits', (t) => {
  const root = fakeTemp(t)
  const temp = createDragTemp({ root })
  const first = temp.next()
  const second = temp.next()
  assert.notEqual(first, second)
  fs.writeFileSync(path.join(first, 'page.pdf'), 'x')
  temp.removeAll()
  assert.deepEqual(fs.readdirSync(root), [])
  temp.removeAll()
})

test('only drag folders of this user older than a day are swept', async (t) => {
  const root = fakeTemp(t)
  const now = Date.now()
  const make = (name, ageHours) => {
    const directory = path.join(root, name)
    fs.mkdirSync(directory)
    fs.writeFileSync(path.join(directory, 'page.pdf'), 'x')
    const time = new Date(now - ageHours * 3600_000)
    fs.utimesSync(directory, time, time)
  }
  make('simple-page-drag-old', 30)
  make('simple-page-drag-new', 2)
  make('someone-else', 300)
  fs.writeFileSync(path.join(root, 'simple-page-drag-file'), 'x')
  assert.deepEqual(await sweepStale({ root, now, uid: -5 }), [], 'another user')
  assert.deepEqual(await sweepStale({ root, now, uid: process.getuid?.() }), ['simple-page-drag-old'])
  assert.deepEqual(fs.readdirSync(root).sort(), ['simple-page-drag-file', 'simple-page-drag-new', 'someone-else'])
})
