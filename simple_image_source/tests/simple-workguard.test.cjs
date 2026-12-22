'use strict'
// A pixel job (resize, adjust, straighten) that finishes after another image opened must not write into it,
// and Next/Previous must find files whose names differ only by case.
const test = require('node:test')
const assert = require('node:assert/strict')
const path = require('node:path')

const root = path.join(__dirname, '..')
const { createWorkGuard } = require(path.join(root, 'src/simple/workGuard.ts'))
const { albumFor, albumIndexOf } = require(path.join(root, 'src/simple/album.ts'))

test('a job is refused its write after another document loaded', () => {
  let documentId = 1
  const guard = createWorkGuard(() => documentId)
  const ticket = guard.begin()
  assert.equal(guard.begin(), null, 'one job at a time')
  ticket.assertCurrent()
  documentId = 2
  assert.throws(() => ticket.assertCurrent(), { name: 'AbortError' }, 'even when nobody cancelled it')
})

test('cancelling aborts the job and frees the guard for the next document', () => {
  const guard = createWorkGuard(() => 1)
  const first = guard.begin()
  assert.equal(guard.cancel(), true)
  assert.equal(first.signal.aborted, true)
  assert.throws(() => first.assertCurrent(), { name: 'AbortError' })
  const second = guard.begin()
  assert.ok(second, 'a new job may start at once')
  assert.equal(guard.end(first), false, 'the old job ending does not end the new one')
  assert.equal(guard.busy, true)
  second.assertCurrent()
  assert.equal(guard.end(second), true)
  assert.equal(guard.cancel(), false)
})

test('the folder list stays while it is read again, so Next works right after a picture opens', () => {
  const paths = ['/p/a.jpg', '/p/b.jpg']
  assert.deepEqual(albumFor({ paths }, '/p/b.jpg'), { paths, index: 1 })
  assert.deepEqual(albumFor({ paths }, '/q/c.jpg'), { paths: ['/q/c.jpg'], index: 0 })
  assert.deepEqual(albumFor({ paths }, null), { paths: [], index: -1 })
})

test('the album position prefers the exact name over one that differs only by case', () => {
  const paths = ['/p/A.jpg', '/p/a.jpg', '/p/b.jpg']
  assert.equal(albumIndexOf(paths, '/p/a.jpg'), 1)
  assert.equal(albumIndexOf(paths, '/p/A.jpg'), 0)
  assert.equal(albumIndexOf(paths, '/P/B.JPG'), 2, 'without an exact match the case is ignored')
  assert.equal(albumIndexOf(paths, '/p/c.jpg'), -1)
})
