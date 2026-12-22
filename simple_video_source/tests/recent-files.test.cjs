'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs/promises')
const os = require('node:os')
const path = require('node:path')
const test = require('node:test')
const { RECENT_LIMIT, createRecentStore, mergeRecent, removeRecent, resumablePosition, sanitizeRecents } = require('../electron/recent-files.cjs')

test('opening a video puts it first and removes a case-insensitive duplicate on Windows', () => {
  const firstPath = path.resolve('Media/First.mp4')
  const existing = [
    { path: firstPath.toUpperCase(), name: 'stale name', openedAt: 10 },
    { path: path.resolve('Media/Other.webm'), name: 'Other.webm', openedAt: 9 },
  ]
  const result = mergeRecent(existing, firstPath, 20, 'win32')
  assert.equal(result.length, 2)
  assert.deepEqual(result[0], { path: firstPath, name: path.basename(firstPath), openedAt: 20 })
  assert.equal(result[1].name, 'Other.webm')
})

test('invalid history entries are discarded and the list is bounded', () => {
  const entries = Array.from({ length: RECENT_LIMIT + 8 }, (_, index) => ({
    path: path.resolve(`video-${index}.mp4`),
    name: `wrong-${index}`,
    openedAt: index,
  }))
  entries.splice(2, 0, { path: '', name: '', openedAt: Number.NaN })
  const result = sanitizeRecents(entries)
  assert.equal(result.length, RECENT_LIMIT)
  assert.equal(result[0].name, path.basename(entries[0].path))
})

test('malformed stored state becomes an empty recent list', () => {
  assert.deepEqual(sanitizeRecents(null), [])
  assert.deepEqual(sanitizeRecents({}), [])
})

test('removing a video keeps a path that differs only in case, except on Windows', () => {
  const list = [
    { path: path.resolve('/media/Trip.mp4'), name: 'Trip.mp4', openedAt: 2 },
    { path: path.resolve('/media/trip.mp4'), name: 'trip.mp4', openedAt: 1 },
  ]
  assert.deepEqual(removeRecent(list, '/media/Trip.mp4', 'linux').map((item) => item.name), ['trip.mp4'])
  assert.deepEqual(removeRecent(list, '/media/TRIP.mp4', 'win32'), [])
})

async function withStore(run) {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), 'simple-video-recents-'))
  const target = path.join(directory, 'profile', 'video-recents.json')
  try { await run(createRecentStore(() => target), target) } finally { await fs.rm(directory, { recursive: true, force: true }) }
}

test('simultaneous changes to the recent list are applied one after another', () => withStore(async (store, target) => {
  const names = Array.from({ length: RECENT_LIMIT }, (_, index) => path.resolve(`/media/${index}.mp4`))
  await Promise.all([...names.map((name) => store.add(name)), store.remove(names[3])])
  const saved = JSON.parse(await fs.readFile(target, 'utf8'))
  assert.deepEqual(saved.map((item) => item.path), names.filter((_, index) => index !== 3).reverse())
  assert.deepEqual(await fs.readdir(path.dirname(target)), ['video-recents.json'], 'no temporary files are left behind')
}))

test('a list that cannot be written rejects that change only', () => withStore(async (store, target) => {
  await fs.mkdir(target, { recursive: true })
  await assert.rejects(store.add('/media/a.mp4'))
  assert.deepEqual(await store.list(), [])
  await fs.rmdir(target)
  await store.add('/media/b.mp4')
  assert.deepEqual((await store.list()).map((item) => item.name), ['b.mp4'])
}))

test('a video resumes where it stopped, but not from its first seconds or its end', () => {
  assert.equal(resumablePosition(3, 600), null)
  assert.equal(resumablePosition(300, 600), 300)
  assert.equal(resumablePosition(585, 600), null)
  assert.equal(resumablePosition(7150, 7200), 7150)
  assert.equal(resumablePosition(7175, 7200), null)
  assert.equal(resumablePosition(8, 12), null)
  assert.equal(resumablePosition(60, Number.NaN), null)
})

test('the position is kept when the video is opened again and forgotten with its entry', () => withStore(async (store, target) => {
  await store.add('/media/a.mp4')
  await store.add('/media/b.mp4')
  await store.setPosition('/media/a.mp4', 42.5, 600)
  await store.add('/media/a.mp4')
  assert.equal(await store.position('/media/a.mp4'), 42.5)
  assert.equal(await store.position('/media/b.mp4'), null)
  await store.setPosition('/media/a.mp4', 599, 600)
  assert.equal(await store.position('/media/a.mp4'), null)
  await store.setPosition('/media/never-listed.mp4', 42.5, 600)
  assert.equal(JSON.parse(await fs.readFile(target, 'utf8')).length, 2)
  await store.setPosition('/media/b.mp4', 42.5, 600)
  await store.clear()
  assert.equal(await store.position('/media/b.mp4'), null)
}))
