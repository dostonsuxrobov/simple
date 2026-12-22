'use strict'
// Read-ahead for Next/Previous: bounded, never stale, and every decoded picture is closed exactly once.
const test = require('node:test')
const assert = require('node:assert/strict')
const path = require('node:path')

const root = path.join(__dirname, '..')
const { createReadAhead } = require(path.join(root, 'src/simple/readAhead.ts'))
const { isOpaqueFile } = require(path.join(root, 'src/simple/encodeHints.ts'))

const settle = () => new Promise((resolve) => setTimeout(resolve, 15))

function setup(sizes, maxPixels) {
  const log = { read: [], decoded: [], closed: [], stale: new Set() }
  const ahead = createReadAhead({
    read: async (file) => { log.read.push(file); if (!(file in sizes)) throw new Error('missing'); return { file } },
    pixels: ({ file }) => sizes[file],
    decode: async ({ file }) => { log.decoded.push(file); await new Promise((resolve) => setTimeout(resolve, 2)); return { width: sizes[file], height: 1, close: () => log.closed.push(file) } },
    isCurrent: async ({ file }) => !log.stale.has(file),
  }, maxPixels)
  return { ahead, log }
}

test('a prepared neighbour is handed over once, without reading it again', async () => {
  const { ahead, log } = setup({ b: 10, a: 10 }, 100)
  ahead.prepare(['b', 'a'])
  await settle()
  assert.deepEqual(log.decoded, ['b', 'a'])
  assert.equal(ahead.pixels, 20)
  assert.equal((await ahead.take('b')).payload.file, 'b')
  assert.equal(await ahead.take('b'), null)
  assert.deepEqual(log.closed, [], 'the caller closes what it took')
  ahead.clear()
  await settle()
  assert.deepEqual(log.closed, ['a'])
  assert.equal(ahead.pixels, 0)
})

test('the pixel budget holds; the likelier neighbour wins', async () => {
  const { ahead, log } = setup({ b: 70, a: 60, huge: 500 }, 100)
  ahead.prepare(['b', 'a'])
  await settle()
  assert.deepEqual(log.decoded, ['b'])
  assert.equal(await ahead.take('a'), null)
  ahead.prepare(['huge'])
  await settle()
  assert.deepEqual([log.decoded, log.closed, ahead.pixels], [['b'], ['b'], 0])
})

test('changed, unreadable and unwanted files are never shown and leave nothing behind', async () => {
  const { ahead, log } = setup({ b: 10, c: 10 }, 100)
  ahead.prepare(['b', 'gone'])
  await settle()
  log.stale.add('b')
  assert.equal(await ahead.take('b'), null)
  assert.equal(await ahead.take('gone'), null)
  assert.deepEqual(log.closed, ['b'])
  // Dropped while it is still decoding: closed when the decode ends.
  ahead.prepare(['c'])
  await new Promise((resolve) => setImmediate(resolve))
  ahead.clear()
  await settle()
  assert.deepEqual(log.closed.filter((file) => file === 'c').length, log.decoded.filter((file) => file === 'c').length)
})

test('a picture that is still decoding is waited for', async () => {
  const { ahead } = setup({ b: 10 }, 100)
  ahead.prepare(['b'])
  assert.equal((await ahead.take('b')).picture.width, 10)
})

test('headers that rule out transparency are recognised', () => {
  const png = (colorType, chunks) => Buffer.concat([
    Buffer.from([0x89, 0x50, 0x4e, 0x47, 0x0d, 0x0a, 0x1a, 0x0a, 0, 0, 0, 13]), Buffer.from('IHDR'), Buffer.from([0, 0, 0, 1, 0, 0, 0, 1, 8, colorType, 0, 0, 0, 0, 0, 0, 0]),
    ...chunks.map((type) => Buffer.concat([Buffer.from([0, 0, 0, 2]), Buffer.from(type), Buffer.alloc(6)])),
  ])
  assert.equal(isOpaqueFile('png', png(2, ['gAMA', 'IDAT'])), true)
  assert.equal(isOpaqueFile('png', png(0, ['IDAT'])), true)
  assert.equal(isOpaqueFile('png', png(2, ['tRNS', 'IDAT'])), false)
  assert.equal(isOpaqueFile('png', png(6, ['IDAT'])), false)
  assert.equal(isOpaqueFile('png', png(3, ['PLTE', 'IDAT'])), false)
  assert.equal(isOpaqueFile('png', png(2, [])), false, 'no pixels seen: do not guess')
  assert.equal(isOpaqueFile('jpg', Buffer.alloc(4)), true)
  assert.equal(isOpaqueFile('webp', Buffer.from('RIFF0000WEBPVP8 ')), true)
  assert.equal(isOpaqueFile('webp', Buffer.from('RIFF0000WEBPVP8X')), false)
})
