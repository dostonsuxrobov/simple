'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs/promises')
const os = require('node:os')
const path = require('node:path')
const test = require('node:test')
const { adjacentVideos } = require('../electron/folder-videos.cjs')
const { decodeSubtitle, readSubtitle } = require('../electron/subtitle-files.cjs')

async function withFolder(names, run) {
  const folder = await fs.mkdtemp(path.join(os.tmpdir(), 'simple-video-folder-'))
  try {
    for (const name of names) await fs.writeFile(path.join(folder, name), 'x')
    await run(folder)
  } finally {
    await fs.rm(folder, { recursive: true, force: true })
  }
}

test('neighbours follow the natural order of the folder and skip everything else', () => withFolder(
  ['Part 10.mp4', 'Part 2.MKV', 'part 1.webm', 'Part 3.txt', '._Part 2.MKV'],
  async (folder) => {
    await fs.mkdir(path.join(folder, 'Part 4.mp4'))
    const at = async (name) => {
      const { previous, next, index, total } = await adjacentVideos(path.join(folder, name))
      return [previous && path.basename(previous), next && path.basename(next), index, total]
    }
    assert.deepEqual(await at('part 1.webm'), [null, 'Part 2.MKV', 0, 3])
    assert.deepEqual(await at('Part 2.MKV'), ['part 1.webm', 'Part 10.mp4', 1, 3])
    assert.deepEqual(await at('Part 10.mp4'), ['Part 2.MKV', null, 2, 3])
    assert.deepEqual(await at('deleted.mp4'), [null, null, -1, 3])
  },
))

test('subtitles are read as UTF-8, UTF-16 or Windows-1252', () => {
  assert.equal(decodeSubtitle(Buffer.from('caf\xe9 \u{263a}', 'utf8')), 'caf\xe9 \u{263a}')
  assert.equal(decodeSubtitle(Buffer.from([0x63, 0x61, 0x66, 0xe9, 0x85])), 'caf\xe9\u{2026}')
  assert.equal(decodeSubtitle(Buffer.concat([Buffer.from([0xff, 0xfe]), Buffer.from('caf\xe9', 'utf16le')])), 'caf\xe9')
})

test('only subtitle files are read', () => withFolder(['a.srt', 'secret.txt'], async (folder) => {
  assert.deepEqual(await readSubtitle(path.join(folder, 'a.srt')), { name: 'a.srt', text: 'x' })
  await assert.rejects(readSubtitle(path.join(folder, 'secret.txt')), /SRT or VTT/)
  await assert.rejects(readSubtitle(undefined), /SRT or VTT/)
}))
