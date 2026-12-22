'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const test = require('node:test')
const esbuild = require('esbuild')

/** The renderer's TypeScript modules without a page around them. */
function load(name) {
  const { outputFiles } = esbuild.buildSync({
    entryPoints: [path.join(__dirname, '..', 'src', name)], bundle: true, format: 'cjs', write: false,
  })
  const loaded = { exports: {} }
  new Function('module', 'exports', outputFiles[0].text)(loaded, loaded.exports)
  return loaded.exports
}

const { stepFrame } = load('frameStep.ts')
const { toWebVtt } = load('subtitles.ts')

/** A video whose frames start at these times, as the player would answer. */
function player(starts) {
  const seeks = []
  return {
    seeks,
    seek: async (seconds) => { seeks.push(seconds); return starts.filter((start) => start <= seconds).at(-1) ?? starts[0] },
  }
}

for (const rate of [24, 29.97, 60, 120]) {
  test(`stepping at ${rate} fps visits every frame once, both ways`, async () => {
    const starts = Array.from({ length: 40 }, (_, index) => Math.round((index / rate) * 1000) / 1000)
    const { seek } = player(starts)
    let at = { start: starts[3], gap: 0 }
    const visited = []
    for (let step = 0; step < 20; step += 1) visited.push((at = await stepFrame(seek, at, 1, 40 / rate)).start)
    assert.deepEqual(visited, starts.slice(4, 24))
    for (let step = 0; step < 20; step += 1) visited.push((at = await stepFrame(seek, at, -1, 40 / rate)).start)
    assert.deepEqual(visited.slice(20), starts.slice(3, 23).reverse())
  })
}

test('stepping stops at both ends and finds the frame after a long still one', async () => {
  const { seek } = player([0, 0.04, 1.5, 1.54])
  assert.equal((await stepFrame(seek, { start: 0, gap: 0.04 }, -1, 1.58)).start, 0)
  assert.equal((await stepFrame(seek, { start: 0.04, gap: 0.04 }, 1, 1.58)).start, 1.5)
  assert.equal((await stepFrame(seek, { start: 1.54, gap: 0.04 }, 1, 1.58)).start, 1.54)
})

test('SubRip becomes WebVTT with its text intact', () => {
  const srt = '\r\n1\r\n00:00:01,000 --> 00:00:02,5\r\n<font color="#fff">Tom & <i>Jerry</i></font>\r\n\r\nstill cue one\r\n\r\n2\r\n00:00:03,000 --> 00:00:04,000 X1:1\r\n{\\an8}a < b\r\n1999\r\n'
  assert.equal(toWebVtt(srt), 'WEBVTT\n\n00:00:01.000 --> 00:00:02.500\nTom &amp; <i>Jerry</i>\nstill cue one\n\n00:00:03.000 --> 00:00:04.000\na &lt; b\n1999\n')
})

test('WebVTT is passed on and text without timings is refused', () => {
  const vtt = 'WEBVTT\n\n00:01.000 --> 00:02.000\nHello\n'
  assert.equal(toWebVtt(vtt), vtt)
  assert.throws(() => toWebVtt('just some notes'), /no timed lines/)
  assert.throws(() => toWebVtt('WEBVTT'), /no timed lines/)
})

test('nothing over the video blurs or animates without end', () => {
  // A blur behind the controls cost most of a CPU core while playing.
  const styles = fs.readFileSync(path.join(__dirname, '..', 'src', 'styles.css'), 'utf8')
  assert.doesNotMatch(styles, /backdrop-filter|\binfinite\b/)
})
