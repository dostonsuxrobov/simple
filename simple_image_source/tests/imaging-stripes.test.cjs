'use strict'
// Splitting a large job over the worker pool must give the bytes of the whole-image run: filters with their
// margins, looks with their vignette, resizes with every method. Runs the real client on in-process workers.
const test = require('node:test')
const assert = require('node:assert/strict')
const path = require('node:path')

const root = path.join(__dirname, '..')
const load = (relative) => require(path.join(root, 'src', relative))
const { createImagingClient } = load('shared/workerClient.ts')
const { HANDLERS, attachImagingWorker } = load('shared/worker-ops/index.ts')
const { stripeMargin, applyFilter } = load('imaging/filters.ts')
const { LOOK_IDS, applyLook } = load('imaging/looks.ts')
const { resample, resampleSourceRows } = load('imaging/resample.ts')
const { mulberry32 } = load('imaging/random.ts')

class LocalWorker {
  constructor(counts) {
    this.listeners = []
    const inbound = []
    const scope = {
      postMessage: (message, transfer = []) => {
        const cloned = structuredClone(message, { transfer })
        setImmediate(() => { for (const listener of this.listeners) listener({ data: cloned }) })
      },
      addEventListener: (_type, listener) => inbound.push(listener),
    }
    this.postMessage = (message, transfer = []) => {
      if (message.type === 'run') counts.runs += 1
      const cloned = structuredClone(message, { transfer })
      setImmediate(() => { for (const listener of inbound) listener({ data: cloned }) })
    }
    setImmediate(() => attachImagingWorker(scope, HANDLERS))
  }
  addEventListener(type, listener) { if (type === 'message') this.listeners.push(listener) }
  terminate() {}
}

function pool() {
  const counts = { runs: 0 }
  const client = createImagingClient({
    workers: 3,
    stripeThresholdPixels: 1000,
    stripeMargins: { adjust: () => 0, filter: (input) => stripeMargin(input.spec) },
    rowAware: true,
    createWorker: () => new LocalWorker(counts),
  })
  return { client, counts }
}

function noise(width, height, seed) {
  const next = mulberry32(seed)
  const data = new Uint8ClampedArray(width * height * 4)
  for (let i = 0; i < data.length; i += 1) data[i] = (i & 3) === 3 && next() < 0.7 ? 255 : next() * 256
  return { width, height, data }
}

const same = (actual, expected, label) => {
  assert.deepEqual([actual.width, actual.height], [expected.width, expected.height], label)
  assert.equal(Buffer.compare(Buffer.from(actual.data.buffer, actual.data.byteOffset, actual.data.byteLength), Buffer.from(expected.data.buffer, expected.data.byteOffset, expected.data.byteLength)), 0, `${label}: identical bytes`)
}

test('filters split over the pool are byte-identical', async () => {
  const { client, counts } = pool()
  const src = noise(61, 240, 5)
  for (const spec of [
    { type: 'gaussian-blur', radius: 3 },
    { type: 'unsharp-mask', amount: 120, radius: 2, threshold: 3 },
    { type: 'median', radius: 2 },
    { type: 'motion-blur', angle: 15, distance: 12 },
    { type: 'find-edges' },
  ]) {
    counts.runs = 0
    const output = await client.run('filter', { src, spec, mask: null }, { transfer: false })
    same(output, applyFilter(src, spec), spec.type)
    assert.ok(counts.runs > 1, `${spec.type} was split`)
  }
  client.dispose()
})

test('looks split over the pool are byte-identical, vignette and intensity included', async () => {
  const { client, counts } = pool()
  const src = noise(67, 131, 8)
  for (const look of LOOK_IDS) {
    for (const intensity of [100, 40]) same(await client.run('look', { src, look, intensity }, { transfer: false }), applyLook(src, look, intensity), `${look} ${intensity}`)
  }
  assert.ok(counts.runs > LOOK_IDS.length * 2 * 2)
  client.dispose()
})

test('resizes split over the pool are byte-identical for every method and direction', async () => {
  const { client, counts } = pool()
  const src = noise(59, 173, 13)
  for (const method of ['nearest', 'bilinear', 'bicubic', 'lanczos3', 'area', 'auto']) {
    for (const [width, height] of [[31, 90], [20, 41], [97, 260], [59, 100], [30, 173], [140, 60]]) {
      counts.runs = 0
      same(await client.run('resample', { src, width, height, method }, { transfer: false }), resample(src, width, height, method), `${method} ${width}x${height}`)
      assert.ok(counts.runs > 1, `${method} ${width}x${height} was split`)
    }
  }
  assert.equal(src.data.byteLength, 59 * 173 * 4, 'the source stays with the caller (it is the Undo step)')
  client.dispose()
})

test('a resize stripe asks only for the rows it reads', () => {
  const { top, bottom } = resampleSourceRows(4000, 1000, 'auto', 250, 500)
  assert.ok(top > 950 && top <= 1000 && bottom >= 2000 && bottom < 2050, `${top}..${bottom}`)
  assert.deepEqual(resampleSourceRows(100, 100, 'auto', 10, 20), { top: 10, bottom: 20 })
})

test('idle workers stop and start again for the next job', async () => {
  const counts = { runs: 0 }
  let started = 0
  let stopped = 0
  const client = createImagingClient({
    workers: 2,
    idleTrimMs: 20,
    createWorker: () => {
      started += 1
      const worker = new LocalWorker(counts)
      worker.terminate = () => { stopped += 1 }
      return worker
    },
  })
  const src = noise(8, 8, 1)
  await client.run('look', { src, look: 'warm', intensity: 100 }, { transfer: false })
  await new Promise((resolve) => setTimeout(resolve, 80))
  assert.deepEqual([started, stopped], [1, 1])
  same(await client.run('look', { src, look: 'warm', intensity: 100 }, { transfer: false }), applyLook(src, 'warm', 100), 'after a restart')
  client.dispose()
})
