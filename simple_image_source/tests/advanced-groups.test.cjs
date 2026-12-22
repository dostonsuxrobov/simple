'use strict'
// Layer groups (src/advanced/groups.ts and everything that treats a group as one thing).
//   Part 1, compositing: a group that is not pass through equals one layer holding its flattened contents, a plain
//   pass-through group changes nothing, one with opacity or a mask fades its whole effect; clipping and
//   adjustment layers inside; tiles and pyramid levels agree with the whole picture.
//   Part 2, commands and tools: group, ungroup, nest, arrange, move, transform, duplicate, delete, merge:
//   one history step each, exact undo.
const test = require('node:test')
const assert = require('node:assert/strict')
const crypto = require('node:crypto')
const path = require('node:path')

const root = path.join(__dirname, '..')

function load(relative) {
  if (!(process.features && process.features.typescript)) throw new Error('These tests import .ts sources: use a Node with built-in type stripping.')
  return require(path.join(root, 'src', relative))
}

const groups = load('advanced/groups.ts')
const documentModule = load('advanced/document.ts')
const tiles = load('advanced/tiles.ts')
const composite = load('advanced/composite.ts')
const commands = load('advanced/commands.ts')
const editorState = load('advanced/editorState.ts')
const shared = load('advanced/tools/shared.ts')
const tools = load('advanced/tools/index.ts')
const workerOps = load('shared/worker-ops/index.ts')
const workerClient = load('shared/workerClient.ts')

const W = 300
const H = 40

function buffer(width, height, at) {
  const data = new Uint8ClampedArray(width * height * 4)
  for (let y = 0; y < height; y += 1) for (let x = 0; x < width; x += 1) data.set(at(x, y), (y * width + x) * 4)
  return { width, height, data }
}
const solid = (width, height, color) => buffer(width, height, () => color)
/** Different everywhere, with every alpha. */
const noise = (width, height, seed) => buffer(width, height, (x, y) => {
  const n = Math.imul(x * 73856093 ^ y * 19349663 ^ seed * 83492791, 2654435761) >>> 0
  return [n & 255, (n >>> 8) & 255, (n >>> 16) & 255, (n >>> 24) & 255]
})
const raster = (name, pixels, init = {}) => documentModule.createRasterLayer({ name, surface: tiles.surfaceFromBuffer(pixels), ...init })
const group = (name, init) => documentModule.createGroupLayer(name, init)
const inside = (parent, ...layers) => [...layers.map((layer) => (layer.parentId ? layer : { ...layer, parentId: parent.id })), parent]
const maskOf = (width, height, at) => {
  const data = new Uint8Array(width * height)
  for (let i = 0; i < data.length; i += 1) data[i] = at(i % width, Math.floor(i / width))
  return documentModule.createLayerMask({ surface: tiles.maskFromBuffer({ width, height, data }, 255, 0, 0) })
}
const doc = (...layers) => ({ width: W, height: H, layers })
const flat = (d) => composite.flattenDocument(d)
const same = (a, b, message, tolerance = 0) => {
  let worst = 0
  // Colour under (nearly) no alpha does not show.
  for (let p = 0; p < a.data.length; p += 4) {
    worst = Math.max(worst, Math.abs(a.data[p + 3] - b.data[p + 3]))
    for (let c = 0; c < 3; c += 1) worst = Math.max(worst, Math.abs(a.data[p + c] * a.data[p + 3] - b.data[p + c] * b.data[p + 3]) / 255)
  }
  assert.ok(worst <= tolerance, `${message}: off by ${worst}`)
}

const base = () => raster('Base', noise(W, H, 1))
const pieces = () => [
  raster('One', noise(200, 30, 2), { offsetX: 20, offsetY: 4 }),
  raster('Two', noise(120, 20, 3), { offsetX: 150, offsetY: 10, blendMode: 'multiply', opacity: 0.7 }),
  raster('Three', noise(260, 36, 4), { offsetX: -10, offsetY: 2, blendMode: 'screen', clipped: true }),
]
const INVERT = { type: 'invert' }

test('a group that is not pass through is one layer: opacity, blend mode, mask', () => {
  for (const [blendMode, opacity, masked] of [['normal', 1, false], ['normal', 0.4, true], ['multiply', 1, false], ['luminosity', 0.6, true], ['difference', 0.8, false]]) {
    const mask = masked ? maskOf(W, H, (x) => x % 256) : null
    const contents = pieces()
    const merged = raster('Merged', flat(doc(...contents)))
    const set = group('Set', { passThrough: false, blendMode, opacity, mask })
    same(flat(doc(base(), ...inside(set, ...contents))), flat(doc(base(), { ...merged, blendMode, opacity, mask })), `${blendMode} ${opacity}`)
  }
})

test('adjustments stay inside a group that is not pass through, and reach below one that is', () => {
  const invert = documentModule.createAdjustmentLayer('Invert', INVERT)
  const one = raster('One', solid(100, H, [10, 20, 30, 255]))
  const floor = raster('Floor', solid(W, H, [200, 150, 100, 255]))
  const isolated = flat(doc(floor, ...inside(group('Set', { passThrough: false }), one, invert)))
  const open = flat(doc(floor, ...inside(group('Set'), one, invert)))
  const at = (pixels, x) => Array.from(pixels.data.subarray(x * 4, x * 4 + 4))
  assert.deepEqual([at(isolated, 50), at(isolated, 200)], [[245, 235, 225, 255], [200, 150, 100, 255]])
  assert.deepEqual([at(open, 50), at(open, 200)], [[245, 235, 225, 255], [55, 105, 155, 255]])
})

test('a plain pass-through group changes nothing; opacity and a mask fade all of it', () => {
  const invert = documentModule.createAdjustmentLayer('Invert', INVERT)
  const contents = [...pieces(), invert]
  const ungrouped = flat(doc(base(), ...contents))
  same(flat(doc(base(), ...inside(group('Set'), ...contents))), ungrouped, 'plain')
  same(flat(doc(base(), ...inside(group('Outer'), ...inside(group('Inner'), ...contents.slice(0, 3)), invert))), ungrouped, 'nested')
  const before = flat(doc(base()))
  const mix = (amount) => buffer(W, H, (x, y) => {
    const p = (y * W + x) * 4
    const t = amount(x)
    const alpha = before.data[p + 3] * (1 - t) + ungrouped.data[p + 3] * t
    const channel = (c) => (alpha ? (before.data[p + c] * before.data[p + 3] * (1 - t) + ungrouped.data[p + c] * ungrouped.data[p + 3] * t) / alpha : 0)
    return [channel(0), channel(1), channel(2), alpha]
  })
  same(flat(doc(base(), ...inside(group('Set', { opacity: 0.5 }), ...contents))), mix(() => 0.5), 'half', 1.5)
  same(flat(doc(base(), ...inside(group('Set', { mask: maskOf(W, H, (x) => x % 256) }), ...contents))), mix((x) => (x % 256) / 255), 'mask', 1.5)
  same(flat(doc(base(), ...inside(group('Set', { opacity: 0 }), ...contents))), before, 'nothing', 1)
  same(flat(doc(base(), ...inside(group('Set', { visible: false }), ...contents))), before, 'hidden')
})

test('clipping: onto a group, of a group, and never out of one', () => {
  const contents = pieces()
  const merged = raster('Merged', flat(doc(...contents)))
  const top = raster('Top', noise(W, H, 7), { clipped: true })
  same(flat(doc(base(), ...inside(group('Set'), ...contents), top)), flat(doc(base(), merged, top)), 'a layer clipped to a group')
  same(flat(doc(base(), ...inside(group('Set', { clipped: true, opacity: 0.5 }), ...contents))), flat(doc(base(), { ...merged, clipped: true, opacity: 0.5 })), 'a clipped group')
  // The lowest layer of a group has nothing to be clipped to.
  const lonely = raster('Lonely', noise(W, H, 8), { clipped: true })
  same(flat(doc(base(), ...inside(group('Set', { passThrough: false }), lonely))), flat(doc(base(), { ...lonely, clipped: false })), 'lowest in a group')
})

test('tiles and pyramid levels of grouped documents match the whole picture', () => {
  const contents = [...pieces(), documentModule.createAdjustmentLayer('Invert', INVERT)]
  const grouped = doc(base(), ...inside(group('Outer', { opacity: 0.6, mask: maskOf(W, H, (x, y) => (x * 3 + y) % 256) }), ...inside(group('Inner', { passThrough: false, blendMode: 'overlay' }), ...contents), raster('Last', noise(90, 30, 9), { offsetX: 200 })))
  const whole = flat(grouped)
  for (const rect of [{ x: 0, y: 0, width: 37, height: 11 }, { x: 250, y: 5, width: 50, height: 35 }, { x: 120, y: 17, width: 1, height: 1 }]) {
    const part = composite.compositeRect(grouped, rect)
    const expected = buffer(rect.width, rect.height, (x, y) => whole.data.subarray(((y + rect.y) * W + x + rect.x) * 4, ((y + rect.y) * W + x + rect.x) * 4 + 4))
    assert.deepEqual(Buffer.from(part.data), Buffer.from(expected.data))
  }
  const small = composite.compositeRect(grouped, { x: 0, y: 0, width: W / 4, height: H / 4 }, { level: 2 })
  assert.ok(small.data.some((value) => value > 0))
})

test('groups.ts: places for a drop, moving blocks, and what a valid order is', () => {
  const [a, b, c] = ['a', 'b', 'c'].map((name) => raster(name, solid(2, 2, [1, 1, 1, 255])))
  const inner = group('inner')
  const outer = group('outer')
  const list = [raster('low', solid(2, 2, [0, 0, 0, 255])), ...inside(outer, a, ...inside(inner, b)), c]
  const placed = list.map((layer) => (layer.id === inner.id ? { ...layer, parentId: outer.id } : layer))
  const names = (layers) => layers.map((layer) => `${'  '.repeat(groups.depthOf(layers, layer))}${layer.name}`)
  assert.deepEqual(names(placed), ['low', '  a', '    b', '  inner', 'outer', 'c'])
  assert.equal(groups.groupProblem(placed), null)
  assert.deepEqual(groups.panelRows(placed).map((layer) => layer.name), ['c', 'outer', 'inner', 'b', 'a', 'low'])
  const closed = placed.map((layer) => (layer.id === outer.id ? { ...layer, expanded: false } : layer))
  assert.deepEqual(groups.panelRows(closed).map((layer) => layer.name), ['c', 'outer', 'low'])
  const at = (layers, name, depth) => {
    const place = groups.dropPlace(layers, layers.find((layer) => layer.name === name), depth)
    return [place.index, layers.find((layer) => layer.id === place.parentId)?.name ?? null]
  }
  assert.deepEqual(at(placed, 'outer', 0), [4, 'outer'], 'under an open group: its top')
  assert.deepEqual(at(closed, 'outer', 1), [1, null], 'under a closed group: past it')
  assert.deepEqual(at(placed, 'b', 2), [2, 'inner'])
  assert.deepEqual(at(placed, 'b', 1), [2, 'outer'], 'moved left: out of the inner group')
  assert.deepEqual(at(placed, 'a', 0), [1, null])
  assert.deepEqual(at(placed, 'a', 3), [1, 'outer'])
  assert.deepEqual(names(groups.movedBlocks(placed, [c.id], { index: 2, parentId: inner.id })), ['low', '  a', '    c', '    b', '  inner', 'outer'])
  assert.deepEqual(names(groups.movedBlocks(placed, [inner.id], { index: 6, parentId: null })), ['low', '  a', 'outer', 'c', '  b', 'inner'])
  assert.equal(groups.movedBlocks(placed, [outer.id], { index: 3, parentId: inner.id }), null, 'not into itself')
  assert.ok(groups.groupProblem([placed[1], placed[0], ...placed.slice(2)]), 'members stay together')
})

function makeHarness(layers, active) {
  let counter = 0
  const host = { revision: 0, nextRevision: () => (counter += 1), setRevision(revision) { host.revision = revision }, currentRevision: () => host.revision }
  const store = documentModule.createDocumentStore({ width: W, height: H, ppi: 72, layers, host, baseLabel: 'Open', activeLayerId: active ?? layers[layers.length - 1].id })
  const editor = editorState.createEditorStore('test', { storage: null, initial: { tool: 'move' } })
  editor.updateOptions('move', { snap: false, autoSelect: true })
  const notes = []
  const ctx = {
    store,
    editor,
    view: { getView: () => ({ zoom: 1, offsetX: 0, offsetY: 0 }), getViewportSize: () => ({ width: 640, height: 480, dpr: 1 }), docToScreen: (p) => p, screenToDoc: (p) => p, requestOverlay() {}, zoomAt() {}, panBy() {} },
    compositor: { level: 0, invalidate() {}, setPreview() {}, settle: async () => {}, flatten: async () => composite.flattenDocument(store.getState()), sample: (...args) => composite.sampleDocument(store.getState(), ...args) },
    imaging: workerClient.createImagingClient({ inline: workerOps.HANDLERS }),
    host: { ...host, notify: (message) => notes.push(message), isSuspended: () => false },
    setCursor() {}, setHint() {}, setOverlayElement() {},
  }
  commands.attachCommands(store)
  const h = {
    store, ctx, editor, notes, host,
    run: (id) => commands.runCommandAsync(id, ctx),
    find: (name) => store.getState().layers.find((layer) => layer.name === name),
    active: () => store.getState().layers.find((layer) => layer.id === store.getState().activeLayerId)?.name,
    choose: (...names) => {
      const ids = names.map((name) => h.find(name).id)
      editor.update({ chosenLayers: ids })
      store.transact('Select Layer', 'layer', (tx) => tx.setActiveLayer(ids[ids.length - 1]), { affectsOutput: false })
    },
    tree: () => store.getState().layers.map((layer) => `${'  '.repeat(groups.depthOf(store.getState().layers, layer))}${layer.name}`),
    labels: () => store.history.getState().entries.slice(1).map((entry) => entry.label),
    hash: () => crypto.createHash('sha1').update(composite.flattenDocument(store.getState()).data).digest('hex'),
    at: (x, y) => Array.from(composite.compositeRect(store.getState(), { x, y, width: 1, height: 1 }).data),
  }
  return h
}

/** Runs one action and checks that it is one step whose undo and redo are exact. */
async function step(h, action, label) {
  const before = { tree: h.tree(), hash: h.hash(), steps: h.labels().length }
  await action()
  assert.equal(h.labels().length, before.steps + 1, `one step: ${h.labels().join(', ')}`)
  if (label) assert.equal(h.labels().at(-1), label)
  const after = { tree: h.tree(), hash: h.hash() }
  h.store.history.undo()
  assert.deepEqual([h.tree(), h.hash()], [before.tree, before.hash], 'undo')
  h.store.history.redo()
  assert.deepEqual([h.tree(), h.hash()], [after.tree, after.hash], 'redo')
}

const stack = () => {
  const background = documentModule.createRasterLayer({ name: 'Background', isBackground: true, surface: tiles.surfaceFromBuffer(solid(W, H, [250, 250, 250, 255])) })
  return [
    background,
    raster('A', solid(20, 20, [255, 0, 0, 255]), { offsetX: 10, offsetY: 5 }),
    raster('B', solid(20, 20, [0, 255, 0, 255]), { offsetX: 50, offsetY: 5 }),
    raster('C', solid(20, 20, [0, 0, 255, 255]), { offsetX: 100, offsetY: 5 }),
  ]
}

test('group, nest, ungroup: one step each, the picture stays', async () => {
  const h = makeHarness(stack())
  const picture = h.hash()
  h.choose('A', 'C')
  await step(h, () => h.run('layer.group'), 'Group Layers')
  assert.deepEqual(h.tree(), ['Background', 'B', '  A', '  C', 'Group 1'])
  assert.equal(h.active(), 'Group 1')
  h.choose('B', 'Group 1')
  await step(h, () => h.run('layer.group'))
  assert.deepEqual(h.tree(), ['Background', '  B', '    A', '    C', '  Group 1', 'Group 2'])
  assert.equal(h.hash(), picture)
  h.choose('Group 1')
  await step(h, () => h.run('layer.ungroup'))
  assert.deepEqual(h.tree(), ['Background', '  B', '  A', '  C', 'Group 2'])
  assert.equal(h.hash(), picture)
  // The Background never goes into a group.
  h.choose('Background')
  const steps = h.labels().length
  await h.run('layer.group')
  assert.deepEqual([h.labels().length, h.tree()[0]], [steps, 'Background'])
})

test('duplicate, delete, move, lock and hide act on the whole group', async () => {
  const h = makeHarness(stack())
  h.choose('A', 'B')
  await h.run('layer.group')
  await step(h, () => h.run('layer.duplicate'), 'Duplicate Group')
  assert.deepEqual(h.tree().map((name) => name.trim().length > 0 && name.search(/\S/) / 2), [0, 1, 1, 0, 1, 1, 0, 0])
  await step(h, () => h.run('layer.delete'), 'Delete Group')
  assert.deepEqual(h.tree(), ['Background', '  A', '  B', 'Group 1', 'C'])
  h.choose('Group 1')
  const move = tools.TOOL_FACTORIES.move()
  move.activate(h.ctx)
  let time = 0
  const pe = (x, y, extra = {}) => ({ doc: { x, y }, screen: { x, y }, pressure: 1, button: 0, buttons: 1, shift: false, alt: false, ctrl: false, pointerType: 'mouse', time: (time += 16), coalesced: [], ...extra })
  const drag = (from, to) => {
    move.pointerDown(pe(from.x, from.y))
    move.pointerMove(pe((from.x + to.x) / 2, (from.y + to.y) / 2))
    move.pointerMove(pe(to.x, to.y))
    move.pointerUp(pe(to.x, to.y, { buttons: 0 }))
  }
  await step(h, () => drag({ x: 15, y: 10 }, { x: 175, y: 15 }), 'Move')
  assert.deepEqual([h.find('A').offsetX, h.find('B').offsetX, h.find('A').offsetY, h.find('C').offsetX], [170, 210, 10, 100])
  assert.deepEqual([h.at(180, 20), h.at(15, 10)], [[255, 0, 0, 255], [250, 250, 250, 255]])
  await step(h, () => h.store.transact('Lock', 'layer', (tx) => tx.updateLayer(h.find('Group 1').id, { locks: { pixels: false, position: true, transparency: false } })))
  const steps = h.labels().length
  drag({ x: 180, y: 20 }, { x: 20, y: 20 })
  assert.equal(h.labels().length, steps, 'a locked group does not move')
  assert.equal(shared.topmostLayerAt(h.store.getState(), { x: 180, y: 20 })?.name, 'A')
  await step(h, () => h.store.transact('Hide', 'layer', (tx) => tx.updateLayer(h.find('Group 1').id, { visible: false })))
  assert.notEqual(shared.topmostLayerAt(h.store.getState(), { x: 180, y: 20 })?.name, 'A', 'hidden with its group')
  assert.deepEqual(h.at(180, 20), [250, 250, 250, 255])
})

test('arranging: raise and lower step through groups, drags are one step, bad orders are refused', async () => {
  const h = makeHarness(stack())
  h.choose('A', 'B')
  await h.run('layer.group')
  await step(h, () => h.store.transact('Layer Order', 'layer', (tx) => {
    const { layers } = tx.state
    tx.arrangeLayers(groups.movedBlocks(layers, [h.find('C').id], { index: 2, parentId: h.find('Group 1').id }))
  }))
  assert.deepEqual(h.tree(), ['Background', '  A', '  C', '  B', 'Group 1'])
  const before = h.tree()
  assert.throws(() => h.store.transact('Bad', 'layer', (tx) => tx.arrangeLayers([...tx.state.layers].reverse())))
  assert.deepEqual(h.tree(), before)
  h.choose('C')
  await step(h, () => h.run('layer.raise'))
  assert.deepEqual(h.tree(), ['Background', '  A', '  B', '  C', 'Group 1'])
  await h.run('layer.raise')
  await h.run('layer.to-back')
  assert.equal(groups.groupProblem(h.store.getState().layers), null)
  assert.equal(h.tree()[0], 'Background')
})

test('merging a group keeps its look; flattening and merging visible take groups along', async () => {
  const make = async () => {
    const h = makeHarness(stack())
    h.choose('A', 'B')
    await h.run('layer.group')
    h.store.transact('Set', 'layer', (tx) => tx.updateLayer(h.find('Group 1').id, { passThrough: false, blendMode: 'multiply', opacity: 0.5 }))
    return h
  }
  let h = await make()
  const picture = h.hash()
  await step(h, () => h.run('layer.merge-down'), 'Merge Group')
  assert.equal(h.hash(), picture)
  assert.deepEqual(h.tree(), ['Background', 'Group 1', 'C'])
  assert.equal(h.find('Group 1').kind, 'raster')
  h = await make()
  await step(h, () => h.run('layer.flatten'))
  assert.deepEqual([h.hash(), h.store.getState().layers.length], [picture, 1])
  h = await make()
  await step(h, () => h.run('layer.merge-visible'))
  assert.deepEqual([h.hash(), h.store.getState().layers.length], [picture, 1])
})

test('free transform scales a whole group in one step', async () => {
  const h = makeHarness(stack())
  h.choose('A', 'B')
  await h.run('layer.group')
  const ft = tools.createFreeTransform()
  ft.activate(h.ctx)
  assert.equal(ft.hasSession(), true)
  const idle = async () => {
    if (ft.whenIdle) await ft.whenIdle()
    await new Promise((resolve) => setTimeout(resolve, 0))
    if (ft.whenIdle) await ft.whenIdle()
  }
  await step(h, async () => {
    // Twice the size about the middle of what the group holds (10..70, 5..25).
    ft.setInfo({ width: 120, height: 40 })
    ft.commitSession()
    await idle()
  }, 'Free Transform')
  const { layers } = h.store.getState()
  // Resampling leaves a faint fringe of a pixel or two.
  const near = (rect, expected) => ['x', 'y', 'width', 'height'].forEach((side) => assert.ok(Math.abs(rect[side] - expected[side]) <= 4, `${side} ${rect[side]}`))
  near(groups.treeBounds(layers, h.find('Group 1')), { x: -20, y: -5, width: 120, height: 40 })
  near(groups.treeBounds(layers, h.find('B')), { x: 60, y: -5, width: 40, height: 40 })
  assert.deepEqual([h.at(5, 15), h.at(40, 15), h.at(80, 15)], [[255, 0, 0, 255], [250, 250, 250, 255], [0, 255, 0, 255]])
})

test('any sequence of group commands keeps a valid order, and undoing all of it brings everything back', async () => {
  const h = makeHarness(stack())
  const first = { tree: h.tree(), hash: h.hash() }
  let seed = 7
  const random = (n) => { seed = (Math.imul(seed, 1103515245) + 12345) >>> 0; return (seed >>> 8) % n }
  const ids = ['layer.group', 'layer.group', 'layer.new-group', 'layer.ungroup', 'layer.duplicate', 'layer.delete', 'layer.raise', 'layer.lower', 'layer.to-front', 'layer.to-back', 'layer.merge-down', 'layer.toggle-clipping', 'layer.new', 'layer.via-copy', 'arrange', 'arrange', 'hide']
  let ran = 0
  for (let round = 0; round < 45; round += 1) {
    const { layers } = h.store.getState()
    const picked = Array.from({ length: 1 + random(3) }, () => layers[random(layers.length)].id)
    h.editor.update({ chosenLayers: picked })
    h.store.transact('Select Layer', 'layer', (tx) => tx.setActiveLayer(picked[picked.length - 1]), { affectsOutput: false })
    const id = ids[random(ids.length)]
    const steps = h.labels().length
    const undoable = h.hash()
    if (id === 'arrange') {
      const place = groups.dropPlace(layers, layers[random(layers.length)], random(4))
      const next = groups.movedBlocks(layers, picked.filter((entry) => entry !== layers[0].id || !layers[0].isBackground), place)
      if (next) h.store.transact('Layer Order', 'layer', (tx) => tx.arrangeLayers(next))
    } else if (id === 'hide') {
      h.store.transact('Hide', 'layer', (tx) => tx.updateLayer(picked[0], { visible: random(3) > 0 }))
    } else if (h.store.getState().layers.length < 60) {
      await h.run(id)
    }
    assert.equal(groups.groupProblem(h.store.getState().layers), null, id)
    assert.ok(h.labels().length <= steps + 1, `${id} is one step`)
    if (h.labels().length > steps) {
      ran += 1
      const now = h.hash()
      h.store.history.undo()
      assert.equal(h.hash(), undoable, `undo ${id}`)
      h.store.history.redo()
      assert.equal(h.hash(), now, `redo ${id}`)
    }
  }
  assert.ok(ran > 20, `${ran} steps`)
  h.store.history.jumpTo(0)
  assert.deepEqual({ tree: h.tree(), hash: h.hash() }, first)
})
