'use strict'
// The brush library (advanced/brushLibrary.ts) and the pointer helpers of the brush tool, without a database.
const test = require('node:test')
const assert = require('node:assert/strict')
const path = require('node:path')

const load = (relative) => require(path.join(__dirname, '..', 'src', relative))

const library = load('advanced/brushLibrary.ts')
const { createEditorStore } = load('advanced/editorState.ts')
const { pullString, snapLine } = load('advanced/tools/brush.ts')
const { stampTip } = load('imaging/brushTips.ts')
const { builtInBrush } = load('imaging/brushPresets.ts')

const picture = (width, height, paint) => {
  const data = new Uint8ClampedArray(width * height * 4)
  for (let i = 0; i < width * height; i += 1) data.set(paint(i % width, Math.floor(i / width)), i * 4)
  return { width, height, data }
}

test('choosing a brush keeps colour, opacity and mode, and remembers each brush\'s size', () => {
  const editor = createEditorStore('b', { storage: null })
  editor.updateOptions('brush', { opacity: 0.5, blendMode: 'multiply', symmetry: 'vertical' })
  const doc = { width: 1600, height: 900 }
  assert.equal(library.chooseBrush(editor, 'brush', 'chalk', doc), true)
  let brush = editor.getState().options.brush
  assert.deepEqual([brush.look.tip, brush.opacity, brush.blendMode, brush.symmetry], ['chalk', 0.5, 'multiply', 'vertical'])
  assert.notEqual(editor.getState().options.eraser.look.tip, 'chalk')
  editor.updateOptions('brush', { size: 123 })
  library.chooseBrush(editor, 'brush', 'sponge', doc)
  library.chooseBrush(editor, 'brush', 'chalk', doc)
  brush = editor.getState().options.brush
  assert.equal(brush.size, 123)
  assert.equal(library.chooseBrush(editor, 'brush', 'gone', doc), false)
  assert.equal(library.brushToolKey('clone-stamp'), 'clone')
  assert.equal(library.brushToolKey('move'), null)
})

test('own brushes: added, renamed, updated, deleted; they work without a database', async () => {
  library.resetBrushLibrary()
  let calls = 0
  const off = library.subscribeBrushes(() => { calls += 1 })
  const made = library.brushFromPixels(picture(20, 10, (x) => (x >= 5 && x < 15 ? [0, 0, 0, 255] : [255, 255, 255, 255])), 'Bar', false)
  const { added, kept } = await library.addBrushes([made])
  assert.equal(kept, false, 'says that it could not be stored')
  const [bar] = added
  assert.deepEqual([bar.recipe.look.preset, bar.recipe.size], [bar.id, 10])
  assert.equal(stampTip(bar.recipe.look.tip), bar.tip)
  assert.equal(library.allBrushes()[0].id, bar.id)
  await library.updateBrush(bar.id, { name: '  Beam ' })
  assert.equal(library.brushName(bar.id), 'Beam')
  await library.updateBrush(bar.id, { recipe: { ...bar.recipe, size: 77 } })
  assert.equal(library.brushLibrary().brushes[0].recipe.size, 77)
  await library.deleteBrush(bar.id)
  assert.equal(library.brushLibrary().brushes.length, 0)
  assert.equal(stampTip(bar.recipe.look.tip), null)
  assert.ok(calls >= 4)
  off()
  assert.equal(library.brushName('chalk'), builtInBrush('chalk').name)
})

test('a brush from a picture: dark paints, white does not, the edges are trimmed', () => {
  const source = picture(8, 8, (x, y) => (x === 3 && y >= 2 && y < 6 ? [0, 0, 0, 255] : x === 4 && y === 2 ? [128, 128, 128, 255] : [254, 254, 254, 255]))
  const tip = library.tipFromPixels(source, false)
  assert.deepEqual([tip.width, tip.height, tip.rgb], [2, 4, null])
  assert.deepEqual([...tip.alpha], [255, 127, 255, 0, 255, 0, 255, 0])
  const color = library.tipFromPixels(picture(2, 1, (x) => (x ? [9, 8, 7, 100] : [0, 0, 0, 0])), true)
  assert.deepEqual([color.width, [...color.alpha], [...color.rgb]], [1, [100], [9, 8, 7]])
  assert.equal(library.tipFromPixels(picture(4, 4, () => [255, 255, 255, 255]), false), null)
})

test('pulled string and 15 degree lines', () => {
  const at = (x, y) => ({ x, y, pressure: 1, time: 0 })
  assert.deepEqual(pullString([at(5, 0), at(9, 0)], { x: 0, y: 0 }, 10), [], 'slack')
  assert.deepEqual(pullString([at(30, 0)], { x: 0, y: 0 }, 10).map(({ x, y }) => [x, y]), [[20, 0]])
  const end = snapLine({ x: 10, y: 10 }, { x: 110, y: 14 })
  assert.ok(Math.abs(end.y - 10) < 1e-9 && end.x > 110)
  const diagonal = snapLine({ x: 0, y: 0 }, { x: 100, y: 96 })
  assert.ok(Math.abs(diagonal.x - diagonal.y) < 1e-9)
})
