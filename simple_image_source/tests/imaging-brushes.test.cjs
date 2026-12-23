'use strict'
// Brush types (imaging/brushLook, brushTips, brushDynamics, brushPresets, strokePreview): settings are always in
// range, strokes repeat exactly, dynamics do what their name says, and parts of a stroke match each other.
const test = require('node:test')
const assert = require('node:assert/strict')
const path = require('node:path')

const load = (relative) => require(path.join(__dirname, '..', 'src', relative))

const { placeDabs, accumulateDab, dabReach } = load('imaging/brush.ts')
const { BRUSH_TEXTURES, LOOK_RANGES, PLAIN_LOOK, hasColorDynamics, sanitizeLook } = load('imaging/brushLook.ts')
const { PICTURE_TIPS, SHAPE_TIPS, registerTip, stampFor, stampTip, textureMap, tipOutline } = load('imaging/brushTips.ts')
const { finishCoverage, finishesCoverage, strokeLook, symmetryCopies } = load('imaging/brushDynamics.ts')
const { BRUSH_GROUPS, brushForPicture, builtInBrush } = load('imaging/brushPresets.ts')
const { strokePreview } = load('imaging/strokePreview.ts')

const BLACK = { r: 0, g: 0, b: 0 }
const WHITE = { r: 255, g: 255, b: 255 }
const line = (length, steps = 10, ms = 10) => Array.from({ length: steps + 1 }, (_, k) => ({ x: (length * k) / steps, y: 0, pressure: 1, time: k * ms }))
const stroke = (look, samples = line(300), more = {}) => {
  const plan = strokeLook({ ...PLAIN_LOOK, ...look }, { size: 20, hardness: 1, flow: 1, pressureSize: false, pressureFlow: false, seed: 7, ...more })
  return { plan, dabs: placeDabs(samples, plan.tip, more.spacing ?? 0.5, 0, {}, plan.dynamics) }
}

test('stored brush settings are always usable', () => {
  assert.deepEqual(sanitizeLook(null), PLAIN_LOOK)
  assert.deepEqual(sanitizeLook('x'), PLAIN_LOOK)
  const wild = sanitizeLook({ tip: 5, angle: 1e9, roundness: 0, count: NaN, scatter: -4, sizeBy: 'magic', texture: 'lava', fade: Infinity, wetEdges: 'yes' })
  for (const [field, range] of Object.entries(LOOK_RANGES)) assert.ok(wild[field] >= range[0] && wild[field] <= range[1], `${field} is ${wild[field]}`)
  assert.equal(wild.sizeBy, 'none')
  assert.equal(wild.texture, 'none')
  assert.equal(typeof wild.tip, 'string')
  assert.equal(wild.wetEdges, false)
  for (const { brushes } of BRUSH_GROUPS) for (const { id, recipe } of brushes) assert.deepEqual(sanitizeLook(recipe.look), recipe.look, id)
})

test('every built-in brush has its own id and name, a tip that exists, and paints', () => {
  const all = BRUSH_GROUPS.flatMap((group) => group.brushes)
  assert.equal(new Set(all.map((brush) => brush.id)).size, all.length)
  assert.equal(new Set(all.map((brush) => brush.name)).size, all.length)
  for (const { id, recipe } of all) {
    assert.equal(builtInBrush(id).recipe, recipe)
    assert.ok(SHAPE_TIPS.includes(recipe.look.tip) || PICTURE_TIPS.includes(recipe.look.tip), id)
    const picture = strokePreview(recipe, { width: 120, height: 40, color: BLACK, background: WHITE })
    assert.equal(picture.data.length, 120 * 40 * 4)
    assert.ok(picture.data.some((value, k) => k % 4 === 3 && value > 40), `${id} paints`)
    assert.deepEqual(strokePreview(recipe, { width: 120, height: 40, color: BLACK, background: WHITE }).data, picture.data, `${id} repeats`)
  }
  assert.equal(builtInBrush('nope'), null)
})

test('built-in brushes fit the picture', () => {
  const { recipe } = builtInBrush('chalk')
  assert.equal(brushForPicture(recipe, 1600, 900).size, recipe.size)
  assert.ok(brushForPicture(recipe, 6400, 3000).size > recipe.size * 3)
  assert.ok(brushForPicture(recipe, 200, 100).size < recipe.size)
  assert.ok(brushForPicture(recipe, 1, 1).size >= 1)
})

test('picture tips: every one is drawn, has an outline and can be registered and removed', () => {
  for (const id of PICTURE_TIPS) {
    const tip = stampTip(id)
    for (const frame of tip.frames) {
      assert.equal(frame.alpha.length, frame.width * frame.height)
      assert.ok(frame.alpha.some((value) => value > 100), id)
    }
    assert.ok(tipOutline(tip).length > 0, id)
  }
  const faint = { frames: [{ width: 200, height: 200, alpha: new Uint8Array(40000).map((_, i) => (i % 200 === 100 ? 30 : 0)), rgb: null }], pick: 'random' }
  assert.ok(tipOutline(faint).length > 0, 'a thin, faint tip has an outline')
  assert.equal(stampTip('round'), null)
  const tip = { frames: [{ width: 2, height: 2, alpha: new Uint8Array(4).fill(255), rgb: null }], pick: 'random' }
  registerTip('custom:test', tip)
  assert.equal(stampTip('custom:test'), tip)
  registerTip('custom:test', null)
  assert.equal(stampTip('custom:test'), null)
})

test('a stamp covers what its picture covers, at any size, and never outside its reach', () => {
  const tip = { frames: [{ width: 32, height: 32, alpha: new Uint8Array(1024).fill(255), rgb: null }], pick: 'random' }
  for (const diameter of [6, 20, 32, 90]) {
    const size = 160
    const coverage = new Float32Array(size * size)
    const dab = { x: 80, y: 80, diameter, flow: 1 }
    const plain = { diameter, hardness: 1, roundness: 1, angle: 0 }
    accumulateDab(coverage, size, size, 0, 0, dab, plain, { stamp: stampFor(tip, dab, { angle: 0, roundness: 1 }) })
    const area = coverage.reduce((a, b) => a + b, 0)
    assert.ok(Math.abs(area - diameter * diameter) < 0.12 * diameter * diameter + 6, `${diameter}: ${area}`)
    const reach = dabReach(plain, dab) * Math.SQRT2 + 2
    for (let i = 0; i < coverage.length; i += 1) if (coverage[i] > 0) assert.ok(Math.hypot((i % size) - 80, Math.floor(i / size) - 80) <= reach + 1)
  }
})

test('fade and speed change size and opacity along the stroke', () => {
  const faded = stroke({ sizeBy: 'fade', minSize: 0.2, fade: 200 }).dabs
  assert.ok(faded[0].diameter > 19 && faded.at(-1).diameter < 4.1)
  for (let k = 1; k < faded.length; k += 1) assert.ok(faded[k].diameter <= faded[k - 1].diameter + 1e-9)
  const vanishing = stroke({ opacityBy: 'fade', fade: 100 }).dabs
  assert.ok(vanishing.at(-1).x < 101, 'paint runs out')
  const slow = stroke({ sizeBy: 'speed', minSize: 0.1 }, line(300, 30, 200)).dabs
  const fast = stroke({ sizeBy: 'speed', minSize: 0.1 }, line(300, 30, 2)).dabs
  assert.ok(fast.at(-1).diameter < slow.at(-1).diameter / 2)
  // Speed is felt on screen: zoomed out, the same pointer movement covers more of the picture.
  assert.ok(stroke({ sizeBy: 'speed', minSize: 0.1 }, line(300, 30, 20), { zoom: 0.1 }).dabs.at(-1).diameter > stroke({ sizeBy: 'speed', minSize: 0.1 }, line(300, 30, 20)).dabs.at(-1).diameter)
})

test('jitter and scatter stay within their limits and repeat with the same seed', () => {
  const look = { sizeJitter: 0.5, minSize: 0.3, scatter: 1, count: 3, angleJitter: 0.25, opacityJitter: 0.4 }
  const { dabs } = stroke(look)
  assert.deepEqual(stroke(look).dabs, dabs)
  assert.notDeepEqual(stroke(look, line(300), { seed: 8 }).dabs, dabs)
  assert.equal(dabs.length % 3, 0)
  for (const dab of dabs) {
    assert.ok(dab.diameter >= 6 - 1e-9 && dab.diameter <= 20)
    assert.ok(Math.abs(dab.y) <= 20 + 1e-9)
    assert.ok(Math.abs(dab.angle) <= 45 + 1e-9)
    assert.ok(dab.strength >= 0.6 - 1e-9 && dab.strength <= 1)
  }
})

test('a brush that turns with the stroke waits for its direction', () => {
  const carry = {}
  const { plan } = stroke({ followDirection: true })
  assert.equal(placeDabs([{ x: 0, y: 0, pressure: 1, time: 0 }], plan.tip, 0.5, 0, carry, plan.dynamics).length, 0)
  const dabs = placeDabs([{ x: 0, y: 40, pressure: 1, time: 10 }], plan.tip, 0.5, 0, carry, plan.dynamics)
  assert.ok(dabs.length > 1)
  assert.deepEqual([dabs[0].x, dabs[0].y], [0, 0], 'the first mark is not lost')
  for (const dab of dabs) assert.ok(Math.abs(dab.angle + 90) < 1e-6, 'down is a quarter turn clockwise')
})

test('symmetry: copies mirror and turn around the middle', () => {
  assert.equal(symmetryCopies('none', 6).length, 1)
  assert.equal(symmetryCopies('both', 6).length, 4)
  assert.equal(symmetryCopies('radial', 5).length, 5)
  assert.equal(symmetryCopies('mandala', 5).length, 10)
  assert.equal(symmetryCopies('radial', 1e9).length, 32)
  const center = { x: 100, y: 50 }
  const at = [{ x: 90, y: 30, pressure: 1, time: 0 }]
  const places = (mode, segments = 4) => stroke({}, at, { symmetry: { mode, segments, center } }).dabs.map(({ x, y }) => [Math.round(x), Math.round(y)])
  assert.deepEqual(places('vertical'), [[90, 30], [110, 30]])
  assert.deepEqual(places('horizontal'), [[90, 30], [90, 70]])
  assert.deepEqual(places('both').sort(), [[110, 30], [110, 70], [90, 30], [90, 70]])
  for (const [x, y] of places('radial', 8)) assert.ok(Math.abs(Math.hypot(x - 100, y - 50) - Math.hypot(10, 20)) < 1)
})

test('colour dynamics: only with a colour, within range, and never all black', () => {
  assert.equal(hasColorDynamics(PLAIN_LOOK), false)
  assert.equal(stroke({ hueJitter: 1 }).plan.colored, false, 'an eraser has no colour')
  const { plan, dabs } = stroke({ hueJitter: 1 }, line(300), { foreground: BLACK, background: WHITE })
  assert.equal(plan.colored, true)
  for (const { color } of dabs) for (const value of [color.r, color.g, color.b]) assert.ok(value >= 0 && value <= 255)
  assert.ok(dabs.every(({ color }) => Math.max(color.r, color.g, color.b) > 150))
  const mixed = stroke({ colorJitter: 1 }, line(300), { foreground: BLACK, background: WHITE }).dabs
  assert.ok(mixed.some(({ color }) => color.r < 90) && mixed.some(({ color }) => color.r > 160))
})

test('paper and wet edges: a stroke finished in parts matches one finished at once', () => {
  const size = 96
  const make = (x, y, width, height) => {
    const out = new Float32Array(width * height)
    for (let j = 0; j < height; j += 1) for (let i = 0; i < width; i += 1) out[j * width + i] = Math.max(0, 1 - Math.hypot(i + x - 48, j + y - 48) / 40)
    return out
  }
  for (const texture of BRUSH_TEXTURES) {
    assert.equal(textureMap(texture) === null, texture === 'none')
    const look = { ...PLAIN_LOOK, texture, textureDepth: 0.8, wetEdges: true }
    assert.equal(finishesCoverage(look), true)
    const whole = make(0, 0, size, size)
    finishCoverage(whole, { x: 0, y: 0, width: size, height: size }, look)
    for (const value of whole) assert.ok(value >= 0 && value <= 1)
    const part = make(31, 17, 40, 50)
    finishCoverage(part, { x: 31, y: 17, width: 40, height: 50 }, look)
    for (let j = 0; j < 50; j += 1) for (let i = 0; i < 40; i += 1) assert.equal(part[j * 40 + i], whole[(j + 17) * size + i + 31])
  }
  assert.equal(finishesCoverage(PLAIN_LOOK), false)
})

test('a pencil has only full and empty pixels', () => {
  const coverage = new Float32Array(400)
  for (const { x, y, diameter, flow } of [{ x: 10.3, y: 9.6, diameter: 7, flow: 1 }]) accumulateDab(coverage, 20, 20, 0, 0, { x, y, diameter, flow }, { diameter: 7, hardness: 1, roundness: 1, angle: 0, aliased: true })
  assert.ok(coverage.some((value) => value === 1))
  assert.ok(coverage.every((value) => value === 0 || value === 1))
})
