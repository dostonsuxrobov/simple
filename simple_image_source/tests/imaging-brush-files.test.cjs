'use strict'
// Brush files of GIMP and Photoshop (imaging/brushFiles.ts), built here byte by byte from their formats: every
// supported kind is read, and damaged files are refused without reading past their end.
const test = require('node:test')
const assert = require('node:assert/strict')
const path = require('node:path')

const load = (relative) => require(path.join(__dirname, '..', 'src', relative))

const { MAX_TIP_EDGE, cleanName, fitTip, readBrushFile } = load('imaging/brushFiles.ts')

const u16 = (...values) => { const out = Buffer.alloc(values.length * 2); values.forEach((value, k) => out.writeUInt16BE(value & 0xffff, k * 2)); return out }
const u32 = (...values) => { const out = Buffer.alloc(values.length * 4); values.forEach((value, k) => out.writeUInt32BE(value >>> 0, k * 4)); return out }
const u8 = (...values) => Buffer.from(values)
const join = (...parts) => new Uint8Array(Buffer.concat(parts))
const read = (bytes, name) => readBrushFile(new Uint8Array(bytes), name)

const pixels = Buffer.from([0, 128, 255, 10, 20, 30])
const gbr = ({ version = 2, depth = 1, body = pixels, name = 'Dots', spacing = 40, width = 3, height = 2 } = {}) => {
  const title = Buffer.from(`${name}\0`)
  return version === 1
    ? Buffer.concat([u32(20 + title.length, 1, width, height, depth), title, body])
    : Buffer.concat([u32(28 + title.length, version, width, height, depth), Buffer.from('GIMP'), u32(spacing), title, body])
}

test('GIMP brushes: grey, colour, old and 16-bit float', () => {
  const [one] = read(gbr(), 'a.gbr').brushes
  assert.equal(one.name, 'Dots')
  assert.equal(one.recipe.size, 3)
  assert.equal(one.recipe.spacing, 0.4)
  assert.deepEqual([...one.tip.frames[0].alpha], [...pixels])
  assert.equal(read(gbr({ version: 1 }), 'a.gbr').brushes[0].recipe.spacing, 0.25)
  const [color] = read(gbr({ depth: 4, width: 1, height: 2, body: u8(1, 2, 3, 200, 4, 5, 6, 0) }), 'a.gbr').brushes
  assert.deepEqual([...color.tip.frames[0].alpha], [200, 0])
  assert.deepEqual([...color.tip.frames[0].rgb], [1, 2, 3, 4, 5, 6])
  const [half] = read(gbr({ version: 3, depth: 18, width: 3, height: 1, body: u16(0x3c00, 0x3800, 0) }), 'a.gbr').brushes
  assert.deepEqual([...half.tip.frames[0].alpha], [255, 128, 0])
  assert.equal(read(gbr({ name: '' }), '/x/My brush.gbr').brushes[0].name, 'My brush', 'the file names a brush without a name')
})

test('GIMP image pipes keep their pictures and how they are picked', () => {
  const pipe = (rest) => Buffer.concat([Buffer.from(`Leaves\n2 ${rest}\n`), gbr(), gbr({ body: Buffer.from(pixels).reverse() })])
  const [one] = read(pipe('ncells:2 dim:1 rank0:2 sel0:incremental'), 'l.gih').brushes
  assert.equal(one.name, 'Leaves')
  assert.equal(one.tip.frames.length, 2)
  assert.equal(one.tip.pick, 'order')
  assert.equal(read(pipe('ncells:2 dim:1 rank0:2 sel0:random'), 'l.gih').brushes[0].tip.pick, 'random')
  assert.equal(read(pipe('ncells:2 dim:1 rank0:2 sel0:angular'), 'l.gih').brushes[0].tip.pick, 'direction')
})

test('GIMP parametric brushes become drawn tips', () => {
  const [round] = read(Buffer.from('GIMP-VBR\n1.0\nSoft\n20.0\n15.5\n0.4\n2.0\n30.0\n'), 's.vbr').brushes
  assert.equal(round.tip, null)
  assert.equal(round.recipe.size, 31)
  assert.equal(round.recipe.hardness, 0.4)
  assert.equal(round.recipe.look.roundness, 0.5)
  assert.equal(round.recipe.look.angle, -30)
  const [square] = read(Buffer.from('GIMP-VBR\n1.5\nBox\nsquare\n20\n10\n2\n1.0\n1.0\n0\n'), 's.vbr').brushes
  assert.equal(square.recipe.look.tip, 'square')
  assert.throws(() => read(Buffer.from('GIMP-VBR\n1.0\nSoft\nx\n'), 's.vbr'), /damaged/)
})

const bounds = (width, height) => u32(5, 5, 5 + height, 5 + width)
const raw = Buffer.concat([bounds(3, 2), u16(8), u8(0), pixels])
const packed = Buffer.concat([bounds(4, 2), u16(8), u8(1), u16(2, 5), u8(0x100 - 3, 77), u8(3, 1, 2, 3, 4)])
const deep = Buffer.concat([bounds(2, 1), u16(16), u8(0), u16(0x1234, 0xff00)])

test('old Photoshop brush sets: round tips, sampled tips and names', () => {
  const round = Buffer.concat([u32(0), u16(30, 50, 60, 45, 80)])
  const sampled = Buffer.concat([u32(0), u16(35), u8(1), u16(0, 0, 3, 2), raw])
  const file = join(u16(1, 3), u16(1), u32(round.length), round, u16(2), u32(sampled.length), sampled, u16(9), u32(2), u8(0, 0))
  const { brushes, skipped } = read(file, 'Old set.abr')
  assert.equal(brushes.length, 2)
  assert.equal(skipped, 1)
  assert.deepEqual([brushes[0].recipe.size, brushes[0].recipe.spacing, brushes[0].recipe.hardness, brushes[0].recipe.look.roundness, brushes[0].recipe.look.angle], [50, 0.3, 0.8, 0.6, 45])
  assert.deepEqual([...brushes[1].tip.frames[0].alpha], [...pixels])
  assert.equal(brushes[1].name, 'Old set 2')
  const named = Buffer.concat([u32(0), u16(35), u32(4), u16(...[...'Rain'].map((c) => c.charCodeAt(0))), u8(1), u16(0, 0, 3, 2), packed])
  const [rain] = read(join(u16(2, 1), u16(2), u32(named.length), named), 'x.abr').brushes
  assert.equal(rain.name, 'Rain')
  assert.deepEqual([...rain.tip.frames[0].alpha], [77, 77, 77, 77, 1, 2, 3, 4])
})

const newSet = (version, minor, samples) => {
  const parts = samples.map((sample) => {
    const body = Buffer.concat([Buffer.alloc(minor === 1 ? 47 : 301), sample])
    return Buffer.concat([u32(body.length), body, Buffer.alloc((4 - (body.length % 4)) % 4)])
  })
  const body = Buffer.concat(parts)
  return join(u16(version, minor), Buffer.from('8BIMtest'), u32(4), u32(0), Buffer.from('8BIMsamp'), u32(body.length), body)
}

test('new Photoshop brush sets: raw, packed and 16-bit tips', () => {
  for (const [version, minor] of [[6, 1], [6, 2], [7, 2], [10, 2]]) {
    const { brushes, skipped } = read(newSet(version, minor, [raw, packed, deep]), 'New.abr')
    assert.deepEqual(brushes.map((brush) => [...brush.tip.frames[0].alpha]), [[...pixels], [77, 77, 77, 77, 1, 2, 3, 4], [0x12, 0xff]], `${version}.${minor}`)
    assert.equal(skipped, 0)
    assert.equal(brushes[2].name, 'New 3')
  }
  const broken = Buffer.concat([bounds(3, 2), u16(8), u8(9), pixels])
  assert.deepEqual([read(newSet(6, 2, [broken, raw]), 'n.abr')].map(({ brushes, skipped }) => [brushes.length, skipped]), [[1, 1]])
})

test('damaged files are refused, wherever they are cut or changed', () => {
  assert.throws(() => read(Buffer.from('hello'), 'a.txt'), /Choose a Photoshop/)
  assert.throws(() => read(Buffer.alloc(0), 'a.abr'), /too early/)
  assert.throws(() => read(gbr({ width: 60000 }), 'a.gbr'), /not a GIMP brush/)
  assert.throws(() => read(gbr({ width: 9000, height: 9000 }), 'a.gbr'), /too early/)
  const files = [[gbr(), 'a.gbr'], [Buffer.concat([Buffer.from('L\n2 x\n'), gbr(), gbr()]), 'a.gih'], [Buffer.from(newSet(6, 2, [raw, packed])), 'a.abr'], [Buffer.from('GIMP-VBR\n1.0\nSoft\n20.0\n15.5\n0.4\n2.0\n30.0\n'), 'a.vbr']]
  let seed = 1
  const random = () => { seed = (seed * 16807) % 2147483647; return seed / 2147483647 }
  for (const [bytes, name] of files) {
    const attempt = (data) => {
      try {
        for (const { tip, recipe } of read(data, name).brushes) {
          assert.ok(recipe.size >= 1 && recipe.size <= 5000 && recipe.spacing > 0)
          for (const frame of tip?.frames ?? []) assert.equal(frame.alpha.length, frame.width * frame.height)
        }
      } catch (error) {
        assert.ok(!(error instanceof RangeError) && !(error instanceof TypeError), String(error.stack))
      }
    }
    for (let end = 0; end < bytes.length; end += 1) attempt(bytes.subarray(0, end))
    for (let k = 0; k < 600; k += 1) {
      const changed = Buffer.from(bytes)
      changed[Math.floor(random() * changed.length)] = Math.floor(random() * 256)
      attempt(changed)
    }
  }
})

test('large tips are reduced and names cleaned', () => {
  const width = MAX_TIP_EDGE * 2
  const small = fitTip({ width, height: 10, alpha: new Uint8Array(width * 10).fill(200), rgb: null })
  assert.deepEqual([small.width, small.height, small.alpha[5]], [MAX_TIP_EDGE, 5, 200])
  assert.equal(cleanName('  a\n\tb ', 'x'), 'a b')
  assert.equal(cleanName('\0', 'x'), 'x')
})
