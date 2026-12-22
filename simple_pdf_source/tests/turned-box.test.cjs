'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const test = require('node:test')
const ts = require('typescript')

const source = fs.readFileSync(path.resolve(__dirname, '..', 'src', 'lib', 'turnedBox.ts'), 'utf8')
const compiled = { exports: {} }
new Function('exports', ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText)(compiled.exports)
const { turnedBox } = compiled.exports

test('a form field on a turned page is typed in along the page and covers the same place', () => {
  const box = { left: 100, top: 40, width: 20, height: 150 }
  assert.deepEqual(turnedBox(box, 0), box)
  assert.deepEqual(turnedBox(box, 360), box, 'a field turned with its page needs no turn')
  assert.deepEqual(turnedBox(box, 180), { ...box, transform: 'rotate(180deg)' })
  for (const degrees of [90, 270, -90]) {
    const turned = turnedBox(box, degrees)
    assert.deepEqual([turned.width, turned.height], [150, 20])
    // The same middle, so turning it covers the original box again.
    assert.deepEqual([turned.left + 75, turned.top + 10], [110, 115])
    assert.equal(turned.transform, `rotate(${(degrees + 360) % 360}deg)`)
  }
})
