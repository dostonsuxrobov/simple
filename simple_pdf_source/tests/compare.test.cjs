'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const test = require('node:test')
const vm = require('node:vm')
const ts = require('typescript')

/** A renderer module without its imports: only its pure functions are used here. */
function load(name) {
  const exports = {}
  const source = fs.readFileSync(path.join(__dirname, '../src/lib', name), 'utf8')
  const compiled = ts.transpileModule(source, { compilerOptions: { module: ts.ModuleKind.CommonJS, target: ts.ScriptTarget.ES2022 } }).outputText
  vm.runInNewContext(compiled, { exports, require: () => ({}), localStorage: { getItem: () => null, setItem() {} } })
  return exports
}

const words = (text) => text.split(' ').map((word) => ({ text: word, pageIndex: 0, left: 0, top: 0, width: 1, height: 1 }))
const plain = (changes) => Array.from(changes, (change) => [change.removed.map((word) => word.text).join(' '), change.added.map((word) => word.text).join(' ')])

test('comparing lists only the words that were removed, added or replaced', () => {
  const { textChanges } = load('compare.ts')
  assert.deepEqual(plain(textChanges(words('the price is 100 dollars today'), words('the price is 120 dollars'))), [['100', '120'], ['today', '']])
  assert.deepEqual(plain(textChanges(words('one two'), words('zero one two'))), [['', 'zero']])
  assert.equal(textChanges(words('same text'), words('same text')).length, 0)
})

test('long documents are compared by unique words, quickly and in order', () => {
  const { textChanges, matchWords } = load('compare.ts')
  const before = Array.from({ length: 40000 }, (_, index) => (index % 3 ? 'the' : `w${index}`))
  const after = before.slice()
  after.splice(39000, 1, 'changed')
  after.splice(20000, 2)
  after.splice(100, 0, 'inserted', 'words')
  const started = Date.now()
  const pairs = matchWords(before, after)
  assert.ok(Date.now() - started < 5000)
  assert.ok(pairs.every(([a, b], index) => before[a] === after[b] && (!index || (a > pairs[index - 1][0] && b > pairs[index - 1][1]))))
  const changes = textChanges(words(before.join(' ')), words(after.join(' ')))
  assert.equal(changes.reduce((sum, change) => sum + change.removed.length, 0), 3)
  assert.equal(changes.reduce((sum, change) => sum + change.added.length, 0), 3)
})

test('measurements use the unit and the drawing scale', () => {
  const { measureLabel } = load('measure.ts')
  const line = [{ x: 0, y: 0 }, { x: 72, y: 0 }]
  assert.match(measureLabel(line, 'distance', { unit: 'in', scale: 1 }), /^1(\.0+)? in$/)
  assert.match(measureLabel(line, 'distance', { unit: 'cm', scale: 100 }), /^254(\.0+)? cm$/)
  const square = [{ x: 0, y: 0 }, { x: 72, y: 0 }, { x: 72, y: 72 }, { x: 0, y: 72 }]
  assert.match(measureLabel(square, 'area', { unit: 'in', scale: 2 }), /^4(\.0+)? sq in$/)
})

test('comments of a file keep their replies and last review status', () => {
  const { commentsFromAnnotations } = load('comments.ts')
  const [comment, ...others] = commentsFromAnnotations([
    { id: '1R', subtype: 'Text', titleObj: { str: 'Ann' }, contentsObj: { str: 'Look' }, color: [255, 0, 0], rect: [0, 0, 20, 20] },
    { id: '2R', subtype: 'Text', inReplyTo: '1R', titleObj: { str: 'Bob' }, contentsObj: { str: 'Done' } },
    { id: '3R', subtype: 'Text', inReplyTo: '1R', stateModel: 'Review', state: 'Completed' },
    { id: '4R', subtype: 'Link', rect: [0, 0, 1, 1] },
  ], 2)
  assert.equal(others.length, 0)
  assert.equal(comment.pageIndex, 2)
  assert.equal(comment.status, 'Completed')
  assert.equal(comment.replies.length, 1)
  assert.equal(comment.replies[0].text, 'Done')
})
