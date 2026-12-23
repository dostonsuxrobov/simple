const test = require('node:test')
const assert = require('node:assert/strict')

// The engine applies the edits; its operations live in a module without exports of its own names.
const engineModule = import('../node_modules/@forevka/wordcanvas/dist-lib/paintStyle-DWikWrWv.js')
const rulesModule = import('../src/review-rules.ts')

const ME = { id: 'local-user', firstName: 'Me', lastName: '' }
const OTHER = { id: 'docx:Ben', firstName: 'Ben', lastName: '' }
const STYLE = { fontFamily: 'Carlito', fontSizePx: 16, bold: false, italic: false, underline: false, strikethrough: false, color: '#000000' }
let ids = 0
const p = (text, style = {}) => ({ kind: 'paragraph', id: 'p' + (ids += 1), revision: 0, runs: [{ text, style: STYLE }], style: { align: 'left', lineHeight: 1, spaceBeforePx: 0, spaceAfterPx: 0, indentFirstLinePx: 0, indentLeftPx: 0, ...style } })
const image = () => ({ kind: 'image', id: 'i' + (ids += 1), revision: 0, src: 'x', widthPx: 10, heightPx: 10, align: 'left' })
const tableRow = (...texts) => ({ cells: texts.map((text) => ({ id: 'c' + (ids += 1), blocks: [p(text)] })) })
const table = (...rows) => ({ kind: 'table', id: 't' + (ids += 1), revision: 0, rows })
const doc = (...blocks) => ({ section: { pageWidthPx: 800, pageHeightPx: 1000, marginPx: { top: 50, right: 50, bottom: 50, left: 50 } }, blocks })
const empty = () => ({ docId: 'local', baseVersion: 0, suggestions: [], threads: [] })

/** The engine's reducer, as far as suggestions go. */
const reduce = (review, op) => {
  const rest = review.suggestions.filter((item) => item.id !== (op.s?.id ?? op.id))
  if (op.type === 'removeSuggestion') return { ...review, suggestions: rest }
  return { ...review, suggestions: review.suggestions.some((item) => item.id === op.s.id) ? review.suggestions.map((item) => (item.id === op.s.id ? op.s : item)) : [...review.suggestions, op.s] }
}
const text = (block) => (block.kind === 'paragraph' ? block.runs.map((run) => run.text).join('') : block.kind === 'table' ? block.rows.map((row) => row.cells.map((cell) => cell.blocks.map(text).join('/')).join('|')) : '[' + block.kind + ']')
const texts = (document) => document.blocks.map(text)

async function editor(document, review = empty()) {
  const { j: apply } = await engineModule
  const rules = await rulesModule
  const state = { doc: document, review }
  const run = (ops, reviewOps) => {
    for (const op of ops) {
      const before = state.doc
      const result = apply(state.doc, op)
      state.doc = result.doc
      state.review = rules.prune(rules.follow(state.review, result.mapPosition, op, before), state.doc)
    }
    for (const op of reviewOps) state.review = reduce(state.review, op)
  }
  return Object.assign(state, {
    run,
    edit: (...ops) => run(ops, []),
    suggest: (ops, author = ME, selectionAfter = null) => { const result = rules.suggest({ ops, selectionAfter, origin: 'command' }, state.review, state.doc, author, 1, { apply, reduce }); run(result.core.ops, result.reviewOps); return result.core.selectionAfter },
    resolve: (id, accept) => { const { ops, reviewOps } = rules.resolve(state.doc, state.review, id, accept); run(ops, reviewOps) },
    all: (accept) => { for (const id of rules.resolveOrder(state.doc, state.review)) if (state.review.suggestions.some((item) => item.id === id)) { const { ops, reviewOps } = rules.resolve(state.doc, state.review, id, accept); run(ops, reviewOps) } assert.deepEqual(state.review.suggestions, []) },
    copy: () => editor(state.doc, state.review),
    list: () => state.review.suggestions.map((item) => rules.suggestionKind(item) + ': ' + rules.suggestionText(state.doc, item)),
  })
}
const at = (block, offset) => ({ blockId: block.id, offset })

test('typing and deleting in Suggesting mode', async () => {
  const [one, two] = [p('Hello world'), p('Second')]
  const state = await editor(doc(one, two))
  state.suggest([{ type: 'insertText', at: at(one, 5), text: '!' }])
  state.suggest([{ type: 'insertText', at: at(one, 6), text: '?' }])
  assert.deepEqual(state.list(), ['Insertion: !?'])
  // One key at a time backwards gives one deletion; what is deleted already is not deleted again.
  state.suggest([{ type: 'deleteRange', blockId: one.id, start: 12, end: 13 }])
  state.suggest([{ type: 'deleteRange', blockId: one.id, start: 11, end: 12 }])
  state.suggest([{ type: 'deleteRange', blockId: one.id, start: 11, end: 13 }])
  assert.deepEqual(state.list(), ['Insertion: !?', 'Deletion: ld'])
  // The author's own insertion just goes.
  state.suggest([{ type: 'deleteRange', blockId: one.id, start: 4, end: 7 }])
  assert.deepEqual(texts(state.doc), ['Hello world', 'Second'])
  assert.deepEqual(state.list(), ['Deletion: ld', 'Deletion: o'])
  // Text over a selection comes behind it, and so does the caret.
  const caret = state.suggest([{ type: 'deleteRange', blockId: two.id, start: 0, end: 6 }, { type: 'insertText', at: at(two, 0), text: 'Last' }], ME, { anchor: at(two, 4), focus: at(two, 4) })
  assert.deepEqual([text(state.doc.blocks[1]), caret.focus.offset], ['SecondLast', 10])
  const accepted = await state.copy()
  accepted.all(true)
  assert.deepEqual(texts(accepted.doc), ['Hell wor', 'Last'])
  state.all(false)
  assert.deepEqual(texts(state.doc), ['Hello world', 'Second'])
})

test('ranges do not swallow text typed at their end; a deleted paragraph mark follows its paragraph', async () => {
  const [one, two] = [p('abc def'), p('next')]
  const anchor = (start, end) => ({ start: at(one, start), end: at(one, end) })
  const review = { ...empty(), suggestions: [
    { id: 'd', kind: 'delete', anchor: anchor(0, 3), author: OTHER, createdAt: 1 },
    { id: 'm', kind: 'structural', anchor: anchor(0, 0), author: OTHER, createdAt: 1, structural: { op: { type: 'mergeParagraphs' }, inverse: { type: 'mergeParagraphs' }, blockId: one.id, pending: true } },
  ], threads: [{ id: 't', anchor: anchor(4, 7), status: 'open', comments: [] }] }
  const state = await editor(doc(one, two), review)
  state.edit({ type: 'insertText', at: at(one, 3), text: 'XY' }, { type: 'insertText', at: at(one, 9), text: '!' })
  assert.deepEqual([state.review.suggestions[0].anchor, state.review.threads[0].anchor], [anchor(0, 3), anchor(6, 9)])
  const before = state.review
  state.edit({ type: 'insertText', at: at(two, 0), text: 'the ' })
  assert.equal(state.review, before, 'an edit elsewhere leaves the items alone')
  state.edit({ type: 'splitParagraph', at: at(one, 5), newBlockId: 'new' })
  assert.equal(state.review.suggestions[1].structural.blockId, 'new')
  state.all(true)
  assert.deepEqual(texts(state.doc), ['XY', ' def!the next'])
})

test('paragraph marks, blocks and rows', async () => {
  const [one, two, three] = [p('One'), p('Two', { align: 'center' }), p('Three')]
  const picture = image()
  const grid = table(tableRow('a', 'b'), tableRow('c', 'd'), tableRow('e', 'f'))
  const start = doc(one, two, picture, three, grid, p('End'))
  const state = await editor(start)
  state.suggest([{ type: 'splitParagraph', at: at(one, 1), newBlockId: 'half' }])
  state.suggest([{ type: 'mergeParagraphs', firstBlockId: 'half' }])
  state.suggest([{ type: 'removeBlock', blockId: picture.id }])
  // The second index counts on the first row being gone.
  state.suggest([{ type: 'removeTableRow', tableId: grid.id, rowIndex: 1 }, { type: 'removeTableRow', tableId: grid.id, rowIndex: 1 }])
  state.suggest([{ type: 'insertTableRow', tableId: grid.id, rowIndex: 1, row: tableRow('new', 'row') }])
  state.suggest([{ type: 'insertBlock', index: 0, block: image() }])
  assert.deepEqual(state.list(), ['Insertion: Paragraph break', 'Deletion: Paragraph break', 'Deletion: Picture', 'Deletion: Table row: c d', 'Deletion: Table row: e f', 'Insertion: Table row: new row', 'Insertion: Picture'])
  assert.deepEqual(texts(state.doc), ['[image]', 'O', 'ne', 'Two', '[image]', 'Three', ['a|b', 'new|row', 'c|d', 'e|f'], 'End'])
  const accepted = await state.copy()
  accepted.all(true)
  assert.deepEqual(texts(accepted.doc), ['[image]', 'O', 'neTwo', 'Three', ['a|b', 'new|row'], 'End'])
  state.all(false)
  assert.deepEqual(texts(state.doc), texts(start))
  assert.equal(state.doc.blocks[1].style.align, 'center')
})

test('a rejected insertion leaves no empty container, a cell over several rows keeps the others', async () => {
  const only = p('all new')
  const wide = table(tableRow('a', 'b'), tableRow('d'), tableRow('e', 'f'))
  wide.rows[0].cells[0].rowSpan = 2
  const cellPicture = image()
  wide.rows[2].cells[1].blocks = [cellPicture]
  const review = { ...empty(), suggestions: [
    { id: '1', kind: 'structural', anchor: { start: at(only, 0), end: at(only, 0) }, author: OTHER, createdAt: 1, structural: { op: { type: 'insertBlock' }, inverse: { type: 'insertBlock' }, blockId: cellPicture.id } },
    { id: '2', kind: 'structural', anchor: { start: at(wide, 0), end: at(wide, 0) }, author: OTHER, createdAt: 1, structural: { op: { type: 'insertTableRow' }, inverse: { type: 'insertTableRow' }, blockId: wide.id, cellId: wide.rows[0].cells[0].id } },
  ] }
  const state = await editor(doc(wide), review)
  state.resolve('1', false)
  assert.equal(state.doc.blocks[0].rows[2].cells[1].blocks[0].kind, 'paragraph')
  state.resolve('2', false)
  assert.deepEqual(texts(state.doc), [['a|d', 'e|']])
  assert.equal(state.doc.blocks[0].rows[0].cells[0].rowSpan ?? 1, 1)
  const last = await editor(doc(only), { ...empty(), suggestions: [{ id: '3', kind: 'structural', anchor: { start: at(only, 0), end: at(only, 0) }, author: OTHER, createdAt: 1, structural: { op: { type: 'insertBlock' }, inverse: { type: 'insertBlock' }, blockId: only.id } }] })
  last.resolve('3', false)
  assert.deepEqual(texts(last.doc), [''])
})

test('changed formatting comes back for every word', async () => {
  const mixed = p('')
  mixed.runs = [{ text: 'red ', style: { ...STYLE, color: '#ff0000' } }, { text: 'blue', style: { ...STYLE, color: '#0000ff', italic: true } }]
  const state = await editor(doc(mixed))
  const runs = state.doc.blocks[0].runs
  state.suggest([{ type: 'setRuns', blockId: mixed.id, runs: runs.map((run) => ({ ...run, style: { ...run.style, color: '#00ff00', link: 'x' } })) }])
  state.suggest([{ type: 'setRuns', blockId: mixed.id, runs: state.doc.blocks[0].runs.map((run) => ({ ...run, style: { ...run.style, bold: true } })) }])
  state.all(false)
  assert.deepEqual(state.doc.blocks[0].runs, runs)
})

test('random edits: rejecting gives the old text, accepting the text the edit would have made', async () => {
  const { j: apply } = await engineModule
  let seed = 7
  const random = (limit) => { seed = (seed * 1103515245 + 12345) % 2147483648; return Math.floor(seed / 65536) % limit }
  for (let round = 0; round < 1500; round += 1) {
    const start = doc(p('alpha beta'), image(), p('gamma'), p(''), p('delta'), table(tableRow('a', 'b'), tableRow('c', 'd'), tableRow('e', 'f')), p('omega'))
    const state = await editor(start)
    const history = []
    for (let step = 0; step < 1 + round % 3; step += 1) {
      let expected = state.doc
      const ops = []
      for (let count = 1 + random(4); count; count -= 1) {
        const paragraphs = expected.blocks.filter((block) => block.kind === 'paragraph')
        const block = paragraphs[random(paragraphs.length)]
        const length = text(block).length
        const index = expected.blocks.indexOf(block)
        const from = random(length + 1)
        const grid = expected.blocks.find((item) => item.kind === 'table')
        const op = [
          () => ({ type: 'insertText', at: at(block, from), text: 'XYZ'.slice(random(3)) }),
          () => ({ type: 'deleteRange', blockId: block.id, start: from, end: from + random(length - from + 1) }),
          () => ({ type: 'splitParagraph', at: at(block, from), newBlockId: 's' + (ids += 1) }),
          () => expected.blocks[index + 1]?.kind === 'paragraph' && { type: 'mergeParagraphs', firstBlockId: block.id },
          () => ({ type: 'insertBlock', index: random(expected.blocks.length + 1), block: random(2) ? image() : p('new') }),
          () => expected.blocks.length > 3 && { type: 'removeBlock', blockId: expected.blocks[random(expected.blocks.length)].id },
          () => grid && { type: 'insertTableRow', tableId: grid.id, rowIndex: random(grid.rows.length + 1), row: tableRow('x', 'y') },
          () => grid?.rows.length > 1 && { type: 'removeTableRow', tableId: grid.id, rowIndex: random(grid.rows.length) },
        ][random(8)]()
        if (!op) continue
        ops.push(op)
        expected = apply(expected, op).doc
      }
      const single = await editor(state.doc)
      history.push(ops)
      const note = 'round ' + round + ' ' + JSON.stringify(history.map((list) => list.map(({ block, row, ...op }) => op)))
      single.suggest(ops)
      single.all(true)
      assert.deepEqual(texts(single.doc), texts(expected), note + ' accepted')
      state.suggest(ops)
      const rejected = await state.copy()
      rejected.all(false)
      assert.deepEqual(texts(rejected.doc), texts(start), note + ' rejected')
    }
  }
})
