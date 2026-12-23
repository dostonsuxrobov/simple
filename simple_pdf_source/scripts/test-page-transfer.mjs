import assert from 'node:assert/strict'
import fs from 'node:fs/promises'
import os from 'node:os'
import path from 'node:path'
import ts from 'typescript'

const sourcePath = path.resolve('src/lib/pageTransfer.ts')
const temporaryDirectory = await fs.mkdtemp(path.join(os.tmpdir(), 'simple-page-transfer-'))
const compiledPath = path.join(temporaryDirectory, 'pageTransfer.mjs')

try {
  const source = await fs.readFile(sourcePath, 'utf8')
  const compiled = ts.transpileModule(source, {
    compilerOptions: {
      module: ts.ModuleKind.ES2022,
      target: ts.ScriptTarget.ES2022,
    },
    fileName: sourcePath,
    reportDiagnostics: true,
  })
  const errors = (compiled.diagnostics || []).filter((diagnostic) => diagnostic.category === ts.DiagnosticCategory.Error)
  assert.equal(errors.length, 0, errors.map((diagnostic) => diagnostic.messageText).join('\n'))
  await fs.writeFile(compiledPath, compiled.outputText)

  const transfer = await import(`${new URL(`file:///${compiledPath.replaceAll('\\', '/')}`)}?t=${Date.now()}`)

  assert.deepEqual(transfer.pageIndicesForTransfer(new Set([5, 1, 3]), 3), [1, 3, 5])
  assert.deepEqual(transfer.pageIndicesForTransfer(new Set([5, 1, 3]), 2), [2])
  assert.deepEqual(transfer.pageIndicesForTransfer(new Set([-1, 2, 2.5, 4]), 4), [2, 4])

  assert.equal(transfer.pageDropEdge(49, 0, 100), 'before')
  assert.equal(transfer.pageDropEdge(50, 0, 100), 'after')
  assert.equal(transfer.pageDropEdge(225, 200, 50), 'after')
  assert.equal(transfer.pageDropInsertIndex(4, 'before'), 4)
  assert.equal(transfer.pageDropInsertIndex(4, 'after'), 5)
  assert.equal(transfer.pageReorderDestination(0, 1), 0)
  assert.equal(transfer.pageReorderDestination(0, 2), 1)
  assert.equal(transfer.pageReorderDestination(4, 1), 1)
  assert.equal(transfer.pageReorderDestination(4, 4), 4)

  assert.equal(transfer.isPdfTransferFile({ name: 'selection.PDF', type: '' }), true)
  assert.equal(transfer.isPdfTransferFile({ name: 'selection', type: 'application/pdf' }), true)
  assert.equal(transfer.isPdfTransferFile({ name: 'notes.txt', type: 'text/plain' }), false)

  // Moving pages to where they are changes nothing.
  assert.equal(transfer.isSamePlace([2], 2), true)
  assert.equal(transfer.isSamePlace([2], 3), true)
  assert.equal(transfer.isSamePlace([2], 4), false)
  assert.equal(transfer.isSamePlace([1, 2, 3], 3), true)
  assert.equal(transfer.isSamePlace([1, 3], 2), false)

  // Seven cards, three in a row.
  const card = (index) => ({ left: (index % 3) * 100, right: (index % 3) * 100 + 90, top: Math.floor(index / 3) * 120, bottom: Math.floor(index / 3) * 120 + 110 })
  assert.deepEqual(transfer.gridInsertPlace(7, card, 10, 10), { insertIndex: 0, beside: 0, edge: 'before' })
  assert.deepEqual(transfer.gridInsertPlace(7, card, 60, 130), { insertIndex: 4, beside: 4, edge: 'before' })
  assert.deepEqual(transfer.gridInsertPlace(7, card, 280, 130), { insertIndex: 6, beside: 5, edge: 'after' })
  assert.deepEqual(transfer.gridInsertPlace(7, card, 290, 900), { insertIndex: 7, beside: 6, edge: 'after' })
  assert.equal(transfer.boxAtHeight(7, card, -50), 0)

  assert.ok(transfer.dragScrollSpeed(5, 0, 600) < 0)
  assert.equal(transfer.dragScrollSpeed(300, 0, 600), 0)
  assert.ok(transfer.dragScrollSpeed(598, 0, 600) > 0)

  assert.equal(transfer.placeName(0, 5), 'before page 1')
  assert.equal(transfer.placeName(2, 5), 'between pages 2 and 3')
  assert.equal(transfer.placeName(5, 5), 'at the end')
  assert.equal(transfer.addingMessage(['a.xlsx'], 'Report.pdf'), 'Adding “a.xlsx” to “Report.pdf” and converting to PDF…')
  assert.equal(transfer.addingMessage(['a.pdf', 'b.pdf'], 'Report.pdf'), 'Adding “a.pdf” and “b.pdf” to “Report.pdf”…')
  assert.equal(transfer.addedMessage([{ name: 'a.pdf', pages: 3, converted: false }], 2), '“a.pdf” is now part of this document (pages 3–5)')
  assert.equal(transfer.addedMessage([{ name: 'a.txt', pages: 1, converted: true }], 0), '“a.txt” was converted to PDF and is now part of this document (page 1)')
  assert.equal(transfer.addedMessage([{ name: 'a.pdf', pages: 1, converted: false }, { name: 'b.txt', pages: 1, converted: true }], 0), '“a.pdf” and “b.txt” (1 converted to PDF) are now part of this document (pages 1–2)')

  console.log('pageTransfer tests passed')
} finally {
  await fs.rm(temporaryDirectory, { recursive: true, force: true })
}
