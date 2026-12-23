'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { desktopTypes, updateDesktop, withTypes } = require('../scripts/desktop-entry.cjs')

test('types are added once, and what is there stays in its order', () => {
  const entry = '[Desktop Entry]\nName=Simple\nMimeType=text/x-own;application/pdf;\n\n[Desktop Action new]\nName=New\n'
  const first = withTypes(entry, ['application/pdf', 'application/rtf'])
  assert.deepEqual(first.added, ['application/rtf'])
  assert.match(first.text, /^MimeType=text\/x-own;application\/pdf;application\/rtf;$/m)
  assert.equal(first.text.replace(/^MimeType=.*$/m, ''), entry.replace(/^MimeType=.*$/m, ''))
  assert.deepEqual(withTypes(first.text, ['application/rtf']), { text: first.text, added: [] })
  assert.match(withTypes('[Desktop Entry]\nName=x\n', ['a/b']).text, /^\[Desktop Entry\]\nMimeType=a\/b;\nName=x$/m)
})

test("the computer's own name for a type is used, the registry's when it has none", () => {
  const types = desktopTypes('50:application/x-quattropro:*.qpw\n50:application/vnd.dbf:*.dbf')
  assert.ok(types.includes('application/vnd.dbf') && !types.includes('application/x-dbf'))
  assert.ok(types.includes('application/x-quattropro') && types.includes('application/pdf'))
  assert.ok(!types.some((type) => type.includes('presentation')), 'PowerPoint is not opened')
})

test('without a desktop entry or icons nothing is created', () => {
  const data = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-desktop-'))
  try {
    assert.deepEqual(updateDesktop(data), [])
    assert.deepEqual(fs.readdirSync(data), [])
    fs.mkdirSync(path.join(data, 'applications'))
    const entry = path.join(data, 'applications', 'simple.desktop')
    fs.writeFileSync(entry, '[Desktop Entry]\nName=Simple\n')
    assert.match(updateDesktop(data)[0], /^Added to "Open with": /)
    assert.match(fs.readFileSync(entry, 'utf8'), /^MimeType=.*application\/pdf;/m)
    assert.deepEqual(updateDesktop(data), ['Every file type is in "Open with" already.'])
  } finally { fs.rmSync(data, { recursive: true, force: true }) }
})
