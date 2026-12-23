const test = require('node:test')
const assert = require('node:assert/strict')
const { createDocumentPasswords, unlockDocument } = require('../electron/document-passwords.cjs')
const { decryptPackage, encryptPackage } = require('../electron/docx-password.cjs')
const { sniffDocumentBytes } = require('../electron/docx-files.cjs')
const { buildEditableDocx } = require('../electron/legacy-doc.cjs')
const { encryptDoc, sampleDoc } = require('./doc-fixtures.cjs')
const { encryptOdf, sampleOdt } = require('./odf-fixtures.cjs')

const PLAIN = Buffer.concat([Buffer.from('PK\x03\x04'), Buffer.alloc(5000, 7)])

test('every kind of protected document asks for its password, and only then opens', async () => {
  const docx = Buffer.from(await buildEditableDocx({ body: 'Test' }, { title: 'Test' }))
  const doc = sampleDoc('Test')
  const odt = await sampleOdt('Test')
  for (const plain of [docx, doc, odt, Buffer.from('Plain text')]) assert.equal(await unlockDocument(plain), null)
  const files = [['word', encryptPackage(docx, 'test-one')], ['doc', encryptDoc(doc, 'test-one', 'rc4')]]
  for (const kind of ['aes', 'blowfish', 'package']) files.push(['odt', await encryptOdf(odt, 'test-one', kind)])
  for (const [kind, sealed] of files) {
    assert.deepEqual(await unlockDocument(sealed), { locked: true })
    assert.deepEqual(await unlockDocument(sealed, 'test-two'), { locked: true, wrongPassword: true })
    const opened = await unlockDocument(sealed, 'test-one')
    assert.equal(opened.kind, kind)
    assert.equal(sniffDocumentBytes(opened.data), { word: 'word', doc: 'ole', odt: 'odt' }[kind])
  }
})

test('a document keeps its password, and only its own window can use it', async () => {
  const passwords = createDocumentPasswords()
  const id = passwords.opened(1, 'test-one', PLAIN)
  assert.equal(passwords.get(1, null), null)
  assert.throws(() => passwords.get(2, id), /no longer has the password/)
  const entry = passwords.get(1, id)
  assert.equal(entry.pending, false)
  const sealed = await passwords.seal(PLAIN, entry)
  assert.equal(sealed.includes('test-one'), false)
  assert.deepEqual(await decryptPackage(sealed, 'test-one'), PLAIN)
})

test('a new password is pending until a save, also when the text is the same', async () => {
  const passwords = createDocumentPasswords()
  const first = passwords.opened(1, 'test-one', PLAIN)
  const second = passwords.replace(1, 'test-two', first)
  passwords.forget(1, second)
  assert.throws(() => passwords.get(1, first), /no longer has the password/)
  const entry = passwords.get(1, second)
  assert.equal(entry.pending, true)
  assert.ok(entry.plainHash)
  const sealed = await passwords.seal(PLAIN, entry)
  await assert.rejects(decryptPackage(sealed, 'test-one'), { code: 'WRONG_PASSWORD' })
  passwords.saved(entry, PLAIN)
  assert.equal(entry.pending, false)
  // A document without a password so far has nothing to compare with yet.
  assert.equal(passwords.get(1, passwords.replace(1, 'test-three')).plainHash, null)
})

test('an unusable password is refused, and closing a window forgets its passwords', () => {
  const passwords = createDocumentPasswords()
  for (const password of ['', null, undefined, 5, 'x'.repeat(256)]) assert.throws(() => passwords.replace(1, password), /1 to 255/)
  const mine = passwords.opened(1, 'test-one', PLAIN)
  const other = passwords.opened(2, 'test-two', PLAIN)
  passwords.forget(1)
  assert.throws(() => passwords.get(1, mine))
  assert.ok(passwords.get(2, other))
})

test('a file that cannot be encrypted is reported, not written open', async () => {
  const passwords = createDocumentPasswords(() => ({ MAX_PASSWORD_LENGTH: 255, encryptPackage: (data) => data, decryptPackage: async () => Buffer.from('other') }))
  await assert.rejects(passwords.seal(PLAIN, { password: 'test-one' }), { code: 'PROTECTION_FAILED' })
})
