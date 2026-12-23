const test = require('node:test')
const assert = require('node:assert/strict')
const { createDocumentPasswords } = require('../electron/document-passwords.cjs')
const { decryptPackage } = require('../electron/docx-password.cjs')

const PLAIN = Buffer.concat([Buffer.from('PK\x03\x04'), Buffer.alloc(5000, 7)])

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
