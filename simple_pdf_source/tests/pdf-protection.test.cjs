'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const test = require('node:test')
const officeCrypto = require('officecrypto-tool')
const { PDFDocument } = require('pdf-lib')
const { loadMupdf, unlockPdf } = require('../electron/pdf-unlock.cjs')
const { openEnvelope, openRecovery, readProtection, seal, sealRecovery } = require('../electron/pdf-protection.cjs')
const { readProtected } = require('../electron/protected-import.cjs')
const { loadMain } = require('./helpers/electron-harness.cjs')
const { encryptedPdf } = require('./helpers/encrypted-fixtures.cjs')
const { pageTexts } = require('./helpers/pdf-test-utils.cjs')

/** The encryption dictionary, apart from what differs in every file. */
async function encryption(bytes) {
  const mupdf = await loadMupdf()
  const document = mupdf.Document.openDocument(bytes, 'application/pdf')
  const values = {}
  document.getTrailer().get('Encrypt').forEach((value, key) => { values[key] = value.toString() })
  document.destroy()
  return values
}

async function edited(bytes, password) {
  const document = await PDFDocument.load((await unlockPdf(bytes, password)).data)
  document.setTitle('Edited')
  document.addPage([100, 100])
  return document.save()
}

const plainPdf = async () => {
  const document = await PDFDocument.create()
  document.addPage([300, 300])
  return document.save()
}

for (const method of ['rc4-40', 'rc4-128', 'aes-128', 'aes-256']) {
  test(`${method}: a changed document keeps both passwords, the restrictions and the method`, async () => {
    const original = await encryptedPdf('Secret', `encrypt=${method},user-password=open,owner-password=own,permissions=-44`)
    // Opened with the password for reading: the other one is not known, and must still work afterwards.
    for (const password of ['open', 'own']) {
      const protection = await readProtection(original, password)
      assert.deepEqual([protection.needsPassword, protection.owner, protection.locked, protection.mayEdit], [true, password === 'own', password === 'open', password === 'own'])
      const output = await seal(await edited(original, password), { ...protection, password })
      assert.deepEqual(await encryption(output), await encryption(original))
      assert.equal((await unlockPdf(output, '')).status, 'needs-password')
      for (const works of ['open', 'own']) {
        const { data } = await unlockPdf(output, works)
        assert.match((await pageTexts(data))[0], /Secret/)
        const document = await PDFDocument.load(data)
        assert.equal(document.getPageCount(), 2)
        assert.equal(document.getTitle(), 'Edited')
      }
      assert.equal(Buffer.from(output).includes('SimpleRecoveryKey'), false, 'the envelope leaves nothing behind')
    }
  })
}

test('restrictions without a password to open stay as they were', async () => {
  const original = await encryptedPdf('Free to read', 'encrypt=aes-256,owner-password=own,permissions=-44')
  const protection = await readProtection(original, '')
  assert.deepEqual([protection.needsPassword, protection.locked, protection.mayEdit], [false, true, false])
  const output = await seal(await edited(original, ''), { ...protection, password: '' })
  assert.deepEqual(await encryption(output), await encryption(original))
})

test('nothing is returned when a document cannot be sealed', async () => {
  const protection = await readProtection(await encryptedPdf('x', 'encrypt=aes-256,user-password=a,owner-password=b'), 'a')
  await assert.rejects(seal(await plainPdf(), { ...protection, password: 'other' }), { code: 'PROTECTION_FAILED' })
  await assert.rejects(seal(Buffer.from('not a pdf'), { ...protection, password: 'a' }), { code: 'PROTECTION_FAILED' })
})

test('a recovery copy opens with any password of the document and is not readable without', async () => {
  const protection = await readProtection(await encryptedPdf('x', 'encrypt=aes-256,user-password=open,owner-password=own'), 'open')
  const sealed = sealRecovery(Buffer.from('typed text'), protection)
  assert.equal(sealed.includes('typed text'), false)
  assert.equal(Buffer.from(protection.envelope).includes(protection.recoveryKey), false)
  assert.equal(await openEnvelope(protection.envelope, 'wrong'), null)
  for (const password of ['open', 'own']) assert.equal(openRecovery(sealed, await openEnvelope(protection.envelope, password)).toString(), 'typed text')
  assert.throws(() => openRecovery(sealed.subarray(0, -1), protection), { code: 'RECOVERY_DAMAGED' })
})

test('the window saves a protected document back to its file', async () => {
  const { invoke, tempFile } = loadMain()
  const target = tempFile('protected.pdf', await encryptedPdf('Mine', 'encrypt=aes-256,user-password=open,owner-password=own'))
  const { data, protection } = await invoke('pdf:unlock', fs.readFileSync(target), 'open')
  assert.deepEqual(Object.keys(protection).sort(), ['id', 'locked', 'mayEdit', 'needsPassword'], 'no password goes to the page')
  const save = (id) => invoke('pdf:save', { data, path: target, name: 'protected.pdf', forceDialog: false, protection: id })
  await save(protection.id)
  assert.equal((await unlockPdf(fs.readFileSync(target), 'open')).status, 'unlocked')
  const before = fs.readFileSync(target)
  await assert.rejects(save('unknown'), /PROTECTION_FAILED/)
  assert.deepEqual(fs.readFileSync(target), before, 'nothing is written without the password')
})

test('changing and removing a password', async () => {
  const { invoke, send, tempFile } = loadMain()
  const target = tempFile('change.pdf')
  const data = await plainPdf()
  const everything = { print: true, copy: true, edit: true, comment: true, form: true }
  const save = async (id) => { await invoke('pdf:save', { data, path: target, name: 'change.pdf', forceDialog: false, protection: id }); return fs.readFileSync(target) }

  const first = (await invoke('pdf:change-protection', null, { openPassword: 'a,"b"', ownerPassword: '', allow: everything }, '')).protection
  assert.equal(first.locked, false)
  assert.equal((await unlockPdf(await save(first.id), 'a,"b"')).status, 'unlocked')

  // Restrictions somebody else set need their password.
  const restricted = await encryptedPdf('x', 'encrypt=aes-256,user-password=open,owner-password=own,permissions=-44')
  const { protection } = await invoke('pdf:unlock', restricted, 'open')
  assert.equal(protection.locked, true)
  assert.equal((await invoke('pdf:change-protection', protection.id, null, 'open')).status, 'wrong-password')
  assert.deepEqual(await invoke('pdf:change-protection', protection.id, null, 'own'), { status: 'changed', protection: null })
  assert.equal((await unlockPdf(await save(undefined), '')).status, 'none')

  send('pdf:protection', null)
  await assert.rejects(save(first.id), /PROTECTION_FAILED/, 'a closed document leaves no password behind')
})

test('recovery copies of a protected document through the window', async () => {
  const { invoke } = loadMain()
  const { protection } = await invoke('pdf:unlock', await encryptedPdf('x', 'encrypt=aes-256,user-password=open,owner-password=own'), 'open')
  const sealed = await invoke('pdf:seal-recovery', protection.id, [Buffer.from('base'), Buffer.from('edits')])
  assert.equal((await invoke('pdf:open-recovery', sealed.envelope, sealed.parts, '')).status, 'needs-password')
  assert.equal((await invoke('pdf:open-recovery', sealed.envelope, sealed.parts, 'no')).status, 'wrong-password')
  const opened = await invoke('pdf:open-recovery', sealed.envelope, sealed.parts, 'open')
  assert.deepEqual(opened.parts.map(String), ['base', 'edits'])
  assert.equal(opened.protection.needsPassword, true)
})

test('protected files that are added ask for their password', async () => {
  const { invoke, window } = loadMain()
  const base = await plainPdf()
  const secret = await encryptedPdf('From a protected file', 'encrypt=aes-256,user-password=open,owner-password=own')
  try {
    window.passwords = ['wrong', 'open']
    const added = await invoke('pdf:insert-dropped-files', base, 1, [{ name: 'secret.pdf', data: secret }])
    assert.deepEqual(window.asked, [['secret.pdf', false], ['secret.pdf', true]])
    assert.match((await pageTexts(added.data))[1], /From a protected file/)
    // Cancelling skips that file and keeps the others.
    window.passwords = [null]
    const partly = await invoke('pdf:insert-dropped-files', base, 1, [{ name: 'secret.pdf', data: secret }, { name: 'plain.pdf', data: base }])
    assert.equal(partly.added, 1)
    assert.deepEqual(partly.skipped.map(({ name, code }) => [name, code]), [['secret.pdf', 'PASSWORD_REQUIRED']])
  } finally {
    window.passwords = null
  }
})

test('protected Office files are decrypted for adding', async () => {
  const zip = new (require('jszip'))()
  zip.file('[Content_Types].xml', '<Types/>')
  const plain = await zip.generateAsync({ type: 'nodebuffer' })
  const asked = []
  const answers = ['no', 'yes']
  const ask = async (name, wrong) => { asked.push(wrong); return answers.shift() ?? null }
  const result = await readProtected(officeCrypto.encrypt(plain, { password: 'yes' }), 'a.docx', ask)
  assert.deepEqual(result, { data: plain, unlocked: true })
  assert.deepEqual(asked, [false, true])
  await assert.rejects(readProtected(officeCrypto.encrypt(plain, { password: 'yes' }), 'a.docx'), { code: 'PASSWORD_REQUIRED' })
  assert.deepEqual(await readProtected(plain, 'a.docx', ask), { data: plain, unlocked: false })
})
