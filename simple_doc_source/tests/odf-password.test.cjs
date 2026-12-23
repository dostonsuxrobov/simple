'use strict'

const assert = require('node:assert/strict')
const crypto = require('node:crypto')
const test = require('node:test')
const JSZip = require('jszip')
const { decryptOdf, isEncryptedOdf } = require('../electron/simple-io/odf-password.cjs')
const { encryptOdf, sampleOdt } = require('./odf-fixtures.cjs')

const password = 'пароль & 1'
const read = async (bytes, name) => (await JSZip.loadAsync(bytes)).file(name).async('nodebuffer')
const kinds = ['aes', 'package', 'package-pbkdf2', ...(crypto.getCiphers().includes('bf-cfb') ? ['blowfish'] : [])]

test('a document is recognized as encrypted only when it is', async () => {
  const plain = await sampleOdt()
  assert.equal(await isEncryptedOdf(plain), false)
  assert.equal(await isEncryptedOdf(Buffer.from('PK not a package')), false)
  assert.deepEqual(await decryptOdf(plain, 'any'), plain)
  for (const kind of kinds) assert.equal(await isEncryptedOdf(new Uint8Array(await encryptOdf(plain, password, kind))), true, kind)
})

for (const kind of kinds) {
  test(`${kind}: the right password opens it, a wrong one is told apart from damage`, async () => {
    const plain = await sampleOdt('Zażółć')
    const sealed = await encryptOdf(plain, password, kind)
    const opened = await decryptOdf(sealed, password)
    for (const name of ['content.xml', 'styles.xml', 'Pictures/a & b.bin']) assert.deepEqual(await read(opened, name), await read(plain, name), name)
    assert.doesNotMatch((await read(opened, 'META-INF/manifest.xml')).toString(), /encryption-data/)
    assert.equal(await isEncryptedOdf(opened), false)
    for (const wrong of ['пароль', '', null]) await assert.rejects(decryptOdf(sealed, wrong), { code: 'WRONG_PASSWORD' })
    await assert.rejects(decryptOdf(sealed.subarray(0, sealed.length - 300), password), { code: 'PROTECTED_DAMAGED' })
  })
}

test('a part that is broken is not blamed on the password', async () => {
  const archive = await JSZip.loadAsync(await encryptOdf(await sampleOdt(), password))
  archive.file('Pictures/a & b.bin', crypto.randomBytes(5024))
  await assert.rejects(decryptOdf(await archive.generateAsync({ type: 'nodebuffer' }), password), { code: 'PROTECTED_DAMAGED' })
})

test('files for a certificate and absurd amounts of work are refused', async () => {
  const change = async (kind, from, to) => {
    const archive = await JSZip.loadAsync(await encryptOdf(await sampleOdt(), password, kind))
    archive.file('META-INF/manifest.xml', (await archive.file('META-INF/manifest.xml').async('string')).replaceAll(from, to))
    return archive.generateAsync({ type: 'nodebuffer' })
  }
  await assert.rejects(decryptOdf(await change('aes', '="PBKDF2"', '="PGP"'), password), /OpenPGP/)
  await assert.rejects(decryptOdf(await change('aes', 'iteration-count="100000"', 'iteration-count="2000000000"'), password), { code: 'PROTECTED_UNSUPPORTED' })
  await assert.rejects(decryptOdf(await change('package', 'argon2-memory="65536"', 'argon2-memory="99999999"'), password), { code: 'PROTECTED_UNSUPPORTED' })
})
