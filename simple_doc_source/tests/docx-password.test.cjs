'use strict'
const test = require('node:test')
const assert = require('node:assert/strict')
const crypto = require('node:crypto')
const fs = require('node:fs')
const path = require('node:path')
const CFB = require('cfb')
const JSZip = require('jszip')
const library = require('officecrypto-tool')
const { decryptPackage, encryptPackage, isProtectedPackage } = require('../electron/docx-password.cjs')
const { sniffDocumentBytes, validateDocxBytes } = require('../electron/docx-files.cjs')
const { convertOfficeBytes } = require('../electron/office-converter.cjs')

const PASSWORD = 'Пароль 密码 #1'
const code = (promise) => promise.then(() => 'opened', (error) => error.code)

async function docx(padding = 0) {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  zip.file('word/document.xml', '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>Secret</w:t></w:r></w:p></w:body></w:document>')
  if (padding) zip.file('word/media/image1.bin', crypto.randomBytes(padding))
  return zip.generateAsync({ type: 'nodebuffer' })
}

/** The file with one of its streams changed. */
function withStream(bytes, name, change) {
  const container = CFB.read(bytes, { type: 'buffer' })
  const entry = CFB.find(container, name)
  entry.content = change(Buffer.from(entry.content))
  entry.size = entry.content.length
  return Buffer.from(CFB.write(container, { type: 'buffer' }))
}
const withInfo = (bytes, change) => withStream(bytes, '/EncryptionInfo', (info) => Buffer.concat([info.subarray(0, 8), Buffer.from(change(info.subarray(8).toString('utf8')))]))

test('a protected document comes back byte for byte, whatever its size', async () => {
  // Past about 7 MB an OLE file needs a second level of sector lists.
  for (const padding of [0, 5000, 9_000_000]) {
    const plain = await docx(padding)
    const sealed = encryptPackage(plain, PASSWORD)
    assert.ok(isProtectedPackage(sealed))
    assert.ok(!sealed.includes('word/document.xml'))
    const opened = await decryptPackage(sealed, PASSWORD)
    assert.ok(opened.equals(plain))
    assert.equal(sniffDocumentBytes(validateDocxBytes(opened)), 'word')
    assert.ok((await library.decrypt(sealed, { password: PASSWORD })).equals(plain))
  }
})

test('both kinds of Word encryption open, and a wrong password is told from a damaged file', async () => {
  const plain = await docx()
  for (const sealed of [library.encrypt(plain, { password: PASSWORD }), library.encrypt(plain, { password: PASSWORD, type: 'standard' })]) {
    assert.ok((await decryptPackage(sealed, PASSWORD)).equals(plain))
    for (const wrong of ['пароль', PASSWORD + ' ', '', undefined]) assert.equal(await code(decryptPackage(sealed, wrong)), 'WRONG_PASSWORD')
    assert.equal(await code(decryptPackage(withStream(sealed, '/EncryptedPackage', (bytes) => bytes.subarray(0, 200)), PASSWORD)), 'PROTECTED_DAMAGED')
    assert.equal(await code(decryptPackage(withStream(sealed, '/EncryptionInfo', (bytes) => bytes.subarray(0, 30)), PASSWORD)), 'PROTECTED_DAMAGED')
  }
})

test('files with a certificate open by password; endless work and rights management are refused', async () => {
  const plain = await docx()
  const sealed = encryptPackage(plain, PASSWORD)
  const certified = withInfo(sealed, (xml) => xml.replace('</keyEncryptors>', '<keyEncryptor uri="http://schemas.microsoft.com/office/2006/keyEncryptor/certificate"><c:encryptedKey encryptedKeyValue="AAAA" X509Certificate="AAAA" certVerifier="AAAA"/></keyEncryptor></keyEncryptors>'))
  assert.ok((await decryptPackage(certified, PASSWORD)).equals(plain))
  const endless = withInfo(sealed, (xml) => xml.replace(/spinCount="\d+"/, 'spinCount="4000000000"'))
  assert.equal(await code(decryptPackage(endless, PASSWORD)), 'PROTECTED_UNSUPPORTED')
  const container = CFB.utils.cfb_new()
  CFB.utils.cfb_add(container, '/EncryptedPackage', Buffer.alloc(600))
  const managed = Buffer.from(CFB.write(container, { type: 'buffer' }))
  assert.ok(isProtectedPackage(managed))
  assert.equal(await code(decryptPackage(managed, PASSWORD)), 'PROTECTED_UNSUPPORTED')
})

test('the container has the parts the format asks for, in directory order', async () => {
  const container = CFB.read(encryptPackage(await docx(), PASSWORD), { type: 'buffer' })
  const names = container.FullPaths.map((name) => name.replace(/^Root Entry/, ''))
  // (cfb signs every file it writes with a four-byte stream of its own.)
  assert.deepEqual(names.filter((name) => !name.endsWith('/') && !name.includes('Sh33tJ5')), [
    '/\x06DataSpaces/Version', '/\x06DataSpaces/DataSpaceMap', '/\x06DataSpaces/DataSpaceInfo/StrongEncryptionDataSpace',
    '/\x06DataSpaces/TransformInfo/StrongEncryptionTransform/\x06Primary', '/EncryptionInfo', '/EncryptedPackage',
  ])
  const map = Buffer.from(CFB.find(container, '/\x06DataSpaces/DataSpaceMap').content)
  assert.equal(map.readUInt32LE(0), 8)
  assert.equal(map.readUInt32LE(8), 0x68)
  assert.equal(map.length, 8 + 0x68)
  const primary = Buffer.from(CFB.find(container, '/\x06DataSpaces/TransformInfo/StrongEncryptionTransform/\x06Primary').content)
  assert.equal(primary.readUInt32LE(0), 0x58)
})

test('ordinary files are not taken for protected ones', async () => {
  assert.equal(isProtectedPackage(await docx()), false)
  const container = CFB.utils.cfb_new()
  CFB.utils.cfb_add(container, '/WordDocument', Buffer.alloc(5000))
  assert.equal(isProtectedPackage(Buffer.from(CFB.write(container, { type: 'buffer' }))), false)
  assert.throws(() => encryptPackage(Buffer.from('PK'), ''), /1 to 255/)
  assert.throws(() => encryptPackage(Buffer.from('PK'), 'x'.repeat(256)), /1 to 255/)
})

test('a protected document never reaches the conversion cache, a page view or a log', async () => {
  let runs = 0
  const run = async (_executable, args) => {
    runs += 1
    fs.writeFileSync(path.join(args[args.indexOf('--outdir') + 1], 'document.doc'), Buffer.from([0xd0, 0xcf, 0x11, 0xe0, 0xa1, 0xb1, 0x1a, 0xe1]))
  }
  const input = { bytes: await docx(), inputExtension: 'docx', outputExtension: 'doc' }
  for (let round = 0; round < 2; round += 1) await convertOfficeBytes(input, { executable: process.execPath, run, cache: false })
  assert.equal(runs, 2)
  const main = fs.readFileSync(path.join(__dirname, '../electron/main.cjs'), 'utf8')
  assert.match(main, /originalLayout: undefined, sourceHash/)
  assert.match(main, /\{ cache: !protection \}/)
  assert.doesNotMatch(main, /console\.[a-z]+\([^)]*password/i)
})
