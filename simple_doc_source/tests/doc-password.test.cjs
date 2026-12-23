const test = require('node:test')
const assert = require('node:assert/strict')
const JSZip = require('jszip')
const WordExtractor = require('word-extractor')
const { decryptDoc, isProtectedDoc } = require('../electron/doc-password.cjs')
const { convertLegacyDocToDocx } = require('../electron/legacy-doc.cjs')
const { encryptDoc, container, sampleDoc, streamsOf } = require('./doc-fixtures.cjs')

const TEXT = `First line of the test. ${'Grüße, Šárka, Привет, 東京. '.repeat(60)}\rLast line.`
const KINDS = [['xor'], ['rc4'], ['cryptoapi', 128], ['cryptoapi', 40], ['cryptoapi', 56]]
const bodyOf = async (bytes) => (await new WordExtractor().extract(bytes)).getBody({ filterUnicode: false })

for (const [kind, bits] of KINDS) {
  test(`a .doc protected with ${kind} ${bits ?? ''} opens with its password only`, async () => {
    for (const password of ['test-one', 'a', 'fifteen-letters', 'Größe']) {
      const plain = sampleDoc(TEXT)
      const sealed = encryptDoc(plain, password, kind, bits)
      assert.equal(isProtectedDoc(sealed), true)
      assert.equal(isProtectedDoc(plain), false)
      assert.equal(sealed.includes(Buffer.from('First line', 'utf16le')), false)
      const opened = decryptDoc(sealed, password)
      assert.equal(isProtectedDoc(opened), false)
      assert.equal(await bodyOf(opened), await bodyOf(plain))
      assert.deepEqual(streamsOf(opened)['1Table'].subarray(700), streamsOf(plain)['1Table'].subarray(700))
      for (const wrong of ['test-two', 'A', '', 'fifteen-lettersx'.slice(1), `${password} `.repeat(2).slice(0, 14)]) assert.throws(() => decryptDoc(sealed, wrong), { code: 'WRONG_PASSWORD' }, wrong)
    }
  })

  test(`a damaged .doc protected with ${kind} ${bits ?? ''} is not called a wrong password`, () => {
    const streams = streamsOf(encryptDoc(sampleDoc(TEXT), 'test-one', kind, bits))
    const change = (edit) => { const copy = Object.fromEntries(Object.entries(streams).map(([name, content]) => [name, Buffer.from(content)])); edit(copy); return container(copy) }
    const broken = [
      change((parts) => { parts.WordDocument[0x1a5] ^= 0x40 }),
      change((parts) => { parts['1Table'] = parts['1Table'].subarray(0, 600) }),
      change((parts) => { parts.WordDocument = parts.WordDocument.subarray(0, 300) }),
      change((parts) => { delete parts['1Table'] }),
    ]
    for (const [index, bytes] of broken.entries()) assert.throws(() => decryptDoc(bytes, 'test-one'), { code: 'PROTECTED_DAMAGED' }, String(index))
  })
}

test('an XOR password counts to its 15th letter, as in Word', () => {
  const sealed = encryptDoc(sampleDoc(TEXT), 'fifteen-letters', 'xor')
  assert.ok(decryptDoc(sealed, 'fifteen-letters and more'))
})

test('unknown encryption and Word 95 files are refused before or with a clear reason', () => {
  const streams = streamsOf(encryptDoc(sampleDoc(TEXT), 'test-one', 'cryptoapi'))
  const table = Buffer.from(streams['1Table'])
  table.writeUInt32LE(0x660e, 20)
  assert.throws(() => decryptDoc(container({ ...streams, '1Table': table }), 'test-one'), { code: 'PROTECTED_UNSUPPORTED' })
  const other = Buffer.from(streams['1Table'])
  other.writeUInt16LE(9, 0)
  assert.throws(() => decryptDoc(container({ ...streams, '1Table': other }), 'test-one'), { code: 'PROTECTED_UNSUPPORTED' })
  assert.throws(() => isProtectedDoc(sampleDoc(TEXT, { 0: 0xa5dc, 10: 0x1300 })), { code: 'PROTECTED_UNSUPPORTED' })
  assert.equal(isProtectedDoc(Buffer.alloc(2000)), false)
})

test('a large protected .doc is decrypted in one short pass', () => {
  const plain = sampleDoc('A line of a long test document. '.repeat(250_000))
  const sealed = encryptDoc(plain, 'test-one', 'xor')
  const start = performance.now()
  decryptDoc(sealed, 'test-one')
  assert.ok(performance.now() - start < 5000)
})

test('decrypted text goes through the built-in reader, never an outside converter', async () => {
  const opened = decryptDoc(encryptDoc(sampleDoc(TEXT), 'test-one', 'rc4'), 'test-one')
  const converted = await convertLegacyDocToDocx(opened, { title: 'locked.doc', inMemory: true, convertOffice: () => { throw new Error('must not run') } })
  assert.equal(converted.conversionMethod, 'text')
  assert.match(converted.warnings[0], /only its text/)
  assert.doesNotMatch(converted.warnings.join(' '), /must not run/)
  const xml = await (await JSZip.loadAsync(converted.data)).file('word/document.xml').async('string')
  assert.match(xml, /First line of the test\. Grüße, Šárka, Привет, 東京/)
})
