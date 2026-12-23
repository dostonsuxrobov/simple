'use strict'

const assert = require('node:assert/strict')
const { execFileSync } = require('node:child_process')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const test = require('node:test')
const { PDFDocument } = require('pdf-lib')
const { certifyPdf, createCertificate, readCertificate } = require('../electron/pdf-certify.cjs')
const { detectSignatures } = require('../electron/pdf-signatures.cjs')

const password = 'test-only-пароль'
const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-certify-'))
process.once('exit', () => fs.rmSync(folder, { recursive: true, force: true }))
const run = (command, args) => { try { return execFileSync(command, args, { encoding: 'utf8', stdio: ['ignore', 'pipe', 'pipe'] }) } catch (error) { if (error.code === 'ENOENT') return null; throw new Error(`${error.message} ${error.stdout} ${error.stderr}`) } }

async function sample() {
  const pdf = await PDFDocument.create()
  pdf.addPage([300, 300]).drawText('Contract', { x: 40, y: 200 })
  pdf.getForm().createTextField('Name').addToPage(pdf.getPage(0), { x: 40, y: 100, width: 100, height: 20 })
  return pdf.save()
}

let made
const certificate = () => (made ??= createCertificate({ name: 'Анна Müller', password }))

/** What poppler makes of the signature; null where it is not installed. */
function check(bytes, name) {
  const target = path.join(folder, name)
  fs.writeFileSync(target, bytes)
  // It ends with an error when a signature does not hold; what it printed is the answer.
  try { return run('pdfsig', ['-nocert', target]) } catch (error) { return error.message }
}

test('a self-made certificate signs a PDF that stays editable', async () => {
  const about = readCertificate(await certificate(), password)
  assert.equal(about.name, 'Анна Müller')
  assert.equal(about.selfSigned, true)
  assert.equal(about.valid, true)
  const { data } = await certifyPdf(await sample(), { certificate: await certificate(), password, reason: 'Проверено' })
  assert.deepEqual(detectSignatures(data), { signed: true, count: 1, intact: true })
  assert.equal(data.includes('/DocMDP'), false, 'nothing is locked unless asked')
  const report = check(data, 'plain.pdf')
  if (report) {
    assert.match(report, /Signature is Valid/)
    assert.match(report, /Total document signed/)
  }
  const pdf = await PDFDocument.load(data)
  assert.equal(pdf.getForm().getTextField('Name').getText(), undefined)
})

test('a change after signing is noticed', async () => {
  const { data } = await certifyPdf(await sample(), { certificate: await certificate(), password })
  const changed = Buffer.from(data)
  changed[changed.indexOf('300')] = 0x34
  const report = check(changed, 'changed.pdf')
  if (report) assert.match(report, /Digest Mismatch/)
})

test('locking is a choice of its own', async () => {
  const { data } = await certifyPdf(await sample(), { certificate: await certificate(), password, lock: true })
  assert.equal(detectSignatures(data).signed, true)
  assert.match(data.toString('latin1'), /\/TransformMethod \/DocMDP[\s\S]*\/P 1/)
  const report = check(data, 'locked.pdf')
  if (report) assert.match(report, /Signature is Valid/)
})

test('certificates made by OpenSSL work, with their chain', async (t) => {
  const at = (name) => path.join(folder, name)
  if (run('openssl', ['version']) === null) { t.skip('no openssl'); return }
  run('openssl', ['req', '-x509', '-newkey', 'rsa:2048', '-nodes', '-keyout', at('ca.key'), '-out', at('ca.pem'), '-days', '30', '-subj', '/CN=Test Authority'])
  run('openssl', ['req', '-newkey', 'rsa:2048', '-nodes', '-keyout', at('me.key'), '-out', at('me.csr'), '-subj', '/CN=Test Signer'])
  run('openssl', ['x509', '-req', '-in', at('me.csr'), '-CA', at('ca.pem'), '-CAkey', at('ca.key'), '-CAcreateserial', '-days', '30', '-out', at('me.pem')])
  run('openssl', ['pkcs12', '-export', '-inkey', at('me.key'), '-in', at('me.pem'), '-certfile', at('ca.pem'), '-out', at('me.p12'), '-passout', 'pass:abc123'])
  const { data, certificate: about } = await certifyPdf(await sample(), { certificate: fs.readFileSync(at('me.p12')), password: 'abc123' })
  assert.deepEqual([about.name, about.issuer, about.selfSigned], ['Test Signer', 'Test Authority', false])
  const report = check(data, 'openssl.pdf')
  if (report) assert.match(report, /Signature is Valid/)
  run('openssl', ['req', '-x509', '-newkey', 'ec', '-pkeyopt', 'ec_paramgen_curve:prime256v1', '-nodes', '-keyout', at('ec.key'), '-out', at('ec.pem'), '-days', '30', '-subj', '/CN=Curve'])
  run('openssl', ['pkcs12', '-export', '-inkey', at('ec.key'), '-in', at('ec.pem'), '-out', at('ec.p12'), '-passout', 'pass:abc123'])
  await assert.rejects(certifyPdf(await sample(), { certificate: fs.readFileSync(at('ec.p12')), password: 'abc123' }), /RSA/)
})

test('what cannot be certified says why', async () => {
  const file = await certificate()
  await assert.rejects(certifyPdf(await sample(), { certificate: file, password: 'wrong' }), /password of the certificate is not right/)
  await assert.rejects(certifyPdf(await sample(), { certificate: Buffer.from('no certificate'), password }), /not a certificate file/)
  const { data } = await certifyPdf(await sample(), { certificate: file, password })
  await assert.rejects(certifyPdf(data, { certificate: file, password }), /already signed/)
  await assert.rejects(createCertificate({ name: ' ', password }), /Enter the name/)
  await assert.rejects(createCertificate({ name: 'A', password: 'short' }), /at least 6/)
})
