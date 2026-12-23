'use strict'

/**
 * Sign a PDF with a digital certificate (PKCS #12, .p12 or .pfx), or make a self-signed one.
 * Nothing is locked unless lock is set. Passwords are used once and never kept.
 */
const forge = require('node-forge')
const { PDFArray, PDFDict, PDFDocument, PDFHexString, PDFName, PDFNumber, PDFString } = require('pdf-lib')
const { SignPdf } = require('@signpdf/signpdf')
const { Signer } = require('@signpdf/utils')
const { documentSignatureStatus } = require('./pdf-signatures.cjs')

const N = PDFName.of
/** Bytes kept free for the signature with its certificates. */
const SIGNATURE_BYTES = 16_384

function binary(bytes) {
  return Buffer.from(bytes).toString('binary')
}

function utf8(value) {
  try { return forge.util.decodeUtf8(value) } catch { return value }
}

function commonName(entity) {
  const attribute = entity.getField('CN') || entity.getField('O') || entity.getField('E')
  return attribute ? utf8(attribute.value) : 'Unknown'
}

/** The key and certificates of a .p12 file, the signer's own certificate first. */
function openCertificate(bytes, password) {
  let store
  let asn1
  try { asn1 = forge.asn1.fromDer(binary(bytes)) } catch { throw new Error('This is not a certificate file. Choose a .p12 or .pfx file.') }
  try {
    store = forge.pkcs12.pkcs12FromAsn1(asn1, false, String(password ?? ''))
  } catch (error) {
    if (/password|MAC/i.test(error.message)) throw new Error('The password of the certificate is not right.')
    throw new Error('This certificate file cannot be read. Choose a .p12 or .pfx file with an RSA key.')
  }
  const bags = (type) => store.getBags({ bagType: type })[type] || []
  const key = [...bags(forge.pki.oids.pkcs8ShroudedKeyBag), ...bags(forge.pki.oids.keyBag)].map((bag) => bag.key).find(Boolean)
  const all = bags(forge.pki.oids.certBag).map((bag) => bag.cert).filter(Boolean)
  const own = key && all.find((one) => one.publicKey?.n && one.publicKey.n.compareTo(key.n) === 0)
  if (!own) throw new Error('This file holds no RSA certificate with its private key, so it cannot sign.')
  return { key, certificate: own, chain: [own, ...all.filter((one) => one !== own)] }
}

function describe(certificate) {
  const { notBefore, notAfter } = certificate.validity
  const now = Date.now()
  return {
    name: commonName(certificate.subject),
    issuer: commonName(certificate.issuer),
    selfSigned: certificate.isIssuer(certificate),
    validFrom: notBefore.toISOString(),
    validTo: notAfter.toISOString(),
    valid: now >= notBefore.getTime() && now <= notAfter.getTime(),
  }
}

function readCertificate(bytes, password) {
  return describe(openCertificate(bytes, password).certificate)
}

/** A certificate that vouches only for itself: it shows later changes, but no authority confirms the name. */
async function createCertificate({ name, password, years = 5 }) {
  const subject = String(name ?? '').trim()
  if (!subject) throw new Error('Enter the name for the certificate.')
  if (String(password ?? '').length < 6) throw new Error('Use a password of at least 6 characters.')
  const keys = await new Promise((resolve, reject) => forge.pki.rsa.generateKeyPair({ bits: 2048 }, (error, pair) => (error ? reject(error) : resolve(pair))))
  const certificate = forge.pki.createCertificate()
  certificate.publicKey = keys.publicKey
  // A leading zero keeps the number positive.
  certificate.serialNumber = `00${forge.util.bytesToHex(forge.random.getBytesSync(15))}`
  certificate.validity.notBefore = new Date(Date.now() - 60_000)
  certificate.validity.notAfter = new Date()
  certificate.validity.notAfter.setFullYear(certificate.validity.notAfter.getFullYear() + years)
  const names = [{ name: 'commonName', value: subject, valueTagClass: forge.asn1.Type.UTF8 }]
  certificate.setSubject(names)
  certificate.setIssuer(names)
  certificate.setExtensions([
    { name: 'basicConstraints', cA: false, critical: true },
    { name: 'keyUsage', digitalSignature: true, nonRepudiation: true, critical: true },
    { name: 'subjectKeyIdentifier' },
  ])
  certificate.sign(keys.privateKey, forge.md.sha256.create())
  const store = forge.pkcs12.toPkcs12Asn1(keys.privateKey, [certificate], String(password), { algorithm: 'aes256', count: 100_000, friendlyName: subject })
  return Buffer.from(forge.asn1.toDer(store).getBytes(), 'binary')
}

class CertificateSigner extends Signer {
  constructor(opened) {
    super()
    this.opened = opened
  }

  async sign(content, signingTime = new Date()) {
    const { key, certificate, chain } = this.opened
    const { oids } = forge.pki
    const message = forge.pkcs7.createSignedData()
    message.content = forge.util.createBuffer(binary(content))
    for (const one of chain) message.addCertificate(one)
    message.addSigner({
      key,
      // forge encodes UTF-8 names of a certificate it has read twice, and then no reader finds the signer's.
      issuer: certificate.issuer.attributes.map((one) => (one.valueTagClass === forge.asn1.Type.UTF8 ? { ...one, value: utf8(one.value) } : one)),
      serialNumber: certificate.serialNumber,
      digestAlgorithm: oids.sha256,
      authenticatedAttributes: [
        { type: oids.contentType, value: oids.data },
        { type: oids.signingTime, value: signingTime },
        { type: oids.messageDigest },
      ],
    })
    message.sign({ detached: true })
    return Buffer.from(forge.asn1.toDer(message.toAsn1()).getBytes(), 'binary')
  }
}

function addSignatureField(pdfDoc, { certificate, reason, lock, pageIndex, time }) {
  const { context, catalog } = pdfDoc
  const byteRange = PDFArray.withContext(context)
  byteRange.push(PDFNumber.of(0))
  // Wide enough for any offset; the signer writes the real numbers over them.
  for (let index = 0; index < 3; index += 1) byteRange.push(N('**********'))
  const signature = context.obj({ Type: 'Sig', Filter: 'Adobe.PPKLite', SubFilter: 'adbe.pkcs7.detached' })
  signature.set(N('ByteRange'), byteRange)
  signature.set(N('Contents'), PDFHexString.of('0'.repeat(SIGNATURE_BYTES * 2)))
  signature.set(N('M'), PDFString.fromDate(time))
  signature.set(N('Name'), PDFHexString.fromText(commonName(certificate.subject)))
  if (reason) signature.set(N('Reason'), PDFHexString.fromText(reason))
  const signatureRef = context.register(signature)
  if (lock) {
    signature.set(N('Reference'), context.obj([{ Type: 'SigRef', TransformMethod: 'DocMDP', TransformParams: { Type: 'TransformParams', P: 1, V: '1.2' } }]))
    const permissions = catalog.lookupMaybe(N('Perms'), PDFDict) ?? context.obj({})
    permissions.set(N('DocMDP'), signatureRef)
    catalog.set(N('Perms'), permissions)
  }

  const form = pdfDoc.getForm()
  const names = new Set(form.getFields().map((field) => field.getName()))
  let number = 1
  while (names.has(`Signature${number}`)) number += 1
  const page = pdfDoc.getPage(Math.max(0, Math.min(pdfDoc.getPageCount() - 1, Number(pageIndex) || 0)))
  // No box of its own: the picture on the page is what readers see.
  const widget = context.obj({ Type: 'Annot', Subtype: 'Widget', FT: 'Sig', Rect: [0, 0, 0, 0], F: 132 })
  widget.set(N('T'), PDFHexString.fromText(`Signature${number}`))
  widget.set(N('V'), signatureRef)
  widget.set(N('P'), page.ref)
  const widgetRef = context.register(widget)
  page.node.addAnnot(widgetRef)
  form.acroForm.addField(widgetRef)
  // Signatures exist; add to the file rather than rewrite it.
  form.acroForm.dict.set(N('SigFlags'), PDFNumber.of(3))
}

/** @returns {Promise<{ data: Buffer, certificate: ReturnType<typeof describe> }>} */
async function certifyPdf(bytes, { certificate: file, password, reason = '', lock = false, pageIndex = 0, time = new Date() }) {
  const opened = openCertificate(file, password)
  const about = describe(opened.certificate)
  if (!about.valid) throw new Error(`The certificate of ${about.name} is not valid today.`)
  const pdfDoc = await PDFDocument.load(bytes, { updateMetadata: false })
  if (documentSignatureStatus(pdfDoc).signed) throw new Error('This PDF is already signed. Certifying it again would break the signature it has.')
  if (pdfDoc.catalog.lookupMaybe(N('AcroForm'), PDFDict)?.has(N('XFA'))) throw new Error('Forms made with Adobe LiveCycle cannot be certified here.')
  addSignatureField(pdfDoc, { certificate: opened.certificate, reason: String(reason).trim().slice(0, 500), lock: lock === true, pageIndex, time })
  const prepared = Buffer.from(await pdfDoc.save({ useObjectStreams: false, updateFieldAppearances: false }))
  const data = await new SignPdf().sign(prepared, new CertificateSigner(opened), time)
  return { data, certificate: about }
}

module.exports = { certifyPdf, createCertificate, readCertificate }
