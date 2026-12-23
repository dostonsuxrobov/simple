'use strict'

// Encrypts an OpenDocument package the ways LibreOffice, OpenOffice and older programs do, for the tests.
// Written after LibreOffice's package code; no file from another program is involved.
const crypto = require('node:crypto')
const zlib = require('node:zlib')
const JSZip = require('jszip')

const hash = (algorithm, bytes) => crypto.createHash(algorithm).update(bytes).digest()
const xmlenc = 'http://www.w3.org/2001/04/xmlenc#'
const manifestNs = 'urn:oasis:names:tc:opendocument:xmlns:manifest:1.0'

/** `kind`: 'aes' (ODF 1.2), 'blowfish' (before), 'package' (LibreOffice 24.2: one Argon2id part) or 'package-pbkdf2'. */
async function encryptOdf(bytes, password, kind = 'aes') {
  const source = await JSZip.loadAsync(bytes)
  const mimetype = await source.file('mimetype').async('string')
  const whole = kind.startsWith('package')
  const old = kind === 'blowfish'
  const salt = crypto.randomBytes(16)
  const secret = hash(old ? 'sha1' : 'sha256', Buffer.from(password, 'utf8'))
  const size = old ? 16 : 32
  const iterations = old ? 1024 : 100_000
  const key = kind === 'package'
    ? Buffer.from(await require('hash-wasm').argon2id({ password: secret, salt, parallelism: 4, iterations: 3, memorySize: 65_536, hashLength: size, outputType: 'binary' }))
    : crypto.pbkdf2Sync(secret, salt, iterations, size, 'sha1')
  const output = new JSZip()
  output.file('mimetype', mimetype, { compression: 'STORE' })
  const entries = []
  const seal = (name, content, type) => {
    const packed = zlib.deflateRawSync(content)
    let data
    let vector
    let checksum = ''
    let algorithm
    if (whole) {
      vector = crypto.randomBytes(12)
      const cipher = crypto.createCipheriv('aes-256-gcm', key, vector)
      data = Buffer.concat([vector, cipher.update(packed), cipher.final(), cipher.getAuthTag()])
      algorithm = 'http://www.w3.org/2009/xmlenc11#aes256-gcm'
    } else if (old) {
      vector = crypto.randomBytes(8)
      const cipher = crypto.createCipheriv('bf-cfb', key, vector)
      data = Buffer.concat([cipher.update(packed), cipher.final()])
      checksum = ` manifest:checksum-type="SHA1/1K" manifest:checksum="${hash('sha1', packed.subarray(0, 1024)).toString('base64')}"`
      algorithm = 'Blowfish CFB'
    } else {
      vector = crypto.randomBytes(16)
      const missing = 16 - packed.length % 16
      const padding = crypto.randomBytes(missing)
      padding[missing - 1] = missing
      const cipher = crypto.createCipheriv('aes-256-cbc', key, vector).setAutoPadding(false)
      data = Buffer.concat([cipher.update(packed), cipher.update(padding), cipher.final()])
      checksum = ` manifest:checksum-type="${manifestNs}#sha256-1k" manifest:checksum="${hash('sha256', packed.subarray(0, 1024)).toString('base64')}"`
      algorithm = `${xmlenc}aes256-cbc`
    }
    output.file(name, data, { compression: 'STORE' })
    const derivation = kind === 'package'
      ? 'manifest:key-derivation-name="urn:org:documentfoundation:names:experimental:office:manifest:argon2id" manifest:key-size="32" loext:argon2-iterations="3" loext:argon2-memory="65536" loext:argon2-lanes="4"'
      : `manifest:key-derivation-name="PBKDF2"${old ? '' : ' manifest:key-size="32"'} manifest:iteration-count="${iterations}"`
    const start = old ? '' : `<manifest:start-key-generation manifest:start-key-generation-name="${xmlenc.replace('xmlenc#', 'xmlenc#')}sha256" manifest:key-size="32"/>`
    entries.push(` <manifest:file-entry manifest:full-path="${name.replaceAll('&', '&amp;')}" manifest:media-type="${type}" manifest:size="${content.length}"><manifest:encryption-data${checksum}><manifest:algorithm manifest:algorithm-name="${algorithm}" manifest:initialisation-vector="${vector.toString('base64')}"/>${start}<manifest:key-derivation ${derivation} manifest:salt="${salt.toString('base64')}"/></manifest:encryption-data></manifest:file-entry>`)
  }
  if (whole) seal('encrypted-package', Buffer.from(bytes), mimetype)
  else {
    entries.push(` <manifest:file-entry manifest:full-path="/" manifest:version="1.2" manifest:media-type="${mimetype}"/>`)
    for (const [name, file] of Object.entries(source.files)) {
      if (!file.dir && name !== 'mimetype' && name !== 'META-INF/manifest.xml') seal(name, await file.async('nodebuffer'), name.endsWith('.xml') ? 'text/xml' : '')
    }
  }
  output.file('META-INF/manifest.xml', `<?xml version="1.0" encoding="UTF-8"?>\n<manifest:manifest xmlns:manifest="${manifestNs}" manifest:version="1.2" xmlns:loext="urn:org:documentfoundation:names:experimental:office:xmlns:loext:1.0">\n${entries.join('\n')}\n</manifest:manifest>`)
  return output.generateAsync({ type: 'nodebuffer' })
}

/** A small text document. */
async function sampleOdt(text = 'Secret line') {
  const archive = new JSZip()
  archive.file('mimetype', 'application/vnd.oasis.opendocument.text', { compression: 'STORE' })
  archive.file('content.xml', `<?xml version="1.0" encoding="UTF-8"?><office:document-content xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" xmlns:text="urn:oasis:names:tc:opendocument:xmlns:text:1.0" office:version="1.2"><office:body><office:text><text:p>${text}</text:p></office:text></office:body></office:document-content>`)
  archive.file('styles.xml', '<?xml version="1.0" encoding="UTF-8"?><office:document-styles xmlns:office="urn:oasis:names:tc:opendocument:xmlns:office:1.0" office:version="1.2"/>')
  archive.file('Pictures/a & b.bin', crypto.randomBytes(5000))
  archive.file('META-INF/manifest.xml', `<?xml version="1.0" encoding="UTF-8"?><manifest:manifest xmlns:manifest="${manifestNs}" manifest:version="1.2"><manifest:file-entry manifest:full-path="/" manifest:media-type="application/vnd.oasis.opendocument.text"/><manifest:file-entry manifest:full-path="content.xml" manifest:media-type="text/xml"/></manifest:manifest>`)
  return archive.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

module.exports = { encryptOdf, sampleOdt }
