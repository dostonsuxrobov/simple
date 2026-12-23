const legacyDoc = require('./legacy-doc.cjs')
const { OPEN_FORMATS } = require('./docx-files.cjs')

/** What the module opens; ../../simple/scripts/verify.cjs compares it with the unified app's routing. */
const SUPPORTED_EXTENSIONS = new Set(Object.keys(OPEN_FORMATS))

module.exports = {
  SUPPORTED_EXTENSIONS,
  ...legacyDoc,
}
