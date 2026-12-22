'use strict'

// Calc's entry to the shared LibreOffice engine (simple-io/office-engine.cjs): one search list
// for every platform, one private macro-free profile per job, and a timeout that ends the whole
// process tree. SIMPLE_FORCE_NO_OFFICE=1 makes the app (and the QA suites) behave exactly as on
// a machine without the optional engine, so the native fallbacks can be tested anywhere.
const engine = require('./simple-io/office-engine.cjs')

/** Conversions are never cached: a save always comes from the workbook it was asked for. */
const convertOfficeBytes = (input, options = {}) => engine.convertOfficeBytes(input, { cache: false, ...options })

/** Whether the local document engine (LibreOffice) can be used right now. Cheap: a few stat calls. */
async function officeEngineAvailable() {
  return Boolean(await engine.findOfficeConverter())
}

module.exports = {
  convertOfficeBytes,
  findOfficeConverter: engine.findOfficeConverter,
  officeEngineAvailable,
  officeEngineForcedOff: engine.isOfficeEngineForcedOff,
  runOfficeConverter: engine.runOfficeConverter,
}
