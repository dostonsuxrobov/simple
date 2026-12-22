'use strict'
// Which printer the print dialog selects and what it may offer (electron/printers.cjs).
const test = require('node:test')
const assert = require('node:assert/strict')
const { defaultPrinterName, preferredPrinter, printerCapabilityHints, printerSummaries } = require('../electron/printers.cjs')

// Options as Electron passes them on from CUPS.
const paused = { name: 'Raw', options: { 'printer-state': '5', 'printer-is-accepting-jobs': 'false', 'printer-type': '524292', 'print-color-mode': 'monochrome' } }
const laser = { name: 'Laser', displayName: 'Office laser', options: { 'printer-state': '3', 'printer-is-accepting-jobs': 'true', 'printer-type': '2134036', 'print-color-mode': 'monochrome' } }
const copier = { name: 'Copier', options: { 'printer-state': '3', 'printer-is-accepting-jobs': 'true', 'printer-type': '2142300', 'print-color-mode': 'color' } }

const lpstat = (error, stdout) => (command, args, options, done) => {
  assert.deepEqual([command, args, options.env.LC_ALL], ['lpstat', ['-d'], 'C'])
  done(error, stdout)
}

test('the system default is read from CUPS, and none is told apart from unknown', async () => {
  assert.equal(await defaultPrinterName({ platform: 'linux', run: lpstat(null, 'system default destination: Laser\n') }), 'Laser')
  assert.equal(await defaultPrinterName({ platform: 'linux', run: lpstat(null, 'no system default destination\n') }), '')
  assert.equal(await defaultPrinterName({ platform: 'linux', run: lpstat(new Error('ENOENT'), '') }), null)
  assert.equal(await defaultPrinterName({ platform: 'win32', run: () => assert.fail('Windows has no lpstat') }), null)
})

test('without a system default the first printer that takes jobs is selected', () => {
  assert.equal(preferredPrinter([paused, laser, copier], 'Copier'), copier)
  assert.equal(preferredPrinter([paused, laser, copier], ''), laser)
  assert.equal(preferredPrinter([paused, laser], 'Removed'), laser)
  assert.equal(preferredPrinter([paused], ''), paused)
  assert.equal(preferredPrinter([paused, laser], null), null, 'the system knows its default, Simple does not')
  assert.equal(preferredPrinter([], ''), null)
  const list = printerSummaries([paused, laser, copier], '')
  assert.deepEqual(list.map((printer) => [printer.name, printer.preferred, printer.isDefault, printer.ready]), [
    ['Raw', false, false, false], ['Laser', true, false, true], ['Copier', false, false, true],
  ])
  assert.equal(list[1].displayName, 'Office laser')
})

test('two-sided and colour printing come from the CUPS printer type', () => {
  assert.deepEqual(printerCapabilityHints(paused.options), { supportsDuplex: false, supportsColor: false })
  assert.deepEqual(printerCapabilityHints(laser.options), { supportsDuplex: true, supportsColor: false })
  assert.deepEqual(printerCapabilityHints(copier.options), { supportsDuplex: true, supportsColor: true })
  assert.deepEqual(printerCapabilityHints({}), { supportsDuplex: false, supportsColor: true }, 'nothing known, as on Windows')
})
