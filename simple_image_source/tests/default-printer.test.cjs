const test = require('node:test')
const assert = require('node:assert/strict')
const {
  directPrintOptions,
  printFailureMessage,
  printerChoices,
  resolvePrinter,
  systemDefaultPrinter,
} = require('../electron/default-printer.cjs')

const cups = (name, state = '3', accepting = 'true') => ({ name, displayName: name, options: { 'printer-state': state, 'printer-is-accepting-jobs': accepting } })

test('directPrintOptions suppresses native UI and names a printer only when one was chosen', () => {
  const original = { silent: false, deviceName: 'Wrong_Queue', printBackground: true, copies: 2 }
  assert.deepEqual(directPrintOptions(original), { silent: true, printBackground: true, copies: 2 })
  assert.equal(directPrintOptions(original, 'Office').deviceName, 'Office')
  assert.equal(original.silent, false)
})

test('the system default is read from CUPS and from the Windows registry', async () => {
  const answer = (output) => ({ execute: async () => output })
  assert.equal(await systemDefaultPrinter({ platform: 'linux', ...answer('system default destination: Office_1\n') }), 'Office_1')
  assert.equal(await systemDefaultPrinter({ platform: 'linux', ...answer('no system default destination\n') }), '')
  assert.equal(await systemDefaultPrinter({ platform: 'win32', ...answer('\r\nHKEY_CURRENT_USER\\x\r\n    Device    REG_SZ    HP Laser, 2nd floor,winspool,Ne01:\r\n\r\n') }), 'HP Laser, 2nd floor')
  assert.equal(await systemDefaultPrinter({ platform: 'win32', ...answer('') }), '')
})

test('the print window starts on the default, else the last used, else a printer that takes jobs', () => {
  const printers = [cups('Old_Raw', '5', 'false'), cups('Brother@host.local'), cups('SHARP_MX')]
  assert.equal(printerChoices(printers, 'SHARP_MX', 'Brother@host.local').selected, 'SHARP_MX')
  assert.equal(printerChoices(printers, '', 'SHARP_MX').selected, 'SHARP_MX')
  assert.equal(printerChoices(printers, '', 'Old_Raw').selected, 'Brother@host.local', 'never a paused queue while another works')
  assert.equal(printerChoices([printers[0]]).selected, 'Old_Raw')
  assert.equal(printerChoices([]).selected, '')
  assert.deepEqual(printerChoices(printers, 'SHARP_MX').printers.map(({ label, ready, isDefault }) => [label, ready, isDefault]), [
    ['Old Raw', false, false], ['Brother on host.local', true, false], ['SHARP MX', true, true],
  ])
})

test('the queue is checked again right before the job is sent', async () => {
  const contents = (printers) => ({ getPrintersAsync: async () => printers })
  const none = async () => ''
  await assert.rejects(resolvePrinter(contents([]), 'Office', none), /No printers are installed/)
  await assert.rejects(resolvePrinter(contents([cups('Other')]), 'Office', none), /no longer available/)
  assert.equal(await resolvePrinter(contents([cups('Office')]), 'Office', none), 'Office')
  assert.equal(await resolvePrinter(contents([cups('Paused', '5'), cups('Office')]), '', none), 'Office', 'no default: a printer that takes jobs')
  assert.equal(await resolvePrinter({ getPrintersAsync: async () => { throw new Error('enumeration unavailable') } }, 'Office', none), 'Office')
})

test('print callback failures are made actionable on every system', () => {
  assert.match(printFailureMessage('Invalid printer settings'), /Choose a printer/)
  assert.match(printFailureMessage('printer offline', 'Office'), /"Office".*on and connected/)
  assert.match(printFailureMessage('paper size rejected', 'Office'), /"Office": paper size rejected/)
  for (const reason of ['', 'offline', 'x']) for (const printer of ['', 'Office']) assert.doesNotMatch(printFailureMessage(reason, printer), /Windows/)
})
