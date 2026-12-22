'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const test = require('node:test')

const root = path.resolve(__dirname, '..')

for (const mode of ['docs', 'calc', 'pdf', 'image', 'video']) {
  test(`the staged ${mode} backend has a silent direct-print path`, () => {
    const backend = fs.readFileSync(path.join(root, 'modules', mode, 'electron', 'main.cjs'), 'utf8')
    assert.match(backend, /silent:\s*true/)
    assert.doesNotMatch(backend, /silent:\s*false/)
    assert.match(backend, /getPrintersAsync/)
  })
}

test('the system default printer is kept; another one is only suggested when there is no default', async () => {
  const source = (folder, file) => require(path.join(root, '..', folder, 'electron', file))
  const idle = { 'printer-state': '3', 'printer-is-accepting-jobs': 'true' }
  const printers = [
    { name: 'paused', displayName: 'Paused', options: { ...idle, 'printer-state': '5' } },
    { name: 'first', displayName: 'First', options: idle },
    { name: 'default', displayName: 'Default', options: idle },
  ]
  const contents = { getPrintersAsync: async () => printers }

  const calc = source('simple_calc_source', 'default-printer.cjs')
  const listed = await calc.listPrinters(contents, { defaultPrinter: async () => 'default' })
  assert.deepEqual(listed.filter((printer) => printer.isDefault).map((printer) => printer.name), ['default'])
  assert.equal(listed.some((printer) => printer.suggested), false)
  const without = await calc.listPrinters(contents, { defaultPrinter: async () => '' })
  assert.deepEqual(without.filter((printer) => printer.suggested).map((printer) => printer.name), ['first'])

  const image = source('simple_image_source', 'default-printer.cjs')
  assert.equal(image.printerChoices(printers, 'default', 'first').selected, 'default')
  assert.equal(image.printerChoices(printers, '', '').selected, 'first')

  const video = source('simple_video_source', 'video-print.cjs')
  assert.equal(video.preferredPrinter(video.describePrinters(printers, 'default', 'linux')).name, 'default')
  assert.equal(video.preferredPrinter(video.describePrinters(printers, '', 'linux')).name, 'first')
})

test('packaged preview smoke never submits a physical print job', () => {
  const smoke = fs.readFileSync(path.join(root, 'scripts', 'print-smoke.cjs'), 'utf8')
  const submissionPatterns = [
    /video-print-action'\)\.click\(\)/,
    /#print-submit'\)\.click\(\)/,
    /primary-action'\)\.click\(\)/,
    /System preview'\)\.click\(\)/,
    /image-print-dialog \.print-submit'\)\.click\(\)/,
  ]
  for (const pattern of submissionPatterns) assert.doesNotMatch(smoke, pattern)
  assert.match(smoke, /final submission intentionally skipped/i)
})
