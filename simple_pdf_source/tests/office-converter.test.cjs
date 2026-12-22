'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const test = require('node:test')
const { findOfficeConverter, runOfficeConverter } = require('../electron/office-converter.cjs')

const alive = (pid) => {
  // A killed process whose parent has not collected it yet still answers signal 0.
  try { return !/^\d+ \(.*\) Z/.test(fs.readFileSync(`/proc/${pid}/stat`, 'utf8')) } catch { return false }
}

test('LibreOffice is found on PATH, but only as a program this user can run', { skip: process.platform === 'win32' }, async (t) => {
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-converter-'))
  const before = { PATH: process.env.PATH, SIMPLE_LIBREOFFICE_PATH: process.env.SIMPLE_LIBREOFFICE_PATH }
  t.after(() => {
    process.env.PATH = before.PATH
    if (before.SIMPLE_LIBREOFFICE_PATH !== undefined) process.env.SIMPLE_LIBREOFFICE_PATH = before.SIMPLE_LIBREOFFICE_PATH
    fs.rmSync(folder, { recursive: true, force: true })
  })
  delete process.env.SIMPLE_LIBREOFFICE_PATH
  for (const name of ['plain', 'program']) fs.mkdirSync(path.join(folder, name))
  fs.writeFileSync(path.join(folder, 'plain', 'soffice'), 'not a program', { mode: 0o644 })
  fs.writeFileSync(path.join(folder, 'program', 'libreoffice'), '#!/bin/sh\nexit 0\n', { mode: 0o755 })
  process.env.PATH = `relative:${folder}/plain:${folder}/program:${before.PATH}`
  assert.equal(await findOfficeConverter(), path.join(folder, 'program', 'libreoffice'))
})

test('a conversion that takes too long is stopped together with the programs it started', { skip: process.platform !== 'linux' }, async (t) => {
  const folder = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-converter-'))
  t.after(() => fs.rmSync(folder, { recursive: true, force: true }))
  const script = path.join(folder, 'soffice')
  fs.writeFileSync(script, `#!/bin/sh\nsleep 60 >/dev/null 2>&1 &\necho $! > "${folder}/child"\nwait\n`, { mode: 0o755 })
  await assert.rejects(runOfficeConverter(script, [], 700), /took too long/)
  const child = Number(fs.readFileSync(path.join(folder, 'child'), 'utf8'))
  await new Promise((resolve) => setTimeout(resolve, 200))
  assert.ok(child > 0)
  assert.equal(alive(child), false)
})
