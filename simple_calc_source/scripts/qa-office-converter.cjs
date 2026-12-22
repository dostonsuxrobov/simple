'use strict'

// LibreOffice on PATH is found and used (Linux, macOS), and a run that takes too long is ended
// with everything it started. A dummy soffice stands in: no LibreOffice is needed.
const assert = require('node:assert/strict')
const fs = require('node:fs/promises')
const os = require('node:os')
const path = require('node:path')

if (process.platform === 'win32') {
  console.log('Office converter QA skipped: the dummy engine is a shell script.')
  process.exit(0)
}

const alive = (pid) => { try { process.kill(pid, 0); return true } catch { return false } }

async function main() {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), 'simple-calc-office-qa-'))
  try {
    for (const key of ['SIMPLE_FORCE_NO_OFFICE', 'SIMPLE_LIBREOFFICE_PATH', 'SIMPLE_OFFICE_RUNTIME_DIR', 'LOCALAPPDATA', 'ProgramFiles', 'ProgramFiles(x86)']) delete process.env[key]
    const { convertOfficeBytes, findOfficeConverter, officeEngineAvailable, runOfficeConverter } = require('../electron/office-converter.cjs')
    const soffice = path.join(directory, 'soffice')
    // --convert-to <format> --outdir <folder> <input>, as LibreOffice takes them.
    await fs.writeFile(soffice, `#!/bin/sh
while [ $# -gt 1 ]; do
  case "$1" in --convert-to) to="\${2%%:*}"; shift;; --outdir) out="$2"; shift;; esac
  shift
done
{ printf 'PK\\003\\004'; cat "$1"; } > "$out/document.$to"
`, { mode: 0o755 })
    process.env.PATH = `${directory}${path.delimiter}${process.env.PATH}`
    assert.equal(await findOfficeConverter(), soffice)
    assert.equal(await officeEngineAvailable(), true)
    const input = Buffer.from('a workbook that is long enough to look like one')
    const converted = await convertOfficeBytes({ bytes: input, inputExtension: 'xlsx', outputExtension: 'ods', filter: 'calc8' })
    assert.deepEqual(converted.subarray(4), input)

    process.env.SIMPLE_FORCE_NO_OFFICE = '1'
    assert.equal(await findOfficeConverter(), null)
    await assert.rejects(convertOfficeBytes({ bytes: input, inputExtension: 'xlsx', outputExtension: 'ods' }), { code: 'NEEDS_OFFICE_ENGINE' })
    delete process.env.SIMPLE_FORCE_NO_OFFICE

    const slow = path.join(directory, 'slow')
    const pidFile = path.join(directory, 'pid')
    await fs.writeFile(slow, '#!/bin/sh\nsleep 60 &\necho $! > "$1"\nwait\n', { mode: 0o755 })
    await assert.rejects(runOfficeConverter(slow, [pidFile], 700), { code: 'CONVERSION_TIMEOUT' })
    const child = Number(await fs.readFile(pidFile, 'utf8'))
    for (let wait = 0; wait < 40 && alive(child); wait += 1) await new Promise((resolve) => setTimeout(resolve, 50))
    assert.equal(alive(child), false, 'the process the engine started is ended too')
    console.log('Office converter QA passed: found on PATH, converts, can be switched off, a timeout ends the whole process group.')
  } finally {
    await fs.rm(directory, { recursive: true, force: true })
  }
}

main().catch((error) => { console.error(error); process.exitCode = 1 })
