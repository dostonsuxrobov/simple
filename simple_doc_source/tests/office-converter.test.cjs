const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs/promises')
const path = require('node:path')
const os = require('node:os')
const { fileURLToPath } = require('node:url')
const { clearDocumentConversions, convertOfficeBytes, findOfficeConverter, readDiskConversion, runOfficeConverter, storeDiskConversion } = require('../electron/office-converter.cjs')

test('Office conversion isolates source/profile and returns only a completed output', async () => {
  let folder
  const result = await convertOfficeBytes({ bytes: Buffer.from('original'), inputExtension: 'xls', outputExtension: 'xlsx', filter: 'Calc MS Excel 2007 XML' }, {
    executable: 'fixture-office',
    run: async (executable, args) => {
      assert.equal(executable, 'fixture-office')
      assert.ok(args.includes('--headless'))
      assert.ok(args.includes('xlsx:Calc MS Excel 2007 XML'))
      const inputPath = args.at(-1)
      folder = path.dirname(inputPath)
      const profilePath = fileURLToPath(args[0].replace('-env:UserInstallation=', ''))
      assert.equal(await fs.readFile(inputPath, 'utf8'), 'original')
      assert.match(await fs.readFile(path.join(profilePath, 'user', 'registrymodifications.xcu'), 'utf8'), /MacroSecurityLevel.*<value>3<\/value>/)
      const outputPath = args[args.indexOf('--outdir') + 1]
      await fs.writeFile(path.join(outputPath, 'document.xlsx'), 'converted')
    },
  })
  assert.equal(result.toString(), 'converted')
  await assert.rejects(fs.access(folder))
})

test('failed conversions remove temporary input and never claim a result', async () => {
  let folder
  await assert.rejects(convertOfficeBytes({ bytes: Buffer.from('original'), inputExtension: 'doc', outputExtension: 'docx' }, {
    executable: 'fixture-office',
    run: async (_executable, args) => { folder = path.dirname(args.at(-1)); throw new Error('conversion failed') },
  }), /conversion failed/)
  await assert.rejects(fs.access(folder))
})

test('conversion rejects unsafe extensions before launching the engine', async () => {
  await assert.rejects(convertOfficeBytes({ bytes: Buffer.from('original'), inputExtension: '../doc', outputExtension: 'docx' }, { executable: 'unused' }), /Unsupported/)
})

test('disk conversion cache checks content hash and signatures before reusing a result', async () => {
  const directory = await fs.mkdtemp(path.join(os.tmpdir(), 'simple-office-cache-test-'))
  const previous = process.env.LOCALAPPDATA
  process.env.LOCALAPPDATA = directory
  try {
    const bytes = Buffer.from('%PDF-1.7\nfixture content\n%%EOF')
    await storeDiskConversion('fixture-key', 'pdf', bytes)
    assert.deepEqual(await readDiskConversion('fixture-key', 'pdf'), bytes)
    assert.equal(await readDiskConversion('other-key', 'pdf'), null)
    const cacheDirectory = path.join(directory, 'simple', 'conversion-cache', 'v1')
    const file = (await fs.readdir(cacheDirectory)).find(name => name.endsWith('.pdf'))
    const corrupt = Buffer.from(bytes)
    corrupt[12] ^= 1
    await fs.writeFile(path.join(cacheDirectory, file), corrupt)
    assert.equal(await readDiskConversion('fixture-key', 'pdf'), null, 'same-size corruption must fail the hash check')

    // A document that gets a password must not stay readable here; other files are not touched.
    await storeDiskConversion('fixture-key', 'pdf', bytes)
    await storeDiskConversion('sheet-key', 'xlsx', Buffer.concat([Buffer.from('PK'), Buffer.alloc(40)]))
    await clearDocumentConversions()
    assert.equal(await readDiskConversion('fixture-key', 'pdf'), null)
    assert.ok(await readDiskConversion('sheet-key', 'xlsx'))
    assert.deepEqual((await fs.readdir(cacheDirectory)).map((name) => path.extname(name)).sort(), ['.json', '.xlsx'])
  } finally {
    if (previous === undefined) delete process.env.LOCALAPPDATA
    else process.env.LOCALAPPDATA = previous
    await fs.rm(directory, { recursive: true, force: true })
  }
})

const onUnix = process.platform === 'win32' ? { skip: 'process groups are POSIX only' } : {}

test('a conversion that takes too long ends with every process it started', onUnix, async (t) => {
  const folder = await fs.mkdtemp(path.join(os.tmpdir(), 'simple-office-timeout-'))
  t.after(() => fs.rm(folder, { recursive: true, force: true }))
  const script = path.join(folder, 'soffice')
  const pidFile = path.join(folder, 'pid')
  await fs.writeFile(script, `#!/bin/sh\nsleep 30 &\necho $! > "${pidFile}"\nwait\n`, { mode: 0o755 })
  const started = Date.now()
  await assert.rejects(runOfficeConverter(script, [], 400), /took too long/)
  assert.ok(Date.now() - started < 5000)
  const pid = Number(await fs.readFile(pidFile, 'utf8'))
  await new Promise((resolve) => setTimeout(resolve, 100))
  const state = await fs.readFile(`/proc/${pid}/stat`, 'utf8').then((text) => text.split(') ')[1][0], () => 'gone')
  assert.ok(['gone', 'Z'].includes(state), `the child is ${state}`)
})

test('LibreOffice is found on PATH and through SIMPLE_LIBREOFFICE_PATH', onUnix, async (t) => {
  const folder = await fs.mkdtemp(path.join(os.tmpdir(), 'simple-office-path-'))
  const previous = { PATH: process.env.PATH, SIMPLE_LIBREOFFICE_PATH: process.env.SIMPLE_LIBREOFFICE_PATH }
  t.after(async () => {
    for (const [name, value] of Object.entries(previous)) if (value === undefined) delete process.env[name]; else process.env[name] = value
    await fs.rm(folder, { recursive: true, force: true })
  })
  const program = path.join(folder, 'soffice')
  await fs.writeFile(program, '#!/bin/sh\n', { mode: 0o755 })
  delete process.env.SIMPLE_LIBREOFFICE_PATH
  process.env.PATH = `${folder}${path.delimiter}${previous.PATH}`
  assert.equal(await findOfficeConverter(), program)
  process.env.PATH = previous.PATH
  process.env.SIMPLE_LIBREOFFICE_PATH = program
  assert.equal(await findOfficeConverter(), program)
  await fs.chmod(program, 0o644)
  assert.notEqual(await findOfficeConverter(), program, 'a file that cannot run is not an engine')
})
