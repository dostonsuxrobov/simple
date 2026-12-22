const test = require('node:test')
const assert = require('node:assert/strict')
const { EventEmitter } = require('node:events')
const { PassThrough } = require('node:stream')
const fs = require('node:fs/promises')
const os = require('node:os')
const path = require('node:path')
const { installedDictionaries, parseAnswer } = require('../electron/spelling-pipe.cjs')
const { createSpellHost } = require('../electron/spelling.cjs')
const { findExecutable } = require('../electron/find-executable.cjs')

const listDictionaries = (names) => (_command, args, _options, done) => { assert.deepEqual(args, ['dump', 'dicts']); done(null, names.join('\n')) }

/** A checker that speaks the pipe protocol, answering in two chunks to prove lines are reassembled. */
function fakeChecker(known, log) {
  return (command, args, options) => {
    assert.equal(options.shell, false)
    log.starts.push([command, ...args])
    const child = new EventEmitter()
    child.stdin = new PassThrough()
    child.stdout = new PassThrough()
    child.kill = () => { log.kills += 1; child.emit('exit', null, 'SIGTERM') }
    child.stdout.write('@(#) International Ispell (fake)\n')
    let suggesting = !args.includes('--dont-suggest')
    let pending = ''
    child.stdin.on('data', (data) => {
      pending += data
      const lines = pending.split('\n')
      pending = lines.pop()
      for (const line of lines) {
        log.lines.push(line)
        if (line.startsWith('$$cs suggest,')) suggesting = line.endsWith('true')
        if (line[0] !== '^') continue
        const word = line.slice(1)
        const answer = known.has(word) ? '\n' : suggesting ? `& ${word} 2 1: ${word}er, ${word}'s\n\n` : `# ${word} 1\n\n`
        child.stdout.write(answer.slice(0, 1))
        if (answer.length > 1) child.stdout.write(answer.slice(1))
      }
    })
    log.child = child
    return child
  }
}

const hostWith = (known, extra = {}) => {
  const log = { starts: [], lines: [], kills: 0 }
  const host = createSpellHost({ platform: 'linux', find: async (name) => (name === 'aspell' ? '/usr/bin/aspell' : null), execFile: listDictionaries(['en', 'en_US', 'en_US-w_accents', 'de_DE']), folders: [], spawn: fakeChecker(new Set(known), log), ...extra })
  return { host, log }
}

test('the pipe checker keeps one process, checks each word once and answers in order', async () => {
  const { host, log } = hostWith(['hello', 'naive', "don't"])
  assert.deepEqual(await host.languages(), ['de-DE', 'en', 'en-US'])
  assert.equal(host.source, 'system')
  const [first, second] = await Promise.all([
    host.check(['hello', 'wrld', '', 'don’t', 'naïve', 'wrld'], 'en-US'),
    host.check(['teh', 'hello'], 'en-US'),
  ])
  assert.deepEqual(first, { language: 'en-US', misspelled: [false, true, false, false, false, true] })
  assert.deepEqual(second.misspelled, [true, false])
  assert.deepEqual((await host.suggest('wrld', 'en-US')).suggestions, ['wrlder', "wrld's"])
  assert.deepEqual((await host.check(['wrld'], 'en-US')).misspelled, [true])
  assert.equal(log.starts.length, 1)
  assert.deepEqual(log.starts[0], ['/usr/bin/aspell', '-a', '-l', 'en_US', '--encoding=utf-8', '--mode=none', '--dont-suggest'])
  assert.equal(log.lines.filter((line) => line === '^wrld').length, 3, 'a repeated word is sent once per request')
  assert.equal(await host.check(['x'], 'ja-JP'), null)
  host.dispose()
  assert.equal(log.kills, 1)
  assert.equal(await host.check(['hello'], 'en-US'), null)
  assert.equal(log.starts.length, 1, 'nothing starts after quitting')
})

test('a missing or failing checker never throws', async () => {
  const missing = createSpellHost({ platform: 'linux', find: async () => null, folders: [] })
  assert.equal(await missing.languages(), null)
  assert.equal(await missing.check(['x'], 'en-US'), null)
  assert.equal(await missing.suggest('x', 'en-US'), null)
  assert.equal(missing.available, false)
  const gone = hostWith([], { spawn: () => { const child = new EventEmitter(); child.stdin = new PassThrough(); child.stdout = new PassThrough(); child.kill = () => {}; setImmediate(() => child.emit('error', new Error('ENOENT'))); return child } }).host
  for (let index = 0; index < 4; index += 1) assert.equal(await gone.check(['x'], 'en-US'), null)
  assert.equal(gone.available, false, 'three failures switch it off')
  const { host, log } = hostWith(['ok'])
  assert.deepEqual((await host.check(['ok'], 'en-US')).misspelled, [false])
  log.child.emit('exit', 1)
  assert.deepEqual((await host.check(['ok'], 'en-US')).misspelled, [false], 'a crashed checker is started again')
  assert.equal(log.starts.length, 2)
  host.dispose()
})

test('a checker that stops answering is given up on in time', async () => {
  const { host } = hostWith([], { requestTimeoutMs: 40, spawn: () => { const child = new EventEmitter(); child.stdin = new PassThrough(); child.stdout = new PassThrough(); child.kill = () => {}; return child } })
  assert.equal(await host.check(['x'], 'en-US'), null)
  host.dispose()
})

test('Hunspell dictionaries come from their folders, and answers are parsed', async (t) => {
  const folder = await fs.mkdtemp(path.join(os.tmpdir(), 'simple-hunspell-'))
  t.after(() => fs.rm(folder, { recursive: true, force: true }))
  for (const name of ['en_US.aff', 'en_US.dic', 'hyph_en_US.dic', 'pl_PL.dic', 'sr_Latn_RS.aff', 'sr_Latn_RS.dic']) await fs.writeFile(path.join(folder, name), '')
  const found = await installedDictionaries({ find: async (name) => (name === 'hunspell' ? '/usr/bin/hunspell' : null), folders: [folder, path.join(folder, 'missing')] })
  assert.deepEqual([...found.keys()].sort(), ['en-US', 'sr-Latn-RS'])
  assert.equal(found.get('en-US').dictionary, path.join(folder, 'en_US'))
  assert.deepEqual(parseAnswer([]), { misspelled: false, suggestions: [] })
  assert.deepEqual(parseAnswer(['*', '+ RUN']), { misspelled: false, suggestions: [] })
  assert.deepEqual(parseAnswer(['& teh 2 1: the, tech']), { misspelled: true, suggestions: ['the', 'tech'] })
  assert.deepEqual(parseAnswer(['# qzx 1']), { misspelled: true, suggestions: [] })
})

test('the installed Aspell finds and corrects English mistakes', async (t) => {
  const aspell = process.platform === 'win32' ? null : await findExecutable('aspell')
  const host = createSpellHost()
  t.after(() => host.dispose())
  if (!aspell || !(await host.languages())?.includes('en-US')) return t.skip('Aspell with en_US is not installed')
  const words = Array.from({ length: 900 }, (_item, index) => (index % 3 ? 'receive' : 'recieve'))
  assert.deepEqual((await host.check([...words, 'don’t', 'café', 'Привет', 'its'], 'en-US')).misspelled, [...words.map((word) => word === 'recieve'), false, false, false, false])
  assert.ok((await host.suggest('recieve', 'en-US')).suggestions.includes('receive'))
  assert.deepEqual((await host.check(['wrng', 'right'], 'en-US')).misspelled, [true, false], 'checking goes on after suggestions')
})
