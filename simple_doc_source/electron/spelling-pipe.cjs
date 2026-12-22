'use strict'
/**
 * Spell checking on Linux and macOS through the installed Aspell or Hunspell: one hidden
 * child process per language, speaking the ispell pipe protocol ("-a") over stdin and
 * stdout. No shell, no network, and nothing is written to the checkers' own dictionaries.
 *
 * Protocol: one word per line, prefixed with ^ so it is never read as a command. The
 * checker answers with zero or more lines and then an empty line: & and ? carry
 * suggestions, # means misspelled without suggestions, everything else is correct.
 */
const childProcess = require('node:child_process')
const fs = require('node:fs/promises')
const os = require('node:os')
const path = require('node:path')
const { findExecutable } = require('./find-executable.cjs')

const MAX_SUGGESTIONS = 8
const MAX_REMEMBERED_SUGGESTIONS = 2000
// en, en_US, sr_Latn_RS; never Aspell's variants (en_US-w_accents) or hyphenation files.
const DICTIONARY_NAME = /^[a-z]{2,3}(?:_[A-Z][a-z]{3})?(?:_[A-Z]{2})?$/

const tagOf = (name) => name.replace(/_/g, '-')

function hunspellFolders(env = process.env) {
  return [
    ...String(env.DICPATH || '').split(path.delimiter),
    '/usr/share/hunspell', '/usr/share/myspell', '/usr/share/myspell/dicts', '/usr/local/share/hunspell',
    path.join(os.homedir(), '.local', 'share', 'hunspell'), '/Library/Spelling', path.join(os.homedir(), 'Library', 'Spelling'),
  ].filter((folder) => path.isAbsolute(folder))
}

function runForText(execFile, command, args) {
  return new Promise((resolve) => {
    execFile(command, args, { timeout: 5000, maxBuffer: 1024 * 1024 }, (error, stdout) => resolve(error ? '' : String(stdout)))
  })
}

/** Installed dictionaries: Map of language tag -> { engine, command, dictionary }. */
async function installedDictionaries({ find = findExecutable, execFile = childProcess.execFile, folders = hunspellFolders() } = {}) {
  const found = new Map()
  const [aspell, hunspell] = await Promise.all([find('aspell'), find('hunspell')])
  if (hunspell) {
    for (const folder of folders) {
      const names = await fs.readdir(folder).catch(() => [])
      const present = new Set(names)
      for (const name of names) {
        const dictionary = name.endsWith('.dic') ? name.slice(0, -4) : ''
        if (DICTIONARY_NAME.test(dictionary) && present.has(`${dictionary}.aff`) && !found.has(tagOf(dictionary))) {
          found.set(tagOf(dictionary), { engine: 'hunspell', command: hunspell, dictionary: path.join(folder, dictionary) })
        }
      }
    }
  }
  // Aspell can check without computing suggestions, so it wins where both have a language.
  if (aspell) {
    for (const line of (await runForText(execFile, aspell, ['dump', 'dicts'])).split('\n')) {
      const dictionary = line.trim()
      if (DICTIONARY_NAME.test(dictionary)) found.set(tagOf(dictionary), { engine: 'aspell', command: aspell, dictionary })
    }
  }
  return found
}

function checkerArguments({ engine, dictionary }) {
  return engine === 'aspell'
    ? ['-a', '-l', dictionary, '--encoding=utf-8', '--mode=none', '--dont-suggest']
    : ['-a', '-i', 'utf-8', '-d', dictionary]
}

/** The word as the checker knows it: typewriter apostrophes, and for English no accents (naïve, café). */
function lookupForm(word, language) {
  let form = String(word).replace(/[‘’]/g, "'").replace(/[\s\p{Cc}]/gu, '')
  if (/^en\b/i.test(language)) form = form.normalize('NFD').replace(/\p{M}/gu, '').normalize('NFC')
  return form
}

/** One answer (the lines before the empty line). */
function parseAnswer(lines) {
  let misspelled = false
  let suggestions = []
  for (const line of lines) {
    if (line[0] === '#') misspelled = true
    else if (line[0] === '&' || line[0] === '?') {
      misspelled = true
      const list = line.slice(line.indexOf(':') + 1).split(',').map((item) => item.trim()).filter(Boolean)
      if (!suggestions.length) suggestions = list.slice(0, MAX_SUGGESTIONS)
    }
  }
  return { misspelled, suggestions }
}

/**
 * The same interface as createWindowsSpellHost: languages(), check(), suggest(), dispose().
 * Every method resolves to null when no checker or dictionary is installed.
 */
function createPipeSpellHost(options = {}) {
  const spawn = options.spawn || childProcess.spawn
  const resolveLanguage = options.resolveLanguage
  const requestTimeoutMs = options.requestTimeoutMs ?? 10000
  const idleMs = options.idleMs ?? 5 * 60 * 1000
  const maxFailures = options.maxFailures ?? 3
  const processes = new Map()
  // Hunspell always sends suggestions along; keep them, so the context menu needs no second lookup.
  const remembered = new Map()
  let dictionaries = null
  let disabled = false
  let failures = 0
  let idleTimer = null

  const load = () => (disabled ? Promise.resolve(null) : dictionaries ||= installedDictionaries(options).catch(() => new Map()).then((found) => {
    if (!found.size) disabled = true
    return found.size ? found : null
  }))

  const stopProcess = (entry) => {
    if (processes.get(entry.language) === entry) processes.delete(entry.language)
    if (entry.stopped) return
    entry.stopped = true
    for (const request of entry.queue.splice(0)) request.settle(null)
    try { entry.child.stdin.end() } catch {}
    try { entry.child.kill() } catch {}
  }
  const stopAll = () => {
    clearTimeout(idleTimer)
    idleTimer = null
    for (const entry of [...processes.values()]) stopProcess(entry)
  }
  const touch = () => {
    clearTimeout(idleTimer)
    idleTimer = setTimeout(stopAll, idleMs)
    idleTimer.unref?.()
  }
  const fail = (entry) => {
    const ended = entry.stopped
    stopProcess(entry)
    if (!ended && ++failures >= maxFailures) disabled = true
  }

  const processFor = (language, dictionary) => {
    const running = processes.get(language)
    if (running) return running
    let child
    try {
      child = spawn(dictionary.command, checkerArguments(dictionary), { stdio: ['pipe', 'pipe', 'ignore'], shell: false, windowsHide: true, env: { ...process.env, LC_ALL: 'C.UTF-8' } })
    } catch {
      disabled = true
      return null
    }
    const entry = { language, engine: dictionary.engine, child, queue: [], stopped: false }
    processes.set(language, entry)
    let buffer = ''
    let greeted = false
    let lines = []
    child.stdout.setEncoding('utf8')
    child.stdout.on('data', (chunk) => {
      buffer += chunk
      const complete = buffer.split('\n')
      buffer = complete.pop()
      for (const raw of complete) {
        const line = raw.replace(/\r$/, '')
        // The first line is the version banner ("@(#) International Ispell ...").
        if (!greeted) { greeted = true; continue }
        if (line) { lines.push(line); continue }
        const request = entry.queue[0]
        if (request) {
          request.answers.push(parseAnswer(lines))
          if (request.answers.length === request.count) {
            entry.queue.shift()
            failures = 0
            request.settle(request.answers)
          }
        }
        lines = []
      }
    })
    child.stdin.on('error', () => {})
    child.on('error', () => fail(entry))
    child.on('exit', () => fail(entry))
    // Terse mode: no line at all for correct words.
    child.stdin.write('!\n')
    return entry
  }

  /** Sends words (never empty) and resolves one answer per word, or null. */
  const ask = (entry, words, suggest = false) => new Promise((resolve) => {
    const request = { count: words.length, answers: [], settle: (value) => { clearTimeout(request.timer); resolve(value) } }
    request.timer = setTimeout(() => fail(entry), requestTimeoutMs)
    request.timer.unref?.()
    entry.queue.push(request)
    const body = words.map((word) => `^${word}\n`).join('')
    const toggles = suggest && entry.engine === 'aspell'
    try { entry.child.stdin.write(toggles ? `$$cs suggest,true\n${body}$$cs suggest,false\n` : body) } catch { fail(entry) }
  })

  const open = async (language) => {
    const found = await load()
    if (!found || disabled) return null
    const resolved = resolveLanguage(language, [...found.keys()])
    if (!resolved) return null
    const entry = processFor(resolved, found.get(resolved))
    if (!entry) return null
    touch()
    return { entry, resolved }
  }
  const remember = (key, suggestions) => {
    remembered.delete(key)
    remembered.set(key, suggestions)
    if (remembered.size > MAX_REMEMBERED_SUGGESTIONS) remembered.delete(remembered.keys().next().value)
  }

  return {
    source: 'system',
    /** Language tags with an installed dictionary, or null. */
    async languages() {
      const found = await load()
      return found ? [...found.keys()].sort() : null
    },
    /** { language, misspelled: boolean[] } or null. */
    async check(words, language) {
      const opened = await open(language)
      if (!opened) return null
      const forms = words.map((word) => lookupForm(word, opened.resolved))
      const asked = [...new Set(forms.filter(Boolean))]
      const answers = asked.length ? await ask(opened.entry, asked) : []
      if (!answers) return null
      const wrong = new Set()
      asked.forEach((form, index) => {
        if (!answers[index].misspelled) return
        wrong.add(form)
        if (answers[index].suggestions.length) remember(`${opened.resolved}\n${form}`, answers[index].suggestions)
      })
      return { language: opened.resolved, misspelled: forms.map((form) => wrong.has(form)) }
    },
    /** { language, suggestions: string[] } or null. */
    async suggest(word, language) {
      const opened = await open(language)
      if (!opened) return null
      const form = lookupForm(word, opened.resolved)
      if (!form) return { language: opened.resolved, suggestions: [] }
      const key = `${opened.resolved}\n${form}`
      let suggestions = remembered.get(key)
      if (!suggestions) {
        const answers = await ask(opened.entry, [form], true)
        if (!answers) return null
        suggestions = answers[0].suggestions
        remember(key, suggestions)
      }
      return { language: opened.resolved, suggestions: suggestions.slice(0, MAX_SUGGESTIONS) }
    },
    get available() { return !disabled },
    get running() { return processes.size > 0 },
    dispose() { disabled = true; stopAll() },
  }
}

module.exports = { createPipeSpellHost, installedDictionaries, parseAnswer }
