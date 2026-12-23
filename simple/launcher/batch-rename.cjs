'use strict'

// Renaming many files by a pattern: every new name is worked out and checked
// before the first file is touched, nothing is ever replaced, and a rename
// that fails half way is taken back. The last one can be undone.

const fs = require('node:fs/promises')
const path = require('node:path')
const { CombineError } = require('./combine-policy.cjs')

const FORBIDDEN = /[\\/:*?"<>|\x00-\x1f]/
const RESERVED = /^(?:con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i

const day = (time) => { const date = new Date(time); return [date.getFullYear(), String(date.getMonth() + 1).padStart(2, '0'), String(date.getDate()).padStart(2, '0')].join('-') }

/**
 * The new names, in order.
 * {name} the old name without its ending · {n} a number, {nnn} with zeros in front · {date} the day the file was changed
 * @param {Array<{path: string, mtimeMs: number}>} files
 * @param {{pattern?: string, find?: string, replace?: string, start?: number}} options
 * @returns {Array<{path: string, name: string, next: string, problem: string|null}>}
 */
function newNames(files, { pattern = '{name}', find = '', replace = '', start = 1 } = {}) {
  const taken = new Map()
  const first = Number.isInteger(start) && start >= 0 ? start : 1
  return files.map((file, index) => {
    const name = path.basename(file.path)
    const extension = path.extname(name)
    const old = name.slice(0, name.length - extension.length)
    const changed = find ? old.split(find).join(replace) : old
    const stem = String(pattern || '{name}').replace(/\{(name|n+|date)\}/gi, (_match, token) => {
      const kind = token.toLowerCase()
      if (kind === 'name') return changed
      if (kind === 'date') return day(file.mtimeMs)
      return String(first + index).padStart(kind.length, '0')
    }).trim()
    const next = `${stem}${extension}`
    let problem = null
    if (!stem || /^\.+$/.test(stem)) problem = 'The name is empty.'
    else if (FORBIDDEN.test(next)) problem = 'A name cannot have \\ / : * ? " < > or |.'
    else if (RESERVED.test(next) || /[. ]$/.test(next)) problem = 'Windows does not allow this name.'
    else if (Buffer.byteLength(next) > 255) problem = 'The name is too long.'
    const key = path.join(path.dirname(file.path), next).toLowerCase()
    if (!problem && taken.has(key)) problem = `"${taken.get(key)}" would get this name too.`
    if (!taken.has(key)) taken.set(key, name)
    return { path: file.path, name, next, problem }
  })
}

/** Moves a file without ever replacing another one. */
async function moveNew(from, to) {
  try {
    await fs.link(from, to)
  } catch (error) {
    if (error.code === 'EEXIST' || error.code === 'ENOENT') throw error
    // No hard links on this drive: look first, then rename.
    if (await fs.lstat(to).then(() => true, () => false)) throw Object.assign(new Error('exists'), { code: 'EEXIST' })
    await fs.rename(from, to)
    return
  }
  await fs.unlink(from)
}

/**
 * Renames all or nothing. Files go through a temporary name, so names can be swapped.
 * @param {Array<{from: string, to: string}>} moves
 * @returns {Promise<number>} how many got another name
 */
async function renameAll(moves) {
  const wanted = moves.filter(({ from, to }) => from !== to)
  const steps = []
  const step = async (from, to) => { await moveNew(from, to); steps.push([from, to]) }
  let current = null
  try {
    const waiting = []
    for (const [index, move] of wanted.entries()) {
      current = move
      const temporary = path.join(path.dirname(move.from), `.simple-rename-${process.pid}-${index}`)
      await step(move.from, temporary)
      waiting.push([temporary, move])
    }
    for (const [temporary, move] of waiting) { current = move; await step(temporary, move.to) }
    return wanted.length
  } catch (error) {
    const stuck = []
    for (const [from, to] of steps.reverse()) await moveNew(to, from).catch(() => stuck.push(to))
    const name = path.basename(current.from)
    const why = error.code === 'EEXIST' ? `"${path.basename(current.to)}" exists already.` : error.code === 'ENOENT' ? `"${name}" was moved or deleted.` : `"${name}" could not be renamed.`
    throw new CombineError(error.code === 'EEXIST' ? 'EXISTS' : 'RENAME_FAILED', stuck.length ? `${why} Some files have a temporary name now: ${stuck.join(', ')}` : `${why} Every file has its old name.`)
  }
}

module.exports = { newNames, renameAll }
