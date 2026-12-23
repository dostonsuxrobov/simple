'use strict'

// "Change many files at once": the main-process side of batch.js. The work runs
// in batch-worker.cjs; renaming is done here, because it only moves names.

const crypto = require('node:crypto')
const fs = require('node:fs/promises')
const path = require('node:path')
const { dialog, shell } = require('electron')
const { CombineError } = require('./combine-policy.cjs')
const { runTool } = require('./tool-host.cjs')
const { ACTIONS, MAX_FILES, PICTURE_FORMATS, actionsFor } = require('./batch-policy.cjs')
const { newNames, renameAll } = require('./batch-rename.cjs')

/** The last renaming, for Undo: [{from, to}] as it was done. */
let lastRename = null

const strings = (value) => {
  if (!Array.isArray(value) || value.length > MAX_FILES || value.some((item) => typeof item !== 'string' || !path.isAbsolute(item))) throw new CombineError('INVALID', `Choose up to ${MAX_FILES} files at a time.`)
  return value
}

/** The files among these paths; a folder stands for the files directly in it. */
async function describe(paths) {
  const files = []
  let left = 0
  const add = async (filePath) => {
    if (files.length >= MAX_FILES) { left += 1; return }
    const stat = await fs.stat(filePath).catch(() => null)
    if (stat?.isFile()) files.push({ path: filePath, name: path.basename(filePath), size: stat.size, can: actionsFor(filePath) })
  }
  for (const filePath of paths) {
    const stat = await fs.stat(filePath).catch(() => null)
    if (!stat?.isDirectory()) { await add(filePath); continue }
    const names = (await fs.readdir(filePath)).filter((name) => !name.startsWith('.'))
    for (const name of names.sort((a, b) => a.localeCompare(b, undefined, { numeric: true }))) await add(path.join(filePath, name))
  }
  return { files, left, limit: MAX_FILES }
}

async function withDates(paths) {
  return Promise.all(paths.map(async (filePath) => ({ path: filePath, mtimeMs: (await fs.stat(filePath).catch(() => ({ mtimeMs: Date.now() }))).mtimeMs })))
}

function renameOptions(options = {}) {
  return { pattern: String(options.pattern ?? '{name}').slice(0, 300), find: String(options.find ?? '').slice(0, 200), replace: String(options.replace ?? '').slice(0, 200), start: Number(options.start ?? 1) }
}

const between = (value, minimum, maximum, fallback) => (Number.isFinite(Number(value)) ? Math.min(maximum, Math.max(minimum, Number(value))) : fallback)

const actions = {
  async pick({ folder } = {}, { owner }) {
    const result = await dialog.showOpenDialog(owner, folder
      ? { title: 'Add the files of a folder', properties: ['openDirectory', 'multiSelections'] }
      : { title: 'Add files', properties: ['openFile', 'multiSelections'] })
    return result.canceled ? { files: [], left: 0 } : describe(result.filePaths)
  },
  describe: async (paths) => describe(strings(paths)),
  async target(_payload, { owner }) {
    const result = await dialog.showOpenDialog(owner, { title: 'Folder for the new files', properties: ['openDirectory', 'createDirectory'] })
    return { folder: result.canceled ? null : result.filePaths[0] }
  },
  names: async ({ paths, options }) => ({ names: newNames(await withDates(strings(paths)), renameOptions(options)).map(({ next, problem }) => ({ next, problem })) }),
  async run({ action, paths, folder, options = {} }, { signal, askPassword, progress }) {
    strings(paths)
    if (!ACTIONS.includes(action) || !paths.length) throw new CombineError('INVALID', 'Add files first.')
    if (action === 'rename') {
      const plan = newNames(await withDates(paths), renameOptions(options))
      const bad = plan.find((item) => item.problem)
      if (bad) throw new CombineError('INVALID_NAME', `${bad.name}: ${bad.problem}`)
      const moves = plan.map((item) => ({ from: item.path, to: path.join(path.dirname(item.path), item.next) }))
      const made = await renameAll(moves)
      if (made) lastRename = moves
      return { made, skipped: moves.length - made, failed: 0, paths: moves.map((move) => move.to) }
    }
    const target = typeof folder === 'string' && path.isAbsolute(folder) ? folder : null
    if (target && !(await fs.stat(target).catch(() => null))?.isDirectory()) throw new CombineError('FOLDER_MISSING', 'The folder for the new files was moved or deleted. Choose another one.')
    const part = `.simple-${crypto.randomBytes(6).toString('hex')}.part`
    const pictures = require('./batch-pictures.cjs').pictureMaker()
    const { printHtmlToPdf } = require('../shared/electron/html-to-pdf.cjs')
    try {
      return await runTool('batch', {
        action, paths, folder: target, part,
        options: {
          format: Object.hasOwn(PICTURE_FORMATS, options.format) ? options.format : 'jpeg',
          quality: between(options.quality, 20, 100, 85),
          maxSide: between(options.maxSide, 0, 16_000, 0),
          dpi: between(options.dpi, 50, 600, 150),
          password: typeof options.password === 'string' ? options.password : '',
        },
      }, { printHtml: printHtmlToPdf, picture: (input) => pictures.make(input), askPassword, progress }, { signal })
    } finally {
      pictures.close()
      // A stopped worker can leave its unfinished file behind.
      for (const place of new Set(target ? [target] : paths.map((filePath) => path.dirname(filePath)))) await fs.rm(path.join(place, part), { force: true }).catch(() => {})
    }
  },
  async undo() {
    if (!lastRename) throw new CombineError('INVALID', 'There is nothing to undo.')
    await renameAll(lastRename.map(({ from, to }) => ({ from: to, to: from })))
    const paths = lastRename.map(({ from }) => from)
    lastRename = null
    return { paths }
  },
  async reveal(filePath) {
    if (typeof filePath === 'string' && path.isAbsolute(filePath)) shell.showItemInFolder(filePath)
    return {}
  },
}

module.exports = { actions, describe }
