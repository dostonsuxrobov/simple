'use strict'
const fs = require('node:fs/promises')
const { constants } = require('node:fs')
const os = require('node:os')
const path = require('node:path')

// A desktop launcher may start Simple with a short PATH, so the usual folders are always searched too.
const USUAL_FOLDERS = ['/usr/bin', '/usr/local/bin', '/bin', '/opt/homebrew/bin', '/opt/local/bin']

async function isExecutable(filePath) {
  try {
    if (!(await fs.stat(filePath)).isFile()) return false
    await fs.access(filePath, constants.X_OK)
    return true
  } catch {
    return false
  }
}

/** The first of `names` found on PATH or in the usual folders (Linux and macOS), or null. */
async function findExecutable(names, { env = process.env, folders = [...USUAL_FOLDERS, path.join(os.homedir(), '.local', 'bin')] } = {}) {
  const search = [...new Set([...String(env.PATH || '').split(path.delimiter), ...folders])].filter((folder) => path.isAbsolute(folder))
  for (const name of [names].flat()) {
    for (const folder of search) {
      const candidate = path.join(folder, name)
      if (await isExecutable(candidate)) return candidate
    }
  }
  return null
}

module.exports = { findExecutable, isExecutable }
