'use strict'

const fs = require('node:fs/promises')
const path = require('node:path')
const { isSupportedVideoPath } = require('./routing.cjs')
const { recentIdentity } = require('./recent-files.cjs')

const collator = new Intl.Collator(undefined, { numeric: true, sensitivity: 'base' })

/**
 * The videos before and after this one in its folder, in the order a file
 * manager shows them ("Part 2" before "Part 10"). Read fresh every time, so
 * files added or removed meanwhile are seen.
 */
async function adjacentVideos(filePath) {
  const resolved = path.resolve(filePath)
  const folder = path.dirname(resolved)
  const names = (await fs.readdir(folder, { withFileTypes: true }))
    .filter((entry) => !entry.name.startsWith('.') && !entry.isDirectory() && isSupportedVideoPath(entry.name))
    .map((entry) => entry.name)
    .sort((left, right) => collator.compare(left, right) || (left < right ? -1 : 1))
  const identity = recentIdentity(resolved)
  const index = names.findIndex((name) => recentIdentity(path.join(folder, name)) === identity)
  const at = (position) => (index >= 0 && names[position] ? path.join(folder, names[position]) : null)
  return { previous: at(index - 1), next: at(index + 1), index, total: names.length }
}

module.exports = { adjacentVideos }
