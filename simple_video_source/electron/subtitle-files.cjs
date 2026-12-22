'use strict'

const fs = require('node:fs/promises')
const path = require('node:path')

const SUBTITLE_EXTENSIONS = Object.freeze(['.srt', '.vtt'])
const MAX_SUBTITLE_BYTES = 8 * 1024 * 1024

/** UTF-8 or UTF-16 when the bytes say so; older SubRip files are nearly always Windows-1252. */
function decodeSubtitle(bytes) {
  if (bytes[0] === 0xff && bytes[1] === 0xfe) return new TextDecoder('utf-16le').decode(bytes)
  if (bytes[0] === 0xfe && bytes[1] === 0xff) return new TextDecoder('utf-16be').decode(bytes)
  try {
    return new TextDecoder('utf-8', { fatal: true }).decode(bytes)
  } catch {
    return new TextDecoder('windows-1252').decode(bytes)
  }
}

async function readSubtitle(filePath) {
  if (typeof filePath !== 'string' || !SUBTITLE_EXTENSIONS.includes(path.extname(filePath).toLowerCase())) {
    throw new Error('Choose an SRT or VTT subtitle file.')
  }
  const resolved = path.resolve(filePath)
  const stat = await fs.stat(resolved)
  if (!stat.isFile()) throw new Error('The selected item is not a subtitle file.')
  if (stat.size > MAX_SUBTITLE_BYTES) throw new Error('This subtitle file is too large.')
  return { name: path.basename(resolved), text: decodeSubtitle(await fs.readFile(resolved)) }
}

module.exports = { SUBTITLE_EXTENSIONS, decodeSubtitle, readSubtitle }
