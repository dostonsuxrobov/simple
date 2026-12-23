'use strict'

// What "Change many files" can do with which files. Node built-ins only: the
// main process loads it unbundled, and the worker bundle includes it too.

const path = require('node:path')

const WORD = ['.docx', '.docm', '.dotx', '.dotm']
const SHEETS = ['.xlsx', '.xlsm', '.xltx', '.xltm']
const OLD_OFFICE = ['.doc', '.xls']
const PICTURES = ['.png', '.jpg', '.jpeg', '.jfif', '.webp', '.gif', '.bmp', '.avif', '.ico', '.svg', '.tif', '.tiff', '.heic', '.heif', '.hif']

/** action → the extensions it works on; 'rename' takes every file. */
const ACCEPTS = Object.freeze({
  pdf: new Set([...WORD, ...SHEETS, ...OLD_OFFICE, '.ods', '.odt', '.rtf', '.csv', '.tsv', '.txt', '.md', ...PICTURES]),
  pictures: new Set(['.pdf', ...PICTURES]),
  smaller: new Set(['.pdf']),
  text: new Set(['.pdf']),
  protect: new Set(['.pdf', ...WORD, ...SHEETS, '.xlsb']),
  unprotect: new Set(['.pdf', ...WORD, ...SHEETS, '.xlsb', '.xls', '.ods', '.odt']),
})
const ACTIONS = Object.freeze([...Object.keys(ACCEPTS), 'rename'])
const PICTURE_FORMATS = Object.freeze({ png: '.png', jpeg: '.jpg', webp: '.webp' })
const MAX_FILES = 2000
const MAX_FILE_BYTES = 512 * 1024 * 1024

const extensionOf = (name) => path.extname(String(name || '')).toLowerCase()
const isPicture = (extension) => PICTURES.includes(extension)

/** The actions that work on a file of this name. */
function actionsFor(name) {
  const extension = extensionOf(name)
  return ACTIONS.filter((action) => action === 'rename' || ACCEPTS[action].has(extension))
}

module.exports = { ACCEPTS, ACTIONS, MAX_FILES, MAX_FILE_BYTES, PICTURE_FORMATS, SHEETS, WORD, actionsFor, extensionOf, isPicture }
