'use strict'

// Turns pictures into PNG, JPEG or WebP in a hidden window that exists only while
// a batch runs. HEIC and TIFF go through the decoders of the picture workspace.

const fs = require('node:fs')
const path = require('node:path')
const { BrowserWindow, ipcMain } = require('electron')
const { CombineError } = require('./combine-policy.cjs')

const TYPES = { '.png': 'image/png', '.jpg': 'image/jpeg', '.jpeg': 'image/jpeg', '.jfif': 'image/jpeg', '.webp': 'image/webp', '.gif': 'image/gif', '.bmp': 'image/bmp', '.avif': 'image/avif', '.ico': 'image/x-icon', '.svg': 'image/svg+xml' }
const TIMEOUT_MS = 60_000

/** The decoders start themselves as threads, so they are files of their own in the build too. */
function decoder(name) {
  const file = [path.join(__dirname, '..', 'modules', 'image', 'electron', name), path.join(__dirname, '..', '..', 'simple_image_source', 'electron', name)].find((candidate) => fs.existsSync(candidate))
  if (!file) throw new CombineError('UNAVAILABLE', "Simple can't read this kind of picture here.")
  return require(file)
}

function pictureMaker() {
  let window = null
  let last = 0
  const waiting = new Map()
  const made = (event, reply) => {
    if (!window || window.isDestroyed() || event.sender !== window.webContents) return
    const request = waiting.get(reply.id)
    if (!request) return
    waiting.delete(reply.id)
    clearTimeout(request.timer)
    if (reply.failed) request.reject(new CombineError('IMAGE_DAMAGED', 'This picture is damaged or not really a picture.'))
    else request.resolve(reply)
  }
  const open = async () => {
    if (window && !window.isDestroyed()) return
    window = new BrowserWindow({ show: false, width: 100, height: 100, webPreferences: { preload: path.join(__dirname, 'picture-preload.cjs'), sandbox: true, contextIsolation: true, nodeIntegration: false, backgroundThrottling: false, partition: 'simple-pictures' } })
    window.webContents.setWindowOpenHandler(() => ({ action: 'deny' }))
    window.webContents.session.webRequest.onBeforeRequest((details, answer) => answer({ cancel: !/^(?:blob|data|about):/.test(details.url) }))
    ipcMain.removeListener('picture:made', made)
    ipcMain.on('picture:made', made)
    await window.loadURL('data:text/html,')
  }
  return {
    /** @returns {Promise<{bytes: Uint8Array, pages: number}>} */
    async make({ bytes, extension, format = 'png', quality = 90, maxSide = 0, page = 0 }) {
      let input = { bytes, type: TYPES[extension] }
      let pages = 1
      if (['.heic', '.heif', '.hif'].includes(extension)) {
        const { width, height, rgba } = await decoder('heic-decode.cjs').decodeHeic(bytes)
        input = { pixels: rgba, width, height }
      } else if (['.tif', '.tiff'].includes(extension)) {
        const picture = await decoder('tiff-decode.cjs').decodeTiffFile(bytes, { page })
        input = { pixels: picture.rgba, width: picture.width, height: picture.height }
        pages = picture.pageCount || 1
      }
      await open()
      const id = last += 1
      const reply = await new Promise((resolve, reject) => {
        const timer = setTimeout(() => { waiting.delete(id); reject(new CombineError('TIMEOUT', 'This picture took too long.')) }, TIMEOUT_MS)
        waiting.set(id, { resolve, reject, timer })
        window.webContents.send('picture:make', { id, input, format, quality, maxSide })
      })
      return { bytes: reply.bytes, pages }
    },
    close() {
      ipcMain.removeListener('picture:made', made)
      for (const { reject, timer } of waiting.values()) { clearTimeout(timer); reject(new CombineError('CANCELED', 'Stopped.')) }
      waiting.clear()
      if (window && !window.isDestroyed()) window.destroy()
      window = null
    },
  }
}

module.exports = { pictureMaker }
