'use strict'

// Runs in the hidden window that turns pictures into another format (batch-pictures.cjs).
// Pictures are shown to an <img> only: no scripts, and nothing is loaded from outside.

const { ipcRenderer } = require('electron')

async function source({ bytes, type, pixels, width, height }) {
  if (pixels) return { width, height, draw: await createImageBitmap(new ImageData(new Uint8ClampedArray(pixels), width, height)) }
  const url = URL.createObjectURL(new Blob([bytes], { type }))
  try {
    const image = new Image()
    image.src = url
    await image.decode()
    return { width: image.naturalWidth || 1000, height: image.naturalHeight || 1000, draw: image }
  } finally { setTimeout(() => URL.revokeObjectURL(url), 1000) }
}

ipcRenderer.on('picture:make', async (_event, { id, input, format, quality, maxSide }) => {
  try {
    const { width, height, draw } = await source(input)
    const scale = Math.min(1, maxSide ? maxSide / Math.max(width, height) : 1, 16_000 / Math.max(width, height))
    const canvas = new OffscreenCanvas(Math.max(1, Math.round(width * scale)), Math.max(1, Math.round(height * scale)))
    const context = canvas.getContext('2d')
    // JPEG has no transparency; paper is white.
    if (format === 'jpeg') { context.fillStyle = '#fff'; context.fillRect(0, 0, canvas.width, canvas.height) }
    context.imageSmoothingQuality = 'high'
    context.drawImage(draw, 0, 0, canvas.width, canvas.height)
    draw.close?.()
    const blob = await canvas.convertToBlob({ type: `image/${format}`, quality: quality / 100 })
    ipcRenderer.send('picture:made', { id, bytes: new Uint8Array(await blob.arrayBuffer()) })
  } catch { ipcRenderer.send('picture:made', { id, failed: true }) }
})
