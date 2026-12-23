// src/advanced/dropFiles.ts
// Pictures dropped on the editor (from Files, a browser or another program), read into layers:
//   - dropTransfer.ts takes the files or addresses out of the drop;
//   - dropImages() decodes them one by one, scales a picture down only when it is larger than the canvas,
//     and adds them together as one history step; files that are no pictures are reported by name;
//   - a PDF gives one layer per page (the first ten).
// Nothing is downloaded: this program works offline, so a plain web link is refused with advice.
import type { PixelBuffer, Point, Size } from '../imaging/types.ts'
import type { LayerId, ToolContext } from './types.ts'
import { LIMITS } from './types.ts'
import { ensureMemory } from './memory.ts'
import type { DroppedImages } from './dropTransfer.ts'
import type { PlacedImage } from './commands.ts'
import { placeImages, runDocumentJob } from './commands.ts'
import { fitInside } from './toolGeometry.ts'
import { uprightMatrix, uprightSize } from '../shared/canvas.ts'
import { webpOrientation } from '../simple/encodeHints.ts'

/** Pages of one PDF added as layers at most. */
const PDF_LAYER_PAGES = 10
const UNREADABLE = 'could not be read as an image'

/** Where dropped layers go: centred on a document point, or into the stack at an index (0 = bottom). */
export type DropPlace = { readonly point: Point } | { readonly index: number; readonly parentId?: LayerId | null } | null

/** Reads one dropped item; tests replace the browser decoding. Pages of a PDF arrive one by one. */
export type DropDecoder = (source: File | string, canvas: Size, add: (image: PlacedImage) => boolean) => Promise<string | null>

/** "photo.final.png" -> "photo.final". */
export function layerNameOfFile(name: string): string {
  return name.replace(/\.[^.]+$/, '').trim() || name.trim() || 'Image'
}

function listNames(names: readonly string[]): string {
  if (names.length <= 1) return names[0] ?? ''
  if (names.length > 4) return `${names.slice(0, 3).join(', ')} and ${names.length - 3} more`
  return `${names.slice(0, -1).join(', ')} and ${names[names.length - 1]}`
}

// ---------------------------------------------------------------------------------------------
// Decoding (browser)
// ---------------------------------------------------------------------------------------------

/** Draws a picture at `size` and returns its pixels. */
function drawPixels(source: CanvasImageSource, size: Size, stored: Size | null = null, orientation = 1): PixelBuffer {
  const scratch = new OffscreenCanvas(size.width, size.height)
  try {
    const context = scratch.getContext('2d', { willReadFrequently: true })
    if (!context) throw new Error('could not be drawn')
    context.imageSmoothingEnabled = true
    context.imageSmoothingQuality = 'high'
    if (stored && orientation > 1) {
      const upright = uprightSize(orientation, stored.width, stored.height)
      context.scale(size.width / upright.width, size.height / upright.height)
      context.transform(...uprightMatrix(orientation, stored.width, stored.height))
      context.drawImage(source, 0, 0, stored.width, stored.height)
    } else context.drawImage(source, 0, 0, size.width, size.height)
    const pixels = context.getImageData(0, 0, size.width, size.height)
    return { width: size.width, height: size.height, data: pixels.data }
  } finally {
    scratch.width = 1
    scratch.height = 1
  }
}

async function decodeAddress(url: string, name: string, canvas: Size, add: (image: PlacedImage) => boolean, orientation = 1): Promise<string | null> {
  const picture = new Image()
  picture.decoding = 'async'
  picture.src = url
  try {
    await picture.decode()
  } catch {
    return `${name} ${UNREADABLE}`
  }
  const stored = { width: picture.naturalWidth, height: picture.naturalHeight }
  const size = uprightSize(orientation, stored.width, stored.height)
  if (!size.width || !size.height) return `${name} has no size of its own`
  if (size.width > LIMITS.maxDimension || size.height > LIMITS.maxDimension || size.width * size.height > LIMITS.maxPixels) {
    return `${name} is larger than 50 megapixels`
  }
  const fitted = fitInside(size, canvas)
  add({ name: layerNameOfFile(name), pixels: drawPixels(picture, fitted, stored, orientation), scaled: fitted.width !== size.width || fitted.height !== size.height })
  return null
}

async function decodePdf(bytes: Uint8Array, name: string, canvas: Size, add: (image: PlacedImage) => boolean): Promise<string | null> {
  const { renderPdfPages } = await import('../pdf-pages.ts')
  const stem = layerNameOfFile(name)
  let added = 0
  const result = await renderPdfPages(bytes, PDF_LAYER_PAGES, (page, pageCount) => {
    let pixels: PixelBuffer = { width: page.width, height: page.height, data: page.data }
    const fitted = fitInside(page, canvas)
    const scaled = fitted.width !== page.width || fitted.height !== page.height
    if (scaled) {
      const full = new OffscreenCanvas(page.width, page.height)
      try {
        full.getContext('2d')?.putImageData(new ImageData(page.data as Uint8ClampedArray<ArrayBuffer>, page.width, page.height), 0, 0)
        pixels = drawPixels(full, fitted)
      } finally {
        full.width = 1
        full.height = 1
      }
    }
    if (!add({ name: pageCount > 1 ? `${stem} p${page.page}` : stem, pixels, scaled })) return false
    added += 1
    return true
  })
  return added === PDF_LAYER_PAGES && result.pageCount > added ? `Only the first ${added} of ${result.pageCount} pages of ${name} were added` : null
}

/** Whether the file moves (GIF, animated PNG, WebP or AVIF); a layer holds one frame of it. */
async function isAnimated(file: Blob): Promise<boolean> {
  if (!/^image\/(gif|a?png|webp|avif)$/.test(file.type) || typeof ImageDecoder === 'undefined') return false
  let decoder: ImageDecoder | null = null
  try {
    decoder = new ImageDecoder({ data: await file.arrayBuffer(), type: file.type === 'image/apng' ? 'image/png' : file.type })
    await decoder.tracks.ready
    return Array.from(decoder.tracks).some((track) => track.animated)
  } catch {
    return false
  } finally {
    decoder?.close()
  }
}

/** HEIC and TIFF, which Chromium cannot read: the main process decodes the file and gives a plain bitmap. */
async function decodeInMain(source: File, canvas: Size, add: (image: PlacedImage) => boolean): Promise<string | null> {
  const path = window.simpleImage.pathForFile(source)
  const payload = path ? await window.simpleImage.openPath(path) : await window.simpleImage.openBytes(source.name, await source.arrayBuffer())
  const remark = await decodeItem(new File([payload.data as BlobPart], source.name, { type: payload.mime }), canvas, add, true)
  return remark ?? ((payload.pageCount ?? 1) > 1 ? `Only page 1 of ${payload.pageCount} of ${source.name} was added` : null)
}

const decodeInBrowser: DropDecoder = (source, canvas, add) => decodeItem(source, canvas, add, false)

/** `read`: the main process has already read this file, so it is not asked again. */
async function decodeItem(source: File | string, canvas: Size, add: (image: PlacedImage) => boolean, read: boolean): Promise<string | null> {
  if (typeof source === 'string') {
    if (/^data:image\//i.test(source)) return decodeAddress(source, 'Image', canvas, add)
    if (/^file:/i.test(source)) {
      const path = decodeURIComponent(source.replace(/^file:\/\/(localhost)?/i, '').replace(/^\/([a-z]:)/i, '$1'))
      const name = path.split(/[\\/]/).pop() || 'Image'
      const payload = await window.simpleImage.openPath(path)
      return decodeItem(new File([payload.data as BlobPart], name, { type: payload.mime }), canvas, add, true)
    }
    return 'That picture is only a web link here. Save it first, or copy the image and paste it'
  }
  const extension = source.name.split('.').pop()?.toLowerCase() ?? ''
  if (extension === 'pdf' || source.type === 'application/pdf') return decodePdf(new Uint8Array(await source.arrayBuffer()), source.name, canvas, add)
  if (extension === 'psd') return `${source.name} is a layered document. Open it on its own instead`
  if (!read && /^(heic|heif|hif|tiff?)$/.test(extension)) return decodeInMain(source, canvas, add)
  // Windows does not always report a type, and an SVG only decodes with one.
  const blob = source.type || extension !== 'svg' ? source : new Blob([await source.arrayBuffer()], { type: 'image/svg+xml' })
  const url = URL.createObjectURL(blob)
  try {
    const orientation = extension === 'webp' || source.type === 'image/webp' ? webpOrientation(new Uint8Array(await source.arrayBuffer())) : 1
    const remark = await decodeAddress(url, source.name, canvas, add, orientation)
    // A phone photo may be named .jpg and still be HEIC.
    if (remark?.endsWith(UNREADABLE) && !read) return await decodeInMain(source, canvas, add).catch(() => remark)
    return remark ?? (await isAnimated(source) ? `${source.name} is animated; only its first frame was added` : null)
  } finally {
    URL.revokeObjectURL(url)
  }
}

// ---------------------------------------------------------------------------------------------
// Dropping
// ---------------------------------------------------------------------------------------------

/** Adds dropped pictures as layers (one history step for all) and says what could not be read. */
export function dropImages(ctx: ToolContext, dropped: DroppedImages, place: DropPlace, decode: DropDecoder = decodeInBrowser): Promise<LayerId[]> {
  return runDocumentJob(ctx.store, async () => {
    const { width, height } = ctx.store.getState()
    const images: PlacedImage[] = []
    const unreadable: string[] = []
    const remarks: string[] = []
    let full: string | null = null
    let bytes = 0
    const add = (image: PlacedImage): boolean => {
      const next = bytes + image.pixels.width * image.pixels.height * 4
      const room = ensureMemory(ctx.store, next, 'add these pictures')
      if (!room.ok) full = room.message
      else if (ctx.store.getState().layers.length + images.length + 1 > LIMITS.maxLayers) full = `A document can have at most ${LIMITS.maxLayers} layers.`
      if (full) return false
      bytes = next
      images.push(image)
      return true
    }
    for (const source of dropped.files.length ? dropped.files : dropped.links) {
      if (full) break
      const name = typeof source === 'string' ? 'The dragged picture' : source.name
      try {
        const remark = await decode(source, { width, height }, add)
        if (remark?.endsWith(UNREADABLE)) unreadable.push(name)
        else if (remark) remarks.push(remark)
      } catch (error) {
        // The main process's own sentence, without Electron's words in front of it.
        const message = error instanceof Error ? error.message.replace(/^Error invoking remote method '[^']*': (?:[A-Za-z]*Error: )?/, '') : ''
        if (message) remarks.push(`${name}: ${message.replace(/\.$/, '')}`)
        else unreadable.push(name)
      }
    }
    const ids = images.length ? placeImages(ctx, images, place) : []
    if (unreadable.length) remarks.unshift(`${listNames(unreadable)} could not be read as ${unreadable.length === 1 ? 'an image' : 'images'}`)
    if (full) remarks.push(full)
    const added = ids.length === 1 ? `Added ${images[0].name}${images[0].scaled ? ', scaled to fit' : ''}` : ids.length ? `Added ${ids.length} layers` : ''
    if (remarks.length) {
      const text = [added, ...remarks].filter(Boolean).map((part) => part.replace(/\.$/, '')).join('. ')
      ctx.host.notify(`${text}.`, unreadable.length || full || !ids.length ? 'error' : 'normal')
    } else if (added) ctx.host.notify(`${added}.`)
    else ctx.host.notify('There is no picture in what was dropped.', 'error')
    return ids
  })
}
