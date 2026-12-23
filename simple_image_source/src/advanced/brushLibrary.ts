// src/advanced/brushLibrary.ts
// The user's own brushes: made from a picture, saved from the current settings, or imported from Photoshop and
// GIMP files. They are kept in IndexedDB on this computer (tip pictures are too big for localStorage) and
// their tips are registered with imaging/brushTips.ts, so strokes and previews find them by id. One library
// serves the whole window. Without a database (tests, blocked storage) it works for the session only.
import type { PixelBuffer } from '../imaging/types.ts'
import type { BrushRecipe } from '../imaging/brushPresets.ts'
import { BRUSH_GROUPS, brushForPicture, builtInBrush } from '../imaging/brushPresets.ts'
import { cleanName, fitTip, recipeForTip } from '../imaging/brushFiles.ts'
import type { ImportedBrush } from '../imaging/brushFiles.ts'
import { sanitizeLook } from '../imaging/brushLook.ts'
import type { StampTip, TipImage } from '../imaging/brushTips.ts'
import { registerTip } from '../imaging/brushTips.ts'
import type { BrushOptions, EditorStore, ToolId } from './types.ts'

export interface SavedBrush {
  readonly id: string
  readonly name: string
  readonly recipe: BrushRecipe
  readonly tip: StampTip | null
  /** Order in the list. */
  readonly added: number
}

export interface BrushLibraryState {
  readonly brushes: readonly SavedBrush[]
  /** False until the stored brushes have been read. */
  readonly ready: boolean
}

const DATABASE = 'simple-image-brushes'
const STORE = 'brushes'
export const MAX_SAVED_BRUSHES = 1000

let state: BrushLibraryState = { brushes: [], ready: false }
const listeners = new Set<() => void>()
let loading: Promise<void> | null = null
let database: IDBDatabase | null = null

function set(next: Partial<BrushLibraryState>): void {
  state = { ...state, ...next }
  for (const listener of [...listeners]) listener()
}

export function brushLibrary(): BrushLibraryState {
  return state
}

export function subscribeBrushes(listener: () => void): () => void {
  listeners.add(listener)
  return () => { listeners.delete(listener) }
}

function settled<T>(request: IDBRequest<T>): Promise<T> {
  return new Promise((resolve, reject) => {
    request.onsuccess = () => resolve(request.result)
    request.onerror = () => reject(request.error ?? new Error('The brush library could not be read.'))
  })
}

function validTip(value: unknown): StampTip | null {
  const tip = value as StampTip | null
  if (!tip || !Array.isArray(tip.frames)) return null
  const frames = (tip.frames as TipImage[]).filter((frame) => frame && frame.alpha instanceof Uint8Array && frame.width > 0 && frame.height > 0
    && frame.alpha.length === frame.width * frame.height && (!frame.rgb || frame.rgb.length === frame.alpha.length * 3))
  return frames.length ? { frames, pick: tip.pick === 'order' || tip.pick === 'direction' ? tip.pick : 'random' } : null
}

function validRecipe(value: unknown): BrushRecipe {
  const source = (value && typeof value === 'object' ? value : {}) as Record<string, unknown>
  const base = recipeForTip(40, 0.25)
  const number = (key: 'size' | 'hardness' | 'flow' | 'spacing' | 'smoothing', min: number, max: number) => {
    const given = source[key]
    return typeof given === 'number' && Number.isFinite(given) ? Math.min(max, Math.max(min, given)) : base[key]
  }
  return {
    size: number('size', 1, 5000),
    hardness: number('hardness', 0, 1),
    flow: number('flow', 0.01, 1),
    spacing: number('spacing', 0.01, 10),
    smoothing: number('smoothing', 0, 1),
    pressureSize: source.pressureSize === true,
    pressureOpacity: source.pressureOpacity === true,
    look: sanitizeLook(source.look),
  }
}

/** Reads the stored brushes (once). Never fails: without them the built-in brushes still work. */
export function loadBrushes(): Promise<void> {
  if (loading) return loading
  loading = (async () => {
    const factory = (globalThis as { indexedDB?: IDBFactory }).indexedDB
    if (!factory) {
      set({ ready: true })
      return
    }
    try {
      const opening = factory.open(DATABASE, 1)
      opening.onupgradeneeded = () => { opening.result.createObjectStore(STORE, { keyPath: 'id' }) }
      database = await settled(opening)
      // Another window with a newer version may upgrade the database.
      database.onversionchange = () => { database?.close(); database = null }
      const stored = await settled(database.transaction(STORE).objectStore(STORE).getAll()) as Partial<SavedBrush>[]
      const brushes: SavedBrush[] = []
      for (const one of stored) {
        if (typeof one?.id !== 'string') continue
        const tip = validTip(one.tip)
        if (one.tip && !tip) continue
        const brush = { id: one.id, name: cleanName(String(one.name ?? ''), 'Brush'), recipe: validRecipe(one.recipe), tip, added: Number(one.added) || 0 }
        if (tip) registerTip(tipId(one.id), tip)
        brushes.push(brush)
      }
      // Brushes added while the stored ones were being read stay.
      const known = new Set(brushes.map((brush) => brush.id))
      set({ brushes: [...brushes, ...state.brushes.filter((brush) => !known.has(brush.id))].sort((a, b) => a.added - b.added), ready: true })
    } catch (error) {
      console.error(error)
      database = null
      set({ ready: true })
    }
  })()
  return loading
}

function tipId(id: string): string {
  return `custom:${id}`
}

/** Runs a change on the database; false when the brushes will only last for this session. */
async function store(change: (table: IDBObjectStore) => void): Promise<boolean> {
  await loadBrushes()
  if (!database) return false
  try {
    const transaction = database.transaction(STORE, 'readwrite')
    const done = new Promise<void>((resolve, reject) => {
      transaction.oncomplete = () => resolve()
      transaction.onerror = () => reject(transaction.error ?? new Error('The brush could not be saved.'))
      transaction.onabort = () => reject(transaction.error ?? new Error('The brush could not be saved.'))
    })
    change(transaction.objectStore(STORE))
    await done
    return true
  } catch (error) {
    console.error(error)
    return false
  }
}

function newId(): string {
  const { crypto } = globalThis
  return typeof crypto?.randomUUID === 'function' ? crypto.randomUUID() : `${Date.now().toString(36)}-${Math.random().toString(36).slice(2)}`
}

/** Adds brushes to the end of the list. `kept` is false when they could not be stored for next time. */
export async function addBrushes(items: readonly ImportedBrush[]): Promise<{ readonly added: readonly SavedBrush[]; readonly kept: boolean }> {
  await loadBrushes()
  const room = Math.max(0, MAX_SAVED_BRUSHES - state.brushes.length)
  if (items.length && !room) throw new Error('The brush list is full. Delete some brushes first.')
  let order = Math.max(Date.now(), ...state.brushes.map((brush) => brush.added + 1))
  const added = items.slice(0, room).map((item): SavedBrush => {
    const id = newId()
    const tip = item.tip
    if (tip) registerTip(tipId(id), tip)
    const look = { ...item.recipe.look, preset: id, tip: tip ? tipId(id) : item.recipe.look.tip }
    return { id, name: cleanName(item.name, 'Brush'), recipe: { ...item.recipe, look }, tip, added: order++ }
  })
  set({ brushes: [...state.brushes, ...added] })
  const kept = await store((table) => { for (const brush of added) table.put(brush) })
  return { added, kept }
}

export async function updateBrush(id: string, patch: { readonly name?: string; readonly recipe?: BrushRecipe }): Promise<boolean> {
  const current = state.brushes.find((brush) => brush.id === id)
  if (!current) return false
  const next: SavedBrush = {
    ...current,
    name: patch.name === undefined ? current.name : cleanName(patch.name, current.name),
    recipe: patch.recipe ? { ...patch.recipe, look: { ...patch.recipe.look, preset: id } } : current.recipe,
  }
  set({ brushes: state.brushes.map((brush) => (brush.id === id ? next : brush)) })
  return store((table) => { table.put(next) })
}

export async function deleteBrush(id: string): Promise<boolean> {
  const brush = state.brushes.find((item) => item.id === id)
  if (!brush) return false
  set({ brushes: state.brushes.filter((item) => item.id !== id) })
  if (brush.tip) registerTip(tipId(id), null)
  return store((table) => { table.delete(id) })
}

/** For tests: forgets everything in memory. */
export function resetBrushLibrary(): void {
  for (const brush of state.brushes) if (brush.tip) registerTip(tipId(brush.id), null)
  state = { brushes: [], ready: false }
  loading = null
  database?.close()
  database = null
}

// ---------------------------------------------------------------------------------------------
// Choosing brushes
// ---------------------------------------------------------------------------------------------

export type BrushToolKey = 'brush' | 'eraser' | 'clone'

/** The brush options a tool paints with, or null for tools without them. */
export function brushToolKey(tool: ToolId): BrushToolKey | null {
  return tool === 'brush' || tool === 'eraser' ? tool : tool === 'clone-stamp' ? 'clone' : null
}

/** Every brush in list order: the user's own first. */
export function allBrushes(): readonly { readonly id: string; readonly name: string; readonly recipe: BrushRecipe; readonly own: boolean }[] {
  return [
    ...state.brushes.map(({ id, name, recipe }) => ({ id, name, recipe, own: true })),
    ...BRUSH_GROUPS.flatMap((group) => group.brushes).map(({ id, name, recipe }) => ({ id, name, recipe, own: false })),
  ]
}

export function brushName(id: string): string {
  return builtInBrush(id)?.name ?? state.brushes.find((brush) => brush.id === id)?.name ?? 'Brush'
}

/** The size last used with each brush, so going back to one finds it as it was left. */
const lastSizes = new Map<string, number>()

/** Makes a brush the current one of a tool. Colour, opacity, blend mode and symmetry stay. */
export function chooseBrush(editor: EditorStore, key: BrushToolKey, id: string, picture: { readonly width: number; readonly height: number }): boolean {
  const own = state.brushes.find((brush) => brush.id === id)
  const builtIn = own ? null : builtInBrush(id)
  const recipe = own ? own.recipe : builtIn ? brushForPicture(builtIn.recipe, picture.width, picture.height) : null
  if (!recipe) return false
  const current = editor.getState().options[key]
  lastSizes.set(current.look.preset, current.size)
  editor.updateOptions(key, { ...recipe, size: lastSizes.get(id) ?? recipe.size })
  return true
}

/** The current options as a brush. */
export function recipeOf(options: BrushOptions): BrushRecipe {
  const { size, hardness, flow, spacing, smoothing, pressureSize, pressureOpacity, look } = options
  return { size, hardness, flow, spacing, smoothing, pressureSize, pressureOpacity, look }
}

/**
 * A brush tip from picture pixels: dark is paint and white is not, as in Photoshop; with `keepColors` the
 * pixels themselves are painted. Null when nothing would paint.
 */
export function tipFromPixels(pixels: PixelBuffer, keepColors: boolean): TipImage | null {
  const { width, height, data } = pixels
  const count = width * height
  const full = new Uint8Array(count)
  let left = width
  let right = -1
  let top = height
  let bottom = -1
  for (let i = 0, p = 0; i < count; i += 1, p += 4) {
    const gray = 0.299 * data[p] + 0.587 * data[p + 1] + 0.114 * data[p + 2]
    const value = keepColors ? data[p + 3] : Math.round(((255 - gray) * data[p + 3]) / 255)
    full[i] = value
    // Nearly white is still white (JPEG pictures of a drawing are never quite clean).
    if (value < 6) {
      full[i] = 0
      continue
    }
    const x = i % width
    const y = (i - x) / width
    if (x < left) left = x
    if (x > right) right = x
    if (y < top) top = y
    if (y > bottom) bottom = y
  }
  if (right < left) return null
  const w = right - left + 1
  const h = bottom - top + 1
  const alpha = new Uint8Array(w * h)
  const rgb = keepColors ? new Uint8Array(w * h * 3) : null
  for (let y = 0; y < h; y += 1) {
    for (let x = 0; x < w; x += 1) {
      const from = (y + top) * width + x + left
      const to = y * w + x
      alpha[to] = full[from]
      if (rgb) for (let c = 0; c < 3; c += 1) rgb[to * 3 + c] = data[from * 4 + c]
    }
  }
  return { width: w, height: h, alpha, rgb }
}

/** A ready brush from picture pixels, or null when nothing would paint. */
export function brushFromPixels(pixels: PixelBuffer, name: string, keepColors: boolean): ImportedBrush | null {
  const image = tipFromPixels(pixels, keepColors)
  if (!image) return null
  return { name, recipe: recipeForTip(Math.max(image.width, image.height), 0.25), tip: { frames: [fitTip(image)], pick: 'random' } }
}
