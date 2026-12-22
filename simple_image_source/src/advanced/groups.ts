// src/advanced/groups.ts
// Layer groups. The document keeps one flat list, bottom to top; a group is an entry of its own (kind
// 'group') that lies directly above everything in it, and each layer names the group it is in (parentId).
// So [sky, body, wheel, Car, title] with body and wheel in "Car" shows as Title / Car (Wheel, Body) / Sky.
// Everything here is pure: the store, the compositor, the panel and the tools share it.
import type { IntRect } from '../imaging/types.ts'
import type { DocumentState, GroupLayer, Layer, LayerId, LayerLocks } from './types.ts'
import { LIMITS } from './types.ts'
import { layerContentBounds } from './layerBounds.ts'

type Layers = readonly Layer[]

/** A place in the stack: an index of the flat list and the group it is in. */
export interface LayerPlace {
  readonly index: number
  readonly parentId: LayerId | null
}

export function isGroup(layer: Layer | null | undefined): layer is GroupLayer {
  return Boolean(layer && layer.kind === 'group')
}

export function parentIdOf(layer: Layer): LayerId | null {
  return layer.parentId ?? null
}

/** The groups a layer is in, the nearest first. */
export function ancestorsOf(layers: Layers, layer: Layer): GroupLayer[] {
  const out: GroupLayer[] = []
  let id = parentIdOf(layer)
  while (id !== null && out.length <= layers.length) {
    const parent = layers.find((entry) => entry.id === id)
    if (!isGroup(parent)) break
    out.push(parent)
    id = parentIdOf(parent)
  }
  return out
}

export function depthOf(layers: Layers, layer: Layer): number {
  return ancestorsOf(layers, layer).length
}

export function isWithin(layers: Layers, layer: Layer, groupId: LayerId): boolean {
  return ancestorsOf(layers, layer).some((group) => group.id === groupId)
}

/** Index of the lowest entry of the block that ends at `index`: the layer itself, or the bottom of a group's contents. */
export function blockStart(layers: Layers, index: number): number {
  const layer = layers[index]
  if (!isGroup(layer)) return index
  let start = index
  while (start > 0 && isWithin(layers, layers[start - 1], layer.id)) start -= 1
  return start
}

/** A layer with everything in it, bottom to top (the layer itself last). */
export function blockOf(layers: Layers, id: LayerId): Layer[] {
  const index = layers.findIndex((layer) => layer.id === id)
  return index < 0 ? [] : layers.slice(blockStart(layers, index), index + 1)
}

/** The layer just below in the same group, or null. */
export function siblingBelow(layers: Layers, id: LayerId): Layer | null {
  const index = layers.findIndex((layer) => layer.id === id)
  if (index < 0) return null
  const below = layers[blockStart(layers, index) - 1]
  return below && parentIdOf(below) === parentIdOf(layers[index]) ? below : null
}

/** The layer just above in the same group, or null. */
export function siblingAbove(layers: Layers, id: LayerId): Layer | null {
  const layer = layers.find((entry) => entry.id === id)
  if (!layer) return null
  for (let index = layers.indexOf(layer) + 1; index < layers.length; index += 1) {
    if (layers[index].id === parentIdOf(layer)) return null
    if (parentIdOf(layers[index]) === parentIdOf(layer)) return layers[index]
  }
  return null
}

/** False when the layer or a group it is in is hidden. */
export function shownInGroups(layers: Layers, layer: Layer): boolean {
  return layer.visible && ancestorsOf(layers, layer).every((group) => group.visible)
}

/** The layer's own locks together with those of the groups it is in. */
export function effectiveLocks(layers: Layers, layer: Layer): LayerLocks {
  const chain = [layer, ...ancestorsOf(layers, layer)]
  return {
    pixels: chain.some((entry) => entry.locks.pixels),
    position: chain.some((entry) => entry.locks.position),
    transparency: chain.some((entry) => entry.locks.transparency),
  }
}

/** The entry that keeps a layer (with everything in it) in place, or null: itself, a group around it, or something in it. */
export function positionLock(layers: Layers, layer: Layer): Layer | null {
  return [...blockOf(layers, layer.id).reverse(), ...ancestorsOf(layers, layer)].find((entry) => entry.locks.position) ?? null
}

/** Document-space bounds of the pixels of a layer, or of everything in a group. */
export function treeBounds(layers: Layers, layer: Layer, visibleOnly = false): IntRect | null {
  if (!isGroup(layer)) return layerContentBounds(layer)
  let x0 = Infinity
  let y0 = Infinity
  let x1 = -Infinity
  let y1 = -Infinity
  for (const entry of blockOf(layers, layer.id)) {
    if (visibleOnly && !shownInGroups(layers, entry)) continue
    const b = layerContentBounds(entry)
    if (!b) continue
    x0 = Math.min(x0, b.x)
    y0 = Math.min(y0, b.y)
    x1 = Math.max(x1, b.x + b.width)
    y1 = Math.max(y1, b.y + b.height)
  }
  return x1 > x0 && y1 > y0 ? { x: x0, y: y0, width: x1 - x0, height: y1 - y0 } : null
}

/** Area whose composite depends on a layer ('all' when it, or something in it, is an adjustment). */
export function treeDirty(layers: Layers, layer: Layer): IntRect | 'all' | null {
  if (layer.kind === 'adjustment') return 'all'
  if (isGroup(layer) && blockOf(layers, layer.id).some((entry) => entry.kind === 'adjustment')) return 'all'
  return treeBounds(layers, layer)
}

/** Groups below which a group may still go: 0 for a plain layer. */
export function blockHeight(layers: Layers, id: LayerId): number {
  const block = blockOf(layers, id)
  const top = block[block.length - 1]
  if (!top) return 0
  const own = depthOf(layers, top)
  return block.reduce((height, entry) => Math.max(height, isGroup(entry) ? depthOf(layers, entry) - own + 1 : 0), 0)
}

/** Groups a layer put between layers[index - 1] and layers[index] can be in, the innermost first (null = none). */
export function parentsAt(layers: Layers, index: number): (LayerId | null)[] {
  const above = layers[index]
  const below = layers[index - 1]
  const out: (LayerId | null)[] = []
  let id: LayerId | null = above ? (isGroup(above) ? above.id : parentIdOf(above)) : null
  for (;;) {
    out.push(id)
    // Something of this group lies below: the gap cannot be outside it.
    if (id === null || (below && isWithin(layers, below, id))) return out
    const group = layers.find((layer) => layer.id === id)
    id = group ? parentIdOf(group) : null
  }
}

/** The wanted group when a layer at `index` can be in it, else the one the layer below is in. */
export function parentAt(layers: Layers, index: number, wanted: LayerId | null | undefined): LayerId | null {
  const allowed = parentsAt(layers, index)
  if (wanted !== undefined && allowed.includes(wanted)) return wanted
  const below = layers[index - 1]
  const natural = below ? parentIdOf(below) : null
  return allowed.includes(natural) ? natural : allowed[allowed.length - 1]
}

/** Where a new layer goes: in the active group when it is open, else above the active layer. */
export function placeForNew(state: Pick<DocumentState, 'layers' | 'activeLayerId'>): LayerPlace {
  const index = state.layers.findIndex((layer) => layer.id === state.activeLayerId)
  const active = state.layers[index]
  if (!active) return { index: state.layers.length, parentId: null }
  if (isGroup(active) && active.expanded) return { index, parentId: active.id }
  return { index: index + 1, parentId: parentIdOf(active) }
}

/** What is wrong with the grouping of a layer list, or null. */
export function groupProblem(layers: Layers): string | null {
  // From the top down, the open groups are a stack; a layer closes every group it is not in.
  const open: LayerId[] = []
  for (let index = layers.length - 1; index >= 0; index -= 1) {
    const layer = layers[index]
    const parent = parentIdOf(layer)
    while (open.length && open[open.length - 1] !== parent) open.pop()
    if (parent !== null && !open.length) return `"${layer.name}" is not next to the rest of its group`
    if (isGroup(layer)) {
      open.push(layer.id)
      if (open.length > LIMITS.maxGroupDepth) return `groups can be at most ${LIMITS.maxGroupDepth} deep`
    }
  }
  return null
}

/** The chosen layers in stack order, without those that are in a chosen group anyway. */
export function topmostOf(layers: Layers, ids: Iterable<LayerId>): Layer[] {
  const wanted = new Set(ids)
  return layers.filter((layer) => wanted.has(layer.id) && !ancestorsOf(layers, layer).some((group) => wanted.has(group.id)))
}

/** The layers the panel shows as selected: its own choice as long as the active layer is one of them. */
export function selectedIds(state: Pick<DocumentState, 'layers' | 'activeLayerId'>, chosen: readonly LayerId[]): LayerId[] {
  const { activeLayerId } = state
  if (activeLayerId === null) return []
  if (!chosen.includes(activeLayerId)) return [activeLayerId]
  return state.layers.filter((layer) => chosen.includes(layer.id)).map((layer) => layer.id)
}

/**
 * The list with the blocks of `ids` lifted out and put back together at `index` (an index of the list as
 * it is now) in group `parentId`, or null when they cannot go there.
 */
export function movedBlocks(layers: Layers, ids: Iterable<LayerId>, place: LayerPlace): Layer[] | null {
  const tops = topmostOf(layers, ids)
  const taken = new Set<LayerId>()
  const lifted: Layer[] = []
  for (const top of tops) {
    for (const entry of blockOf(layers, top.id)) {
      taken.add(entry.id)
      lifted.push(entry === top && parentIdOf(top) !== place.parentId ? { ...top, parentId: place.parentId } : entry)
    }
  }
  if (!lifted.length || (place.parentId !== null && taken.has(place.parentId))) return null
  const index = Math.min(Math.max(0, place.index), layers.length)
  const next = [
    ...layers.slice(0, index).filter((layer) => !taken.has(layer.id)),
    ...lifted,
    ...layers.slice(index).filter((layer) => !taken.has(layer.id)),
  ]
  return groupProblem(next) ? null : next
}

/** The rows of the Layers panel, top first: what is in a closed group has none. */
export function panelRows(layers: Layers): Layer[] {
  return layers.filter((layer) => ancestorsOf(layers, layer).every((group) => group.expanded)).reverse()
}

/** How far a layer put into `parentId` is indented in the panel. */
export function depthIn(layers: Layers, parentId: LayerId | null): number {
  const group = parentId === null ? undefined : layers.find((layer) => layer.id === parentId)
  return group ? depthOf(layers, group) + 1 : 0
}

/**
 * Where a drop into the gap just under the panel row `above` (null: over the first row) can go, the
 * innermost group first. Under the last layer of a group that is in the group or outside it: the place
 * whose indentation is nearest to `depth` is taken.
 */
export function dropPlace(layers: Layers, above: Layer | null, depth: number): LayerPlace {
  if (!above) return { index: layers.length, parentId: null }
  const at = layers.indexOf(above)
  // Nothing goes under the Background.
  if (above.kind === 'raster' && above.isBackground) return { index: at + 1, parentId: null }
  const index = isGroup(above) && above.expanded ? at : blockStart(layers, at)
  let parents = parentsAt(layers, index)
  if (isGroup(above) && !above.expanded) parents = parents.slice(parents.indexOf(above.id) + 1)
  const parentId = parents.reduce((best, id) => (Math.abs(depthIn(layers, id) - depth) < Math.abs(depthIn(layers, best) - depth) ? id : best), parents[0])
  return { index, parentId }
}
