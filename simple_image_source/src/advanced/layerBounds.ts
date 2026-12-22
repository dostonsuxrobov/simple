// src/advanced/layerBounds.ts
import type { IntRect } from '../imaging/types.ts'
import type { Layer } from './types.ts'

/** Document-space bounds of a layer's own pixels (raster surface or text/shape raster cache), or null. */
export function layerContentBounds(layer: Layer): IntRect | null {
  let bounds: IntRect | null = null
  let ox = 0
  let oy = 0
  if (layer.kind === 'raster') {
    bounds = layer.surface.contentBounds()
    ox = layer.offsetX
    oy = layer.offsetY
  } else if (layer.kind === 'text' || layer.kind === 'shape') {
    bounds = layer.raster.surface.contentBounds()
    ox = layer.raster.offsetX
    oy = layer.raster.offsetY
  }
  return bounds ? { x: bounds.x + ox, y: bounds.y + oy, width: bounds.width, height: bounds.height } : null
}
