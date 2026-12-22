import type { InkPoint } from '../types'

export type MeasureUnit = 'in' | 'ft' | 'mm' | 'cm' | 'm' | 'pt'

export interface MeasureSettings {
  unit: MeasureUnit
  /** Drawing scale 1 : scale (1 = the size on paper). */
  scale: number
}

const KEY = 'folio:measure:v1'
/** How many PDF points one unit is on paper. */
const POINTS: Record<MeasureUnit, number> = { in: 72, ft: 864, mm: 72 / 25.4, cm: 72 / 2.54, m: 7200 / 2.54, pt: 1 }

let settings: MeasureSettings | null = null

export function measureSettings(): MeasureSettings {
  if (settings) return settings
  try {
    const stored = JSON.parse(localStorage.getItem(KEY) || '{}')
    settings = {
      unit: stored.unit in POINTS ? stored.unit : 'in',
      scale: Number.isFinite(stored.scale) && stored.scale > 0 ? stored.scale : 1,
    }
  } catch {
    settings = { unit: 'in', scale: 1 }
  }
  return settings
}

export function saveMeasureSettings(next: MeasureSettings) {
  settings = next
  localStorage.setItem(KEY, JSON.stringify(next))
}

export function polygonArea(points: InkPoint[]) {
  let twice = 0
  for (let index = 0; index < points.length; index += 1) {
    const next = points[(index + 1) % points.length]
    twice += points[index].x * next.y - next.x * points[index].y
  }
  return Math.abs(twice) / 2
}

function format(value: number) {
  const digits = value >= 1000 ? 0 : value >= 100 ? 1 : 2
  return value.toLocaleString('en-US', { minimumFractionDigits: digits, maximumFractionDigits: digits })
}

/** The measured length or area of points in PDF space, as shown on the page. */
export function measureLabel(points: InkPoint[], mode: 'distance' | 'area', { unit, scale } = measureSettings()) {
  const factor = scale / POINTS[unit]
  if (mode === 'area') return `${format(polygonArea(points) * factor * factor)} sq ${unit}`
  const [from, to] = [points[0], points[points.length - 1]]
  return `${format(Math.hypot(to.x - from.x, to.y - from.y) * factor)} ${unit}`
}
