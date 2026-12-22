/**
 * Tells whether pages are flying past. What nobody can use at that speed (the
 * selectable text of a page) is made only when the scrolling slows down.
 */
const FAST_PX_PER_MS = 6
const WINDOW_MS = 250
/** Without a scroll event for this long the view is at rest. */
const REST_MS = 150

let steps: Array<{ time: number; top: number }> = []
let waiting: Array<() => void> = []
let timer: ReturnType<typeof setTimeout> | undefined

export function noteScroll(top: number, now = performance.now()) {
  steps = steps.filter((step) => now - step.time <= WINDOW_MS)
  steps.push({ time: now, top })
  if (!waiting.length) return
  clearTimeout(timer)
  if (isScrollingFast(now)) timer = setTimeout(release, REST_MS)
  else release()
}

/** A single jump (Page Down, a click on a thumbnail) is not fast scrolling. */
export function isScrollingFast(now = performance.now()) {
  const first = steps[0]
  const last = steps[steps.length - 1]
  if (steps.length < 3 || now - last.time > REST_MS) return false
  return Math.abs(last.top - first.top) > FAST_PX_PER_MS * Math.max(1, last.time - first.time)
}

function release() {
  clearTimeout(timer)
  const ready = waiting
  waiting = []
  for (const run of ready) run()
}

/** Resolves at once, or when fast scrolling ends. */
export function scrollingSlow(): Promise<void> {
  if (!isScrollingFast()) return Promise.resolve()
  if (!waiting.length) timer = setTimeout(release, REST_MS)
  return new Promise((resolve) => { waiting.push(resolve) })
}
