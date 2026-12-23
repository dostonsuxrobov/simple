export type PageDropEdge = 'before' | 'after'

export function pageIndicesForTransfer(selectedPages: ReadonlySet<number>, draggedPage: number) {
  const indices = selectedPages.has(draggedPage) ? [...selectedPages] : [draggedPage]
  return [...new Set(indices)]
    .filter((index) => Number.isInteger(index) && index >= 0)
    .sort((a, b) => a - b)
}

export function pageDropEdge(clientY: number, top: number, height: number): PageDropEdge {
  return clientY < top + Math.max(0, height) / 2 ? 'before' : 'after'
}

export function pageDropInsertIndex(pageIndex: number, edge: PageDropEdge) {
  return pageIndex + (edge === 'after' ? 1 : 0)
}

export function pageReorderDestination(draggedPage: number, insertIndex: number) {
  return insertIndex - (draggedPage < insertIndex ? 1 : 0)
}

export function isPdfTransferFile(file: Pick<File, 'name' | 'type'>) {
  return file.type.toLowerCase() === 'application/pdf' || /\.pdf$/i.test(file.name)
}

/** True when moving these pages to `insertIndex` would leave everything where it is. */
export function isSamePlace(indices: readonly number[], insertIndex: number) {
  if (!indices.length) return true
  const first = Math.min(...indices)
  const last = Math.max(...indices)
  return last - first + 1 === new Set(indices).size && insertIndex >= first && insertIndex <= last + 1
}

export interface PageBox { left: number; top: number; right: number; bottom: number }

/** The last of `count` boxes, ordered from top to bottom, that starts at or above `y` (the first when none does). */
export function boxAtHeight(count: number, boxAt: (index: number) => PageBox, y: number) {
  let low = 0
  let high = count - 1
  while (low < high) {
    const middle = Math.ceil((low + high) / 2)
    if (boxAt(middle).top <= y) low = middle
    else high = middle - 1
  }
  return low
}

/** Where a drop at (x, y) goes in pages laid out in rows, and the page it is drawn beside. */
export function gridInsertPlace(count: number, boxAt: (index: number) => PageBox, x: number, y: number): { insertIndex: number; beside: number; edge: PageDropEdge } {
  const last = boxAtHeight(count, boxAt, y)
  const top = boxAt(last).top
  let first = last
  while (first > 0 && Math.abs(boxAt(first - 1).top - top) < 1) first -= 1
  for (let index = first; index <= last; index += 1) {
    const box = boxAt(index)
    if (x < (box.left + box.right) / 2) return { insertIndex: index, beside: index, edge: 'before' }
  }
  return { insertIndex: last + 1, beside: last, edge: 'after' }
}

/** Scroll speed (px per frame) for a pointer near the top or bottom of a scrolling area while dragging. */
export function dragScrollSpeed(y: number, top: number, bottom: number) {
  const zone = Math.min(90, (bottom - top) / 3)
  if (zone <= 0) return 0
  if (y < top + zone) return -Math.ceil((1 - Math.max(0, y - top) / zone) * 28)
  if (y > bottom - zone) return Math.ceil((1 - Math.max(0, bottom - y) / zone) * 28)
  return 0
}

/** "between pages 2 and 3", for the label at the place of a drop. */
export function placeName(insertIndex: number, pageCount: number) {
  if (insertIndex <= 0) return 'before page 1'
  if (insertIndex >= pageCount) return 'at the end'
  return `between pages ${insertIndex} and ${insertIndex + 1}`
}

function quoted(names: readonly string[]) {
  return names.length === 1 ? `“${names[0]}”` : names.length === 2 ? `“${names[0]}” and “${names[1]}”` : `“${names[0]}” and ${names.length - 1} other files`
}

/** Said while files are being added. */
export function addingMessage(names: readonly string[], documentName: string) {
  const converts = names.some((name) => !/\.pdf$/i.test(name))
  return `Adding ${quoted(names)} to “${documentName}”${converts ? ' and converting to PDF' : ''}…`
}

/** Said once files are part of the document. */
export function addedMessage(files: ReadonlyArray<{ name: string; pages: number; converted: boolean }>, insertIndex: number) {
  const pages = files.reduce((total, file) => total + file.pages, 0)
  const converted = files.filter((file) => file.converted).length
  const how = !converted ? '' : files.length === 1 ? ' was converted to PDF and' : converted === files.length ? ' were converted to PDF and' : ` (${converted} converted to PDF)`
  const where = pages === 1 ? `page ${insertIndex + 1}` : `pages ${insertIndex + 1}–${insertIndex + pages}`
  return `${quoted(files.map((file) => file.name))}${how} ${files.length === 1 ? 'is' : 'are'} now part of this document (${where})`
}
