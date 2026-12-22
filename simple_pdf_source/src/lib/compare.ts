import type { PDFDocumentProxy } from 'pdfjs-dist'
import { getPageTextContent, pdfjs } from './pdf'

export interface ComparedWord {
  text: string
  pageIndex: number
  /** On the page as shown at 100 %. */
  left: number
  top: number
  width: number
  height: number
}

export interface TextChange {
  removed: ComparedWord[]
  added: ComparedWord[]
}

/** A longest common subsequence costs one table cell per word pair; larger stretches are divided first. */
const MAX_TABLE = 2_000_000

/**
 * Pairs of equal words of two texts, in order. Long texts are divided at words
 * that occur once in both; only the short stretches between are compared in full.
 */
export function matchWords(a: string[], b: string[]): Array<[number, number]> {
  const pairs: Array<[number, number]> = []
  const stack: Array<[number, number, number, number]> = [[0, a.length, 0, b.length]]
  while (stack.length) {
    let [a0, a1, b0, b1] = stack.pop()!
    while (a0 < a1 && b0 < b1 && a[a0] === b[b0]) pairs.push([a0++, b0++])
    while (a0 < a1 && b0 < b1 && a[a1 - 1] === b[b1 - 1]) pairs.push([--a1, --b1])
    const [n, m] = [a1 - a0, b1 - b0]
    if (!n || !m) continue
    if (n * m <= MAX_TABLE) {
      const width = m + 1
      const table = new Uint32Array((n + 1) * width)
      for (let i = n - 1; i >= 0; i -= 1) {
        for (let j = m - 1; j >= 0; j -= 1) {
          table[i * width + j] = a[a0 + i] === b[b0 + j] ? table[(i + 1) * width + j + 1] + 1 : Math.max(table[(i + 1) * width + j], table[i * width + j + 1])
        }
      }
      for (let i = 0, j = 0; i < n && j < m;) {
        if (a[a0 + i] === b[b0 + j]) pairs.push([a0 + i++, b0 + j++])
        else if (table[(i + 1) * width + j] >= table[i * width + j + 1]) i += 1
        else j += 1
      }
      continue
    }
    const once = new Map<string, { a: number; b: number }>()
    for (let i = a0; i < a1; i += 1) once.set(a[i], once.has(a[i]) ? { a: -1, b: -1 } : { a: i, b: -1 })
    for (let j = b0; j < b1; j += 1) {
      const entry = once.get(b[j])
      if (entry && entry.a >= 0) entry.b = entry.b === -1 ? j : -2
    }
    // The longest run of those words that keeps its order in both texts.
    const anchors = [...once.values()].filter((entry) => entry.a >= 0 && entry.b >= 0).sort((x, y) => x.a - y.a)
    const tails: number[] = []
    const previous = new Int32Array(anchors.length).fill(-1)
    for (let index = 0; index < anchors.length; index += 1) {
      let low = 0
      let high = tails.length
      while (low < high) {
        const middle = (low + high) >> 1
        if (anchors[tails[middle]].b < anchors[index].b) low = middle + 1
        else high = middle
      }
      if (low) previous[index] = tails[low - 1]
      tails[low] = index
    }
    if (!tails.length) continue
    const chain: Array<{ a: number; b: number }> = []
    for (let index = tails[tails.length - 1]; index >= 0; index = previous[index]) chain.unshift(anchors[index])
    let [fromA, fromB] = [a0, b0]
    for (const anchor of chain) {
      stack.push([fromA, anchor.a, fromB, anchor.b])
      pairs.push([anchor.a, anchor.b])
      fromA = anchor.a + 1
      fromB = anchor.b + 1
    }
    stack.push([fromA, a1, fromB, b1])
  }
  return pairs.sort((x, y) => x[0] - y[0])
}

/** Runs of removed and added words between the words both texts share. */
export function textChanges(before: ComparedWord[], after: ComparedWord[]): TextChange[] {
  const changes: TextChange[] = []
  let [i, j] = [0, 0]
  for (const [nextI, nextJ] of [...matchWords(before.map((word) => word.text), after.map((word) => word.text)), [before.length, after.length]]) {
    if (nextI > i || nextJ > j) changes.push({ removed: before.slice(i, nextI), added: after.slice(j, nextJ) })
    i = nextI + 1
    j = nextJ + 1
  }
  return changes
}

/** Every word of a document with its place on the page. */
export async function documentWords(pdf: PDFDocumentProxy, isCancelled: () => boolean): Promise<ComparedWord[]> {
  const words: ComparedWord[] = []
  for (let index = 0; index < pdf.numPages; index += 1) {
    if (isCancelled()) return words
    const page = await pdf.getPage(index + 1)
    const viewport = page.getViewport({ scale: 1 })
    const content = await getPageTextContent(page)
    for (const item of content.items) {
      if (!('str' in item) || !item.str.trim()) continue
      const matrix = pdfjs.Util.transform(viewport.transform, item.transform)
      const size = Math.hypot(matrix[2], matrix[3]) || item.height
      const angle = Math.atan2(matrix[1], matrix[0])
      for (const match of item.str.matchAll(/\S+/g)) {
        // Words are placed by their share of the run: close enough to mark them.
        const start = item.width * match.index / item.str.length
        const length = item.width * match[0].length / item.str.length
        const [x, y] = [matrix[4] + Math.cos(angle) * start, matrix[5] + Math.sin(angle) * start]
        const corners = [[0, 0], [length, 0], [0, -size], [length, -size]].map(([u, w]) => [x + Math.cos(angle) * u - Math.sin(angle) * w, y + Math.sin(angle) * u + Math.cos(angle) * w])
        const left = Math.min(...corners.map((corner) => corner[0]))
        const top = Math.min(...corners.map((corner) => corner[1])) + size * 0.18
        words.push({
          text: match[0].normalize('NFKC'),
          pageIndex: index,
          left,
          top,
          width: Math.max(...corners.map((corner) => corner[0])) - left,
          height: Math.max(...corners.map((corner) => corner[1])) - top + size * 0.24,
        })
      }
    }
  }
  return words
}
