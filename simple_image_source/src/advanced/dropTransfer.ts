// src/advanced/dropTransfer.ts
// What a drop on the window carries, read at once (the browser empties a drop when its event ends): files
// first; a picture dragged as a link or a data: address when there is no file. Kept apart from dropFiles.ts
// so the viewer does not load the editor for it.
export interface DroppedImages {
  readonly files: readonly File[]
  /** Addresses of dragged pictures (data:, file: or web), used only when there are no files. */
  readonly links: readonly string[]
}

/** True while something that can become a layer is dragged over the window. */
export function carriesImages(transfer: Pick<DataTransfer, 'types'> | null | undefined): boolean {
  const types = transfer ? Array.from(transfer.types) : []
  return types.includes('Files') || types.includes('text/uri-list')
}

/** The addresses in dropped text: the pictures of an HTML fragment, else the lines of a link list. */
export function linksOf(html: string, uriList: string): string[] {
  const pictures = [...html.matchAll(/<img\b[^>]*?\bsrc\s*=\s*(?:"([^"]*)"|'([^']*)')/gi)]
    .map((match) => (match[1] ?? match[2] ?? '').replace(/&amp;/g, '&').trim())
    .filter(Boolean)
  if (pictures.length) return [...new Set(pictures)]
  return [...new Set(uriList.split(/\r?\n/).map((line) => line.trim()).filter((line) => line && !line.startsWith('#')))]
}

/** The path in a file: address. */
export function pathOfFileAddress(address: string): string {
  return decodeURIComponent(address.replace(/^file:\/\/(localhost)?/i, '').replace(/^\/([a-z]:)/i, '$1'))
}

/** Everything a drop carries, read while its event is still being handled. */
export function readTransfer(transfer: DataTransfer): DroppedImages {
  const files = Array.from(transfer.files)
  if (files.length) return { files, links: [] }
  return { files, links: linksOf(transfer.getData('text/html'), transfer.getData('text/uri-list')) }
}
