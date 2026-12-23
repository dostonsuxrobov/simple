/// <reference types="vite/client" />

interface ImagePayload {
  data: Uint8Array
  name: string
  path: string | null
  size: number
  /** Lower-case extension without the dot ('png', 'jpg', 'psd', ...). */
  format: string
  mime: string
  directSave: boolean
  /** Modification time of the file when it was read (null without a file). */
  mtimeMs?: number | null
  /** Nothing in the picture is transparent (known for formats the main process decodes: HEIC and TIFF). */
  opaque?: boolean
  /** TIFF: the page shown (from 1) and how many the file has. */
  page?: number
  pageCount?: number
}

interface SavedImage {
  path: string
  name: string
  size: number
  format: string
}

interface ConvertedPdf {
  path: string
  name: string
  size: number
}

interface SaveImageInput {
  data: Uint8Array
  path: string | null
  name: string
  /** 'psd' is sent only from Advanced mode (layered documents). */
  format: 'png' | 'jpeg' | 'webp' | 'psd'
  forceDialog: boolean
  purpose?: 'save' | 'export'
}

interface ImagePrintSettings {
  paper: 'letter' | 'a4' | 'legal'
  orientation: 'portrait' | 'landscape'
  marginMm: number
  scaleMode: 'fit' | 'fill' | 'actual' | 'custom'
  scalePercent: number
  position: 'center' | 'top-left' | 'top-right' | 'bottom-left' | 'bottom-right'
  background: string
  grayscale: boolean
  copies: number
}

interface PrinterChoice {
  name: string
  label: string
  /** False when its queue is paused or refuses jobs. */
  ready: boolean
  isDefault: boolean
}

interface SimpleImageBridge {
  openFile(): Promise<ImagePayload | null>
  /**
   * `latest`: a newer request with it stops this one early (holding Next shows only the last picture).
   * `page`: of a TIFF, from 1. `maxPixels`: refuse a larger HEIC or TIFF before the work of decoding it.
   */
  openPath(path: string, options?: { latest?: boolean; page?: number; maxPixels?: number }): Promise<ImagePayload>
  /** Whether the file still has the size and time it had when it was read ahead. Optional: older test hosts lack it. */
  isCurrent?(path: string, size: number, mtimeMs: number): Promise<boolean>
  listSiblings(path: string): Promise<string[]>
  openBytes(name: string, data: ArrayBuffer): Promise<ImagePayload>
  /** A PDF file's bytes, to be drawn as a picture (Advanced layers, the viewer's preview). */
  readPdf(path: string): Promise<{ data: Uint8Array; name: string; path: string; size: number }>
  openInNewWindow(path?: string): Promise<boolean>
  newWindow(): Promise<boolean>
  saveImage(input: SaveImageInput): Promise<SavedImage | null>
  /**
   * Makes the file for dragging the picture out and returns its path. Without `data`: a copy of the file at
   * `path` (null: the one it was opened from), or null when that is no longer what this document read or wrote.
   */
  prepareDrag(input: { path: string | null; sourceToken: string } | { data: Uint8Array; name: string; format: 'png' | 'jpeg'; sourceToken?: string; sourcePath?: string }): Promise<string | null>
  /** Hands the file to the system's drag; resolves when it is dropped. */
  startDrag(path: string): Promise<void>
  convertToPdf(input: { data: Uint8Array; name: string }): Promise<ConvertedPdf | null>
  printImage(input: { data: Uint8Array; name: string; width: number; height: number; settings: ImagePrintSettings; deviceName?: string }): Promise<boolean>
  /** The printers of this computer and the one to start with. Optional: older test hosts lack it. */
  listPrinters?(lastUsed?: string): Promise<{ printers: PrinterChoice[]; selected: string }>
  copyPng(data: Uint8Array): Promise<{ width: number; height: number }>
  /**
   * System clipboard image as validated PNG bytes, or null when the clipboard holds no image.
   * Optional until the preload provides it ('clipboard:read-image'); callers must feature-check.
   */
  readClipboardImage?(): Promise<Uint8Array | null>
  /** Whether the system clipboard currently offers an image. Optional like readClipboardImage. */
  clipboardHasImage?(): Promise<boolean>
  getVersion(): Promise<string>
  pathForFile(file: File): string | null
  setTitle(title: string): void
  minimize(): void
  toggleMaximize(): void
  confirmClose(): void
  onMaximized(callback: (maximized: boolean) => void): () => void
  onOpenExternal(callback: (path: string) => void): () => void
  onCloseRequested(callback: () => void): () => void
}

interface Window {
  simpleImage: SimpleImageBridge
}
