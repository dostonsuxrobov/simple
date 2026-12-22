import type { SheetData, WorkbookModel } from '../spreadsheet-types'
import { DocumentSession } from '../simple-io/document-session'
import type { DocumentSessionOptions } from '../simple-io/document-session'
import type { RecoveryEntry, RecoveryPart, RecoveryPayload, SimpleIO } from '../simple-io/io-client'

/**
 * Crash recovery for the open workbook. The shared DocumentSession decides when a copy is
 * written (3 s after the last edit, at the latest 30 s into continuous editing) and when it is
 * dropped; this file turns the model into recovery parts and back.
 *
 * The model is immutable, so a copy is made in slices between which the page stays responsive.
 * Each sheet is its own compressed part, and a sheet that did not change since the last copy
 * is neither serialized nor written again.
 */
const VERSION = 1
/** Longest stretch of work between two pauses. */
const SLICE_MS = 6
const CELLS_PER_LINE = 256
/** Text handed to the compressor at once. */
const CHUNK_CHARS = 64 * 1024

interface CellPosition { row: number; col: number }

/** What a recovery copy stores next to the workbook. */
export interface RecoveryDetails {
  version: number
  sourceFormat: string
  warnings: string[]
  /** The selected cells of the active sheet. */
  selection: { anchor: CellPosition; focus: CellPosition } | null
}

/** Lets input, painting and other tasks run. Unlike a timer it is not slowed down in a hidden window. */
function createPauser() {
  const channel = new MessageChannel()
  let resume: (() => void) | null = null
  channel.port1.onmessage = () => { const next = resume; resume = null; next?.() }
  let sliceStart = performance.now()
  return {
    async pauseIfDue() {
      if (performance.now() - sliceStart < SLICE_MS) return
      await new Promise<void>((resolve) => { resume = resolve; channel.port2.postMessage(0) })
      sliceStart = performance.now()
    },
    close() { channel.port1.close(); channel.port2.close() },
  }
}

type Pauser = ReturnType<typeof createPauser>

async function readAll(stream: ReadableStream<Uint8Array>): Promise<Uint8Array> {
  return new Uint8Array(await new Response(stream as ReadableStream<Uint8Array<ArrayBuffer>>).arrayBuffer())
}

/** A sheet as compressed lines of JSON: the sheet without its cells, then the cells in groups. */
async function packSheet(sheet: SheetData, pauser: Pauser): Promise<Uint8Array> {
  const compressor = new CompressionStream('gzip')
  const output = readAll(compressor.readable)
  const writer = compressor.writable.getWriter()
  const encoder = new TextEncoder()
  let text = ''
  const flush = async () => {
    if (!text) return
    const bytes = encoder.encode(text)
    text = ''
    await writer.write(bytes)
    await pauser.pauseIfDue()
  }
  const { cells, ...rest } = sheet
  text = JSON.stringify(rest) + '\n'
  let group: SheetData['cells'] = {}
  let count = 0
  for (const address in cells) {
    group[address] = cells[address]
    count += 1
    if (count < CELLS_PER_LINE) continue
    text += JSON.stringify(group) + '\n'
    group = {}
    count = 0
    if (text.length >= CHUNK_CHARS) await flush()
    else await pauser.pauseIfDue()
  }
  if (count) text += JSON.stringify(group) + '\n'
  await flush()
  await writer.close()
  return output
}

async function unpackSheet(data: Uint8Array, pauser: Pauser): Promise<SheetData> {
  const stream = new Blob([data as Uint8Array<ArrayBuffer>]).stream().pipeThrough(new DecompressionStream('gzip'))
  const text = new TextDecoder().decode(await readAll(stream))
  let start = text.indexOf('\n')
  const sheet = { ...JSON.parse(text.slice(0, start)), cells: {} } as SheetData
  while (start + 1 < text.length) {
    const end = text.indexOf('\n', start + 1)
    if (end < 0) throw new Error('The recovery copy is incomplete.')
    Object.assign(sheet.cells, JSON.parse(text.slice(start + 1, end)))
    start = end
    await pauser.pauseIfDue()
  }
  return sheet
}

/** Makes the recovery parts of a workbook, keeping the parts of unchanged sheets from call to call. */
export function createWorkbookPacker() {
  let previous = new Map<SheetData, Uint8Array>()
  return async (workbook: WorkbookModel): Promise<RecoveryPart[]> => {
    const pauser = createPauser()
    try {
      const next = new Map<SheetData, Uint8Array>()
      const parts: RecoveryPart[] = []
      for (const [index, sheet] of workbook.sheets.entries()) {
        const data = previous.get(sheet) || await packSheet(sheet, pauser)
        next.set(sheet, data)
        parts.push({ name: `sheet-${index + 1}.gz`, data })
      }
      previous = next
      const { sheets, ...rest } = workbook
      return [{ name: 'workbook.json', data: JSON.stringify({ ...rest, sheetCount: sheets.length }) }, ...parts]
    } finally {
      pauser.close()
    }
  }
}

/** Rebuilds a workbook from its recovery parts. Throws when one is missing or damaged. */
export async function unpackWorkbook(payload: RecoveryPayload): Promise<WorkbookModel> {
  if (payload.ok === false) throw new Error(payload.message || 'The recovery copy could not be read.')
  const parts = new Map<string, Uint8Array | string>()
  if (Array.isArray(payload.parts)) for (const part of payload.parts) { if (part.data !== undefined) parts.set(part.name, part.data) }
  else for (const [name, data] of Object.entries(payload.parts)) parts.set(name, data)
  const head = parts.get('workbook.json')
  if (typeof head !== 'string') throw new Error('The recovery copy is incomplete.')
  const { sheetCount, ...rest } = JSON.parse(head) as WorkbookModel & { sheetCount: number }
  const pauser = createPauser()
  try {
    const sheets: SheetData[] = []
    for (let index = 1; index <= sheetCount; index += 1) {
      const data = parts.get(`sheet-${index}.gz`)
      if (!(data instanceof Uint8Array)) throw new Error('The recovery copy is incomplete.')
      sheets.push(await unpackSheet(data, pauser))
    }
    if (!sheets.length) throw new Error('The recovery copy is incomplete.')
    return { ...rest, sheets }
  } finally {
    pauser.close()
  }
}

/** The details stored next to a copy; the bridge returns them as `meta`. */
export function recoveryDetails(entry: RecoveryEntry, payload: RecoveryPayload): RecoveryDetails {
  const stored = payload as { meta?: unknown; extra?: unknown }
  const details = (stored.meta ?? stored.extra ?? {}) as Partial<RecoveryDetails>
  return {
    version: details.version ?? VERSION,
    sourceFormat: details.sourceFormat || entry.format || 'xlsx',
    warnings: Array.isArray(details.warnings) ? details.warnings.filter((item) => typeof item === 'string') : [],
    selection: details.selection || null,
  }
}

export interface RecoverySource {
  workbook: WorkbookModel
  name: string
  details: Omit<RecoveryDetails, 'version'>
}

export interface WorkbookRecovery {
  readonly documentId: string
  /** The workbook changed (also by Undo and Redo). */
  changed(): void
  /** Everything up to now is in the file: the copy is dropped. */
  saved(name: string, path: string, format: string): Promise<void>
  /** The changes are not wanted: the copy is dropped. */
  discard(): Promise<void>
  /** Writes what the copy does not have yet, waiting at most this long. */
  flush(reason: string, deadlineMs?: number): Promise<void>
  /** Stops writing copies, after dropping this document's. */
  close(): Promise<void>
  /** Stops writing copies and leaves this document's alone. */
  dispose(): void
}

export interface WorkbookRecoveryHost {
  /** The open workbook, or null once this document was replaced. */
  source(): RecoverySource | null
  /** Whether it has unsaved changes. */
  dirty(): boolean
  options?: Pick<DocumentSessionOptions, 'recovery' | 'timers' | 'log' | 'windowEvents'>
}

interface RestoredWorkbook { workbook: WorkbookModel; details: RecoveryDetails }

function createSession(io: SimpleIO, documentId: string | undefined, host: WorkbookRecoveryHost, onRestore?: (restored: RestoredWorkbook) => void) {
  const pack = createWorkbookPacker()
  let saved = { path: '', name: '', format: '' }
  const session = new DocumentSession({
    commitPendingEdits: () => undefined,
    isPristine: () => !host.dirty(),
    // The app saves the workbook itself; this only tells the session that it did.
    save: async (request) => ({ ok: true, ...saved, revision: request.revision }),
    snapshotForRecovery: async () => {
      const source = host.source()
      if (!source) return null
      const parts = await pack(source.workbook)
      const warnings = source.details.warnings.slice(0, 100).map((warning) => warning.slice(0, 500))
      return { parts, title: source.name, format: source.details.sourceFormat, extra: { version: VERSION, ...source.details, warnings } }
    },
    restoreFromRecovery: async (entry, payload) => { onRestore?.({ workbook: await unpackWorkbook(payload), details: recoveryDetails(entry, payload) }) },
    title: () => host.source()?.name || '',
    notify: () => {},
  }, io, { module: 'calc', kind: 'spreadsheet', docId: documentId, windowTitle: false, handleRequests: false, ...host.options })
  const recovery: WorkbookRecovery = {
    get documentId() { return session.docId },
    changed: () => session.noteChange(),
    saved: async (name, path, format) => {
      saved = { name, path, format }
      await session.save()
    },
    discard: () => session.discard(),
    flush: (reason, deadlineMs) => session.flushRecovery(reason, deadlineMs),
    close: async () => {
      await session.discard()
      session.dispose()
    },
    dispose: () => session.dispose(),
  }
  return { session, recovery }
}

/** Keeps recovery copies of a document the app just opened or created. */
export function trackWorkbook(io: SimpleIO, documentId: string, host: WorkbookRecoveryHost): WorkbookRecovery {
  return createSession(io, documentId, host).recovery
}

/**
 * Reads a recovery copy back and takes it over for this window.
 * @returns null when it could not be restored; it then stays on offer
 */
export async function restoreWorkbook(io: SimpleIO, entry: RecoveryEntry, host: WorkbookRecoveryHost): Promise<(RestoredWorkbook & { recovery: WorkbookRecovery }) | null> {
  let restored: RestoredWorkbook | null = null
  const { session, recovery } = createSession(io, undefined, host, (value) => { restored = value })
  if (await session.restore(entry) && restored) return { ...(restored as RestoredWorkbook), recovery }
  session.dispose()
  return null
}
