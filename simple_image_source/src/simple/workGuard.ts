// src/simple/workGuard.ts
// One long pixel job (resize, adjust, straighten) at a time, tied to the document it started on. The canvas
// is reused when another image opens, so a result that arrives late must never reach it: opening a document
// cancels the running job, and a job checks its ticket right before it writes pixels.
import { abortError } from '../shared/workerClient.ts'

export interface WorkTicket {
  /** Aborted when another document loads. */
  readonly signal: AbortSignal
  /** Throws an AbortError unless the document the job started on is still open. */
  assertCurrent(): void
}

export interface WorkGuard {
  readonly busy: boolean
  /** Starts a job, or returns null while another one runs. */
  begin(): WorkTicket | null
  /** Ends the job of `ticket`; false when it was cancelled before (a newer job may be running). */
  end(ticket: WorkTicket): boolean
  /** Cancels the running job, if any. */
  cancel(): boolean
}

export function createWorkGuard(currentDocument: () => number): WorkGuard {
  let running: { ticket: WorkTicket; controller: AbortController } | null = null
  return {
    get busy() { return running !== null },
    begin() {
      if (running) return null
      const controller = new AbortController()
      const documentId = currentDocument()
      const ticket: WorkTicket = {
        signal: controller.signal,
        assertCurrent() {
          if (controller.signal.aborted || currentDocument() !== documentId) throw abortError()
        },
      }
      running = { ticket, controller }
      return ticket
    },
    end(ticket) {
      if (running?.ticket !== ticket) return false
      running = null
      return true
    },
    cancel() {
      if (!running) return false
      const { controller } = running
      running = null
      controller.abort()
      return true
    },
  }
}
