import type { SaveResult } from '../spreadsheet-types'

type RecoverySave = () => Promise<SaveResult | null>

let recoverySave: RecoverySave | null = null

export function registerRecoverySave(handler: RecoverySave) {
  recoverySave = handler
}

export function runRecoverySave(): Promise<SaveResult | null> {
  if (!recoverySave) return Promise.reject(new Error('No workbook is open to recover.'))
  return recoverySave()
}

let recoveryFlush: (() => Promise<void>) | null = null

export function registerRecoveryFlush(handler: () => Promise<void>) {
  recoveryFlush = handler
}

/** Writes the latest edits to the recovery copy, which the reloaded page then offers. */
export async function flushRecovery(): Promise<void> {
  try { await recoveryFlush?.() } catch { /* the copy written before still counts */ }
}
