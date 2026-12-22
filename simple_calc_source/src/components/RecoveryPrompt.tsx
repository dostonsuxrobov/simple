import { useEffect, useRef } from 'react'
import { History, X } from 'lucide-react'
import type { RecoveryEntry } from '../simple-io/io-client'
import { catalogText } from '../simple-io/io-client'
import { describeRecoveryEntry, findRecoveryForPath, orphanBannerText, recoveryBannerText } from '../simple-io/document-session'
import './recovery-prompt.css'

interface RecoveryActions {
  busy: boolean
  onRestore: (entry: RecoveryEntry) => void
  onDiscard: (entry: RecoveryEntry) => void
}

/** The workbooks a crash left unsaved, each with Restore and Discard. */
export function RecoveryList({ entries, busy, onRestore, onDiscard }: RecoveryActions & { entries: RecoveryEntry[] }) {
  return (
    <ul className="recovery-list">
      {entries.map((entry) => {
        const row = describeRecoveryEntry(entry)
        return (
          <li key={row.id}>
            <span className="recovery-copy">
              <strong title={row.title}>{row.title}</strong>
              <small>{row.subtitle}</small>
              {row.folder && <small className="recovery-folder" title={row.folder}>{row.folder}</small>}
              {row.notes.map((note) => <small key={note}>{note}</small>)}
            </span>
            <button type="button" className="ui-button outline sm" disabled={busy} aria-label={`Discard ${row.title}`} onClick={() => onDiscard(entry)}>{catalogText('recovery.discard')}</button>
            <button type="button" className="ui-button sm" disabled={busy || !row.restorable} aria-label={`Restore ${row.title}`} onClick={() => onRestore(entry)}>{catalogText('recovery.restore')}</button>
          </li>
        )
      })}
    </ul>
  )
}

/** The start screen's card. */
export function RecoveryCard(props: RecoveryActions & { entries: RecoveryEntry[] }) {
  if (!props.entries.length) return null
  return (
    <section className="recovery-card ui-card" aria-labelledby="recovery-card-title">
      <h2 id="recovery-card-title"><History size={15} /> {catalogText('recovery.cardTitle')}</h2>
      <RecoveryList {...props} />
    </section>
  )
}

/** The same list over an open workbook. */
export function RecoveryDialog({ onClose, ...props }: RecoveryActions & { entries: RecoveryEntry[]; onClose: () => void }) {
  const closeRef = useRef<HTMLButtonElement>(null)
  useEffect(() => { closeRef.current?.focus() }, [])
  return (
    <div className="recovery-overlay" onMouseDown={(event) => { if (event.target === event.currentTarget) onClose() }}>
      <section
        className="recovery-dialog ui-dialog"
        role="dialog"
        aria-modal="true"
        aria-labelledby="recovery-dialog-title"
        onKeyDown={(event) => { if (event.key === 'Escape') { event.stopPropagation(); onClose() } }}
      >
        <header>
          <h2 id="recovery-dialog-title"><History size={15} /> {catalogText('recovery.cardTitle')}</h2>
          <button ref={closeRef} type="button" className="ui-button ghost icon sm" aria-label="Close" onClick={onClose}><X size={15} /></button>
        </header>
        <RecoveryList {...props} />
      </section>
    </div>
  )
}

/** One line above an open workbook: unsaved changes to this very file, or to others. */
export function RecoveryBar({ entries, path, busy, onRestore, onDiscard, onShow, onDismiss }: RecoveryActions & {
  entries: RecoveryEntry[]
  path: string | null
  onShow: () => void
  onDismiss: () => void
}) {
  if (!entries.length) return null
  const own = path ? findRecoveryForPath(entries, path) : null
  const canRestore = own ? describeRecoveryEntry(own).restorable : false
  return (
    <div className="recovery-bar" role="status">
      <History size={14} />
      <span>{own ? recoveryBannerText(own) : orphanBannerText(entries.length)}</span>
      {own && canRestore && <button type="button" className="ui-button sm" disabled={busy} onClick={() => onRestore(own)}>{catalogText('recovery.bannerRestore')}</button>}
      {own && <button type="button" className="ui-button outline sm" disabled={busy} onClick={() => onDiscard(own)}>{catalogText('recovery.bannerDiscard')}</button>}
      {(!own || entries.length > 1) && <button type="button" className="ui-button outline sm" onClick={onShow}>{catalogText('recovery.show')}</button>}
      <button type="button" className="ui-button ghost icon sm" aria-label="Not now" title="Not now" onClick={onDismiss}><X size={14} /></button>
    </div>
  )
}
