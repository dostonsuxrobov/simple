import { FileImage, FileText, FileType2, FolderOpen, ShieldCheck, X } from 'lucide-react'
import type { DragEvent } from 'react'
import type { RecentFile } from '../types'
import type { RecoveryEntry } from '../simple-io/io-client'
import { Button } from './ui'

interface WelcomeProps {
  recentFiles: RecentFile[]
  isDragging: boolean
  onOpen: () => void
  onOpenRecent: (file: RecentFile) => void
  onRemoveRecent: (path: string) => void
  /** Unsaved work an earlier run left behind. */
  recoverable: RecoveryEntry[]
  onRestore: (entry: RecoveryEntry) => void
  onDiscard: (entry: RecoveryEntry) => void
  onDrop: (event: DragEvent<HTMLDivElement>) => void
  onDragEnter: (event: DragEvent<HTMLDivElement>) => void
  onDragLeave: (event: DragEvent<HTMLDivElement>) => void
}

export function Welcome({ recentFiles, isDragging, onOpen, onOpenRecent, onRemoveRecent, recoverable, onRestore, onDiscard, onDrop, onDragEnter, onDragLeave }: WelcomeProps) {
  return (
    <main
      className="welcome"
      onDrop={onDrop}
      onDragOver={(event) => event.preventDefault()}
      onDragEnter={onDragEnter}
      onDragLeave={onDragLeave}
    >
      <section className="welcome-hero">
        <h1>Open a PDF to start</h1>
        <p>Read, edit, comment, sign, redact and organize pages. Files stay on this device.</p>
        <div className={`drop-card ${isDragging ? 'is-dragging' : ''}`}>
          <div className="drop-icon"><FolderOpen size={24} strokeWidth={1.6} /></div>
          <strong>{isDragging ? 'Drop to open' : 'Open a document'}</strong>
          <span>Drop a file here, or several to combine them into one PDF.</span>
          <Button icon={FolderOpen} variant="primary" onClick={onOpen}>Choose file</Button>
          <div className="file-types">
            <span><FileType2 size={14} /> PDF</span>
            <span><FileImage size={14} /> Pictures</span>
            <span><FileText size={14} /> Word, Excel, text and more</span>
          </div>
        </div>
      </section>

      <aside className="recent-panel">
        {recoverable.length > 0 && (
          <section className="recovery-card" aria-label="Unsaved work">
            <h2>Unsaved changes from last time</h2>
            {recoverable.map((entry) => (
              <div key={entry.id} className="recovery-row">
                <span>
                  <strong>{entry.title || 'Untitled PDF'}</strong>
                  <small>{entry.restorable === false ? 'Cannot be restored: the file changed since' : `Kept ${new Date(entry.updatedAt || entry.createdAt || Date.now()).toLocaleString()}`}</small>
                </span>
                <button type="button" className="ui-button ghost sm" aria-label={`Delete the unsaved changes to ${entry.title || 'this PDF'}`} onClick={() => onDiscard(entry)}>Delete</button>
                <button type="button" className="ui-button sm" disabled={entry.restorable === false} aria-label={`Restore ${entry.title || 'this PDF'}`} onClick={() => onRestore(entry)}>Restore</button>
              </div>
            ))}
          </section>
        )}
        <div className="section-heading">
          <div>
            <h2>Recent files</h2>
          </div>
        </div>
        {recentFiles.length ? (
          <div className="recent-list">
            {recentFiles.map((file) => (
              <button key={file.path} type="button" className="recent-row" onClick={() => onOpenRecent(file)}>
                <span className="recent-file-icon"><FileType2 size={17} /></span>
                <span className="recent-copy">
                  <strong>{file.name}</strong>
                  <small>{file.path}</small>
                </span>
                <span
                  role="button"
                  tabIndex={0}
                  className="recent-remove"
                  aria-label={`Remove ${file.name} from recent files`}
                  onClick={(event) => { event.stopPropagation(); onRemoveRecent(file.path) }}
                  onKeyDown={(event) => {
                    if (event.key === 'Enter' || event.key === ' ') {
                      event.stopPropagation()
                      onRemoveRecent(file.path)
                    }
                  }}
                ><X size={14} /></span>
              </button>
            ))}
          </div>
        ) : (
          <div className="recent-empty">
            <FileType2 size={20} />
            <strong>No recent files yet</strong>
            <span>Documents you open will appear here.</span>
          </div>
        )}
        <div className="privacy-note">
          <ShieldCheck size={15} />
          <p><strong>Local-first.</strong> simple never uploads your documents.</p>
        </div>
      </aside>
    </main>
  )
}
