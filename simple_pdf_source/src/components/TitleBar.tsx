import { useEffect, useState } from 'react'
import type { PointerEvent } from 'react'
import { FileText, Minus, Square, Copy, X } from 'lucide-react'
import { IconButton } from './ui'

interface TitleBarProps {
  fileName?: string
  dirty?: boolean
  /** The press on the name that may become a drag of the whole document. */
  onDocumentPress?: (event: PointerEvent<HTMLElement>) => void
  onClose: () => void
}

export function TitleBar({ fileName, dirty, onDocumentPress, onClose }: TitleBarProps) {
  const [maximized, setMaximized] = useState(false)

  useEffect(() => window.simple.onMaximized(setMaximized), [])

  return (
    <header className="titlebar">
      <div className="titlebar-drag">
        <img className="brand-mark" src="./brand-icon.png" alt="" />
        {fileName && (
          <>
            <span className="title-divider">/</span>
            {onDocumentPress ? (
              <span className="document-title is-draggable" title={`${fileName}\nDrag out of the window to save a copy`} onPointerDown={onDocumentPress}>
                <FileText size={13} strokeWidth={1.8} aria-hidden="true" /><span>{fileName}</span>
              </span>
            ) : <span className="document-title" title={fileName}>{fileName}</span>}
            {dirty && <span className="dirty-dot" aria-label="Unsaved changes" title="Unsaved changes" />}
          </>
        )}
      </div>
      <div className="window-controls">
        <IconButton icon={Minus} label="Minimize" onClick={() => window.simple.minimize()} />
        <IconButton icon={maximized ? Copy : Square} label={maximized ? 'Restore' : 'Maximize'} onClick={() => window.simple.toggleMaximize()} />
        <IconButton icon={X} label="Close" className="window-close" onClick={onClose} />
      </div>
    </header>
  )
}
