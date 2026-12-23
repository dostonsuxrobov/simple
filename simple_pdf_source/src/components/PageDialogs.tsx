import { useEffect, useRef, useState } from 'react'
import type { FormEvent, KeyboardEvent, ReactNode } from 'react'
import type { FormFieldKind, FormFieldSettings, FormFieldTarget, PdfProtection, PdfRect, ProtectOptions } from '../types'
import { parsePageRange } from './PrintDialog'
import { Button } from './ui'

interface DialogProps {
  title: string
  submitLabel: string
  submitDisabled?: boolean
  destructive?: boolean
  width?: number
  children: ReactNode
  /** An extra action at the left of the footer. */
  extra?: ReactNode
  /** Leave out the Cancel button when the other two already say it all. */
  noCancel?: boolean
  onSubmit: () => void
  onClose: () => void
}

/** A modal form: Tab stays inside, Escape closes, Enter confirms. */
export function Dialog({ title, submitLabel, submitDisabled, destructive, width = 440, children, extra, noCancel, onSubmit, onClose }: DialogProps) {
  const formRef = useRef<HTMLFormElement>(null)
  useEffect(() => {
    const before = document.activeElement as HTMLElement | null
    const form = formRef.current
    const first = form?.querySelector<HTMLElement>('[data-autofocus]') || form?.querySelector<HTMLElement>('.dialog-body input:not([type=radio]):not([type=checkbox]), .dialog-body select, .dialog-body textarea, .dialog-body input')
    first?.focus()
    // The click that led here may still hand the focus to the page behind.
    const keepInside = (event: FocusEvent) => {
      if (form && event.target instanceof Node && !form.contains(event.target)) first?.focus()
    }
    document.addEventListener('focusin', keepInside)
    return () => { document.removeEventListener('focusin', keepInside); if (before?.isConnected) before.focus({ preventScroll: true }) }
  }, [])

  function keepFocus(event: KeyboardEvent<HTMLFormElement>) {
    if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); onClose(); return }
    if (event.key !== 'Tab') return
    const controls = [...event.currentTarget.querySelectorAll<HTMLElement>('button, input, select, textarea')].filter((element) => !(element as HTMLButtonElement).disabled && element.offsetParent)
    const edge = event.shiftKey ? controls[0] : controls.at(-1)
    if (document.activeElement !== edge) return
    event.preventDefault()
    ;(event.shiftKey ? controls.at(-1) : controls[0])?.focus()
  }

  return (
    <div className="ui-overlay dialog-layer" role="presentation">
      <form
        ref={formRef}
        className="ui-dialog tool-dialog"
        style={{ width }}
        role="dialog"
        aria-modal="true"
        aria-label={title}
        onKeyDown={keepFocus}
        onSubmit={(event: FormEvent) => { event.preventDefault(); if (!submitDisabled) onSubmit() }}
      >
        <header><h2>{title}</h2></header>
        <div className="dialog-body">{children}</div>
        <footer>
          {extra}
          <span className="footer-space" />
          {!noCancel && <Button variant="secondary" onClick={onClose}>Cancel</Button>}
          <button type="submit" data-autofocus={noCancel || undefined} className={`ui-button${destructive ? ' destructive' : ''}`} disabled={submitDisabled}>{submitLabel}</button>
        </footer>
      </form>
    </div>
  )
}

interface PageScope {
  pageCount: number
  currentPage: number
  selectedPages: number[]
}

type Scope = 'all' | 'current' | 'selected' | 'range'

function usePageScope({ pageCount, currentPage, selectedPages }: PageScope, initial: Scope = 'all') {
  const [scope, setScope] = useState<Scope>(initial)
  const [range, setRange] = useState(`1-${pageCount}`)
  const pages = scope === 'all' ? Array.from({ length: pageCount }, (_, index) => index)
    : scope === 'current' ? [currentPage]
      : scope === 'selected' ? selectedPages
        : parsePageRange(range, pageCount)
  const field = (
    <div className="dialog-row">
      <label className="dialog-field">
        <span>Pages</span>
        <select className="ui-input" value={scope} onChange={(event) => setScope(event.target.value as Scope)}>
          <option value="all">All pages</option>
          <option value="current">Current page ({currentPage + 1})</option>
          {selectedPages.length > 1 && <option value="selected">Selected pages ({selectedPages.length})</option>}
          <option value="range">Range…</option>
        </select>
      </label>
      {scope === 'range' && (
        <label className="dialog-field">
          <span>Range</span>
          <input className="ui-input" value={range} placeholder="1-3, 5" aria-invalid={!pages} onChange={(event) => setRange(event.target.value)} />
        </label>
      )}
    </div>
  )
  return { pages, field }
}

function hexToColor(hex: string): [number, number, number] {
  return [1, 3, 5].map((at) => Number.parseInt(hex.slice(at, at + 2), 16) / 255) as [number, number, number]
}

const SLOTS = [
  ['headerLeft', 'Header left'], ['headerCenter', 'Header centre'], ['headerRight', 'Header right'],
  ['footerLeft', 'Footer left'], ['footerCenter', 'Footer centre'], ['footerRight', 'Footer right'],
] as const

type SlotName = typeof SLOTS[number][0]

export interface PageMarkSubmit {
  operation: Record<string, unknown>
  label: string
  done: string
}

export function HeaderFooterDialog({ scope, fileName, onSubmit, onRemove, onClose }: { scope: PageScope; fileName: string; onSubmit: (submit: PageMarkSubmit) => void; onRemove: () => void; onClose: () => void }) {
  const [slots, setSlots] = useState<Record<SlotName, string>>({ headerLeft: '', headerCenter: '', headerRight: '', footerLeft: '', footerCenter: '{page} / {pages}', footerRight: '' })
  const [focused, setFocused] = useState<SlotName>('footerCenter')
  const [fontSize, setFontSize] = useState(9)
  const [margin, setMargin] = useState(28)
  const [color, setColor] = useState('#000000')
  const [startNumber, setStartNumber] = useState(1)
  const [bates, setBates] = useState({ prefix: '', digits: 6, start: 1 })
  const { pages, field } = usePageScope(scope)
  const usesBates = Object.values(slots).some((text) => text.includes('{bates}'))
  const usesPages = Object.values(slots).some((text) => /\{pages?\}/.test(text))
  const filled = Object.values(slots).some((text) => text.trim())
  const insert = (token: string) => setSlots((current) => ({ ...current, [focused]: `${current[focused]}${current[focused] && !/\s$/.test(current[focused]) ? ' ' : ''}${token}` }))

  return (
    <Dialog
      title="Header, footer and numbers"
      submitLabel="Apply"
      width={620}
      submitDisabled={!filled || !pages?.length}
      extra={<Button variant="ghost" onClick={onRemove}>Remove existing</Button>}
      onClose={onClose}
      onSubmit={() => onSubmit({
        operation: { type: 'header-footer', ...slots, pages, fontSize, margin, color: hexToColor(color), startNumber, bates, date: new Date().toLocaleDateString(), file: fileName },
        label: 'Adding header and footer…',
        done: `Header and footer added to ${pages!.length === 1 ? '1 page' : `${pages!.length} pages`}`,
      })}
    >
      <div className="slot-grid">
        {SLOTS.map(([slot, label]) => (
          <label key={slot} className="dialog-field">
            <span>{label}</span>
            <input className="ui-input" data-autofocus={slot === 'footerCenter' ? true : undefined} value={slots[slot]} onFocus={() => setFocused(slot)} onChange={(event) => setSlots({ ...slots, [slot]: event.target.value })} />
          </label>
        ))}
      </div>
      <div className="token-row" role="group" aria-label="Insert into the chosen box">
        <span className="ui-hint">Insert:</span>
        {([['{page}', 'Page number'], ['{pages}', 'Page count'], ['{date}', 'Date'], ['{file}', 'File name'], ['{bates}', 'Bates number']] as const).map(([token, label]) => (
          <button key={token} type="button" className="ui-button outline sm" onClick={() => insert(token)}>{label}</button>
        ))}
      </div>
      <div className="dialog-row">
        <label className="dialog-field"><span>Size (pt)</span><input className="ui-input" type="number" min={5} max={48} value={fontSize} onChange={(event) => setFontSize(Number(event.target.value) || 9)} /></label>
        <label className="dialog-field"><span>Margin (pt)</span><input className="ui-input" type="number" min={6} max={144} value={margin} onChange={(event) => setMargin(Number(event.target.value) || 28)} /></label>
        <label className="dialog-field"><span>Colour</span><input className="ui-input" type="color" value={color} onChange={(event) => setColor(event.target.value)} /></label>
        {usesPages && <label className="dialog-field"><span>First number</span><input className="ui-input" type="number" min={0} value={startNumber} onChange={(event) => setStartNumber(Math.max(0, Math.round(Number(event.target.value) || 0)))} /></label>}
      </div>
      {usesBates && (
        <div className="dialog-row">
          <label className="dialog-field"><span>Bates prefix</span><input className="ui-input" value={bates.prefix} onChange={(event) => setBates({ ...bates, prefix: event.target.value })} /></label>
          <label className="dialog-field"><span>Digits</span><input className="ui-input" type="number" min={1} max={15} value={bates.digits} onChange={(event) => setBates({ ...bates, digits: Number(event.target.value) || 6 })} /></label>
          <label className="dialog-field"><span>Start at</span><input className="ui-input" type="number" min={0} value={bates.start} onChange={(event) => setBates({ ...bates, start: Number(event.target.value) || 0 })} /></label>
        </div>
      )}
      {field}
      <p className="ui-hint">Applying again replaces the header and footer added here before.</p>
    </Dialog>
  )
}

export function WatermarkDialog({ scope, onSubmit, onRemove, onClose }: { scope: PageScope; onSubmit: (submit: PageMarkSubmit) => void; onRemove: () => void; onClose: () => void }) {
  const [text, setText] = useState('CONFIDENTIAL')
  const [fontSize, setFontSize] = useState(72)
  const [angle, setAngle] = useState(45)
  const [opacity, setOpacity] = useState(20)
  const [color, setColor] = useState('#666666')
  const [behind, setBehind] = useState(false)
  const { pages, field } = usePageScope(scope)
  return (
    <Dialog
      title="Watermark"
      submitLabel="Apply"
      submitDisabled={!text.trim() || !pages?.length}
      extra={<Button variant="ghost" onClick={onRemove}>Remove existing</Button>}
      onClose={onClose}
      onSubmit={() => onSubmit({
        operation: { type: 'watermark', text, fontSize, angle, opacity: opacity / 100, color: hexToColor(color), behind, pages },
        label: 'Adding watermark…',
        done: `Watermark added to ${pages!.length === 1 ? '1 page' : `${pages!.length} pages`}`,
      })}
    >
      <label className="dialog-field"><span>Text</span><input className="ui-input" value={text} maxLength={200} onChange={(event) => setText(event.target.value)} /></label>
      <div className="dialog-row">
        <label className="dialog-field"><span>Largest size (pt)</span><input className="ui-input" type="number" min={8} max={300} value={fontSize} onChange={(event) => setFontSize(Number(event.target.value) || 72)} /></label>
        <label className="dialog-field"><span>Angle</span><input className="ui-input" type="number" min={-90} max={90} value={angle} onChange={(event) => setAngle(Number(event.target.value) || 0)} /></label>
        <label className="dialog-field"><span>Opacity (%)</span><input className="ui-input" type="number" min={3} max={100} value={opacity} onChange={(event) => setOpacity(Number(event.target.value) || 20)} /></label>
        <label className="dialog-field"><span>Colour</span><input className="ui-input" type="color" value={color} onChange={(event) => setColor(event.target.value)} /></label>
      </div>
      <label className="dialog-check"><input type="checkbox" checked={behind} onChange={(event) => setBehind(event.target.checked)} /> Behind the page content</label>
      {field}
    </Dialog>
  )
}

export function CropDialog({ scope, onSubmit, onClose }: { scope: PageScope; onSubmit: (submit: PageMarkSubmit) => void; onClose: () => void }) {
  const [margins, setMargins] = useState({ top: 0, right: 0, bottom: 0, left: 0 })
  const [reset, setReset] = useState(false)
  const { pages, field } = usePageScope(scope)
  const any = Object.values(margins).some((value) => value > 0)
  return (
    <Dialog
      title="Crop pages"
      submitLabel={reset ? 'Restore' : 'Crop'}
      submitDisabled={(!reset && !any) || !pages?.length}
      onClose={onClose}
      onSubmit={() => onSubmit({
        operation: reset ? { type: 'crop-pages', reset: true, pages } : { type: 'crop-pages', margins: Object.fromEntries(Object.entries(margins).map(([side, value]) => [side, value * 72 / 25.4])), pages },
        label: 'Cropping pages…',
        done: reset ? 'The full pages are shown again' : `${pages!.length === 1 ? 'Page' : `${pages!.length} pages`} cropped`,
      })}
    >
      <div className="dialog-row">
        {(['top', 'right', 'bottom', 'left'] as const).map((side) => (
          <label key={side} className="dialog-field"><span>{side[0].toUpperCase() + side.slice(1)} (mm)</span><input className="ui-input" type="number" min={0} step="any" disabled={reset} value={margins[side]} onChange={(event) => setMargins({ ...margins, [side]: Math.max(0, Number(event.target.value) || 0) })} /></label>
        ))}
      </div>
      {field}
      <label className="dialog-check"><input type="checkbox" checked={reset} onChange={(event) => setReset(event.target.checked)} /> Undo earlier crops and show the full page</label>
      <p className="ui-hint">Cropping hides the margins; it does not remove what is in them. Use Redact for that.</p>
    </Dialog>
  )
}

export type ProtectSubmit = ProtectOptions

const EVERYTHING = { print: true, copy: true, edit: true, comment: true, form: true }

export function ProtectDialog({ current, onChange, onSaveCopy, onClose }: {
  /** How the open document is protected already. */
  current?: PdfProtection
  /** Null removes the protection. Resolves to what went wrong. */
  onChange: (options: ProtectSubmit | null, permissionsPassword: string) => Promise<string | null>
  onSaveCopy: (options: ProtectSubmit) => void
  onClose: () => void
}) {
  const [openPassword, setOpenPassword] = useState('')
  const [repeat, setRepeat] = useState('')
  const [restrict, setRestrict] = useState(false)
  const [ownerPassword, setOwnerPassword] = useState('')
  const [allow, setAllow] = useState({ print: false, copy: false, edit: false, comment: false, form: true })
  const [copyOnly, setCopyOnly] = useState(false)
  const [permissionsPassword, setPermissionsPassword] = useState('')
  const [working, setWorking] = useState(false)
  const [failed, setFailed] = useState('')
  const problem = openPassword && repeat && openPassword !== repeat ? 'The two passwords are not the same.'
    : restrict && ownerPassword && ownerPassword === openPassword ? 'Use a different password for the restrictions.' : ''
  const permitted = copyOnly || !current?.locked || Boolean(permissionsPassword)
  const ready = !working && permitted && !problem && (openPassword ? openPassword === repeat : restrict) && (!restrict || Boolean(ownerPassword))

  async function change(options: ProtectSubmit | null) {
    setFailed('')
    setWorking(true)
    setFailed((await onChange(options, permissionsPassword)) || '')
    setWorking(false)
  }
  function submit() {
    const options = { openPassword, ownerPassword: restrict ? ownerPassword : '', allow: restrict ? allow : EVERYTHING }
    if (copyOnly) onSaveCopy(options)
    else void change(options)
  }
  return (
    <Dialog
      title={current ? 'Change the protection' : 'Protect with a password'}
      submitLabel={copyOnly ? 'Save protected copy' : current ? 'Change' : 'Protect'}
      submitDisabled={!ready}
      extra={current && <Button variant="ghost" disabled={working || !permitted || copyOnly} onClick={() => { void change(null) }}>Remove protection</Button>}
      onClose={onClose}
      onSubmit={submit}
    >
      {current?.locked && !copyOnly && (
        <label className="dialog-field"><span>Password for the restrictions this PDF has now</span><input className="ui-input" type="password" autoComplete="off" value={permissionsPassword} onChange={(event) => setPermissionsPassword(event.target.value)} /></label>
      )}
      <div className="dialog-row">
        <label className="dialog-field"><span>{current?.needsPassword ? 'New password to open' : 'Password to open'}</span><input className="ui-input" type="password" autoComplete="new-password" value={openPassword} onChange={(event) => setOpenPassword(event.target.value)} /></label>
        <label className="dialog-field"><span>Repeat</span><input className="ui-input" type="password" autoComplete="new-password" value={repeat} onChange={(event) => setRepeat(event.target.value)} /></label>
      </div>
      <label className="dialog-check"><input type="checkbox" checked={restrict} onChange={(event) => setRestrict(event.target.checked)} /> Restrict what readers may do</label>
      {restrict && (
        <>
          <label className="dialog-field"><span>Password to change the restrictions</span><input className="ui-input" type="password" autoComplete="new-password" value={ownerPassword} onChange={(event) => setOwnerPassword(event.target.value)} /></label>
          <fieldset className="dialog-checks">
            <legend className="ui-label">Still allowed</legend>
            {([['print', 'Printing'], ['copy', 'Copying text and pictures'], ['edit', 'Changing pages'], ['comment', 'Commenting'], ['form', 'Filling in forms']] as const).map(([key, label]) => (
              <label key={key} className="dialog-check"><input type="checkbox" checked={allow[key]} onChange={(event) => setAllow({ ...allow, [key]: event.target.checked })} /> {label}</label>
            ))}
          </fieldset>
          <p className="ui-hint">Restrictions ask other programs to comply; only the password to open keeps the content secret.</p>
        </>
      )}
      <label className="dialog-check"><input type="checkbox" checked={copyOnly} onChange={(event) => setCopyOnly(event.target.checked)} /> Only protect a copy and leave this document as it is</label>
      {(problem || failed) && <p className="dialog-error" role="alert">{problem || failed}</p>}
      <p className="ui-hint">AES-256. A lost password cannot be recovered.{copyOnly ? '' : ' The change takes effect when you save.'}</p>
    </Dialog>
  )
}

/** Asked once after a signature was placed. Enter and Escape both mean no. */
export function CertifyQuestion({ onCertify, onClose }: { onCertify: () => void; onClose: () => void }) {
  return (
    <Dialog title="Certify the document too?" submitLabel="No, only the signature" noCancel extra={<Button variant="secondary" onClick={onCertify}>Certify…</Button>} onSubmit={onClose} onClose={onClose}>
      <p>Your signature is on the page. That is all most documents need.</p>
      <p className="ui-hint">Certifying adds a digital certificate to a copy, so readers can check that nothing was changed afterwards. You can do it later under Fill &amp; sign.</p>
    </Dialog>
  )
}

export interface CertifySubmit { password: string; reason: string; lock: boolean }

export function CertifyDialog({ onSubmit, onClose }: { onSubmit: (submit: CertifySubmit) => Promise<string | null>; onClose: () => void }) {
  const [file, setFile] = useState<string | null>(null)
  const [creating, setCreating] = useState(false)
  const [name, setName] = useState('')
  const [password, setPassword] = useState('')
  const [repeat, setRepeat] = useState('')
  const [reason, setReason] = useState('')
  const [lock, setLock] = useState(false)
  const [working, setWorking] = useState(false)
  const [problem, setProblem] = useState('')
  useEffect(() => { void window.simple.certificateFile(false).then((found) => setFile(found?.name ?? null)) }, [])

  async function run(work: () => Promise<string | null | void>) {
    setProblem('')
    setWorking(true)
    try { setProblem((await work()) || '') } catch (error) { setProblem(error instanceof Error ? error.message.replace(/^Error invoking remote method '[^']+': (Error: )?/, '') : String(error)) } finally { setWorking(false) }
  }
  const choose = () => run(async () => { const found = await window.simple.certificateFile(true); if (found) { setFile(found.name); setPassword('') } })
  const create = () => run(async () => {
    const made = await window.simple.createCertificate({ name: name.trim(), password })
    if (made) { setFile(made.name); setCreating(false) }
  })
  const mismatch = Boolean(repeat) && password !== repeat

  if (creating) {
    return (
      <Dialog key="create" title="Create a certificate" submitLabel={working ? 'Creating…' : 'Create and save'} submitDisabled={working || !name.trim() || password.length < 6 || password !== repeat} extra={<Button variant="ghost" onClick={() => { setCreating(false); setProblem('') }}>Back</Button>} onSubmit={() => { void create() }} onClose={onClose}>
        <label className="dialog-field"><span>Your name</span><input className="ui-input" data-autofocus value={name} maxLength={64} onChange={(event) => setName(event.target.value)} /></label>
        <div className="dialog-row">
          <label className="dialog-field"><span>Password (6 characters or more)</span><input className="ui-input" type="password" autoComplete="new-password" value={password} onChange={(event) => setPassword(event.target.value)} /></label>
          <label className="dialog-field"><span>Repeat</span><input className="ui-input" type="password" autoComplete="new-password" value={repeat} aria-invalid={mismatch} onChange={(event) => setRepeat(event.target.value)} /></label>
        </div>
        {(problem || mismatch) && <p className="dialog-error" role="alert">{problem || 'The two passwords are not the same.'}</p>}
        <p className="ui-hint">A certificate you make yourself shows whether a document was changed, but no authority confirms your name: other programs call the signer unknown. For official papers use one from a certificate authority.</p>
      </Dialog>
    )
  }
  return (
    <Dialog key="certify" title="Certify a copy" submitLabel={working ? 'Certifying…' : 'Certify and save copy'} submitDisabled={working || !file} onSubmit={() => { void run(() => onSubmit({ password, reason: reason.trim(), lock })) }} onClose={onClose}>
      <div className="dialog-field">
        <span>Certificate</span>
        <div className="certificate-file"><strong title={file ?? undefined}>{file ?? 'None chosen'}</strong><Button variant="secondary" onClick={() => { void choose() }}>Choose…</Button><Button variant="secondary" onClick={() => { setPassword(''); setRepeat(''); setProblem(''); setCreating(true) }}>Create…</Button></div>
      </div>
      <label className="dialog-field"><span>Password of the certificate</span><input className="ui-input" data-autofocus type="password" autoComplete="off" value={password} onChange={(event) => setPassword(event.target.value)} /></label>
      <label className="dialog-field"><span>Reason (optional)</span><input className="ui-input" value={reason} maxLength={500} placeholder="I approve this document" onChange={(event) => setReason(event.target.value)} /></label>
      <label className="dialog-check"><input type="checkbox" checked={lock} onChange={(event) => setLock(event.target.checked)} /> Lock the copy: no comments, form entries or other changes allowed</label>
      {problem && <p className="dialog-error" role="alert">{problem}</p>}
      <p className="ui-hint">The open document stays as it is and can still be changed. Your password is not kept.</p>
    </Dialog>
  )
}

export function CompressDialog({ size, onSubmit, onClose }: { size: number; onSubmit: (options: { dpi: number; quality: number }) => void; onClose: () => void }) {
  const [level, setLevel] = useState<'screen' | 'balanced' | 'print'>('balanced')
  const levels = { print: { dpi: 220, quality: 82 }, balanced: { dpi: 150, quality: 70 }, screen: { dpi: 96, quality: 55 } }
  return (
    <Dialog title="Save a smaller copy" submitLabel="Compress and save" onClose={onClose} onSubmit={() => onSubmit(levels[level])}>
      <p className="ui-hint">Now {size >= 1048576 ? `${(size / 1048576).toFixed(1)} MB` : `${Math.max(1, Math.round(size / 1024))} KB`}. Text and drawings stay sharp; only pictures are made smaller.</p>
      <div className="dialog-options" role="radiogroup" aria-label="Quality">
        {([['print', 'High quality', 'Pictures at 220 dpi, for printing'], ['balanced', 'Balanced', 'Pictures at 150 dpi, for e-mail and reading'], ['screen', 'Smallest', 'Pictures at 96 dpi, for screens only']] as const).map(([value, title, detail]) => (
          <label key={value} className="dialog-option"><input type="radio" name="compress-level" checked={level === value} onChange={() => setLevel(value)} /><span><strong>{title}</strong><small>{detail}</small></span></label>
        ))}
      </div>
    </Dialog>
  )
}

export interface SplitPart { name: string; indices: number[] }

export function SplitDialog({ pageCount, chapters, onSubmit, onClose }: { pageCount: number; chapters: Array<{ title: string; pageIndex: number }>; onSubmit: (parts: SplitPart[]) => void; onClose: () => void }) {
  const [mode, setMode] = useState<'every' | 'ranges' | 'bookmarks'>('every')
  const [every, setEvery] = useState(1)
  const [ranges, setRanges] = useState(pageCount > 1 ? `1-${Math.ceil(pageCount / 2)}; ${Math.ceil(pageCount / 2) + 1}-${pageCount}` : '1')
  const label = (indices: number[]) => indices.length === 1 ? `Page ${indices[0] + 1}` : `Pages ${indices[0] + 1}-${indices[indices.length - 1] + 1}`
  const parts = ((): SplitPart[] => {
    const all = Array.from({ length: pageCount }, (_, index) => index)
    if (mode === 'every') {
      const step = Math.max(1, Math.round(every))
      return Array.from({ length: Math.ceil(pageCount / step) }, (_, part) => all.slice(part * step, part * step + step)).map((indices) => ({ name: label(indices), indices }))
    }
    if (mode === 'ranges') {
      const lists = ranges.split(/[;\n]/).filter((part) => part.trim()).map((part) => parsePageRange(part, pageCount))
      return lists.every(Boolean) ? (lists as number[][]).map((indices) => ({ name: label(indices), indices })) : []
    }
    const starts = chapters.filter((chapter, index) => index === 0 || chapter.pageIndex > chapters[index - 1].pageIndex)
    const parts = starts.map((chapter, index) => ({ name: chapter.title, indices: all.slice(chapter.pageIndex, starts[index + 1]?.pageIndex ?? pageCount) }))
    if (starts.length && starts[0].pageIndex > 0) parts.unshift({ name: 'Beginning', indices: all.slice(0, starts[0].pageIndex) })
    return parts
  })()
  return (
    <Dialog title="Split into several files" submitLabel={parts.length > 1 ? `Save ${parts.length} files` : 'Save files'} submitDisabled={parts.length < 2} onClose={onClose} onSubmit={() => onSubmit(parts)}>
      <div className="dialog-options" role="radiogroup" aria-label="How to split">
        <label className="dialog-option"><input type="radio" name="split" checked={mode === 'every'} onChange={() => setMode('every')} /><span><strong>Every few pages</strong><small>Each file gets the same number of pages</small></span></label>
        <label className="dialog-option"><input type="radio" name="split" checked={mode === 'ranges'} onChange={() => setMode('ranges')} /><span><strong>By page ranges</strong><small>One file for each range</small></span></label>
        <label className="dialog-option"><input type="radio" name="split" checked={mode === 'bookmarks'} disabled={!chapters.length} onChange={() => setMode('bookmarks')} /><span><strong>By bookmarks</strong><small>{chapters.length ? `One file for each of the ${chapters.length} top-level bookmarks` : 'This document has no bookmarks'}</small></span></label>
      </div>
      {mode === 'every' && <label className="dialog-field"><span>Pages in each file</span><input className="ui-input" type="number" min={1} max={pageCount - 1} value={every} onChange={(event) => setEvery(Number(event.target.value) || 1)} /></label>}
      {mode === 'ranges' && <label className="dialog-field"><span>Ranges, separated by semicolons</span><input className="ui-input" value={ranges} placeholder="1-3; 4-8; 9" onChange={(event) => setRanges(event.target.value)} /></label>}
      <p className="ui-hint">The files go into a new folder. The open document is not changed.</p>
    </Dialog>
  )
}

export interface LinkTarget {
  pageIndex: number
  rect?: PdfRect
  /** An existing link to change ("12R"). */
  ref?: string
  url?: string
  targetPage?: number
}

export function LinkDialog({ link, pageCount, onSubmit, onDelete, onClose }: { link: LinkTarget; pageCount: number; onSubmit: (target: { url?: string; targetPage?: number }) => void; onDelete: () => void; onClose: () => void }) {
  const [mode, setMode] = useState<'url' | 'page'>(link.targetPage === undefined ? 'url' : 'page')
  const [url, setUrl] = useState(link.url || '')
  const [page, setPage] = useState((link.targetPage ?? link.pageIndex) + 1)
  return (
    <Dialog
      title={link.ref ? 'Change link' : 'Add link'}
      submitLabel={link.ref ? 'Change' : 'Add'}
      submitDisabled={mode === 'url' ? !url.trim() : page < 1 || page > pageCount}
      extra={link.ref ? <Button variant="ghost" onClick={onDelete}>Remove link</Button> : undefined}
      onClose={onClose}
      onSubmit={() => onSubmit(mode === 'url' ? { url: url.trim() } : { targetPage: page - 1 })}
    >
      <div className="dialog-row">
        <label className="dialog-field"><span>Opens</span><select className="ui-input" value={mode} onChange={(event) => setMode(event.target.value as 'url' | 'page')}><option value="url">A web page or e-mail address</option><option value="page">A page of this document</option></select></label>
      </div>
      {mode === 'url'
        ? <label className="dialog-field"><span>Address</span><input className="ui-input" data-autofocus value={url} placeholder="https://example.com or mailto:name@example.com" onChange={(event) => setUrl(event.target.value)} /></label>
        : <label className="dialog-field"><span>Page (1 to {pageCount})</span><input className="ui-input" data-autofocus type="number" min={1} max={pageCount} value={page} onChange={(event) => setPage(Number(event.target.value) || 1)} /></label>}
    </Dialog>
  )
}

const FIELD_NAMES: Record<FormFieldKind, string> = { text: 'text field', checkbox: 'check box', radio: 'option button', dropdown: 'dropdown', list: 'list' }

export function FormFieldDialog({ field, onSubmit, onDelete, onClose }: { field: FormFieldTarget; onSubmit: (settings: FormFieldSettings) => void; onDelete: () => void; onClose: () => void }) {
  const { kind } = field
  const start = field.settings
  const [name, setName] = useState(start.name || '')
  const [value, setValue] = useState(start.value || '')
  const [tooltip, setTooltip] = useState(start.tooltip || '')
  const [required, setRequired] = useState(Boolean(start.required))
  const [multiline, setMultiline] = useState(Boolean(start.multiline))
  const [maxLength, setMaxLength] = useState(start.maxLength ? String(start.maxLength) : '')
  const [align, setAlign] = useState(start.align || 'Left')
  const [options, setOptions] = useState((start.options || []).join('\n'))
  const [editable, setEditable] = useState(Boolean(start.editable))
  const [multiselect, setMultiselect] = useState(Boolean(start.multiselect))
  const choices = options.split('\n').map((line) => line.trim()).filter(Boolean)
  const hasChoices = kind === 'dropdown' || kind === 'list'
  const asksValue = kind === 'radio' && !field.ref
  return (
    <Dialog
      title={`${field.ref ? 'Change' : 'Add'} ${FIELD_NAMES[kind]}`}
      submitLabel={field.ref ? 'Change' : 'Add'}
      submitDisabled={!name.trim() || (asksValue && !value.trim()) || (hasChoices && !choices.length)}
      extra={field.ref ? <Button variant="ghost" onClick={onDelete}>Remove field</Button> : undefined}
      onClose={onClose}
      onSubmit={() => onSubmit({
        name: name.trim(),
        tooltip: tooltip.trim(),
        required,
        ...(asksValue && { value: value.trim() }),
        ...(kind === 'text' && { multiline, maxLength: Number(maxLength) > 0 ? Math.round(Number(maxLength)) : null, align }),
        ...(hasChoices && { options: choices }),
        ...(kind === 'dropdown' && { editable }),
        ...(kind === 'list' && { multiselect }),
      })}
    >
      <label className="dialog-field"><span>{kind === 'radio' ? 'Question (the same for all its buttons)' : 'Name'}</span><input className="ui-input" data-autofocus={asksValue && start.name && !/ \d+$/.test(start.name) ? undefined : true} value={name} maxLength={200} onFocus={(event) => event.target.select()} onChange={(event) => setName(event.target.value)} /></label>
      {asksValue && <label className="dialog-field"><span>This choice</span><input className="ui-input" data-autofocus value={value} placeholder="Yes" onChange={(event) => setValue(event.target.value)} /></label>}
      {hasChoices && <label className="dialog-field"><span>Choices, one on each line</span><textarea className="ui-input" rows={5} value={options} onKeyDown={(event) => { if (event.key === 'Enter') event.stopPropagation() }} onChange={(event) => setOptions(event.target.value)} /></label>}
      <label className="dialog-field"><span>Help text (optional)</span><input className="ui-input" value={tooltip} placeholder="Shown when the pointer rests on the field" onChange={(event) => setTooltip(event.target.value)} /></label>
      {kind === 'text' && (
        <div className="dialog-row">
          <label className="dialog-field"><span>Most characters</span><input className="ui-input" type="number" min={1} value={maxLength} placeholder="No limit" onChange={(event) => setMaxLength(event.target.value)} /></label>
          <label className="dialog-field"><span>Alignment</span><select className="ui-input" value={align} onChange={(event) => setAlign(event.target.value as 'Left' | 'Center' | 'Right')}><option value="Left">Left</option><option value="Center">Centre</option><option value="Right">Right</option></select></label>
        </div>
      )}
      {kind === 'text' && <label className="dialog-check"><input type="checkbox" checked={multiline} onChange={(event) => setMultiline(event.target.checked)} /> Several lines</label>}
      {kind === 'dropdown' && <label className="dialog-check"><input type="checkbox" checked={editable} onChange={(event) => setEditable(event.target.checked)} /> Other text can be typed too</label>}
      {kind === 'list' && <label className="dialog-check"><input type="checkbox" checked={multiselect} onChange={(event) => setMultiselect(event.target.checked)} /> Several can be chosen</label>}
      <label className="dialog-check"><input type="checkbox" checked={required} onChange={(event) => setRequired(event.target.checked)} /> Must be filled in</label>
    </Dialog>
  )
}

export function RedactDialog({ count, pages, onSubmit, onClose }: { count: number; pages: number; onSubmit: (drawings: 'covered' | 'touched') => void; onClose: () => void }) {
  const [touched, setTouched] = useState(true)
  return (
    <Dialog title={`Apply ${count === 1 ? '1 redaction' : `${count} redactions`}?`} submitLabel="Remove content" destructive onClose={onClose} onSubmit={() => onSubmit(touched ? 'touched' : 'covered')}>
      <p>Text, picture parts, drawings, comments with their replies, and form fields under the {count === 1 ? 'mark' : 'marks'} on {pages === 1 ? '1 page' : `${pages} pages`} are removed from the document and the areas are painted black.</p>
      <label className="dialog-check"><input type="checkbox" checked={touched} onChange={(event) => setTouched(event.target.checked)} /> Remove whole drawings that a mark touches, such as table lines</label>
      {!touched && <p className="ui-hint">Drawings that stay are painted over, but their hidden part can still be read from the file.</p>}
      <p className="ui-hint">You can undo this until you close the document. After saving and closing, the content cannot be brought back. Keep the original if you may need it. The document title and bookmarks are not changed; check them if they name what you removed.</p>
    </Dialog>
  )
}
