import { useRef, useState } from 'react'
import { KeyRound } from 'lucide-react'
import { DataToolsDialog } from './DataToolsDialogFrame'

const MAX_PASSWORD_LENGTH = 255

export interface PasswordRequest {
  name: string
  /** Resolves to false when the password is wrong. */
  attempt: (password: string) => Promise<boolean>
  resolve: (opened: boolean) => void
  reject: (error: unknown) => void
  /** Without these, the dialog is about opening the file. */
  title?: string
  message?: string
  confirmLabel?: string
  busyLabel?: string
  /** Another way to go on, without the password. */
  alternative?: { label: string; choose: () => void }
}

/** Asks for the password of a file until it opens or the user cancels. */
export function WorkbookPasswordDialog({ request, onClose }: { request: PasswordRequest; onClose: () => void }) {
  const [password, setPassword] = useState('')
  const [wrong, setWrong] = useState(false)
  const [busy, setBusy] = useState(false)
  const fieldRef = useRef<HTMLInputElement>(null)
  const submit = async () => {
    if (!password || busy) return
    setBusy(true)
    try {
      if (await request.attempt(password)) { onClose(); request.resolve(true); return }
      setWrong(true)
      setBusy(false)
      window.requestAnimationFrame(() => { fieldRef.current?.focus(); fieldRef.current?.select() })
    } catch (error) {
      onClose()
      request.reject(error)
    }
  }
  const cancel = () => { onClose(); request.resolve(false) }
  return (
    <DataToolsDialog
      title={request.title || 'Password needed'}
      subtitle={request.message || `“${request.name}” is password-protected.`}
      icon={<KeyRound size={16} />}
      width={380}
      className="workbook-password-dialog"
      busy={busy}
      onClose={cancel}
      onConfirm={() => { void submit() }}
      footer={(
        <>
          <span className="dt-footer-start">{request.alternative && <button type="button" className="dt-button" disabled={busy} onClick={() => { request.alternative?.choose(); cancel() }}>{request.alternative.label}</button>}</span>
          <button type="button" className="dt-button" disabled={busy} onClick={cancel}>Cancel</button>
          <button type="button" className="dt-button is-primary" disabled={busy || !password} onClick={() => { void submit() }}>{busy ? request.busyLabel || 'Opening…' : request.confirmLabel || 'Open'}</button>
        </>
      )}
    >
      <label className="dt-field">
        <span>Password</span>
        <input ref={fieldRef} className={`dt-input${wrong ? ' is-invalid' : ''}`} type="password" aria-label="Password" aria-invalid={wrong} value={password} readOnly={busy} autoComplete="off" data-autofocus onChange={(event) => { setPassword(event.target.value); setWrong(false) }} />
      </label>
      {wrong && <p className="dt-error" role="alert">The password is not correct. Check Caps Lock and the keyboard language, then try again.</p>}
    </DataToolsDialog>
  )
}

/** Sets, changes or removes the password that opens the file. */
export function ProtectWorkbookDialog({ name, isProtected, onSave, onClose }: {
  name: string
  isProtected: boolean
  /** Saves the workbook with this password, or without one ('') . */
  onSave: (password: string) => void
  onClose: () => void
}) {
  const [password, setPassword] = useState('')
  const [confirm, setConfirm] = useState('')
  const [error, setError] = useState('')
  const submit = () => {
    if (!password) { setError('Enter a password.'); return }
    if (password !== confirm) { setError('The passwords do not match.'); return }
    onSave(password)
  }
  return (
    <DataToolsDialog
      title={isProtected ? 'Workbook password' : 'Protect with password'}
      subtitle={`“${name}”`}
      icon={<KeyRound size={16} />}
      width={400}
      className="protect-workbook-dialog"
      onClose={onClose}
      onConfirm={submit}
      footer={(
        <>
          <span className="dt-footer-start">{isProtected && <button type="button" className="dt-button" onClick={() => onSave('')}>Remove password</button>}</span>
          <button type="button" className="dt-button" onClick={onClose}>Cancel</button>
          <button type="button" className="dt-button is-primary" onClick={submit}>{isProtected ? 'Change and save' : 'Protect and save'}</button>
        </>
      )}
    >
      <label className="dt-field">
        <span>{isProtected ? 'New password' : 'Password'}</span>
        <input className="dt-input" type="password" aria-label="Password" maxLength={MAX_PASSWORD_LENGTH} value={password} autoComplete="new-password" data-autofocus onChange={(event) => { setPassword(event.target.value); setError('') }} />
      </label>
      <label className="dt-field">
        <span>Re-enter password</span>
        <input className="dt-input" type="password" aria-label="Confirm password" maxLength={MAX_PASSWORD_LENGTH} value={confirm} autoComplete="new-password" onChange={(event) => { setConfirm(event.target.value); setError('') }} />
      </label>
      <p className="dt-lead">{isProtected ? 'The file is encrypted: it opens only with its password.' : 'The file is encrypted, and opens only with this password. To only stop changes to cells, use Protect sheet instead.'}</p>
      <p className="dt-lead">A forgotten password cannot be recovered. Without it, nobody can open the file again.</p>
      {error && <p className="dt-error" role="alert">{error}</p>}
    </DataToolsDialog>
  )
}
