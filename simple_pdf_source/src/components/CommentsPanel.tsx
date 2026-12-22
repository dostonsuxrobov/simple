import { useEffect, useMemo, useRef, useState } from 'react'
import { Check, MessageSquareText, MoreHorizontal, Reply, Trash2, X } from 'lucide-react'
import type { CommentChange, CommentItem, CommentStatus } from '../types'
import { sortComments } from '../lib/comments'
import { cx } from '../lib/utils'
import { EmptyState, IconButton } from './ui'

interface CommentsPanelProps {
  items: CommentItem[]
  loading: boolean
  selected: string | null
  /** Changes when a comment should open for typing (a new note, or one opened from the page). */
  editRequest: { id: string; token: number } | null
  author: string
  readOnly: boolean
  onAuthor: (name: string) => void
  onSelect: (item: CommentItem) => void
  onChange: (item: CommentItem, change: CommentChange) => void
  /** The request was taken; without this a panel opened later would start typing again. */
  onEditStarted: () => void
  onClose: () => void
}

const STATUS_LABELS: Record<CommentStatus, string> = { None: 'No status', Accepted: 'Accepted', Rejected: 'Rejected', Cancelled: 'Cancelled', Completed: 'Completed' }

function when(value: number | null) {
  if (!value) return ''
  const date = new Date(value)
  const today = new Date().toDateString() === date.toDateString()
  return date.toLocaleString(undefined, today ? { hour: 'numeric', minute: '2-digit' } : { year: 'numeric', month: 'short', day: 'numeric' })
}

export function CommentsPanel({ items, loading, selected, editRequest, author, readOnly, onAuthor, onSelect, onChange, onEditStarted, onClose }: CommentsPanelProps) {
  const [query, setQuery] = useState('')
  const [filter, setFilter] = useState<'all' | 'open' | 'done'>('all')
  const [editing, setEditing] = useState<{ id: string; mode: 'edit' | 'reply' } | null>(null)
  const [draft, setDraft] = useState('')
  const [menu, setMenu] = useState<string | null>(null)
  const listRef = useRef<HTMLDivElement>(null)
  const itemsRef = useRef(items)
  itemsRef.current = items

  const shown = useMemo(() => {
    const needle = query.trim().toLocaleLowerCase()
    return sortComments(items).filter((item) => {
      const done = item.status === 'Completed' || item.status === 'Accepted' || item.status === 'Rejected' || item.status === 'Cancelled'
      if (filter !== 'all' && done !== (filter === 'done')) return false
      return !needle || [item.kind, item.author, item.text, ...item.replies.flatMap((reply) => [reply.author, reply.text])].some((text) => text.toLocaleLowerCase().includes(needle))
    })
  }, [items, query, filter])

  useEffect(() => {
    if (!editRequest) return
    const item = itemsRef.current.find((entry) => entry.id === editRequest.id)
    setQuery('')
    setFilter('all')
    setDraft(item?.text || '')
    setEditing({ id: editRequest.id, mode: 'edit' })
    onEditStarted()
    // eslint-disable-next-line react-hooks/exhaustive-deps
  }, [editRequest])

  useEffect(() => {
    if (selected) listRef.current?.querySelector(`[data-comment-id="${CSS.escape(selected)}"]`)?.scrollIntoView({ block: 'nearest' })
  }, [selected])

  useEffect(() => {
    if (!menu) return
    const close = (event: Event) => { if (!(event.target as HTMLElement).closest('.comment-menu, .comment-more')) setMenu(null) }
    const escape = (event: KeyboardEvent) => { if (event.key === 'Escape') { event.preventDefault(); setMenu(null) } }
    window.addEventListener('pointerdown', close, true)
    window.addEventListener('keydown', escape, true)
    return () => { window.removeEventListener('pointerdown', close, true); window.removeEventListener('keydown', escape, true) }
  }, [menu])

  function finish(item: CommentItem, keep: boolean) {
    const current = editing
    if (!current) return
    setEditing(null)
    const text = draft.trim()
    if (!keep) return
    if (current.mode === 'edit' && text !== item.text) onChange(item, { action: 'edit', text })
    if (current.mode === 'reply' && text) onChange(item, { action: 'reply', text })
  }

  const field = (item: CommentItem, label: string) => (
    <textarea
      className="ui-input"
      autoFocus
      rows={3}
      aria-label={label}
      placeholder={label}
      value={draft}
      onChange={(event) => setDraft(event.target.value)}
      onClick={(event) => event.stopPropagation()}
      onBlur={() => finish(item, true)}
      onKeyDown={(event) => {
        // Ctrl+S keeps the text and then saves; other keys stay in the field.
        if ((event.ctrlKey || event.metaKey) && event.key.toLocaleLowerCase() === 's') { finish(item, true); return }
        event.stopPropagation()
        if (event.key === 'Escape') { event.preventDefault(); finish(item, false) }
        if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) { event.preventDefault(); finish(item, true) }
      }}
    />
  )

  let lastPage = -1
  return (
    <aside className="side-panel comments-panel" aria-label="Comments">
      <header className="side-panel-header">
        <strong>Comments</strong>
        <span className="ui-badge">{items.length}</span>
        <IconButton icon={X} label="Close comments" compact onClick={onClose} />
      </header>
      <div className="comments-filter">
        <input className="ui-input" type="search" aria-label="Search comments" placeholder="Search comments" value={query} onChange={(event) => setQuery(event.target.value)} />
        <select className="ui-input" aria-label="Show comments" value={filter} onChange={(event) => setFilter(event.target.value as typeof filter)}>
          <option value="all">All</option>
          <option value="open">Open</option>
          <option value="done">Resolved</option>
        </select>
      </div>
      <div className="comments-list" ref={listRef}>
        {shown.map((item) => {
          const heading = item.pageIndex !== lastPage
          lastPage = item.pageIndex
          return (
            <div key={item.id}>
              {heading && <h3>Page {item.pageIndex + 1}</h3>}
              <article
                className={cx('comment-card', selected === item.id && 'is-selected')}
                data-comment-id={item.id}
                onClick={() => onSelect(item)}
              >
                <button type="button" className="comment-head" aria-label={`${item.kind} by ${item.author} on page ${item.pageIndex + 1}`} aria-current={selected === item.id || undefined}>
                  <span className="comment-color" style={{ background: item.color ? `rgb(${item.color.map((channel) => Math.round(channel * 255)).join(' ')})` : 'transparent' }} aria-hidden="true" />
                  <strong>{item.author}</strong>
                  <small>{item.kind}{item.created ? ` · ${when(item.created)}` : ''}</small>
                </button>
                {!readOnly && <button type="button" className="icon-button is-compact comment-more" aria-label="Comment actions" aria-haspopup="menu" aria-expanded={menu === item.id} onClick={(event) => { event.stopPropagation(); setMenu(menu === item.id ? null : item.id) }}><MoreHorizontal size={15} aria-hidden="true" /></button>}
                {menu === item.id && (
                  <div className="ui-menu comment-menu" role="menu" onClick={(event) => event.stopPropagation()}>
                    <div className="ui-menu-label">Review status</div>
                    {(Object.keys(STATUS_LABELS) as CommentStatus[]).map((status) => (
                      <button key={status} type="button" role="menuitemradio" aria-checked={item.status === status} className="ui-menu-item" onClick={() => { setMenu(null); if (item.status !== status) onChange(item, { action: 'status', status }) }}>
                        {item.status === status ? <Check aria-hidden="true" /> : <span className="menu-gap" />}{STATUS_LABELS[status]}
                      </button>
                    ))}
                    <hr className="ui-separator" />
                    <button type="button" role="menuitem" className="ui-menu-item" onClick={() => { setMenu(null); onChange(item, { action: 'delete' }) }}><Trash2 aria-hidden="true" />Delete</button>
                  </div>
                )}
                {editing?.id === item.id && editing.mode === 'edit'
                  ? field(item, 'Write a comment')
                  : (
                    <p
                      className={item.text ? undefined : 'is-empty'}
                      onDoubleClick={() => { if (!readOnly) { setDraft(item.text); setEditing({ id: item.id, mode: 'edit' }) } }}
                    >
                      {item.text || (readOnly ? 'No text' : <button type="button" className="link-button" onClick={(event) => { event.stopPropagation(); onSelect(item); setDraft(''); setEditing({ id: item.id, mode: 'edit' }) }}>Add a comment</button>)}
                    </p>
                  )}
                {item.replies.map((reply) => (
                  <div key={reply.id} className="comment-reply">
                    <strong>{reply.author}</strong> <small>{when(reply.created)}</small>
                    <p>{reply.text}</p>
                  </div>
                ))}
                {editing?.id === item.id && editing.mode === 'reply' && field(item, 'Write a reply')}
                {(item.status !== 'None' || (!readOnly && !editing)) && (
                  <footer>
                    {item.status !== 'None' && <span className="ui-badge"><Check size={11} aria-hidden="true" />{STATUS_LABELS[item.status]}</span>}
                    {!readOnly && !editing && <button type="button" className="link-button" onClick={(event) => { event.stopPropagation(); setDraft(''); setEditing({ id: item.id, mode: 'reply' }) }}><Reply size={13} aria-hidden="true" />Reply</button>}
                    {!readOnly && !editing && item.text && <button type="button" className="link-button" onClick={(event) => { event.stopPropagation(); setDraft(item.text); setEditing({ id: item.id, mode: 'edit' }) }}>Edit</button>}
                  </footer>
                )}
              </article>
            </div>
          )
        })}
        {!shown.length && (loading
          ? <p className="side-panel-note">Reading comments…</p>
          : <EmptyState icon={MessageSquareText} title={items.length ? 'No matching comments' : 'No comments yet'} detail={items.length ? 'Change the search or the filter.' : 'Choose a comment tool above and mark the page.'} />)}
      </div>
      {!readOnly && (
        <label className="comments-author">
          <span>Your name in comments</span>
          <input className="ui-input" defaultValue={author} maxLength={100} onBlur={(event) => onAuthor(event.target.value)} onKeyDown={(event) => { if (event.key === 'Enter') event.currentTarget.blur() }} />
        </label>
      )}
    </aside>
  )
}
