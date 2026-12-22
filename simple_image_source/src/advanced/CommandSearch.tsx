// src/advanced/CommandSearch.tsx
// Find a command by name ("/", like GIMP): every tool and menu command of the editor, best match first, with
// its shortcut. Up / Down choose, Enter runs, Escape closes. Commands that cannot run right now are listed
// last and greyed.
import { useEffect, useMemo, useRef, useState } from 'react'
import type { EditorCommandId } from './commands.ts'
import { COMMAND_IDS } from './commands.ts'

/** Commands that make no sense in a list: digit keys, "next tool" keys and the search itself. */
const HIDDEN = /^(tool\.(opacity|flow)-|tool\.cycle-|session\.|help\.)/

/** How well `text` answers `query` (0 = not at all): word starts beat the middle of words; every word must occur. */
export function searchScore(text: string, query: string): number {
  const haystack = text.toLowerCase()
  const words = query.toLowerCase().split(/\s+/).filter(Boolean)
  if (!words.length) return 1
  let score = 0
  for (const word of words) {
    const at = haystack.indexOf(word)
    if (at < 0) return 0
    score += at === 0 ? 4 : /[\s(/-]/.test(haystack[at - 1]) ? 3 : 1
  }
  return score + 1 / (1 + haystack.length)
}

/** Menu names read out of context need a word more ("Layers" the panel, "Levels" the layer). */
function searchName(id: EditorCommandId, label: string): string {
  const name = label.replace(/…$/, '')
  if (id.startsWith('adjustment-layer.')) return `New Adjustment Layer: ${name}`
  if (id.startsWith('view.panel-')) return `${name} Panel`
  if (id.startsWith('image.rotate-')) return `Rotate Image ${name}`
  if (id.startsWith('select.') && !/select/i.test(name)) return `Select: ${name}`
  if (id === 'view.actual-pixels') return 'Zoom to 100%'
  return name
}

export interface CommandSearchProps {
  readonly label: (command: EditorCommandId) => string
  readonly shortcut: (command: EditorCommandId) => string
  readonly isEnabled: (command: EditorCommandId) => boolean
  readonly run: (command: EditorCommandId) => void
  readonly onClose: () => void
}

export function CommandSearch({ label, shortcut, isEnabled, run, onClose }: CommandSearchProps) {
  const [query, setQuery] = useState('')
  const [index, setIndex] = useState(0)
  const inputRef = useRef<HTMLInputElement>(null)
  const listRef = useRef<HTMLUListElement>(null)
  const commands = useMemo(() => COMMAND_IDS.filter((id) => !HIDDEN.test(id)).map((id) => ({
    id, name: searchName(id, label(id)), keys: shortcut(id), enabled: isEnabled(id),
  })), [isEnabled, label, shortcut])
  const found = useMemo(() => commands
    .map((command) => ({ ...command, score: searchScore(command.name, query) }))
    .filter((command) => command.score > 0)
    .sort((a, b) => Number(b.enabled) - Number(a.enabled) || b.score - a.score)
    .slice(0, 40), [commands, query])

  useEffect(() => inputRef.current?.focus(), [])
  useEffect(() => { listRef.current?.children[index]?.scrollIntoView({ block: 'nearest' }) }, [index])

  const choose = (command: { readonly id: EditorCommandId; readonly enabled: boolean } | undefined) => {
    if (!command?.enabled) return
    onClose()
    run(command.id)
  }

  return (
    <div className="ae-search-layer" onPointerDown={(event) => { if (event.target === event.currentTarget) onClose() }}>
      <div
        className="ae-search"
        role="dialog"
        aria-label="Find a command"
        onKeyDown={(event) => {
          event.stopPropagation()
          if (event.key === 'Escape') onClose()
          else if (event.key === 'Enter') choose(found[index])
          else if (event.key === 'ArrowDown') setIndex((at) => Math.min(found.length - 1, at + 1))
          else if (event.key === 'ArrowUp') setIndex((at) => Math.max(0, at - 1))
          else return
          event.preventDefault()
        }}
      >
        <input
          ref={inputRef}
          type="text"
          role="combobox"
          aria-expanded="true"
          aria-controls="ae-search-list"
          aria-activedescendant={found[index] ? `ae-search-${found[index].id}` : undefined}
          placeholder="Find a tool or command"
          spellCheck={false}
          value={query}
          onChange={(event) => { setQuery(event.currentTarget.value); setIndex(0) }}
          onBlur={onClose}
        />
        <ul ref={listRef} id="ae-search-list" role="listbox" aria-label="Commands">
          {found.map((command, at) => (
            <li
              key={command.id}
              id={`ae-search-${command.id}`}
              role="option"
              aria-selected={at === index}
              aria-disabled={!command.enabled || undefined}
              onPointerMove={() => setIndex(at)}
              onPointerDown={(event) => event.preventDefault()}
              onClick={() => choose(command)}
            >
              <span>{command.name}</span>
              {command.keys && <kbd>{command.keys}</kbd>}
            </li>
          ))}
          {!found.length && <li className="is-empty">Nothing is called that.</li>}
        </ul>
      </div>
    </div>
  )
}
