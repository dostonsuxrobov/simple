import {
  Combine, Download, FileDiff, FileLock2, FileMinus2, LayoutGrid, MessageSquareText, Ruler, ScanText, Signature, SquareDashed, SquarePen, TextCursorInput,
} from 'lucide-react'
import type { LucideIcon } from 'lucide-react'
import type { ToolMode } from '../types'

export type ToolGroup = 'edit' | 'comment' | 'sign' | 'form' | 'redact' | 'measure'
export type RailAction = ToolGroup | 'organize' | 'export' | 'combine' | 'protect' | 'ocr' | 'compare' | 'compress'

/** The tools each group offers; the first is chosen when the group opens. */
export const GROUP_TOOLS: Record<ToolGroup, ToolMode[]> = {
  edit: ['edit', 'addText', 'link', 'crop'],
  comment: ['select', 'note', 'highlight', 'underline', 'strikeout', 'draw', 'rectangle', 'stamp'],
  sign: ['select', 'sign', 'addText'],
  form: ['fieldText', 'fieldCheckbox', 'fieldRadio', 'fieldDropdown', 'fieldList'],
  redact: ['redact', 'redactText'],
  measure: ['measureDistance', 'measureArea'],
}

/** The group a tool belongs to, unless the open group has it too. */
export function groupForTool(tool: ToolMode, open: ToolGroup | null): ToolGroup | null {
  if (open && (GROUP_TOOLS[open].includes(tool) || tool === 'select' || tool === 'hand')) return open
  if (tool === 'select' || tool === 'hand') return null
  return (Object.keys(GROUP_TOOLS) as ToolGroup[]).find((group) => GROUP_TOOLS[group].includes(tool)) ?? null
}

const ITEMS: Array<{ id: RailAction; label: string; title: string; icon: LucideIcon } | 'line'> = [
  { id: 'edit', label: 'Edit', title: 'Edit text, pictures, links and page marks (E)', icon: SquarePen },
  { id: 'comment', label: 'Comment', title: 'Notes, highlights, drawings and stamps', icon: MessageSquareText },
  { id: 'sign', label: 'Fill & sign', title: 'Fill in forms and sign', icon: Signature },
  { id: 'form', label: 'Forms', title: 'Make a form: text fields, check boxes, choices and lists', icon: TextCursorInput },
  { id: 'organize', label: 'Organize', title: 'Reorder, rotate, insert, delete, extract and split pages', icon: LayoutGrid },
  { id: 'redact', label: 'Redact', title: 'Permanently remove text and pictures', icon: SquareDashed },
  { id: 'measure', label: 'Measure', title: 'Measure distances and areas', icon: Ruler },
  'line',
  { id: 'export', label: 'Export', title: 'Export to other formats (Ctrl+Shift+E)', icon: Download },
  { id: 'combine', label: 'Combine', title: 'Add pages from other files', icon: Combine },
  { id: 'protect', label: 'Protect', title: 'Set, change or remove the password', icon: FileLock2 },
  { id: 'compress', label: 'Compress', title: 'Save a smaller copy', icon: FileMinus2 },
  { id: 'ocr', label: 'Scan & OCR', title: 'Recognize text in scanned pages', icon: ScanText },
  { id: 'compare', label: 'Compare', title: 'Compare with another PDF', icon: FileDiff },
]

interface ToolRailProps {
  active: RailAction | null
  disabled: boolean
  onAction: (action: RailAction) => void
}

export function ToolRail({ active, disabled, onAction }: ToolRailProps) {
  return (
    <nav className="tool-rail" aria-label="All tools">
      {ITEMS.map((item, index) => item === 'line'
        ? <hr key={index} />
        : (
          <button
            key={item.id}
            type="button"
            className={active === item.id ? 'is-active' : undefined}
            aria-pressed={active === item.id}
            aria-label={item.title}
            title={item.title}
            disabled={disabled}
            data-tool-group={item.id}
            onClick={() => onAction(item.id)}
          >
            <item.icon size={18} strokeWidth={1.7} aria-hidden="true" />
            <span>{item.label}</span>
          </button>
        ))}
    </nav>
  )
}
