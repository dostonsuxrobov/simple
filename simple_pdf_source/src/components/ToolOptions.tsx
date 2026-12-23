import {
  BadgeCheck, ChevronsUpDown, CircleDot, Crop, EyeOff, Hand, Highlighter, ImagePlus, Link2, List, MousePointer2, PanelRight, Pencil, Ruler, Shapes, Signature, Square, SquareCheck, SquareDashed, Stamp, StickyNote, Strikethrough, TextCursorInput, TextSelect, Type, Underline, X,
} from 'lucide-react'
import type { LucideIcon } from 'lucide-react'
import { COMMENT_COLORS, STAMPS } from '../lib/comments'
import type { MeasureSettings, MeasureUnit } from '../lib/measure'
import type { ToolMode } from '../types'
import type { ToolGroup } from './ToolRail'
import { Button, Separator } from './ui'

export type PageMarkDialog = 'header-footer' | 'watermark' | 'crop'

interface ToolOptionsProps {
  group: ToolGroup
  tool: ToolMode
  onTool: (tool: ToolMode) => void
  onClose: () => void
  color: [number, number, number]
  thickness: number
  onColor: (color: [number, number, number]) => void
  onThickness: (thickness: number) => void
  stamp: number
  onStamp: (index: number) => void
  commentsOpen: boolean
  onToggleComments: () => void
  onAddImage: () => void
  onPageMark: (dialog: PageMarkDialog) => void
  redactionCount: number
  onApplyRedactions: () => void
  onClearRedactions: () => void
  onRemoveHidden: () => void
  onCertify: () => void
  measure: MeasureSettings
  onMeasure: (settings: MeasureSettings) => void
}

const TOOLS: Record<ToolGroup, Array<{ tool: ToolMode; label: string; name: string; icon: LucideIcon; showName?: boolean }>> = {
  edit: [
    { tool: 'edit', label: 'Edit text (E)', name: 'Text & pictures', icon: TextCursorInput, showName: true },
    { tool: 'addText', label: 'Add text (T)', name: 'Add text', icon: Type, showName: true },
    { tool: 'link', label: 'Add or change a link', name: 'Link', icon: Link2, showName: true },
    { tool: 'crop', label: 'Crop page (C)', name: 'Crop', icon: Crop, showName: true },
  ],
  comment: [
    { tool: 'select', label: 'Select text (V)', name: 'Select', icon: MousePointer2 },
    { tool: 'note', label: 'Add a note', name: 'Note', icon: StickyNote },
    { tool: 'highlight', label: 'Highlight text', name: 'Highlight', icon: Highlighter },
    { tool: 'underline', label: 'Underline text', name: 'Underline', icon: Underline },
    { tool: 'strikeout', label: 'Strikeout text', name: 'Strike out', icon: Strikethrough },
    { tool: 'draw', label: 'Draw freehand', name: 'Draw', icon: Pencil },
    { tool: 'rectangle', label: 'Draw rectangle', name: 'Rectangle', icon: Square },
    { tool: 'stamp', label: 'Place a stamp', name: 'Stamp', icon: Stamp },
  ],
  sign: [
    { tool: 'select', label: 'Fill in form fields', name: 'Fill in', icon: Hand, showName: true },
    { tool: 'addText', label: 'Add text (T)', name: 'Add text', icon: Type, showName: true },
    { tool: 'sign', label: 'Sign document', name: 'Sign', icon: Signature, showName: true },
  ],
  form: [
    { tool: 'fieldText', label: 'Add a text field', name: 'Text field', icon: TextCursorInput, showName: true },
    { tool: 'fieldCheckbox', label: 'Add a check box', name: 'Check box', icon: SquareCheck, showName: true },
    { tool: 'fieldRadio', label: 'Add a choice of which one can be picked', name: 'Option button', icon: CircleDot, showName: true },
    { tool: 'fieldDropdown', label: 'Add a dropdown', name: 'Dropdown', icon: ChevronsUpDown, showName: true },
    { tool: 'fieldList', label: 'Add a list', name: 'List', icon: List, showName: true },
    { tool: 'select', label: 'Fill in the form to try it', name: 'Try it', icon: Hand, showName: true },
  ],
  redact: [
    { tool: 'redact', label: 'Mark an area', name: 'Mark area', icon: SquareDashed, showName: true },
    { tool: 'redactText', label: 'Mark selected text', name: 'Mark text', icon: TextSelect, showName: true },
  ],
  measure: [
    { tool: 'measureDistance', label: 'Measure a distance', name: 'Distance', icon: Ruler, showName: true },
    { tool: 'measureArea', label: 'Measure an area', name: 'Area', icon: Shapes, showName: true },
  ],
}

const HINTS: Partial<Record<ToolMode, string>> = {
  edit: 'Click text or a picture to change it',
  addText: 'Click the page where the text should start',
  link: 'Drag over the area that should open the link; click a link to change it',
  crop: 'Drag the part of the page to keep',
  note: 'Click where the note belongs',
  stamp: 'Click the page to place the stamp',
  sign: 'Choose a signature, then click the page',
  fieldText: 'Click or drag where the field belongs; click a field to change it',
  fieldCheckbox: 'Click where the check box belongs; click a field to change it',
  fieldRadio: 'Add one button for each choice, with the same question',
  fieldDropdown: 'Click or drag where the dropdown belongs; click a field to change it',
  fieldList: 'Click or drag where the list belongs; click a field to change it',
  redact: 'Drag over what must be removed',
  redactText: 'Select the text that must be removed',
  measureDistance: 'Drag from one point to the other; hold Shift for a straight line',
  measureArea: 'Click each corner; double-click to finish',
}

/** Options of the open tool group only; nothing is shown while reading. */
export function ToolOptions(props: ToolOptionsProps) {
  const { group, tool, onTool } = props
  const colored = ['note', 'highlight', 'underline', 'strikeout', 'draw', 'rectangle'].includes(tool)
  const lined = tool === 'draw' || tool === 'rectangle'
  return (
    <div className="tool-options" role="toolbar" aria-label={`${group} options`}>
      {TOOLS[group].map((item) => (
        <button
          key={item.tool}
          type="button"
          className={`ui-button ghost sm${item.showName ? '' : ' icon'}`}
          aria-label={item.label}
          aria-pressed={tool === item.tool}
          title={item.label}
          onClick={() => onTool(item.tool)}
        >
          <item.icon strokeWidth={1.8} aria-hidden="true" />
          {item.showName && <span>{item.name}</span>}
        </button>
      ))}

      {group === 'sign' && <button type="button" className="ui-button ghost sm" title="Save a copy signed with a digital certificate" onClick={props.onCertify}><BadgeCheck strokeWidth={1.8} aria-hidden="true" /><span>Certify…</span></button>}
      {colored && (
        <>
          <Separator />
          <div className="color-swatches" role="group" aria-label="Colour">
            {COMMENT_COLORS.map((item) => (
              <button
                key={item.name}
                type="button"
                className="color-swatch"
                title={item.name}
                aria-label={`Colour ${item.name}`}
                aria-pressed={item.value.every((channel, index) => channel === props.color[index])}
                style={{ background: `rgb(${item.value.map((channel) => Math.round(channel * 255)).join(' ')})` }}
                onClick={() => props.onColor(item.value)}
              />
            ))}
          </div>
        </>
      )}
      {lined && (
        <label className="option-field">
          <span>Line</span>
          <select className="ui-input" aria-label="Line thickness" value={props.thickness} onChange={(event) => props.onThickness(Number(event.target.value))}>
            {[1, 1.8, 3, 5, 8].map((value) => <option key={value} value={value}>{value} pt</option>)}
          </select>
        </label>
      )}
      {tool === 'stamp' && (
        <label className="option-field">
          <span>Stamp</span>
          <select className="ui-input" aria-label="Stamp" value={props.stamp} onChange={(event) => props.onStamp(Number(event.target.value))}>
            {STAMPS.map((item, index) => <option key={item.label} value={index}>{item.label}</option>)}
          </select>
        </label>
      )}

      {group === 'edit' && (
        <>
          <Separator />
          <button type="button" className="ui-button ghost sm" onClick={props.onAddImage}><ImagePlus strokeWidth={1.8} aria-hidden="true" /><span>Add picture</span></button>
          <select
            className="ui-input option-menu"
            aria-label="Page marks"
            value=""
            onChange={(event) => { props.onPageMark(event.target.value as PageMarkDialog); event.currentTarget.value = '' }}
          >
            <option value="" disabled>Page marks…</option>
            <option value="header-footer">Header, footer and numbers…</option>
            <option value="watermark">Watermark…</option>
            <option value="crop">Crop by margins…</option>
          </select>
        </>
      )}
      {group === 'redact' && (
        <>
          <Separator />
          <Button variant="danger" className="is-small" disabled={!props.redactionCount} onClick={props.onApplyRedactions}>{`Apply ${props.redactionCount || ''} ${props.redactionCount === 1 ? 'redaction' : 'redactions'}`.replace('  ', ' ')}</Button>
          <button type="button" className="ui-button ghost sm" disabled={!props.redactionCount} onClick={props.onClearRedactions}>Clear marks</button>
          <button type="button" className="ui-button ghost sm" title="Properties, attachments and scripts" onClick={props.onRemoveHidden}><EyeOff strokeWidth={1.8} aria-hidden="true" /><span>Remove hidden information</span></button>
        </>
      )}
      {group === 'measure' && (
        <>
          <Separator />
          <label className="option-field">
            <span>Unit</span>
            <select className="ui-input" aria-label="Unit" value={props.measure.unit} onChange={(event) => props.onMeasure({ ...props.measure, unit: event.target.value as MeasureUnit })}>
              {(['in', 'ft', 'mm', 'cm', 'm', 'pt'] as MeasureUnit[]).map((unit) => <option key={unit} value={unit}>{unit}</option>)}
            </select>
          </label>
          <label className="option-field" title="Drawing scale: 1 on paper is this many in reality">
            <span>Scale 1 :</span>
            <input
              className="ui-input"
              type="number"
              min={0.001}
              step="any"
              aria-label="Drawing scale"
              defaultValue={props.measure.scale}
              onChange={(event) => { const scale = Number(event.target.value); if (scale > 0) props.onMeasure({ ...props.measure, scale }) }}
            />
          </label>
        </>
      )}

      <span className="tool-hint">{HINTS[tool]}</span>
      {group === 'comment' && (
        <button type="button" className="ui-button ghost sm" aria-pressed={props.commentsOpen} aria-label="Comments panel" onClick={props.onToggleComments}><PanelRight strokeWidth={1.8} aria-hidden="true" /><span>Comments</span></button>
      )}
      <button type="button" className="ui-button ghost sm icon" aria-label="Close these tools (Esc)" title="Close these tools (Esc)" onClick={props.onClose}><X aria-hidden="true" /></button>
    </div>
  )
}
