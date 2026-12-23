// src/advanced/panels/BrushPanel.tsx
// The Brush panel (F5): the brush list and every setting of the brush in use, with a live sample stroke. It edits
// the options of the active painting tool (Brush, Eraser or Clone Stamp), otherwise those of the Brush.
// BrushPicker is the short version: size, hardness and the list, opened from the options bar or with a right-click
// on the canvas.
import { useEffect, useId, useLayoutEffect, useRef, useState } from 'react'
import type { ReactNode } from 'react'
import { FileDown, ImagePlus, RotateCcw, Save, SlidersHorizontal } from 'lucide-react'
import type { AdvancedHost, BrushOptions, DocumentStore, EditorStore } from '../types.ts'
import type { BrushFollow, BrushLook, BrushTextureId, SymmetryMode } from '../../imaging/brushLook.ts'
import { LOOK_RANGES } from '../../imaging/brushLook.ts'
import { BRUSH_FILE_TYPES, readBrushFile } from '../../imaging/brushFiles.ts'
import { builtInBrush } from '../../imaging/brushPresets.ts'
import { SHAPE_TIPS, stampTip } from '../../imaging/brushTips.ts'
import type { BrushToolKey } from '../brushLibrary.ts'
import { addBrushes, brushName, brushToolKey, chooseBrush, recipeOf, updateBrush } from '../brushLibrary.ts'
import type { PanelDefinition, PanelProps } from './PanelHost.tsx'
import { useEditorState } from './PanelHost.tsx'
import { CheckField, NumberInput, SelectField, SliderField } from './AdjustmentControls.tsx'
import { BrushList, StrokePreview, useBrushLibrary } from './BrushList.tsx'

const MAX_BRUSH_FILE = 300 * 1024 * 1024

const TIP_NAMES: Readonly<Record<string, string>> = Object.freeze({
  round: 'Round', square: 'Square', diamond: 'Diamond', chalk: 'Chalk', charcoal: 'Charcoal', bristle: 'Bristles', oil: 'Thick bristles',
  sponge: 'Sponge', spatter: 'Spatter', smoke: 'Smoke', watercolor: 'Wet blot', grass: 'Grass', leaf: 'Leaf', star: 'Star', sparkle: 'Sparkle',
  snow: 'Snowflake', bubble: 'Bubble', hatch: 'Hatching', hair: 'Hair',
})
const FOLLOWS: readonly (readonly [BrushFollow, string])[] = [['none', 'Nothing'], ['fade', 'Fades out'], ['speed', 'Speed']]
const TEXTURES: readonly (readonly [BrushTextureId, string])[] = [['none', 'None'], ['paper', 'Paper'], ['canvas', 'Canvas'], ['grain', 'Fine grain'], ['dots', 'Dots']]
const SYMMETRIES: readonly (readonly [SymmetryMode, string])[] = [['none', 'Off'], ['vertical', 'Left and right'], ['horizontal', 'Top and bottom'], ['both', 'Four ways'], ['radial', 'Around the middle'], ['mandala', 'Mandala']]

const percent = (value: number) => Math.round(value * 100)

/** Brush size on a slider that is fine for small sizes and quick for large ones. */
function SizeField({ value, disabled, onChange }: { readonly value: number; readonly disabled?: boolean; readonly onChange: (size: number) => void }) {
  const id = useId()
  const top = Math.log(5000)
  return (
    <div className="ae-sf" title="Brush size ([ and ], or drag with the right mouse button on the picture)">
      <div className="ae-sf-head">
        <label htmlFor={id}>Size</label>
        <NumberInput id={id} label="Size" value={value} min={1} max={5000} step={1} digits={0} disabled={disabled} onChange={onChange} />
        <span className="ae-sf-unit">px</span>
      </div>
      <input
        type="range"
        className="ae-slider"
        aria-label="Size"
        min={0}
        max={1000}
        step={1}
        value={Math.round((Math.log(Math.max(1, value)) / top) * 1000)}
        disabled={disabled}
        onChange={(event) => {
          const next = Math.exp((Number(event.currentTarget.value) / 1000) * top)
          onChange(next < 20 ? Math.max(1, Math.round(next)) : Math.round(next / 2) * 2)
        }}
      />
    </div>
  )
}

/** Which sections are open, for as long as the window lives. */
const openSections = new Set(['Brushes', 'Tip'])

function Section({ title, on, children }: { readonly title: string; /** The section changes the brush right now. */ readonly on?: boolean; readonly children: ReactNode }) {
  const [open, setOpen] = useState(openSections.has(title))
  return (
    <details
      className="ae-section"
      open={open}
      onToggle={(event) => {
        const next = event.currentTarget.open
        setOpen(next)
        if (next) openSections.add(title)
        else openSections.delete(title)
      }}
    >
      <summary>{title}{on && <span className="ae-section-on">On</span>}</summary>
      {open && <div className="ae-section-body">{children}</div>}
    </details>
  )
}

/** Reads brush files into the library and says what came of it. Returns the first new brush. */
async function importBrushes(files: readonly File[], host: AdvancedHost): Promise<string | null> {
  let first: string | null = null
  let count = 0
  let skipped = 0
  let kept = true
  const problems: string[] = []
  for (const file of files) {
    try {
      if (file.size > MAX_BRUSH_FILE) throw new Error('The file is too large.')
      const result = readBrushFile(new Uint8Array(await file.arrayBuffer()), file.name)
      const stored = await addBrushes(result.brushes)
      first ??= stored.added[0]?.id ?? null
      count += stored.added.length
      skipped += result.skipped + result.brushes.length - stored.added.length
      kept &&= stored.kept
    } catch (error) {
      problems.push(`${file.name}: ${error instanceof Error ? error.message : 'it could not be read.'}`)
    }
  }
  const parts = []
  if (count) parts.push(`${count} ${count === 1 ? 'brush' : 'brushes'} added.`)
  if (skipped) parts.push(`${skipped} could not be used.`)
  if (count && !kept) parts.push('They could not be saved and are available until this window closes.')
  parts.push(...problems)
  if (parts.length) host.notify(parts.join(' '), problems.length || !kept ? 'error' : 'normal')
  return first
}

function ImportButton({ host, disabled, compact, onAdded }: { readonly host: AdvancedHost; readonly disabled?: boolean; readonly compact?: boolean; readonly onAdded: (id: string) => void }) {
  const input = useRef<HTMLInputElement>(null)
  return (
    <>
      <button type="button" className={compact ? 'ae-icon-button' : 'ae-text-button'} title="Add brushes from Photoshop (.abr) or GIMP (.gbr, .gih, .vbr) files" aria-label="Import brushes" disabled={disabled} onClick={() => input.current?.click()}>
        <FileDown aria-hidden="true" />{!compact && <span>Import</span>}
      </button>
      <input
        ref={input}
        type="file"
        hidden
        multiple
        accept={BRUSH_FILE_TYPES}
        onChange={(event) => {
          const files = [...event.currentTarget.files ?? []]
          event.currentTarget.value = ''
          void importBrushes(files, host).then((id) => { if (id) onAdded(id) })
        }}
      />
    </>
  )
}

/** The name field of "save as a new brush". */
function SaveAs({ initial, onSave, onClose }: { readonly initial: string; readonly onSave: (name: string) => void; readonly onClose: () => void }) {
  const [name, setName] = useState(initial)
  const ref = useRef<HTMLInputElement>(null)
  useEffect(() => ref.current?.select(), [])
  return (
    <form
      className="ae-brush-save"
      onSubmit={(event) => {
        event.preventDefault()
        if (name.trim()) onSave(name)
      }}
      onKeyDown={(event) => {
        if (event.key !== 'Escape') return
        event.stopPropagation()
        onClose()
      }}
    >
      <input ref={ref} type="text" className="ae-text-input" aria-label="Brush name" value={name} maxLength={80} onChange={(event) => setName(event.currentTarget.value)} />
      <button type="submit" className="ae-text-button is-primary" disabled={!name.trim()}>Save</button>
      <button type="button" className="ae-text-button" onClick={onClose}>Cancel</button>
    </form>
  )
}

function BrushPanel({ context, suspended }: PanelProps): ReactNode {
  const editor = useEditorState(context.editor)
  const library = useBrushLibrary()
  const [saving, setSaving] = useState(false)
  const key: BrushToolKey = brushToolKey(editor.springFrom ?? editor.tool) ?? 'brush'
  const options = editor.options[key]
  const { look } = options
  const recipe = recipeOf(options)
  const own = library.brushes.find((brush) => brush.id === look.preset) ?? null
  const drawn = SHAPE_TIPS.includes(look.tip) || !stampTip(look.tip)
  const custom = look.tip.startsWith('custom:')

  const update = (patch: Partial<BrushOptions>) => {
    context.editor.updateOptions(key, patch)
    context.view.requestOverlay()
  }
  const change = (patch: Partial<BrushLook>) => update({ look: { ...context.editor.getState().options[key].look, ...patch } })
  const choose = (id: string) => {
    chooseBrush(context.editor, key, id, context.store.getState())
    context.view.requestOverlay()
  }
  /** A 0..1 setting as a percentage slider. */
  const amount = (field: 'sizeJitter' | 'minSize' | 'angleJitter' | 'roundnessJitter' | 'opacityJitter' | 'scatter' | 'textureDepth' | 'textureScale' | 'colorJitter' | 'hueJitter' | 'saturationJitter' | 'brightnessJitter' | 'roundness', label: string, title?: string) => (
    <SliderField label={label} title={title} value={percent(look[field])} min={percent(LOOK_RANGES[field][0])} max={percent(LOOK_RANGES[field][1])} unit="%" disabled={suspended} onChange={(value) => change({ [field]: value / 100 })} />
  )

  const save = (name: string) => {
    setSaving(false)
    // A brush keeps its own copy of the picture it paints with, so deleting one never breaks another.
    void addBrushes([{ name, recipe, tip: custom ? stampTip(look.tip) : null }]).then(({ added, kept }) => {
      if (added[0]) choose(added[0].id)
      context.host.notify(kept ? `"${name.trim()}" is in your brushes.` : 'The brush could not be saved: it is available until this window closes.', kept ? 'normal' : 'error')
    }, (error: unknown) => context.host.notify(error instanceof Error ? error.message : 'The brush could not be saved.', 'error'))
  }

  return (
    <div className="ae-brush-panel">
      <div className="ae-brush-now">
        <StrokePreview recipe={{ ...recipe, size: Math.min(recipe.size, 44) }} width={256} height={64} foreground={editor.foreground} background={editor.background} />
        <div className="ae-brush-now-row">
          <strong>{brushName(look.preset)}{key !== 'brush' && <span> · {key === 'eraser' ? 'Eraser' : 'Clone Stamp'}</span>}</strong>
          <button type="button" className="ae-icon-button" title="Back to this brush's own settings" aria-label="Reset brush" disabled={suspended || (!own && !builtInBrush(look.preset))} onClick={() => choose(look.preset)}><RotateCcw aria-hidden="true" /></button>
          <button type="button" className="ae-icon-button" title="Save these settings as a new brush" aria-label="Save as new brush" disabled={suspended} onClick={() => setSaving((open) => !open)}><Save aria-hidden="true" /></button>
          <button type="button" className="ae-icon-button" title="Make a brush from the selection or the active layer (dark parts paint)" aria-label="New brush from picture" disabled={suspended || !context.isEnabled('brush.from-picture')} onClick={() => context.run('brush.from-picture')}><ImagePlus aria-hidden="true" /></button>
          <ImportButton host={context.host} compact disabled={suspended} onAdded={choose} />
        </div>
        {saving && <SaveAs initial={own ? `${own.name} 2` : 'My brush'} onSave={save} onClose={() => setSaving(false)} />}
      </div>

      <Section title="Brushes">
        <BrushList current={look.preset} disabled={suspended} foreground={editor.foreground} background={editor.background} onChoose={(id) => { choose(id); context.focusCanvas() }} />
        {own && (
          <div className="ae-brush-own">
            <input
              key={own.id}
              type="text"
              className="ae-text-input"
              aria-label="Rename brush"
              title="Rename this brush"
              defaultValue={own.name}
              maxLength={80}
              onBlur={(event) => { if (event.currentTarget.value.trim() !== own.name) void updateBrush(own.id, { name: event.currentTarget.value }) }}
              onKeyDown={(event) => { if (event.key === 'Enter') event.currentTarget.blur() }}
            />
            <button type="button" className="ae-text-button" title="Keep the current settings in this brush" disabled={suspended || JSON.stringify(own.recipe) === JSON.stringify(recipe)} onClick={() => void updateBrush(own.id, { recipe })}>Update</button>
          </div>
        )}
      </Section>

      <Section title="Tip">
        <SelectField
          label="Shape"
          inline
          value={look.tip}
          options={[...(custom ? [[look.tip, brushName(look.tip.slice(7))] as const] : []), ...Object.entries(TIP_NAMES).map(([id, name]) => [id, name] as const)]}
          disabled={suspended}
          onChange={(tip) => change({ tip })}
        />
        <SizeField value={options.size} disabled={suspended} onChange={(size) => update({ size })} />
        <SliderField label="Hardness" title={drawn ? 'Shift+[ and Shift+]' : 'Picture tips have their own edges'} value={percent(options.hardness)} min={0} max={100} unit="%" disabled={suspended || !drawn || look.aliased} onChange={(value) => update({ hardness: value / 100 })} />
        <SliderField label="Angle" value={Math.round(look.angle)} min={-180} max={180} unit="°" disabled={suspended} onChange={(angle) => change({ angle })} />
        {amount('roundness', 'Roundness')}
        <SliderField label="Spacing" title="Distance between marks, in brush sizes" value={percent(options.spacing)} min={1} max={300} unit="%" disabled={suspended} onChange={(value) => update({ spacing: value / 100 })} />
        <div className="ae-check-row">
          <CheckField label="Flip sideways" checked={look.flipX} disabled={suspended} onChange={(flipX) => change({ flipX })} />
          <CheckField label="Flip upside down" checked={look.flipY} disabled={suspended} onChange={(flipY) => change({ flipY })} />
        </div>
      </Section>

      <Section title="Stroke" on={look.airbrush || look.wetEdges || look.aliased || options.pulled}>
        <SliderField label="Flow" title="Paint per mark (Shift+number keys)" value={percent(options.flow)} min={1} max={100} unit="%" disabled={suspended} onChange={(value) => update({ flow: value / 100 })} />
        <SliderField label="Smoothing" value={percent(options.smoothing)} min={0} max={100} unit="%" disabled={suspended} onChange={(value) => update({ smoothing: value / 100 })} />
        <CheckField label="Pull on a string" title="Smoothing drags the brush behind the pointer: calm, exact curves" checked={options.pulled} disabled={suspended} onChange={(pulled) => update({ pulled })} />
        <CheckField label="Airbrush" title="Paint keeps building up while you hold still" checked={look.airbrush} disabled={suspended} onChange={(airbrush) => change({ airbrush })} />
        <CheckField label="Wet edges" title="Paint gathers along the edge, like watercolor" checked={look.wetEdges} disabled={suspended} onChange={(wetEdges) => change({ wetEdges })} />
        <CheckField label="Pencil edge" title="Hard pixels without a soft edge" checked={look.aliased} disabled={suspended} onChange={(aliased) => change({ aliased })} />
        <CheckField label="Pen pressure changes size" checked={options.pressureSize} disabled={suspended} onChange={(pressureSize) => update({ pressureSize })} />
        <CheckField label="Pen pressure changes flow" checked={options.pressureOpacity} disabled={suspended} onChange={(pressureOpacity) => update({ pressureOpacity })} />
      </Section>

      <Section title="Variation" on={look.sizeBy !== 'none' || look.opacityBy !== 'none' || look.sizeJitter > 0 || look.opacityJitter > 0 || look.angleJitter > 0 || look.roundnessJitter > 0 || look.followDirection || look.flipJitter}>
        <SelectField label="Size follows" inline value={look.sizeBy} options={FOLLOWS} disabled={suspended} onChange={(sizeBy) => change({ sizeBy })} />
        <SelectField label="Opacity follows" inline value={look.opacityBy} options={FOLLOWS} disabled={suspended} onChange={(opacityBy) => change({ opacityBy })} />
        {(look.sizeBy === 'fade' || look.opacityBy === 'fade') && <SliderField label="Fade length" value={Math.round(look.fade)} min={10} max={5000} unit="px" disabled={suspended} onChange={(fade) => change({ fade })} />}
        {amount('sizeJitter', 'Random size')}
        {amount('minSize', 'Smallest size')}
        {amount('opacityJitter', 'Random opacity')}
        {amount('angleJitter', 'Random angle')}
        {amount('roundnessJitter', 'Random roundness')}
        <CheckField label="Turn with the stroke" checked={look.followDirection} disabled={suspended} onChange={(followDirection) => change({ followDirection })} />
        <CheckField label="Flip at random" checked={look.flipJitter} disabled={suspended} onChange={(flipJitter) => change({ flipJitter })} />
      </Section>

      <Section title="Scatter" on={look.scatter > 0 || look.count > 1}>
        {amount('scatter', 'Distance')}
        <SliderField label="Marks per step" value={look.count} min={1} max={16} disabled={suspended} onChange={(count) => change({ count })} />
        <CheckField label="Along the stroke too" checked={look.scatterBoth} disabled={suspended} onChange={(scatterBoth) => change({ scatterBoth })} />
      </Section>

      <Section title="Texture" on={look.texture !== 'none'}>
        <SelectField label="Surface" inline value={look.texture} options={TEXTURES} disabled={suspended} onChange={(texture) => change({ texture })} />
        {look.texture !== 'none' && amount('textureDepth', 'Depth')}
        {look.texture !== 'none' && amount('textureScale', 'Scale')}
      </Section>

      {key === 'brush' && (
        <Section title="Color" on={look.colorJitter > 0 || look.hueJitter > 0 || look.saturationJitter > 0 || look.brightnessJitter > 0}>
          {amount('colorJitter', 'Mix in background color')}
          {amount('hueJitter', 'Random hue')}
          {amount('saturationJitter', 'Random saturation')}
          {amount('brightnessJitter', 'Random brightness')}
        </Section>
      )}

      {key !== 'clone' && (
        <Section title="Symmetry" on={options.symmetry !== 'none'}>
          <SelectField label="Repeat" inline value={options.symmetry} options={SYMMETRIES} disabled={suspended} onChange={(symmetry) => update({ symmetry })} />
          {(options.symmetry === 'radial' || options.symmetry === 'mandala') && <SliderField label="Copies" value={options.segments} min={2} max={32} disabled={suspended} onChange={(segments) => update({ segments })} />}
        </Section>
      )}
    </div>
  )
}

export const panel: PanelDefinition = { id: 'brush', title: 'Brush', component: BrushPanel }

/** Where the picker opens, in window coordinates. */
export interface PickerPlace {
  readonly x: number
  readonly y: number
}

export function BrushPicker({ editor, store, host, tool, place, anchor, onAll, onClose }: {
  readonly editor: EditorStore
  readonly store: DocumentStore
  readonly host: AdvancedHost
  readonly tool: BrushToolKey
  readonly place: PickerPlace
  /** The button that opened it (a press there toggles, not closes and reopens). */
  readonly anchor?: HTMLElement | null
  readonly onAll: () => void
  readonly onClose: () => void
}): ReactNode {
  const state = useEditorState(editor)
  const options = state.options[tool]
  const ref = useRef<HTMLDivElement>(null)
  const [at, setAt] = useState(place)
  const drawn = SHAPE_TIPS.includes(options.look.tip) || !stampTip(options.look.tip)
  useLayoutEffect(() => {
    const box = ref.current?.getBoundingClientRect()
    if (!box) return
    setAt({ x: Math.max(8, Math.min(place.x, window.innerWidth - box.width - 8)), y: Math.max(8, Math.min(place.y, window.innerHeight - box.height - 8)) })
    ref.current?.focus({ preventScroll: true })
  }, [place])
  const close = useRef(onClose)
  close.current = onClose
  useEffect(() => {
    const outside = (event: PointerEvent) => {
      const target = event.target
      if (target instanceof Node && (ref.current?.contains(target) || anchor?.contains(target))) return
      close.current()
    }
    document.addEventListener('pointerdown', outside, true)
    return () => document.removeEventListener('pointerdown', outside, true)
  }, [anchor])
  const choose = (id: string) => chooseBrush(editor, tool, id, store.getState())
  return (
    <div
      ref={ref}
      className="ae-brush-picker"
      role="dialog"
      aria-label="Brushes"
      tabIndex={-1}
      style={{ left: at.x, top: at.y }}
      onContextMenu={(event) => event.preventDefault()}
      onKeyDown={(event) => {
        if (event.key !== 'Escape' && event.key !== 'Enter') return
        if (event.key === 'Enter' && event.target instanceof HTMLButtonElement) return
        event.preventDefault()
        event.stopPropagation()
        onClose()
      }}
    >
      <SizeField value={options.size} onChange={(size) => editor.updateOptions(tool, { size })} />
      <SliderField label="Hardness" value={percent(options.hardness)} min={0} max={100} unit="%" disabled={!drawn || options.look.aliased} onChange={(value) => editor.updateOptions(tool, { hardness: value / 100 })} />
      <BrushList current={options.look.preset} foreground={state.foreground} background={state.background} onChoose={choose} />
      <div className="ae-brush-picker-foot">
        <button type="button" className="ae-text-button" onClick={onAll}><SlidersHorizontal aria-hidden="true" /><span>All settings</span></button>
        <ImportButton host={host} onAdded={choose} />
      </div>
    </div>
  )
}
