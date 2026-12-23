'use strict'

/**
 * Simple's own file icons: one white page with an S, and the file type on a black strip.
 *
 *   node scripts/file-icons.cjs            draw assets/file-icons/*.svg again
 *   node scripts/file-icons.cjs --install  add them to the icon theme the Linux desktop uses
 *
 * The types come from shared/electron/formats.json. Letters are outlines, so the
 * icons need no font. The install adds one folder to a theme in
 * ~/.local/share/icons (system themes are never changed) and keeps the theme's
 * first index.theme as index.theme.before-simple; to undo, put that file back
 * and delete scalable/simple-files.
 */
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { execFileSync } = require('node:child_process')

const ROOT = path.resolve(__dirname, '..')
const OUTPUT = path.join(ROOT, 'assets', 'file-icons')
const PDF_MODULES = path.join(ROOT, '..', 'simple_pdf_source', 'node_modules')
const THEME_FOLDER = 'scalable/simple-files'

/** Web pages keep the browser's icon. */
const LEFT_OUT = new Set(['html'])
/** Strip text where the first extension is not the best name. */
const LABELS = Object.freeze({ tiff: 'TIFF', jfif: 'JPG', numbers: 'NUM', lotus: 'WKS', 'lotus-123': 'WKS', 'quattro-dos': 'QPW', 'quattro-win': 'QPW' })

const PAGE = 'M7 1H19.5L28 9.5V28A3 3 0 0 1 25 31H7A3 3 0 0 1 4 28V4A3 3 0 0 1 7 1Z'
const EDGE = 'M7 1.5H19.3L27.5 9.7V28A2.5 2.5 0 0 1 25 30.5H7A2.5 2.5 0 0 1 4.5 28V4A2.5 2.5 0 0 1 7 1.5Z'
const FOLD = 'M19.5 1L28 9.5H21.5A2 2 0 0 1 19.5 7.5Z'
const LETTER_S = 'M14.29 6.29L14.29 8.08Q13.59 7.77 12.93 7.61Q12.26 7.45 11.67 7.45Q10.89 7.45 10.51 7.67Q10.14 7.89 10.14 8.34Q10.14 8.68 10.39 8.87Q10.64 9.06 11.31 9.20L12.24 9.38Q13.65 9.67 14.25 10.25Q14.84 10.83 14.84 11.89Q14.84 13.30 14.01 13.98Q13.18 14.66 11.47 14.66Q10.67 14.66 9.85 14.51Q9.04 14.36 8.23 14.06L8.23 12.21Q9.04 12.64 9.80 12.86Q10.56 13.08 11.26 13.08Q11.98 13.08 12.36 12.84Q12.74 12.60 12.74 12.16Q12.74 11.76 12.48 11.55Q12.22 11.33 11.45 11.16L10.60 10.97Q9.33 10.70 8.74 10.11Q8.16 9.51 8.16 8.50Q8.16 7.23 8.97 6.55Q9.79 5.87 11.32 5.87Q12.02 5.87 12.76 5.97Q13.50 6.08 14.29 6.29Z'

/** [{label, extensions, mimes}] for every type Simple opens now. */
function iconTypes() {
  const { formats } = JSON.parse(fs.readFileSync(path.join(ROOT, 'shared', 'electron', 'formats.json'), 'utf8'))
  return formats
    .filter((format) => (format.status || 'active') === 'active' && !LEFT_OUT.has(format.id))
    .map((format) => ({ label: LABELS[format.id] || format.extensions[0].slice(1).toUpperCase(), extensions: format.extensions, mime: format.mime }))
}

let font = null
/** `label` as an SVG path, centred on (16, 22.5) and narrowed to fit the page. */
function labelPath(label) {
  if (!font) {
    const fontkit = require(path.join(PDF_MODULES, '@pdf-lib', 'fontkit'))
    font = (fontkit.default || fontkit).create(fs.readFileSync(path.join(PDF_MODULES, 'pdfjs-dist', 'standard_fonts', 'LiberationSans-Bold.ttf')))
  }
  const commands = []
  let [advance, left, right] = [0, Infinity, -Infinity]
  for (const glyph of font.layout(label).glyphs) {
    left = Math.min(left, advance + glyph.bbox.minX)
    right = Math.max(right, advance + glyph.bbox.maxX)
    const offset = advance
    for (const { command, args } of glyph.path.commands) commands.push([command, args.map((value, index) => (index % 2 ? value : value + offset))])
    advance += glyph.advanceWidth + 0.02 * font.unitsPerEm
  }
  const capHeight = font.capHeight || 1409
  const scaleY = 6 / capHeight
  const scaleX = Math.min(scaleY, 20 / (right - left))
  const letters = { moveTo: 'M', lineTo: 'L', quadraticCurveTo: 'Q', bezierCurveTo: 'C', closePath: 'Z' }
  return commands.map(([command, args]) => letters[command] + args.map((value, index) => (index % 2
    ? 22.5 - (value - capHeight / 2) * scaleY
    : 16 + (value - (left + right) / 2) * scaleX).toFixed(2)).join(' ')).join('')
}

function iconSvg(label) {
  return '<svg xmlns="http://www.w3.org/2000/svg" width="32" height="32" viewBox="0 0 32 32">'
    + `<path d="${PAGE}" fill="#fff"/><path d="${EDGE}" fill="none" stroke="#b4b4b4"/><path d="${FOLD}" fill="#b4b4b4"/>`
    + `<path d="${LETTER_S}" fill="#111"/><path d="M5 18H27V27H5Z" fill="#111"/><path d="${labelPath(label)}" fill="#fff"/></svg>\n`
}

/** {'PDF.svg': '<svg…'} */
function drawAll() {
  return Object.fromEntries([...new Set(iconTypes().map((type) => type.label))].sort().map((label) => [`${label}.svg`, iconSvg(label)]))
}

/** The computer's own list of which extension is which type: the system's and the user's. */
function readGlobs(data) {
  return ['/usr/share/mime/globs2', path.join(data, 'mime', 'globs2')].map((file) => { try { return fs.readFileSync(file, 'utf8') } catch { return '' } }).join('\n')
}

/** extension → the MIME types this computer gives it (the ones with the highest weight). */
function mimesByExtension(globs) {
  const all = new Map()
  for (const line of globs.split('\n')) {
    const [weight, mime, pattern] = line.split(':')
    if (!pattern?.startsWith('*.')) continue
    const extension = pattern.slice(1).toLowerCase()
    if (!all.has(extension)) all.set(extension, [])
    all.get(extension).push({ mime, weight: Number(weight) })
  }
  return new Map([...all].map(([extension, known]) => {
    const best = Math.max(...known.map((entry) => entry.weight))
    return [extension, [...new Set(known.filter((entry) => entry.weight === best).map((entry) => entry.mime))]]
  }))
}

/** Icon file name (a MIME type with "-" for "/") → label, using the names this computer gives each extension. */
function themeNames(globs) {
  const byExtension = mimesByExtension(globs)
  const names = new Map()
  const add = (mime, label) => { const name = mime.replace('/', '-'); if (!names.has(name)) names.set(name, label) }
  for (const { mime, label } of iconTypes()) add(mime, label)
  for (const { extensions, label } of iconTypes()) for (const extension of extensions) for (const mime of byExtension.get(extension) || []) add(mime, label)
  return names
}

/** index.theme with Simple's folder listed first (unchanged when it already is). */
function withThemeFolder(index) {
  if (index.includes(`[${THEME_FOLDER}]`)) return index
  if (!/^Directories=/m.test(index)) throw new Error('This icon theme has no Directories list.')
  return `${index.replace(/^Directories=/m, () => `Directories=${THEME_FOLDER},`).trimEnd()}\n\n[${THEME_FOLDER}]\nContext=MimeTypes\nSize=32\nMinSize=8\nMaxSize=512\nType=Scalable\n`
}

function currentTheme() {
  return process.env.SIMPLE_ICON_THEME
    || execFileSync('gsettings', ['get', 'org.gnome.desktop.interface', 'icon-theme'], { encoding: 'utf8' }).trim().replace(/^'|'$/g, '')
}

/** True when the desktop's theme already has Simple's icons, so an update may refresh them. */
function isInstalled(data) {
  try { return fs.existsSync(path.join(data, 'icons', currentTheme(), THEME_FOLDER)) } catch { return false }
}

function install() {
  const data = process.env.XDG_DATA_HOME || path.join(os.homedir(), '.local', 'share')
  const theme = currentTheme()
  const folder = path.join(data, 'icons', theme)
  const indexPath = path.join(folder, 'index.theme')
  if (!fs.existsSync(indexPath)) throw new Error(`"${theme}" is not a theme in ${path.join(data, 'icons')}, so it was left as it is.`)
  const index = fs.readFileSync(indexPath, 'utf8')
  const next = withThemeFolder(index)
  const globs = readGlobs(data)
  const target = path.join(folder, THEME_FOLDER)
  fs.rmSync(target, { recursive: true, force: true })
  fs.mkdirSync(target, { recursive: true })
  const names = themeNames(globs)
  for (const [name, label] of names) fs.copyFileSync(path.join(OUTPUT, `${label}.svg`), path.join(target, `${name}.svg`))
  if (next !== index) {
    if (!fs.existsSync(`${indexPath}.before-simple`)) fs.copyFileSync(indexPath, `${indexPath}.before-simple`)
    fs.writeFileSync(indexPath, next)
  }
  execFileSync('gtk-update-icon-cache', ['-f', '-q', folder], { stdio: 'inherit' })
  console.log(`${names.size} file types in "${theme}" now use Simple's icons.`)
}

module.exports = { OUTPUT, THEME_FOLDER, drawAll, iconTypes, install, isInstalled, mimesByExtension, readGlobs, themeNames, withThemeFolder }

if (require.main === module) {
  if (process.argv.includes('--install')) install()
  else {
    fs.rmSync(OUTPUT, { recursive: true, force: true })
    fs.mkdirSync(OUTPUT, { recursive: true })
    const icons = drawAll()
    for (const [name, svg] of Object.entries(icons)) fs.writeFileSync(path.join(OUTPUT, name), svg)
    console.log(`Drew ${Object.keys(icons).length} icons in ${OUTPUT}.`)
  }
}
