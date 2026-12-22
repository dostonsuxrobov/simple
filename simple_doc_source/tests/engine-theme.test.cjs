'use strict'
// Simple restyles the editor engine's own style sheets to the shared neutral tokens
// (src/ui/engine-theme.ts). The last test runs over every sheet in the installed engine,
// so a new engine version that brings back blue chrome fails here.
const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')

const load = () => import('../src/ui/engine-theme.ts')

test('blue and tinted grey chrome becomes neutral tokens', async () => {
  const { neutralEngineCss } = await load()
  const css = neutralEngineCss('.cw-a{background:#e8f0fe;color:#1a73e8;border:1px solid #dadce0}.cw-b{background:#2b579a;color:#fff;border-color:#2b579a}')
  assert.equal(css, '.cw-a{background:var(--accent);color:var(--foreground);border:1px solid var(--border)}.cw-b{background:var(--primary);color:var(--primary-foreground);border-color:var(--ring)}')
})

test('reds stay a warning and the user\'s own colours are not touched', async () => {
  const { neutralEngineCss } = await load()
  assert.equal(neutralEngineCss('.cw-del{color:#c5221f}'), '.cw-del{color:var(--destructive)}')
  const swatch = '.cw-fmtbar-hl .bar{background:#ffff00}'
  assert.equal(neutralEngineCss(swatch), swatch)
  const author = '.cw-card{border-left:3px solid var(--cw-author,#1a73e8)}'
  assert.equal(neutralEngineCss(author), author)
})

test('engine fonts, small text and capitals follow the rest of the window', async () => {
  const { neutralEngineCss } = await load()
  assert.equal(neutralEngineCss('.cw-a{font:12px "Segoe UI",Arial,sans-serif}'), '.cw-a{font:12px var(--font-sans)}')
  assert.equal(neutralEngineCss('.cw-a{font-size:10px;text-transform:uppercase}'), '.cw-a{font-size:11px;text-transform:none}')
})

test('key frames and data URLs survive the rewrite', async () => {
  const { neutralEngineCss } = await load()
  const css = neutralEngineCss('@keyframes cw-in{from{opacity:0}to{opacity:1}}.cw-a{background:url("data:image/svg+xml;utf8,<svg/>") no-repeat}')
  assert.match(css, /@keyframes cw-in\{from\{opacity:0\}to\{opacity:1\}\}/)
  assert.ok(css.includes('url("data:image/svg+xml;utf8,<svg/>") no-repeat'))
})

test('no sheet of the installed engine keeps an accent colour', async () => {
  const { neutralEngineCss } = await load()
  const directory = path.join(__dirname, '..', 'node_modules', '@forevka', 'wordcanvas', 'dist-lib')
  let sheets = 0
  for (const name of fs.readdirSync(directory).filter((file) => file.endsWith('.js'))) {
    const source = fs.readFileSync(path.join(directory, name), 'utf8')
    for (const [, css] of source.matchAll(/`([^`$]*\.(?:cw-|rib-)[\w-]+[^`$]*\{[^`$]*\})\s*`/g)) {
      sheets += 1
      // Swatches show the user's colours and the author colour tells people apart.
      const kept = neutralEngineCss(css)
        .replace(/[^{}]*\.cw-fmtbar-(?:hl|color)\b[^{}]*\{[^{}]*\}/g, '')
        .replace(/var\(--cw-author,[^)]*\)/g, '')
      assert.doesNotMatch(kept, /#(?:2b579a|0b57d0|1a73e8|e8f0fe|d3e3fd|cfe3fb)\b/i)
    }
  }
  assert.ok(sheets > 0, 'the engine style sheets were found')
})
