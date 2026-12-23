'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const { OUTPUT, drawAll, iconTypes, themeNames, withThemeFolder } = require('../scripts/file-icons.cjs')

test('every type Simple opens has its icon, drawn by the current script', () => {
  const icons = drawAll()
  assert.deepEqual(fs.readdirSync(OUTPUT).sort(), Object.keys(icons).sort(), 'Run: node scripts/file-icons.cjs')
  for (const [name, svg] of Object.entries(icons)) assert.equal(fs.readFileSync(`${OUTPUT}/${name}`, 'utf8'), svg, name)
  for (const { label } of iconTypes()) assert.ok(label.length <= 4, `${label} is too long to read`)
})

test('icons are named after the types the desktop uses, web pages excepted', () => {
  const names = themeNames('50:application/pdf:*.pdf\n50:application/x-quattropro:*.qpw\n10:text/x-weak:*.csv\n50:text/csv:*.csv')
  assert.equal(names.get('application-pdf'), 'PDF')
  assert.equal(names.get('application-x-quattropro'), 'QPW')
  assert.equal(names.get('image-jpeg'), 'JPG')
  assert.equal(names.get('text-plain'), 'TXT')
  assert.equal(names.has('text-x-weak'), false)
  assert.equal(names.has('text-html'), false)
})

test('the theme lists the icon folder once', () => {
  const once = withThemeFolder('[Icon Theme]\nName=x\nDirectories=16x16/actions\n\n[16x16/actions]\nSize=16\n')
  assert.match(once, /^Directories=scalable\/simple-files,16x16\/actions$/m)
  assert.equal(withThemeFolder(once), once)
})
