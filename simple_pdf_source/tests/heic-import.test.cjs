'use strict'

const assert = require('node:assert/strict')
const fs = require('node:fs')
const path = require('node:path')
const test = require('node:test')
const { PDFDocument } = require('pdf-lib')
const { convertToPdf, detectImportKind, pickedImageData } = require('../electron/office-import.cjs')

// 96 x 64 pixels in four flat colours, made for the tests of Simple's image editor (heic-fixtures.cjs).
const PHOTO = Buffer.from('AAAAGGZ0eXBoZWljAAAAAG1pZjFoZWljAAABQG1ldGEAAAAAAAAAIWhkbHIAAAAAAAAAAHBpY3QAAAAAAAAAAAAAAAAAAAAADnBpdG0AAAAAAAEAAAAeaWxvYwAAAABEAAABAAEAAAABAAABYAAAAOQAAAAjaWluZgAAAAAAAQAAABVpbmZlAgAAAAABAABodmMxAAAAAMRpcHJwAAAAo2lwY28AAAB3aHZjQwEECAAAAAAAAAAAAB7wAPz/+PgAAA8DIAABABdAAQwB//8ECAAAAwCeOAAAAwAAHroCQCEAAQAqQgEBBAgAAAMAnjgAAAMAAB6QBhAgst1JJTXNwENBgQAAAwABAAADAAEIIgABAAhEAcFyhgwCJAAAABRpc3BlAAAAAAAAAGAAAABAAAAAEHBpeGkAAAAAAwgICAAAABlpcG1hAAAAAQAAAAEAAQOAAQACAAMAAADsbWRhdAAAAOAoAa8GOFr8/Tf4lgf//7gG+h/rtHC75Wm6/EvV//qm7//vfx2Y4U5doCdzqoj4zwDM0sWNk22BfgBHWnPoOgiaEB2juq9AEtuQAQgF7jPNUdC3jgyoAkhq8kl5zIxTO+WwNAEwcN14bxOiZuTcCQa0df7pqqN/DxWf/2xRfxWDPj10YQKfJlD+uKsPP3rxG9UY/aHgvfXvZuj+qDa/ivJ/gbkMAIhA90lNkFOAgIge21277Y7J/2SH//7uvNjj/r//+RQrnsNAdHjL3EFIf5m/bCC3OHKWgm0SzvX1/6ZB3g==', 'base64')

test('a HEIC photo becomes a PDF page of its shape', async () => {
  assert.equal(detectImportKind(PHOTO, 'IMG_0001.HEIC').kind, 'image')
  assert.equal(detectImportKind(PHOTO, 'renamed.jpg').kind, 'image')
  const { data, kind } = await convertToPdf(PHOTO, { name: 'IMG_0001.HEIC' })
  assert.equal(kind, 'image')
  const pdf = await PDFDocument.load(data)
  const { width, height } = pdf.getPage(0).getSize()
  assert.equal(pdf.getPageCount(), 1)
  assert.ok(Math.abs(width / height - 1.5) < 0.01)
})

test('a HEIC photo can be put on a page, and a damaged one says so', async () => {
  const { data, mime } = await pickedImageData(PHOTO, 'IMG_0001.HEIC')
  assert.equal(mime, 'image/png', 'plain Node has no JPEG encoder')
  assert.equal(data.readUInt32BE(16), 96)
  assert.equal(data.readUInt32BE(20), 64)
  await assert.rejects(pickedImageData(PHOTO.subarray(0, PHOTO.length - 200), 'IMG_0001.HEIC'), /damaged/)
})

test('the decoder is the copy of the image editor', { skip: !fs.existsSync(path.join(__dirname, '../../simple_image_source')) }, () => {
  const read = (folder) => fs.readFileSync(path.join(__dirname, folder, 'electron/heic-decode.cjs'), 'utf8')
  assert.equal(read('..'), read('../../simple_image_source'))
})
