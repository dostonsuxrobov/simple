// Reads a printed page in every shipped language with the models of the app and counts the words that are right.
//   node scripts/test-ocr-languages.mjs [code,code+code,...]
import assert from 'node:assert/strict'
import { execFileSync } from 'node:child_process'
import { mkdtempSync, readFileSync, rmSync, symlinkSync } from 'node:fs'
import { createRequire } from 'node:module'
import os from 'node:os'
import path from 'node:path'
import { fileURLToPath } from 'node:url'
import * as mupdf from 'mupdf'

const require = createRequire(import.meta.url)
const { PDFDocument } = require('pdf-lib')
const Tesseract = require('tesseract.js')
const root = path.resolve(path.dirname(fileURLToPath(import.meta.url)), '..')
const fontFile = execFileSync('fc-match', ['-f', '%{file}', 'DejaVu Sans']).toString()

const TEXTS = {
  eng: 'The agreement starts on Monday and ends after twelve months. Both sides receive a signed copy.',
  rus: 'Договор вступает в силу в понедельник и действует двенадцать месяцев. Обе стороны получают подписанный экземпляр.',
  ukr: 'Договір набирає чинності в понеділок і діє дванадцять місяців. Обидві сторони отримують підписаний примірник.',
  kaz: 'Келісім дүйсенбі күні күшіне енеді және он екі ай бойы қолданылады. Екі тарап қол қойылған данасын алады.',
  uzb: 'Shartnoma dushanba kuni kuchga kiradi va bir yil davomida amal qiladi. Ikkala tomon imzolangan nusxani oladi.',
  uzb_cyrl: 'Шартнома душанба куни кучга киради ва бир йил давомида амал қилади. Иккала томон имзоланган нусхани олади.',
  tur: 'Sözleşme pazartesi günü yürürlüğe girer ve on iki ay geçerlidir. Her iki taraf imzalı bir nüsha alır.',
  spa: 'El contrato empieza el lunes y termina después de doce meses. Ambas partes reciben una copia firmada mañana.',
  fra: 'Le contrat prend effet lundi et se termine après douze mois. Les deux parties reçoivent une copie signée.',
  deu: 'Der Vertrag beginnt am Montag und endet nach zwölf Monaten. Beide Seiten erhalten eine unterschriebene Ausfertigung für Bücher.',
  ita: 'Il contratto inizia lunedì e termina dopo dodici mesi. Entrambe le parti ricevono una copia firmata perché è necessario.',
  por: 'O contrato começa na segunda-feira e termina após doze meses. Ambas as partes recebem uma cópia assinada amanhã.',
  pol: 'Umowa wchodzi w życie w poniedziałek i obowiązuje przez dwanaście miesięcy. Obie strony otrzymują podpisany egzemplarz.',
  'rus+eng': 'Договор вступает в силу в понедельник. The agreement starts on Monday and ends after twelve months.',
}

async function scan(text) {
  const pdf = await PDFDocument.create()
  pdf.registerFontkit(require('@pdf-lib/fontkit'))
  const font = await pdf.embedFont(readFileSync(fontFile), { subset: true })
  pdf.addPage([595, 300]).drawText(text, { x: 50, y: 240, size: 12, lineHeight: 20, maxWidth: 480, font })
  const page = mupdf.Document.openDocument(await pdf.save(), 'application/pdf').loadPage(0)
  return Buffer.from(page.toPixmap(mupdf.Matrix.scale(300 / 72, 300 / 72), mupdf.ColorSpace.DeviceGray, false).asPNG())
}

const models = mkdtempSync(path.join(os.tmpdir(), 'simple-ocr-languages-'))
for (const code of Object.keys(TEXTS).filter((one) => !one.includes('+'))) {
  symlinkSync(path.join(root, 'node_modules', '@tesseract.js-data', code, '4.0.0_best_int', `${code}.traineddata.gz`), path.join(models, `${code}.traineddata.gz`))
}

const words = (text) => text.normalize('NFC').split(/\s+/).filter(Boolean)
const failures = []
for (const code of (process.argv[2] ?? Object.keys(TEXTS).join(',')).split(',')) {
  const image = await scan(TEXTS[code])
  const worker = await Tesseract.createWorker(code, Tesseract.OEM.LSTM_ONLY, { langPath: models, gzip: true, cacheMethod: 'none' })
  const { data } = await worker.recognize(image)
  await worker.terminate()
  const read = words(data.text)
  const expected = words(TEXTS[code])
  const right = expected.filter((word) => read.includes(word)).length
  console.log(`${code}: ${right} of ${expected.length} words`)
  if (right / expected.length < 0.9) failures.push(`${code}: ${data.text.trim()}`)
}
rmSync(models, { recursive: true })
assert.deepEqual(failures, [])
