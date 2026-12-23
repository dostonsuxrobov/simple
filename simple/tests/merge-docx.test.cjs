'use strict'

const test = require('node:test')
const assert = require('node:assert/strict')
const JSZip = require('../../simple_pdf_source/node_modules/jszip')
const { DOMParser } = require('../../simple_pdf_source/node_modules/@xmldom/xmldom')
const { readTemplate } = require('../launcher/merge-docx.cjs')
const { nameKey } = require('../launcher/merge-text.cjs')

const W = 'xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"'
const XML = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\r\n'
const run = (text, format = '') => `<w:r>${format && `<w:rPr>${format}</w:rPr>`}<w:t xml:space="preserve">${text}</w:t></w:r>`
const p = (...content) => `<w:p>${content.join('')}</w:p>`
const mark = (type, format = '') => `<w:r>${format && `<w:rPr>${format}</w:rPr>`}<w:fldChar w:fldCharType="${type}"/></w:r>`
const code = (text) => `<w:r><w:instrText xml:space="preserve">${text}</w:instrText></w:r>`
const field = (instruction, shown = '«x»', format = '') => mark('begin') + (Array.isArray(instruction) ? instruction : [instruction]).map((part) => (part.startsWith('<') ? part : code(part))).join('') + mark('separate') + run(shown, format) + mark('end')

/** A .docx made in code; parts replace or add to the usual ones. */
async function docx(body, parts = {}) {
  const zip = new JSZip()
  const overrides = Object.keys(parts).filter((name) => /^word\/(header|footer|footnotes|endnotes)\d*\.xml$/.test(name))
    .map((name) => `<Override PartName="/${name}" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.${/[a-z]+/.exec(name.slice(5))[0]}+xml"/>`).join('')
  zip.file('[Content_Types].xml', `${XML}<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>${overrides}</Types>`)
  zip.file('_rels/.rels', `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>`)
  zip.file('word/document.xml', `${XML}<w:document ${W} xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"><w:body>${body}<w:sectPr/></w:body></w:document>`)
  for (const [name, content] of Object.entries(parts)) zip.file(name, content)
  return zip.generateAsync({ type: 'nodebuffer', compression: 'DEFLATE' })
}

const record = (values, extra = {}) => {
  const byKey = new Map(Object.entries(values).map(([name, value]) => [nameKey(name), typeof value === 'object' ? value : { text: String(value) }]))
  return { record: 1, sequence: 1, language: 'en-US', value: (name) => byKey.get(nameKey(name)) || { text: '' }, ...extra }
}
/** A part of the filled document, checked to be well-formed. */
async function part(bytes, name = 'word/document.xml') {
  const xml = await (await JSZip.loadAsync(bytes, { checkCRC32: true })).file(name).async('string')
  const errors = []
  new DOMParser({ onError: (level, message) => errors.push(message), errorHandler: (level, message) => errors.push(message) }).parseFromString(xml, 'text/xml')
  assert.deepEqual(errors, [])
  return xml
}
const shown = (xml) => (xml.match(/<w:p>[^]*?<\/w:p>|<w:p\/>/g) || []).map((text) => text.replace(/<w:instrText[^]*?<\/w:instrText>/g, '').replace(/<w:br\/>/g, '\n').replace(/<w:tab\/>/g, '\t').replace(/<[^>]*>/g, ''))
const merge = async (body, values, parts) => part(readTemplate(await docx(body, parts)).fill(record(values)))

test('typed placeholders are filled, also when Word split them over runs', async () => {
  const xml = await merge([
    p(run('Dear {{First Name}} «Last»,')),
    p(run('A {', '<w:b/>'), '<w:proofErr w:type="spellStart"/>', run('{Fir', '<w:i/>'), run('st'), run(' name}', '<w:u/>'), run('} B')),
    p(run('«'), run('last'), run('»!')),
    p(run('{{First Name}}{{Last}}')),
    p(run('{ {First Name} } {{}} {{Unfinished')),
  ].join(''), { 'First name': 'Ann', Last: 'Berg' })
  assert.deepEqual(shown(xml), ['Dear Ann Berg,', 'A Ann B', 'Berg!', 'AnnBerg', '{ {First Name} } {{}} {{Unfinished'])
  assert.match(xml, /<w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">A <\/w:t><w:t xml:space="preserve">Ann<\/w:t>/, 'the first run keeps its formatting')
})

test('a placeholder does not reach over a tab, a line break or a paragraph', async () => {
  const body = p('<w:r><w:t>{{Na</w:t><w:tab/><w:t>me}}</w:t></w:r>') + p(run('{{Na')) + p(run('me}}'))
  const template = readTemplate(await docx(body))
  assert.deepEqual(template.fields, [])
  assert.match(await part(template.fill(record({}))), /\{\{Na<\/w:t><w:tab\/>/)
})

test('Word merge fields are replaced whole: simple, complex, split and without a result', async () => {
  const xml = await merge([
    p(run('1 '), '<w:fldSimple w:instr=" MERGEFIELD  &quot;First Name&quot;  \\* MERGEFORMAT "><w:r><w:rPr><w:b/></w:rPr><w:t>«First Name»</w:t></w:r></w:fldSimple>', run(' end')),
    p(run('2 '), field(' MERGEFIELD Last \\* MERGEFORMAT ', '«Last»', '<w:color w:val="FF0000"/>'), run(' end')),
    p(run('3 '), mark('begin'), code(' MERGE'), code('FIELD La'), code('st '), mark('separate'), run('«La'), '<w:proofErr w:type="spellStart"/>', run('st»'), mark('end')),
    p(run('4 '), mark('begin', '<w:i/>'), code(' MERGEFIELD Last '), mark('end')),
    p(run('5 '), '<w:fldSimple w:instr="MERGEFIELD Last"/>'),
    p(run('6 '), '<w:r><w:fldChar w:fldCharType="begin"/><w:instrText>MERGEFIELD First_Name</w:instrText><w:fldChar w:fldCharType="separate"/><w:t>x</w:t><w:fldChar w:fldCharType="end"/></w:r>'),
  ].join(''), { 'First Name': 'Ann', Last: 'Berg' })
  assert.deepEqual(shown(xml), ['1 Ann end', '2 Berg end', '3 Berg', '4 Berg', '5 Berg', '6 Ann'])
  assert.doesNotMatch(xml, /fldChar|instrText|fldSimple|MERGEFIELD/)
  assert.match(xml, /<w:rPr><w:color w:val="FF0000"\/><\/w:rPr><w:t xml:space="preserve">Berg/)
  assert.match(xml, /<w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">Ann/)
  assert.match(xml, /<w:rPr><w:i\/><\/w:rPr><w:t xml:space="preserve">Berg/)
})

test('switches: letters, text before and after, dates and numbers', async () => {
  const cases = [
    ['MERGEFIELD Name \\* Upper', 'ANN DE BERG'], ['MERGEFIELD Name \\* Lower', 'ann de berg'], ['MERGEFIELD Name \\* FirstCap', 'Ann de Berg'],
    ['MERGEFIELD Name \\* Caps \\* MERGEFORMAT', 'Ann De Berg'], ['MERGEFIELD Name \\b "Mrs. " \\f ","', 'Mrs. ann de Berg,'], ['MERGEFIELD Gone \\b "Mrs. " \\f ","', ''],
    ['MERGEFIELD Date \\@ "d MMMM yyyy"', '5 March 2024'], ['MERGEFIELD Date \\@ "dddd, MMM dd, yy"', 'Tuesday, Mar 05, 24'], ["MERGEFIELD Date \\@ \"yyyy-MM-dd 'at' HH:mm\"", '2024-03-05 at 14:30'],
    ['MERGEFIELD Date \\@ "h:mm am/pm"', '2:30 pm'], ['MERGEFIELD TextDate \\@ dd.MM.yyyy', '31.12.2023'], ['MERGEFIELD Name \\@ "yyyy"', 'ann de Berg'],
    ['MERGEFIELD Sum \\# "#,##0.00"', '1,234.50'], ['MERGEFIELD Sum \\# $,0.00', '$1,234.50'], ['MERGEFIELD Sum \\# "0"', '1235'], ['MERGEFIELD Sum \\# "#.##0,00 €"', '1.234,50 €'],
    ['MERGEFIELD Minus \\# "#,##0.00;(#,##0.00)"', '(12.00)'], ['MERGEFIELD Minus \\# 0.0', '-12.0'], ['MERGEFIELD Share \\# 0%', '5%'], ['MERGEFIELD TextSum \\# 0.0', '1234.5'],
  ]
  const xml = await merge(cases.map(([instruction]) => p(field(instruction))).join(''), {
    Name: 'ann de Berg', Date: { text: '3/5/2024', date: 45356 + 14.5 / 24 }, TextDate: '2023-12-31', Sum: { text: '1234.5', number: 1234.5 },
    Minus: { text: '-12', number: -12 }, Share: { text: '5%', number: 0.05 }, TextSum: '$1,234.50',
  })
  assert.deepEqual(shown(xml), cases.map(([, expected]) => expected))
})

test('IF fields choose with the record; what Simple cannot work out keeps its field', async () => {
  const sex = field('MERGEFIELD Sex')
  const xml = await merge([
    p(field(['IF ', sex, ' = "M" "Mr." "Ms."'], 'Mr.', '<w:b/>')),
    p(field(['IF ', field('MERGEFIELD Sum'), ' &gt; 100 "Dear ', field('MERGEFIELD Name'), '" ""'])),
    p(field(['IF ', field('MERGEFIELD Name'), ' &lt;&gt; "A*" "other" "A name"'])),
    p(field(['HYPERLINK "mailto:', field('MERGEFIELD Mail'), '"'], 'Write')),
    p(field(['= ', field('MERGEFIELD Sum'), ' * 2'], '99')),
    p(field(' PAGE ', '1')),
  ].join(''), { Sex: 'F', Sum: '250', Name: 'Ann', Mail: 'a"\\b@x.org' })
  assert.deepEqual(shown(xml), ['Ms.', 'Dear Ann', 'A name', 'Write', '99', '1'])
  assert.match(xml, /<w:rPr><w:b\/><\/w:rPr><w:t xml:space="preserve">Ms\./)
  assert.match(xml, /HYPERLINK "mailto:<\/w:instrText><\/w:r><w:r><w:instrText xml:space="preserve">a\\"\\\\b@x\.org<\/w:instrText>/, 'a value stays one text in the code')
  assert.match(xml, /= <\/w:instrText><\/w:r><w:r><w:instrText xml:space="preserve">250</)
  const template = readTemplate(await docx(p(field([field('MERGEFIELD Evil'), ' "x"'])) + p(field(' ADDRESSBLOCK ')) + p(field(' NEXT ', '«Next Record»'), run('x'))))
  const evil = await part(template.fill(record({ Evil: 'DDEAUTO c:\\x.exe' })))
  assert.doesNotMatch(evil.replace(/<w:instrText[^]*?<\/w:instrText>/g, (text) => (/DDEAUTO/.test(text) ? 'BAD' : '')), /BAD/, 'data never becomes the kind of a field')
  assert.equal(template.notes.length, 2)
})

test('tables, text boxes, headers, footers and notes are filled; the rest stays byte for byte', async () => {
  const box = `<w:r><mc:AlternateContent><mc:Choice Requires="wps"><w:drawing><w:txbxContent>${p(run('Box {{Na'), run('me}}'))}</w:txbxContent></w:drawing></mc:Choice><mc:Fallback><w:pict><w:txbxContent>${p(run('Old {{Name}}'))}</w:txbxContent></w:pict></mc:Fallback></mc:AlternateContent></w:r>`
  const table = `<w:tbl><w:tblPr/><w:tr><w:tc><w:tcPr/>${p(field('MERGEFIELD Name'))}<w:tbl><w:tr><w:tc>${p(run('{{City}}'))}</w:tc></w:tr></w:tbl><w:p/></w:tc></w:tr></w:tbl>`
  const untouched = '<w:p w:rsidR="00A1"  ><w:r ><w:t>a &#8211; b &#x2014; &quot;c&quot;</w:t></w:r><!-- note --><w:bookmarkStart w:id="0" w:name="x>y"/></w:p>'
  const parts = {}
  for (const [name, root] of [['header1', 'hdr'], ['footer2', 'ftr'], ['footnotes', 'footnotes'], ['endnotes', 'endnotes']]) parts[`word/${name}.xml`] = `${XML}<w:${root} ${W}>${p(run(`${name} {{`), run('Name}}'))}</w:${root}>`
  parts['word/styles.xml'] = `${XML}<w:styles ${W}><w:style w:styleId="{{Name}}"/></w:styles>`
  const source = await docx(untouched + table + p(run('before {{Name'), box, run('}}')) + p('<w:ins w:id="1">', run('{{City}}'), '</w:ins><w:del w:id="2"><w:r><w:delText>{{City}}</w:delText></w:r></w:del>'), parts)
  const template = readTemplate(source)
  assert.deepEqual(template.fields.map(({ name }) => name), ['Name', 'City'])
  const filled = template.fill(record({ Name: 'Ann', City: 'Köln' }))
  const xml = await part(filled)
  assert.ok(xml.includes(untouched))
  assert.match(xml, /Box <\/w:t><w:t xml:space="preserve">Ann/)
  assert.match(xml, /Old <\/w:t><w:t xml:space="preserve">Ann/)
  assert.match(xml, /Köln<\/w:t><\/w:r><\/w:p><\/w:tc>/)
  assert.match(xml, /<w:delText>\{\{City\}\}<\/w:delText>/)
  assert.doesNotMatch(xml, /before \{\{/)
  for (const name of ['header1', 'footer2', 'footnotes', 'endnotes']) assert.deepEqual(shown(await part(filled, `word/${name}.xml`)), [`${name} Ann`])
  const [before, after] = await Promise.all([source, filled].map((bytes) => JSZip.loadAsync(bytes)))
  assert.deepEqual(Object.keys(after.files).filter((name) => !name.endsWith('/')), Object.keys(before.files).filter((name) => !name.endsWith('/')))
  assert.equal(await after.file('word/styles.xml').async('string'), parts['word/styles.xml'])
})

test('values are text: markup, emoji, line breaks, long values and characters XML does not allow', async () => {
  const value = `<w:p/> & "quotes" 'single' ]]> 👩‍👩‍👧 é \x00\x08\x0b`
  const long = 'abc &<> 😀 '.repeat(20_000)
  const xml = await merge(p(run('{{A}}')) + p(run('{{B}}')) + p(run('{{C}}')) + p(run('{{D}}')), { A: value, B: 'one\r\ntwo\nthree\tfour', C: long, D: `lone ${String.fromCharCode(0xd83d)} half` })
  const text = shown(xml).map((line) => line.replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&amp;/g, '&'))
  assert.equal(text[0], `<w:p/> & "quotes" 'single' ]]> 👩‍👩‍👧 é \n`)
  assert.equal(text[1], 'one\ntwo\nthree\tfour')
  assert.equal(text[2], long)
  assert.equal(text[3], 'lone \u{fffd} half')
})

test("Word's link to the old data source is removed with its files", async () => {
  const settings = `${XML}<w:settings ${W} xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><w:zoom w:percent="100"/><w:mailMerge><w:mainDocumentType w:val="formLetters"/><w:connectString w:val="Provider=x;Data Source=C:\\secret.xlsx"/><w:dataSource r:id="rId1"/><w:odso><w:recipientData r:id="rId2"/></w:odso></w:mailMerge><w:defaultTabStop w:val="708"/></w:settings>`
  const type = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
  const links = `${XML}<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="${type}/mailMergeSource" Target="file:///C:/secret.xlsx" TargetMode="External"/><Relationship Id="rId2" Type="${type}/recipientData" Target="recipientData.xml"/><Relationship Id="rId3" Type="${type}/attachedTemplate" Target="x.dotx" TargetMode="External"/></Relationships>`
  const filled = readTemplate(await docx(p(run('{{A}}')), { 'word/settings.xml': settings, 'word/_rels/settings.xml.rels': links, 'word/recipientData.xml': '<x/>' })).fill(record({ A: '1' }))
  assert.equal(await part(filled, 'word/settings.xml'), settings.replace(/<w:mailMerge>.*<\/w:mailMerge>/, ''))
  const kept = await part(filled, 'word/_rels/settings.xml.rels')
  assert.doesNotMatch(kept, /mailMerge|recipientData/)
  assert.match(kept, /attachedTemplate/)
  assert.equal((await JSZip.loadAsync(filled)).file('word/recipientData.xml'), null)
})

test('other prefixes and the strict namespace are read by their namespace', async () => {
  const bytes = await docx('', { 'word/document.xml': `${XML}<x:document xmlns:x="http://purl.oclc.org/ooxml/wordprocessingml/main" xmlns:w="urn:other"><x:body><x:p><x:r><x:t>{{A}}</x:t></x:r></x:p><w:p><w:r><w:t>{{A}}</w:t></w:r></w:p></x:body></x:document>` })
  const xml = await part(readTemplate(bytes).fill(record({ A: 'v' })))
  assert.match(xml, /<x:r><x:t xml:space="preserve">v<\/x:t><\/x:r>/)
  assert.match(xml, /<w:t>\{\{A\}\}<\/w:t>/)
})

test('damaged files are refused in plain words', async () => {
  for (const bytes of [Buffer.from('not a zip'), Buffer.alloc(0), await docx('<w:p>'), await docx('', { 'word/document.xml': '<!DOCTYPE x [<!ENTITY a "b">]><x/>' }), await new JSZip().file('a.txt', 'x').generateAsync({ type: 'nodebuffer' })]) {
    assert.throws(() => readTemplate(bytes), (error) => error.code === 'DAMAGED' && /damaged/.test(error.message))
  }
})

test('a thousand records take seconds, not minutes', async () => {
  const picture = require('node:crypto').randomBytes(1_000_000)
  const body = p(run('Dear {{Name}},')) + p(run('Lorem ipsum dolor sit amet. ')).repeat(300) + p(field('MERGEFIELD Name \\* Upper'))
  const template = readTemplate(await docx(body, { 'word/media/image1.png': picture }))
  const started = Date.now()
  let last
  for (let index = 0; index < 1000; index += 1) last = template.fill(record({ Name: `Person ${index}` }))
  assert.ok(Date.now() - started < 15_000, `${Date.now() - started} ms`)
  assert.equal(shown(await part(last))[0], 'Dear Person 999,')
  assert.deepEqual(await (await JSZip.loadAsync(last)).file('word/media/image1.png').async('nodebuffer'), picture)
})
