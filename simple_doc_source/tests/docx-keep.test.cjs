const test = require('node:test')
const assert = require('node:assert/strict')
const JSZip = require('jszip')
const { BODY, ORDER, paragraph, richDocx, run, table, row, cell, field, control } = require('./keep-fixtures.cjs')
const { erase, find, open, paragraphs, part, save, textOf, type } = require('./keep-document.cjs')

const documentXml = (bytes) => part(bytes, 'word/document.xml')
const has = (xml, ...pieces) => { for (const piece of pieces) assert.ok(xml.includes(piece), 'kept: ' + piece.slice(0, 160) + '\nin ' + xml.slice(0, 3000)) }
const count = (xml, piece) => xml.split(piece).length - 1
/** One named part of the fixture, opened, edited and saved. */
async function edited(names, change, options = {}) {
  const bytes = await richDocx({ body: [].concat(names).map((name) => BODY[name] ?? name).join('') + paragraph(run('Next paragraph.')), ...options })
  const opened = await open(bytes)
  await change(opened.doc, opened)
  const saved = await save(opened)
  return { ...saved, xml: await documentXml(saved.bytes), opened, original: bytes }
}

test('an edit leaves every other paragraph and part of the file as it was', async () => {
  const bytes = await richDocx()
  const opened = await open(bytes)
  type(opened.doc, 'The end of the agreement.', ' Signed.')
  const saved = await save(opened)
  assert.equal(saved.replaced, 0)
  const [before, after] = [await JSZip.loadAsync(bytes), await JSZip.loadAsync(saved.bytes)]
  const xml = await documentXml(saved.bytes)
  // The paragraph with a comment is written again: comments get new numbers.
  for (const name of ORDER.filter((item) => item !== 'last' && item !== 'tracked')) assert.ok(xml.includes(BODY[name]), name + ' is unchanged')
  has(xml, 'The end of the agreement. Signed.', '<w:sectPrChange', '<w:commentRangeStart w:id="0"/>', '<w:commentReference w:id="0"/>')
  const untouched = Object.keys(before.files).filter((name) => !before.files[name].dir && !/^(?:\[Content_Types\]\.xml|word\/(?:document|comments)\.xml|word\/_rels\/document\.xml\.rels)$/.test(name))
  assert.ok(untouched.length > 25)
  for (const name of untouched) assert.deepEqual(await after.file(name)?.async('uint8array'), await before.file(name).async('uint8array'), name)
})

test('the editor sees the same document with and without the marks for its originals', async () => {
  const bytes = await richDocx()
  const [marked, plain] = [await open(bytes), await open(bytes, { keep: false })]
  assert.deepEqual(paragraphs(marked.doc).map((block) => [textOf(block), block.style]).map(([text, style]) => [text, { ...style, tocEntry: undefined }]), paragraphs(plain.doc).map((block) => [textOf(block), { ...block.style, tocEntry: undefined }]))
  assert.deepEqual(Object.values(marked.doc.sdts), Object.values(plain.doc.sdts))
  assert.equal(marked.doc.blocks.length, plain.doc.blocks.length)
})

test('fields around, before and behind an edit in their paragraph stay fields', async () => {
  const { xml, replaced } = await edited('intro', (doc) => { type(doc, 'This agreement', ' (the contract)'); type(doc, 'last words', ' really') })
  assert.equal(replaced, 0)
  has(xml, 'This agreement (the contract) is made between ', ' MERGEFIELD Client \\* MERGEFORMAT ', '«Client»', ' DATE \\@ "d MMMM yyyy" ', ' REF _RefTerms \\h ', ' PAGEREF _RefTerms \\h ', 'The last words really stay.',
    '<w:spacing w:beforeLines="50" w:before="120" w:after="160" w:line="259" w:lineRule="auto"/><w:ind w:firstLineChars="200" w:firstLine="440"/>', '<w:textboxTightWrap w:val="allLines"/><w:divId w:val="12345"/>',
    '<w:rFonts w:asciiTheme="majorHAnsi" w:hAnsiTheme="majorHAnsi"/><w:color w:val="C00000" w:themeColor="accent2" w:themeShade="BF"/><w:lang w:val="en-GB"/>', 'w14:paraId="3A000001"')
  assert.equal(count(xml, 'w:fldCharType="begin"'), 4)
})

test('text typed inside a field stays inside; a deleted field is gone with its code', async () => {
  const typed = await edited('intro', (doc) => type(doc, '«Cli', 'XX'))
  has(typed.xml, '«CliXXent»</w:t></w:r><w:r><w:fldChar w:fldCharType="end"/>')
  const gone = await edited('intro', (doc) => erase(doc, '«Client»'))
  assert.ok(!gone.xml.includes('MERGEFIELD'))
  assert.equal(count(gone.xml, 'w:fldCharType="begin"'), 3)
})

test('conditions, form fields, document properties and index entries survive an edit in their paragraph', async () => {
  const condition = await edited('condition', (doc) => type(doc, ', please read', ' and sign'))
  has(condition.xml, ' IF ', ' MERGEFIELD Gender ', ' = "F" "Madam" "Sir" ', ', please read and sign this letter.')
  const form = await edited('form', (doc) => type(doc, 'signed by', ' them'))
  has(form.xml, '<w:ffData><w:name w:val="Name"/>', '<w:maxLength w:val="30"/>', '<w:checkBox><w:sizeAuto/><w:default w:val="1"/></w:checkBox>', ' FORMCHECKBOX ', ' signed by them both.')
  const property = await edited('property', (doc) => type(doc, 'applies', ' here'))
  has(property.xml, '<w:fldSimple w:instr=" DOCPROPERTY Reference ">', ' XE "reference" ', ' applies here.')
})

test('controls keep what the editor does not know about them, also when they are used', async () => {
  const beside = await edited('controls', (doc) => type(doc, 'in full', ' today'))
  has(beside.xml, 'in full today.', '<w:placeholder><w:docPart w:val="P1"/></w:placeholder><w15:color w:val="FF0000"/>', '<w:date w:fullDate="2024-03-01T00:00:00Z">', '<w:storeMappedDataAs w:val="dateTime"/>', '<w14:checkedState w14:val="2612" w14:font="MS Gothic"/>', '<w:lock w:val="sdtLocked"/>', '<w:id w:val="100200305"/>')
  const used = await edited('controls', (doc) => {
    const box = Object.entries(doc.sdts).find(([, item]) => item.type === 'checkbox')
    box[1].checked = false
    for (const block of paragraphs(doc)) for (const run of block.runs) if (run.style.sdtPath?.includes(box[0])) run.text = '☐'
    erase(doc, 'losed'); type(doc, 'Status C', 'ancelled')
  })
  has(used.xml, '<w14:checked w14:val="0"/><w14:checkedState w14:val="2612" w14:font="MS Gothic"/>', '>☐</w:t>', '>Cancelled</w:t>', '<w:alias w:val="Status"/>')
})

test('a control tied to data loses the tie when its text changes, so that Word shows what was typed', async () => {
  const beside = await edited('cover', (doc) => type(doc, 'Next', ' new'))
  has(beside.xml, BODY.cover)
  const { xml } = await edited('cover', (doc) => type(doc, 'Service', ' and supply'))
  has(xml, '<w:alias w:val="Title"/><w:tag w:val="title"/><w:id w:val="100200300"/>', 'Service and supply agreement')
  assert.ok(!xml.includes('w:dataBinding'))
})

test('a table of contents stays one with its field, its control and its entries', async () => {
  const names = ['toc', 'scope', 'terms']
  const beside = await edited(names, (doc) => type(doc, 'Next', ' new'))
  has(beside.xml, BODY.toc)
  const { xml } = await edited(names, (doc) => type(doc, 'Contents', ' of this agreement'))
  has(xml, 'Contents of this agreement', '<w:docPartGallery w:val="Table of Contents"/>', ' TOC \\o "1-3" \\h \\z \\u ', ' PAGEREF _Toc1 \\h ', ' PAGEREF _Toc2 \\h ')
  const heading = await edited(names, (doc) => { const block = doc.blocks.filter((item) => item.kind === 'paragraph' && textOf(item) === 'Scope').at(-1); block.runs[0].text = 'Scope of work' })
  has(heading.xml, '<w:bookmarkStart w:id="1" w:name="_Toc1"/>', 'Scope of work', BODY.toc)
})

test('a table of contents that loses its first or its last line is still one', async () => {
  for (const place of [0, 1, 2]) {
    const { xml } = await edited(['toc', 'scope', 'terms'], (doc) => { const at = doc.blocks.findIndex((block) => textOf(block) === ['Scope', 'Terms', ''][place]); doc.blocks.splice(at, 1) })
    assert.equal(count(xml, ' TOC \\o "1-3" '), 1)
    assert.equal(count(xml, ' PAGEREF '), place < 2 ? 1 : 2)
    assert.match(xml, /<w:fldChar w:fldCharType="end"\/><\/w:r><\/w:p><\/w:sdtContent>/)
  }
})

test('charts, SmartArt and embedded objects stay where they are in the text', async () => {
  const chart = await edited('chartInText', (doc) => { type(doc, 'Sales grew', ' fast'); type(doc, 'figures', ' of 2024') })
  assert.match(chart.xml, /Sales grew fast, see <\/w:t>(?:<\/w:r><w:r>)?<w:drawing>.*<c:chart [^>]*r:id="rIdChart2"\/>.*<\/w:drawing>(?:<\/w:r><w:r>)?<w:t xml:space="preserve"> for the figures of 2024\./)
  const ole = await edited('ole', (doc) => type(doc, 'is embedded', ' here'))
  has(ole.xml, '<o:OLEObject Type="Embed" ProgID="Excel.Sheet.12"', ' is embedded here.')
  const alone = await edited(['chartAlone', 'smartArt'], (doc) => { doc.blocks[0].runs = [{ ...doc.blocks[0].runs[0], text: 'Now with words' }] })
  has(alone.xml, 'Now with words', 'r:id="rIdChart"', '<dgm:relIds ', '<w:jc w:val="center"/>')
  for (const name of ['word/charts/chart1.xml', 'word/charts/_rels/chart1.xml.rels', 'word/embeddings/sheet1.xlsx', 'word/diagrams/data1.xml', 'word/embeddings/sheet3.xlsx']) assert.equal(Boolean(await part(alone.bytes, name)), name !== 'word/embeddings/sheet3.xlsx', name)
})

test('a deleted paragraph takes its chart along, with the parts of it', async () => {
  const { xml, bytes } = await edited(['chartAlone', 'chartInText'], (doc) => doc.blocks.shift())
  assert.ok(!xml.includes('r:id="rIdChart"'))
  has(xml, 'r:id="rIdChart2"')
  assert.equal(await part(bytes, 'word/charts/chart1.xml'), undefined)
  assert.equal(await part(bytes, 'word/embeddings/sheet1.xlsx'), undefined)
  assert.ok(await part(bytes, 'word/charts/chart2.xml'))
})

test('pictures keep their effects and take a new size', async () => {
  const { xml, replaced } = await edited('logo', (doc) => { const picture = doc.blocks.find((block) => block.kind === 'image'); picture.widthPx = 160; picture.heightPx = 96 })
  assert.equal(replaced, 0)
  has(xml, '<wp:extent cx="1524000" cy="914400"/>', '<a:ext cx="1524000" cy="914400"/>', '<a:outerShdw blurRad="50800" dist="38100">', 'r:embed="rIdImage"', '<a:picLocks noChangeAspect="1"/>')
  const gone = await edited('logo', (doc) => { doc.blocks = doc.blocks.filter((block) => block.kind !== 'image') })
  assert.ok(!gone.xml.includes('<w:drawing>'))
  assert.equal(await part(gone.bytes, 'word/media/image1.png'), undefined, 'a deleted picture is not in the file')
})

test('a text box keeps its look and its fields when its text changes', async () => {
  const { xml, replaced } = await edited('textBox', (doc) => type(doc, 'Box text', ' new'))
  assert.equal(replaced, 0)
  assert.equal(count(xml, 'Box text new '), 2, 'in both forms of the box')
  assert.equal(count(xml, ' REF _RefTerms \\h '), 2)
  has(xml, '<a:lumMod val="20000"/>', 'fillcolor="#dbe5f1"', '<wp:wrapSquare wrapText="bothSides"/>')
})

test('tracked changes of paragraphs and tables stay, and accepting text next to them works', async () => {
  const { xml } = await edited(['formatChange', 'table'], (doc) => { type(doc, 'Centred', ' today'); type(doc, 'Service', ' fee') })
  has(xml, 'Centred today by', '<w:pPrChange w:id="50"', '<w:pPr><w:jc w:val="left"/></w:pPr></w:pPrChange>', '<w:tblPrChange w:id="54"', '<w:tcPrChange w:id="53"')
  const aligned = await edited('formatChange', (doc) => { doc.blocks[0].style.align = 'right' })
  has(aligned.xml, '<w:jc w:val="right"/><w:pPrChange')
})

test('tables keep what the editor does not show when text, rows and columns change', async () => {
  const text = await edited('table', (doc) => type(doc, 'Service ', 'fee '))
  has(text.xml, 'Service fee ', ' MERGEFIELD Service ', '<w:tl2br ', '<w:shd w:val="pct15" w:color="auto" w:fill="F2F2F2" w:themeFill="background1" w:themeFillShade="F2"/>', '<w:tblpPr ', '<w:tblCellSpacing w:w="15" w:type="dxa"/>', '<w:cnfStyle w:val="100000000000"/>', ' =SUM(ABOVE) ', '<w:tblLook w:val="04A0"')
  const rows = await edited('table', (doc) => {
    const grid = doc.blocks.find((block) => block.kind === 'table')
    const added = structuredClone(grid.rows[1])
    added.cells.forEach((cell, index) => { cell.id = 'cell-' + index; cell.blocks.forEach((block, at) => { block.id = 'added-' + index + '-' + at; block.runs = [{ ...block.runs[0], text: 'New ' + index }] }) })
    grid.rows.splice(2, 0, added)
    grid.rows.shift()
  })
  assert.equal(count(rows.xml, '<w:tr>'), 3)
  assert.match(rows.xml, /Service .*New 0.*New 1.*Total/)
  assert.ok(!rows.xml.includes('>Item<'))
  has(rows.xml, '<w:tblpPr ', ' MERGEFIELD Service ', ' =SUM(ABOVE) ')
  const columns = await edited('table', (doc) => {
    const grid = doc.blocks.find((block) => block.kind === 'table')
    grid.rows.forEach((line) => line.cells.splice(1, 1))
    grid.colFractions = [1]
  })
  has(columns.xml, '<w:tblGrid><w:gridCol w:w="9000"/></w:tblGrid>', '<w:tcW w:w="9000" w:type="dxa"/>', ' MERGEFIELD Service ')
  assert.ok(!columns.xml.includes('SUM(ABOVE)'))
})

test('sections keep their own headers, page numbers and columns', async () => {
  const { xml, bytes } = await edited(['sectionEnd', 'columns', 'last'], (doc) => type(doc, 'End of the', ' very'))
  has(xml, 'End of the very first part.', '<w:headerReference w:type="default" r:id="rIdHeader1"/><w:headerReference w:type="first" r:id="rIdHeader2"/>', '<w:footnotePr><w:numFmt w:val="lowerRoman"/></w:footnotePr>', '<w:pgNumType w:fmt="lowerRoman" w:start="1"/>', '<w:titlePg/>', '<w:cols w:num="2" w:space="720" w:sep="1"/>', '<w:br w:type="column"/>')
  has(await part(bytes, 'word/header1.xml'), 'Part one')
  const merged = await edited(['sectionEnd', 'columns', 'last'], (doc) => doc.blocks.splice(doc.blocks.indexOf(find(doc, 'End of the first')), 1))
  assert.match(merged.xml, /<w:sectPr><w:headerReference w:type="default" r:id="rIdHeader1"\/><w:headerReference w:type="first" r:id="rIdHeader2"\/><w:footerReference w:type="default" r:id="rIdFooter1"\/>/, 'the next section keeps the headers it had')
})

test('headers and footers keep their fields and controls when they are edited', async () => {
  const { bytes } = await edited(['sectionEnd', 'last'], (doc) => { type(doc, 'Part two', ' (final)'); type(doc, 'Page ', 'no. ') })
  const footer = await part(bytes, 'word/footer1.xml')
  has(footer, 'Page no. ', ' PAGE \\* MERGEFORMAT ', ' NUMPAGES ', '<w:ptab w:relativeTo="margin" w:alignment="right" w:leader="none"/>', ' STYLEREF "heading 1" ')
  has(await part(bytes, 'word/header3.xml'), 'Part two (final)', '<w:alias w:val="Version"/>')
  has(await part(bytes, 'word/header1.xml'), 'Part one')
})

test('notes keep their number, fields and style; a new note gets a number of its own', async () => {
  const { bytes, xml } = await edited(['terms', 'notes'], (doc) => {
    type(doc, 'for the definitions', ' above')
    const block = find(doc, 'A claim')
    const style = block.runs[0].style
    block.runs.push({ text: '3', style: { ...style, footnoteRef: 'fn_x-9' } })
    doc.footnotes['fn_x-9'] = [{ kind: 'paragraph', id: 'new-note', revision: 0, runs: [{ text: 'A new note.', style }], style: block.style }]
  })
  const notes = await part(bytes, 'word/footnotes.xml')
  has(notes, 'for the definitions above.', ' REF _RefTerms \\h ', '<w:pStyle w:val="FootnoteText"/>', '<w:rStyle w:val="FootnoteReference"/>', 'Second note.', 'A new note.')
  assert.equal(count(notes, '<w:footnoteRef/>'), 3)
  has(xml, '<w:footnoteReference w:id="3"/>', '<w:footnoteReference w:id="1"/>')
  const removed = await edited(['terms', 'notes'], (doc) => { const block = find(doc, 'A claim'); block.runs = block.runs.filter((item) => item.style.footnoteRef !== 'fn2'); delete doc.footnotes.fn2 })
  assert.ok(!(await part(removed.bytes, 'word/footnotes.xml')).includes('Second note.'))
})

test('drop caps, optional hyphens and text effects stay around an edit', async () => {
  const { xml } = await edited('frame', (doc) => type(doc, 'glow', 'ing'))
  has(xml, '<w:framePr w:dropCap="drop"', '<w:softHyphen/>', '<w14:glow w14:rad="63500">', '<w14:ligatures w14:val="standard"/>', '>glowing</w:t>')
})

test('styles, lists and settings change only where the user changed them', async () => {
  const { bytes, xml } = await edited(['scope', 'list'], (doc) => {
    const heading = doc.stylesheet.styles.find((style) => style.id === 'Heading1')
    heading.char = { ...heading.char, color: '#123456' }
    const list = doc.lists['7']
    list.levels = [{ ...list.levels[0], indentLeftPx: 96 }, ...list.levels.slice(1)]
    doc.lists.fresh = structuredClone(doc.lists['2'])
    find(doc, 'Second point').style.list = { listId: 'fresh', level: 0 }
    doc.defaultTabStopPx = 96
  })
  const styles = await part(bytes, 'word/styles.xml')
  has(styles, '<w:docDefaults>', '<w:latentStyles ', '<w:next w:val="Normal"/><w:link w:val="Heading1Char"/>', '<w:color w:val="123456"/>', '<w:numPr><w:numId w:val="2"/></w:numPr>', '<w:autoRedefine/>')
  const numbering = await part(bytes, 'word/numbering.xml')
  has(numbering, '<w:nsid w:val="1A2B3C4D"/>', '<w:suff w:val="space"/>', '<w:isLgl/>', '<w:startOverride w:val="5"/>', 'w:left="1440"', '<w:num w:numId="10">')
  has(xml, '<w:numPr><w:ilvl w:val="0"/><w:numId w:val="7"/></w:numPr><w:contextualSpacing/>', '<w:numId w:val="10"/>')
  const settings = await part(bytes, 'word/settings.xml')
  has(settings, '<w:defaultTabStop w:val="1440"/>', '<w:docVar w:name="client" w:val="Northwind"/>', '<w:rsidRoot w:val="00A11111"/>', '<w:themeFontLang w:val="en-US"/>', '<w:attachedTemplate r:id="rIdTemplate"/>', '<w:trackRevisions/>', '<w:compatSetting w:name="compatibilityMode"')
})

test('a divided and a joined paragraph keep what was in them, once', async () => {
  const split = await edited('intro', (doc) => {
    const block = doc.blocks[0]
    const at = block.runs.findIndex((item) => item.text.includes('It is described'))
    const tail = { ...structuredClone(block), id: 'tail', runs: block.runs.splice(at) }
    delete tail.paraId
    doc.blocks.splice(1, 0, tail)
  })
  assert.equal(count(split.xml, '<w:p>') + count(split.xml, '<w:p '), 3)
  for (const code of [' MERGEFIELD ', ' DATE ', ' REF _RefTerms', ' PAGEREF _RefTerms']) assert.equal(count(split.xml, code), 1, code)
  assert.equal(count(split.xml, '<w:textboxTightWrap'), 2, 'both parts look like the paragraph did')
  assert.equal(count(split.xml, 'w14:paraId="3A000001"'), 1)
  const joined = await edited(['intro', 'chartInText'], (doc) => { doc.blocks[0].runs.push(...doc.blocks[1].runs); doc.blocks.splice(1, 1) })
  assert.equal(count(joined.xml, '<w:p>') + count(joined.xml, '<w:p '), 2)
  has(joined.xml, 'r:id="rIdChart2"', ' PAGEREF _RefTerms')
})

test('macros and signatures never get into an edited file', async () => {
  const { bytes } = await edited('last', (doc) => type(doc, 'The end', ' really'), {
    parts: { 'word/vbaProject.bin': Buffer.from('macros'), '_xmlsignatures/origin.sigs': Buffer.from('') , '_rels/.rels': '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/><Relationship Id="rId9" Type="http://schemas.openxmlformats.org/package/2006/relationships/digital-signature/origin" Target="_xmlsignatures/origin.sigs"/></Relationships>' },
    types: '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Default Extension="sigs" ContentType="application/vnd.openxmlformats-package.digital-signature-origin"/>',
    rels: ['<Relationship Id="rIdMacros" Type="http://schemas.microsoft.com/office/2006/relationships/vbaProject" Target="vbaProject.bin"/>'],
  })
  const names = Object.keys((await JSZip.loadAsync(bytes)).files)
  assert.deepEqual(names.filter((name) => /vba|signature/i.test(name)), [])

  // Parts that nothing links to, as some programs leave them.
  const loose = await edited('last', (doc) => type(doc, 'The end', ' really'), {
    parts: { 'word/vbaProject.bin': Buffer.from('macros'), 'word/vbaData.xml': '<x/>', '_xmlsignatures/sig1.xml': '<x/>', 'word/other.bin': Buffer.from('macros') },
    types: '<Default Extension="bin" ContentType="application/vnd.ms-office.vbaProject"/><Override PartName="/word/other.bin" ContentType="application/vnd.ms-office.vbaProjectSignature"/>',
  })
  const zip = await JSZip.loadAsync(loose.bytes)
  assert.deepEqual(Object.keys(zip.files).filter((name) => /vba|signature|other/i.test(name)), [])
  assert.doesNotMatch(await zip.file('[Content_Types].xml').async('string'), /other\.bin|macroEnabled/)
})

test('comments and tracked changes made here go into the original paragraph', async () => {
  const author = { id: 'me', firstName: 'Me', lastName: 'Reviewer' }
  const { xml, bytes } = await edited(['intro', 'tracked', 'chartInText'], (doc, { review }) => {
    const [intro, tracked, chart] = doc.blocks
    const at = (block, words) => { const from = textOf(block).indexOf(words); assert.ok(from >= 0); return { start: { blockId: block.id, offset: from }, end: { blockId: block.id, offset: from + words.length } } }
    review.threads.push({ id: 'new', anchor: at(intro, '1 March 2024'), status: 'open', comments: [{ id: 'c', author, body: [{ text: 'Which date?', style: {} }], createdAt: 1735787045000 }] })
    review.suggestions.push({ id: 's1', author, createdAt: 1735787045000, kind: 'delete', anchor: at(intro, ' is made') })
    type(doc, 'Sales grew', ' fast')
    review.suggestions.push({ id: 's2', author, createdAt: 1735787045000, kind: 'insert', anchor: at(chart, ' fast') })
    // "30" for "45" is accepted.
    review.suggestions = review.suggestions.filter((item) => item.anchor.start.blockId !== tracked.id)
    erase(doc, '30')
    const [thread] = review.threads
    thread.anchor.start.offset -= 2
    thread.anchor.end.offset -= 2
  })
  has(xml, '<w:delText xml:space="preserve"> is made</w:delText>', ' MERGEFIELD Client ', ' DATE ', 'r:id="rIdChart2"', '>Payment is due in 45 days, </w:t>')
  assert.match(xml, /<w:ins [^>]*w:author="Me Reviewer"[^>]*><w:r><w:t xml:space="preserve"> fast<\/w:t><\/w:r><\/w:ins>/)
  assert.match(xml, /<w:commentRangeStart w:id="\d+"\/>.*1 March 2024.*<w:commentRangeEnd w:id="\d+"\/>/)
  const comments = await part(bytes, 'word/comments.xml')
  has(comments, 'Which date?', 'Net or gross?')
  assert.equal((await open(bytes)).review.threads.length, 2)
  const without = await edited(['tracked'], (_doc, { review }) => { review.threads = [] })
  assert.doesNotMatch(without.xml, /w:comment/)
  assert.equal(await part(without.bytes, 'word/comments.xml'), undefined)
  has(without.xml, '<w:del w:id=', '<w:ins w:id=')
})

test('new pictures, links and copies get parts and relationships of their own', async () => {
  const png = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAYAAAAfFcSJAAAADUlEQVR42mNk+M9QDwADhgGAWjR9awAAAABJRU5ErkJggg==', 'base64')
  const bytes = await richDocx({ body: BODY.logo + BODY.intro + paragraph(run('Next paragraph.')) })
  const opened = await open(bytes)
  const image = opened.doc.blocks.find((block) => block.kind === 'image')
  opened.doc.blocks.push({ ...structuredClone(image), id: 'fresh', src: 'blob:new' }, { ...structuredClone(image), id: 'copy' })
  const next = find(opened.doc, 'Next')
  next.runs = [{ ...next.runs[0], text: 'Next ' }, { text: 'site', style: { ...next.runs[0].style, link: 'https://example.com/a?b=1&c=2' } }]
  opened.doc.blocks.push({ ...structuredClone(next), id: 'end', runs: [{ ...next.runs[0], text: 'End.' }] })
  const saved = await save(opened, { 'blob:new': png })
  const xml = await documentXml(saved.bytes)
  assert.equal(count(xml, '<w:drawing>'), 3)
  has(xml, '<a:outerShdw blurRad="50800" dist="38100">', '>Next </w:t>')
  const links = await part(saved.bytes, 'word/_rels/document.xml.rels')
  has(links, 'Target="https://example.com/a?b=1&amp;c=2" TargetMode="External"')
  const again = await open(saved.bytes)
  assert.deepEqual(again.doc.blocks.filter((block) => block.kind === 'image').map((block) => [Math.round(block.widthPx), Math.round(block.heightPx)]), Array(3).fill([Math.round(image.widthPx), Math.round(image.heightPx)]))
  assert.equal(again.media.length, 2)
})

test('page setup changes the sections that looked the same, and keeps the rest of them', async () => {
  const { xml } = await edited(['sectionEnd', 'columns', 'last'], (doc) => { doc.section.pageWidthPx = 1056; doc.section.pageHeightPx = 816; doc.section.marginPx = { ...doc.section.marginPx, left: 48 } })
  assert.equal(count(xml.replace(/<w:sectPrChange.*?<\/w:sectPrChange>/g, ''), 'w:w="15840"'), 3)
  has(xml, '<w:pgNumType w:fmt="lowerRoman" w:start="1"/>', '<w:cols w:num="2" w:space="720" w:sep="1"/>', '<w:docGrid w:linePitch="360"/>', 'w:left="720"')
})

test('a style given to a paragraph is written as the style, not as its look', async () => {
  const { xml } = await edited(['scope', 'intro'], (doc) => {
    const [heading, , next] = doc.blocks
    next.style = structuredClone(heading.style)
    next.runs = next.runs.map((item) => ({ ...item, style: structuredClone(heading.runs[0].style) }))
  })
  assert.match(xml, /<w:p><w:pPr><w:pStyle w:val="Heading1"\/><\/w:pPr><w:r><w:t xml:space="preserve">Next paragraph\.<\/w:t><\/w:r><\/w:p>/)
})

test('tracked formatting survives an edit in its paragraph, and pieces of its text get numbers of their own', async () => {
  const change = '<w:rPrChange w:id="700" w:author="Kim" w:date="2024-01-02T03:04:05Z"><w:rPr><w:i/><w:lang w:val="en-GB"/></w:rPr></w:rPrChange>'
  const { xml, opened } = await edited('<w:p><w:r><w:rPr><w:b/>' + change + '</w:rPr><w:t>Set in bold since then</w:t></w:r></w:p>', (doc) => type(doc, 'Set in', ' very'))
  assert.equal(opened.review.suggestions?.length ?? Object.keys(opened.review.suggestions ?? {}).length, 1)
  has(xml, 'very', '<w:rPrChange ', '<w:i/>')
  const ids = [...xml.matchAll(/<w:rPrChange w:id="(\d+)"/g)].map((match) => match[1])
  assert.equal(new Set(ids).size, ids.length)
})

test('a plain document without the parts others have gets what an edit needs', async () => {
  const zip = new JSZip()
  zip.file('[Content_Types].xml', '<?xml version="1.0"?><Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>')
  zip.file('_rels/.rels', '<?xml version="1.0"?><Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>')
  zip.file('word/document.xml', '<?xml version="1.0"?><w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body><w:p><w:r><w:t>One</w:t></w:r></w:p><w:p><w:r><w:t>Two</w:t></w:r></w:p></w:body></w:document>')
  const opened = await open(await zip.generateAsync({ type: 'uint8array' }))
  const [first, second] = opened.doc.blocks
  type(opened.doc, 'One', ' more')
  const band = structuredClone(second)
  opened.doc.section.header = [{ ...band, id: 'band', runs: [{ ...band.runs[0], text: 'Page {page}' }] }]
  opened.doc.lists = { made: { id: 'made', levels: Array.from({ length: 9 }, (_item, level) => ({ format: 'decimal', text: '%' + (level + 1) + '.', start: 1, indentLeftPx: 48 * (level + 1), hangingPx: 24 })) } }
  second.style = { ...second.style, list: { listId: 'made', level: 0 } }
  opened.review.threads.push({ id: 't', anchor: { start: { blockId: first.id, offset: 0 }, end: { blockId: first.id, offset: 3 } }, status: 'open', comments: [{ id: 'c', author: { id: 'me', firstName: 'Me', lastName: '' }, body: [{ text: 'Hm', style: {} }], createdAt: 1735787045000 }] })
  const saved = await save(opened)
  const again = await open(saved.bytes)
  assert.deepEqual(paragraphs(again.doc).map(textOf).filter(Boolean), ['One more', 'Two', 'Page {page}'])
  assert.ok(find(again.doc, 'Two').style.list)
  assert.equal(again.review.threads.length, 1)
})

test('many random edits give a sound file with the text of the editor', { timeout: 120000 }, async () => {
  let seed = 7
  const random = (limit) => { seed = (seed * 1103515245 + 12345) & 0x7fffffff; return Math.floor(seed / 0x7fffffff * limit) }
  for (let turn = 0; turn < 40; turn += 1) {
    const names = ORDER.filter(() => random(3) === 0)
    const opened = await open(await richDocx({ body: names.map((name) => BODY[name]).join('') + paragraph(run('Last one.')) }))
    const { blocks } = opened.doc
    for (let step = 0; step < 4; step += 1) {
      const at = random(blocks.length)
      const block = blocks[at]
      const action = random(5)
      if (block.kind !== 'paragraph') continue
      if (action === 0) { const item = block.runs[random(block.runs.length)]; if (!item.style.footnoteRef && !item.style.sdtPath) item.text += 'new ' + step }
      else if (action === 1 && at < blocks.length - 1) blocks.splice(at, 1)
      else if (action === 2) block.style = { ...block.style, align: 'right' }
      else if (action === 3) { const copy = structuredClone(block); copy.id = 'made-' + step; copy.runs = [{ text: 'Made ' + step, style: { ...find(opened.doc, 'Last').runs[0]?.style } }]; delete copy.style.tocEntry; delete copy.style.pageBreakBefore; blocks.splice(at + 1, 0, copy) }
      else if (blocks[at + 1]?.kind === 'paragraph' && !block.style.tocEntry && !blocks[at + 1].style.tocEntry && at + 1 < blocks.length - 1) { block.runs.push(...blocks[at + 1].runs); blocks.splice(at + 1, 1) }
    }
    const saved = await save(opened)
    const words = (doc) => paragraphs({ ...doc, section: {}, footnotes: {}, endnotes: {} }).map(textOf).join('').replace(/\s/g, '')
    assert.equal(words((await open(saved.bytes, { keep: false })).doc), words(opened.doc), 'turn ' + turn + ': ' + names)
  }
})
