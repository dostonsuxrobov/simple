'use strict'

// Mail merge: the window. The work is in merge-main.cjs and merge-worker.cjs.
{
  const dialog = document.createElement('dialog')
  dialog.id = 'merge-dialog'
  dialog.className = 'tool-dialog'
  dialog.setAttribute('aria-labelledby', 'merge-title')
  // Fixed text only; everything that comes from a file is set with textContent below.
  dialog.innerHTML = `
    <div class="combine-header"><div><h2 id="merge-title">Mail merge</h2><p>Fill a Word document or a PDF form with each row of a spreadsheet.</p></div><button id="merge-close" class="text-button tool-close" aria-label="Close mail merge">×</button></div>
    <div class="merge-body">
    <div class="tool-options">
      <label for="merge-template">Template</label>
      <div class="tool-inline"><span id="merge-template-name" class="tool-path"></span><button id="merge-template" class="secondary">Choose…</button></div>
      <label for="merge-data">Data</label>
      <div class="tool-inline"><span id="merge-data-name" class="tool-path"></span><select id="merge-sheet" aria-label="Sheet" hidden></select><button id="merge-data" class="secondary">Choose…</button></div>
    </div>
    <p id="merge-empty" class="tool-empty"></p>
    <div id="merge-work" hidden>
      <div class="merge-head">
        <strong>Fields</strong>
        <div class="tool-inline" role="group" aria-label="Record to look at">
          <button id="merge-previous" class="text-button" aria-label="Previous record" title="Previous record">‹</button>
          <input id="merge-record" inputmode="numeric" autocomplete="off" aria-label="Record number"><span id="merge-of"></span>
          <button id="merge-next" class="text-button" aria-label="Next record" title="Next record">›</button>
          <button id="merge-preview" class="text-button" title="Make this record's document and open it in Simple">Open this one</button>
        </div>
      </div>
      <ol id="merge-fields" class="tool-list" aria-label="Fields of the template"></ol>
      <p id="merge-missing" class="combine-hint" role="status"></p>
      <div class="tool-options">
        <label for="merge-output">Make</label>
        <div class="tool-inline"><select id="merge-output"><option value="word">A Word file for each record</option><option value="pdf">A PDF for each record</option><option value="one">One PDF with all records</option></select>
        <input id="merge-records" autocomplete="off" placeholder="All records, or 1-20, 25" aria-label="Records: leave empty for all, or a range such as 1-20, 25"></div>
        <label id="merge-pattern-label" for="merge-pattern">File name</label>
        <input id="merge-pattern" autocomplete="off" spellcheck="false" aria-describedby="merge-hint">
      </div>
      <p id="merge-hint" class="combine-hint"></p>
    </div>
    </div>
    <progress id="merge-progress" hidden aria-label="Progress"></progress>
    <p id="merge-message" class="tool-message" role="status" aria-live="polite"></p>
    <ul id="merge-problems" class="merge-problems" hidden></ul>
    <div class="combine-footer"><button id="merge-open" class="secondary" hidden>Open folder</button><span id="merge-count" class="tool-count"></span><button id="merge-stop" class="secondary" hidden>Stop</button><button id="merge-run" class="primary" disabled>Merge…</button></div>`
  document.body.append(dialog)

  const call = async (action, payload) => {
    const result = await window.simpleLauncher.tool('merge', action, payload)
    if (!result.ok) throw Object.assign(new Error(result.message), { code: result.code })
    return result
  }
  const many = (count, word) => `${count.toLocaleString()} ${word}${count === 1 ? '' : 's'}`
  const empty = { template: null, data: null, matches: {}, pattern: '' }
  let state = empty
  /** field key → column index; -1 leaves it empty */
  let matches = {}
  /** Fields the user has decided on, so they are not called missing. */
  let decided = new Set()
  let record = 0
  let ownPattern = false
  let busy = false
  let running = false
  let asked = 0

  const message = (text, kind = 'ok', problems = []) => {
    $('#merge-message').textContent = text
    $('#merge-message').dataset.kind = kind
    $('#merge-problems').hidden = !problems.length
    $('#merge-problems').replaceChildren(...problems.map((problem) => { const item = document.createElement('li'); item.textContent = problem; return item }))
  }
  const complete = () => Boolean(state.template && state.data?.count)
  const settings = () => ({ matches, pattern: $('#merge-pattern').value, output: $('#merge-output').value, records: $('#merge-records').value })

  function render() {
    const { template, data } = state
    const locked = busy || running
    for (const [id, item, none] of [['#merge-template-name', template, 'A Word document (.docx) or a PDF form'], ['#merge-data-name', data, 'An Excel, OpenDocument, CSV or TSV file']]) {
      $(id).textContent = item ? item.name : none
      $(id).title = item ? item.name : ''
      $(id).classList.toggle('merge-none', !item)
    }
    const sheet = $('#merge-sheet')
    sheet.hidden = !(data?.sheets.length > 1)
    sheet.replaceChildren(...(data?.sheets || []).map(({ index, name }) => new Option(name, index, false, index === data.sheet)))
    const ready = complete()
    $('#merge-work').hidden = !ready || !template.fields.length
    $('#merge-empty').hidden = ready && template.fields.length > 0
    $('#merge-empty').textContent = busy ? 'Reading…'
      : template && !template.fields.length ? 'This document has no fields. Type names in double braces where the data should go, such as {{Name}}, save it and choose it again.'
        : data && !data.count ? 'This sheet has no records. The first row holds the column names, and each row below it is one record.'
          : template ? 'Now choose the data: the first row holds the column names.'
            : data ? 'Now choose the template. In Word, mark the places with merge fields or type names in double braces, such as {{Name}}.'
              : 'Choose a template and the data, or drop both files here.'
    const word = $('#merge-output').querySelector('[value="word"]')
    word.hidden = word.disabled = template?.kind === 'pdf'
    if (word.disabled && $('#merge-output').value === 'word') $('#merge-output').value = 'pdf'
    const one = $('#merge-output').value === 'one'
    $('#merge-pattern-label').hidden = $('#merge-pattern').hidden = one
    for (const element of dialog.querySelectorAll('button, select, input')) if (element.id !== 'merge-close' && element.id !== 'merge-stop') element.disabled = locked
    $('#merge-run').disabled = locked || !ready || !template.fields.length
    $('#merge-stop').hidden = $('#merge-progress').hidden = !running
    $('#merge-stop').disabled = false
    if (!running) $('#merge-count').textContent = data ? many(data.count, 'record') : ''
  }

  function renderFields() {
    const { template, data } = state
    if (!complete()) return
    // Fields without a column come first, so none is missed further down.
    const ordered = [...template.fields].sort((a, b) => (matches[a.key] < 0 ? 0 : 1) - (matches[b.key] < 0 ? 0 : 1))
    $('#merge-fields').replaceChildren(...ordered.map((field) => {
      const row = document.createElement('li')
      row.className = 'combine-row merge-row'
      row.dataset.key = field.key
      const name = document.createElement('div')
      name.className = 'combine-name'
      const strong = document.createElement('strong')
      strong.textContent = strong.title = field.name
      name.append(strong, document.createElement('small'))
      const select = document.createElement('select')
      select.setAttribute('aria-label', `Column for ${field.name}`)
      const none = new Option(template.kind === 'pdf' ? 'Leave as it is' : 'Leave empty', -1)
      select.append(none, ...data.columns.map((column, index) => new Option(column, index)))
      select.value = String(matches[field.key] ?? -1)
      select.addEventListener('change', () => {
        matches[field.key] = Number(select.value)
        decided.add(field.key)
        renderMissing()
        void showRecord()
      })
      const value = document.createElement('span')
      value.className = 'merge-value'
      row.append(name, select, value)
      return row
    }))
    renderMissing()
  }

  function renderMissing() {
    let count = 0
    for (const row of $('#merge-fields').children) {
      const missing = matches[row.dataset.key] < 0 && !decided.has(row.dataset.key)
      if (missing) count += 1
      row.classList.toggle('merge-unmatched', missing)
      row.querySelector('small').textContent = missing ? 'No column has this name' : ''
    }
    $('#merge-missing').textContent = [
      count ? `${many(count, 'field')} ${count === 1 ? 'has' : 'have'} no column. Choose one, or leave ${count === 1 ? 'it' : 'them'} ${state.template.kind === 'pdf' ? 'as in the template' : 'empty'}.` : '',
      state.data.headerRow > 1 ? `The column names are taken from row ${state.data.headerRow}.` : '',
      ...state.template.notes,
    ].filter(Boolean).join(' ')
    $('#merge-missing').hidden = !$('#merge-missing').textContent
  }

  async function showRecord(index = record) {
    if (!complete()) return
    const request = asked += 1
    let shown
    try { shown = await call('record', { ...settings(), index }) } catch (error) { message(cleanMessage(error, 'Could not read this record.'), 'error'); return }
    if (request !== asked) return
    record = shown.index
    $('#merge-record').value = String(record + 1)
    $('#merge-of').textContent = `of ${shown.count.toLocaleString()}`
    $('#merge-record').title = `Row ${shown.row} of the sheet`
    if (!busy && !running) {
      $('#merge-previous').disabled = record === 0
      $('#merge-next').disabled = record === shown.count - 1
    }
    for (const row of $('#merge-fields').children) {
      const { text, misfit } = shown.values[row.dataset.key]
      const value = row.querySelector('.merge-value')
      value.textContent = misfit ? `${text} (not a choice)` : text
      value.title = text
      value.classList.toggle('merge-misfit', Boolean(misfit))
    }
    const output = $('#merge-output').value
    const own = state.template.kind === 'word' && output !== 'word' ? 'Simple lays out the PDF itself, so it can look different from Word. ' : ''
    const flat = state.template.kind === 'pdf' && output === 'one' ? 'The fields become plain text in the PDF. ' : ''
    $('#merge-hint').textContent = own + flat + (output === 'one' ? '' : shown.problem || `Use column names in braces, and {n} for the number. This record: ${shown.name}.${output === 'word' ? 'docx' : 'pdf'}`)
  }

  /** Reads a new template or new data and starts again with its fields. */
  async function read(action, payload) {
    if (busy || running) return false
    busy = true
    message('')
    $('#merge-open').hidden = true
    render()
    try {
      const result = await call(action, payload)
      if (result.canceled) return false
      const before = state
      state = { template: result.template, data: result.data }
      // A choice stays while the same column is there, also with a new version of the template or data.
      const kept = (key) => (decided.has(key) && before.data ? before.data.columns[matches[key]] : undefined)
      const next = {}
      const still = new Set()
      for (const { key } of result.template?.fields || []) {
        const column = result.data ? result.data.columns.indexOf(kept(key)) : -1
        next[key] = column >= 0 ? column : result.matches[key] ?? -1
        if (column >= 0) still.add(key)
      }
      matches = next
      decided = still
      record = 0
      if (!ownPattern) $('#merge-pattern').value = result.pattern
      return true
    } catch (error) {
      message(cleanMessage(error, 'Could not read this file.'), 'error')
      return false
    } finally {
      busy = false
      render()
      renderFields()
      void showRecord()
    }
  }

  $('#merge').hidden = false
  $('#merge').addEventListener('click', () => { render(); dialog.showModal(); $(state.template && !state.data ? '#merge-data' : '#merge-template').focus() })
  $('#merge-close').addEventListener('click', () => dialog.close())
  $('#merge-template').addEventListener('click', () => void read('template').then(() => $(state.data ? '#merge-template' : '#merge-data').focus()))
  $('#merge-data').addEventListener('click', () => void read('data').then(() => $('#merge-data').focus()))
  $('#merge-sheet').addEventListener('change', (event) => void read('data', { sheet: Number(event.target.value) }).then(() => $('#merge-sheet').focus()))
  $('#merge-output').addEventListener('change', () => { render(); void showRecord() })
  $('#merge-pattern').addEventListener('input', () => { ownPattern = $('#merge-pattern').value !== ''; void showRecord() })
  $('#merge-previous').addEventListener('click', () => void showRecord(record - 1).then(() => { if ($('#merge-previous').disabled) $('#merge-next').focus() }))
  $('#merge-next').addEventListener('click', () => void showRecord(record + 1).then(() => { if ($('#merge-next').disabled) $('#merge-previous').focus() }))
  $('#merge-record').addEventListener('change', () => void showRecord((Number.parseInt($('#merge-record').value, 10) || record + 1) - 1))
  dialog.addEventListener('dragover', (event) => event.preventDefault())
  dialog.addEventListener('drop', async (event) => {
    event.preventDefault()
    const paths = Array.from(event.dataTransfer.files, (file) => window.simpleLauncher.pathForFile(file)).filter(Boolean)
    const template = paths.find((path) => /\.(docx|pdf)$/i.test(path))
    const data = paths.find((path) => /\.(xlsx|xlsm|xls|ods|csv|tsv)$/i.test(path))
    if (!template && !data) { if (paths.length) message('Drop a .docx or .pdf template, and an Excel, OpenDocument, CSV or TSV file.', 'error'); return }
    if (template && !(await read('template', { path: template }))) return
    if (data) await read('data', { path: data })
  })

  $('#merge-preview').addEventListener('click', async () => {
    if (busy || running) return
    busy = true
    render()
    message('Making this document…')
    try {
      const { notes } = await call('preview', { ...settings(), index: record })
      message('Opened in Simple. It is only a preview and goes when Simple is closed.', 'ok', notes)
    } catch (error) { message(cleanMessage(error, 'Could not make this document.'), 'error') }
    busy = false
    render()
    void showRecord()
    $('#merge-preview').focus()
  })

  window.simpleLauncher.onToolProgress('merge', ({ done, total, label }) => {
    if (!running) return
    $('#merge-progress').max = total
    $('#merge-progress').value = done
    $('#merge-count').textContent = done < total ? `${done + 1} of ${total}: ${label}` : `${label}…`
  })

  /** What a finished merge says: how many, and what went wrong. */
  function report(result) {
    const files = result.output === 'one' ? many(result.pages || 0, 'page') : many(result.saved, 'file')
    const parts = []
    if (result.stopped) parts.push(result.saved && result.output !== 'one' ? `Stopped. ${files} of ${result.total} made; they are in “${result.place}”.` : 'Stopped. Nothing was saved.')
    else if (result.halted) parts.push(`${result.halted} ${files} of ${result.total} made.`)
    else if (!result.saved) parts.push('No file could be made.')
    else if (result.output === 'one') parts.push(`Saved “${result.place}” with ${many(result.made, 'record')} on ${files}.`)
    else parts.push(`Made ${files} in “${result.place}”.`)
    if (result.failures) parts.push(`${many(result.failures, 'record')} could not be made:`)
    else if (result.warned) parts.push(`${many(result.warned, 'record')} need${result.warned === 1 ? 's' : ''} a look:`)
    const listed = [...result.failed, ...result.notes]
    const hidden = result.failures + result.warned - listed.length
    if (hidden > 0) listed.push(`And ${hidden.toLocaleString()} more.`)
    return { text: parts.join(' '), kind: result.halted || result.failures ? 'error' : 'ok', listed }
  }

  $('#merge-run').addEventListener('click', async () => {
    if (busy || running || !complete()) return
    running = true
    $('#merge-progress').removeAttribute('value')
    $('#merge-open').hidden = true
    $('#merge-count').textContent = ''
    message('')
    render()
    let outcome = null
    try {
      const result = await call('run', settings())
      if (!result.canceled) {
        outcome = report(result)
        $('#merge-open').hidden = !result.saved
        $('#merge-open').textContent = result.output === 'one' ? 'Open the PDF' : 'Open the folder'
      }
    } catch (error) { outcome = { text: cleanMessage(error, 'Could not merge these files.'), kind: 'error', listed: [] } }
    running = false
    render()
    if (outcome) {
      message(outcome.text, outcome.kind, outcome.listed)
      if (!dialog.open) showStatus(outcome.text, outcome.kind)
    }
    void showRecord()
    $($('#merge-open').hidden ? '#merge-run' : '#merge-open').focus()
  })
  $('#merge-stop').addEventListener('click', () => { $('#merge-stop').disabled = true; void window.simpleLauncher.tool('merge', 'stop') })
  $('#merge-open').addEventListener('click', () => void call('openResult').catch((error) => message(cleanMessage(error, 'Could not open it.'), 'error')))
}
