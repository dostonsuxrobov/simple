'use strict'

// "Change many files at once" on the start screen. The work is done by batch-main.cjs.

{
  const ACTIONS = {
    pdf: { label: 'Turn into PDF', button: 'Turn into PDF', hint: 'Word, Excel, OpenDocument, text and pictures become PDFs. Page breaks can differ from Word and Excel.' },
    pictures: { label: 'Turn into pictures', button: 'Make pictures', hint: 'Each page of a PDF becomes a picture. Pictures change their format and size; location and camera details are left out.' },
    smaller: { label: 'Make PDFs smaller', button: 'Make smaller', hint: 'Text stays sharp; pictures in the PDF get smaller. Signed PDFs are left out.' },
    text: { label: 'Take the text out of PDFs', button: 'Take out text', hint: 'One text file for each PDF. Scans have no text until Scan & OCR in PDF has added it.' },
    protect: { label: 'Add a password', button: 'Add password', hint: 'PDF, Word and Excel. A forgotten password cannot be recovered.' },
    unprotect: { label: 'Remove the password', button: 'Remove password', hint: 'Simple asks for each password it does not know yet.' },
    rename: { label: 'Rename', button: 'Rename', hint: 'Use {name} for the old name, {n} or {nnn} for a number and {date} for the day a file was changed.' },
  }
  const dialog = document.createElement('dialog')
  dialog.id = 'batch-dialog'
  dialog.className = 'tool-dialog'
  dialog.setAttribute('aria-labelledby', 'batch-title')
  dialog.innerHTML = `
    <div class="combine-header"><div><h2 id="batch-title">Change many files</h2><p>Do the same thing to a whole list of files.</p></div><button id="batch-close" class="text-button tool-close" aria-label="Close change many files">×</button></div>
    <div class="tool-options">
      <label for="batch-action">What to do</label><select id="batch-action"></select>
      <label for="batch-format" data-for="pictures">Format</label><div class="tool-inline" data-for="pictures"><select id="batch-format"><option value="jpeg">JPEG</option><option value="png">PNG</option><option value="webp">WebP</option></select><select id="batch-side" aria-label="Largest side"><option value="0">Full size</option><option value="3000">At most 3000 pixels</option><option value="2000">At most 2000 pixels</option><option value="1200">At most 1200 pixels</option><option value="600">At most 600 pixels</option></select></div>
      <label for="batch-dpi" data-for="smaller">Quality</label><select id="batch-dpi" data-for="smaller"><option value="220:82">High, for printing</option><option value="150:70" selected>Medium, for the screen</option><option value="96:55">Low, smallest file</option></select>
      <label for="batch-password" data-for="protect">Password</label><div class="tool-inline" data-for="protect"><input id="batch-password" type="password" autocomplete="new-password"><input id="batch-again" type="password" autocomplete="new-password" placeholder="Type it again" aria-label="Type the password again"></div>
      <label for="batch-pattern" data-for="rename">New name</label><div class="tool-inline" data-for="rename"><input id="batch-pattern" value="{name}" spellcheck="false" aria-describedby="batch-hint"><label>starts at <input id="batch-start" type="number" min="0" value="1" aria-label="First number"></label></div>
      <label for="batch-find" data-for="rename">Replace</label><div class="tool-inline" data-for="rename"><input id="batch-find" placeholder="this" spellcheck="false" aria-label="Replace this in the old name"><span>with</span><input id="batch-replace" placeholder="nothing" spellcheck="false" aria-label="With this"></div>
      <label for="batch-folder" data-for="new">Save in</label><div class="tool-inline" data-for="new"><span id="batch-path" class="tool-path">The folder of each file</span><button id="batch-folder" class="secondary">Choose…</button><button id="batch-beside" class="text-button" hidden>Reset</button></div>
    </div>
    <p id="batch-hint" class="combine-hint"></p>
    <ol id="batch-list" class="tool-list"></ol>
    <p id="batch-empty" class="tool-empty">Add files or a folder, or drop them here.</p>
    <progress id="batch-progress" aria-label="Progress" hidden></progress>
    <p id="batch-message" class="tool-message" role="status" aria-live="polite"></p>
    <div class="combine-footer"><button id="batch-add" class="secondary">Add files</button><button id="batch-add-folder" class="secondary">Add folder</button><span id="batch-count" class="tool-count"></span><button id="batch-extra" class="text-button" hidden></button><button id="batch-run" class="primary" disabled></button></div>`
  document.querySelector('#combine-dialog').after(dialog)

  const part = (name) => dialog.querySelector(`#batch-${name}`)
  const tool = async (action, payload) => {
    const result = await window.simpleLauncher.tool('batch', action, payload)
    if (!result.ok) throw Object.assign(new Error(result.message), { code: result.code })
    return result
  }
  for (const [value, { label }] of Object.entries(ACTIONS)) part('action').add(new Option(label, value))

  /** {path, name, size, can, state?, note?, next?, problem?} */
  let files = []
  let folder = null
  let working = false
  let extra = null

  const action = () => part('action').value
  const usable = () => files.filter((file) => file.can.includes(action()))
  const sizeOf = (bytes) => (bytes > 1024 * 1024 ? `${(bytes / 1024 / 1024).toFixed(1)} MB` : `${Math.ceil(bytes / 1024)} KB`)
  const plural = (count, word = 'file') => `${count} ${word}${count === 1 ? '' : 's'}`
  const message = (text, kind = 'ok') => { part('message').textContent = text; part('message').dataset.kind = kind }

  function rowOf(file, index) {
    const row = document.createElement('li')
    row.className = 'combine-row'
    const used = file.can.includes(action())
    row.classList.toggle('tool-unused', !used)
    const name = document.createElement('div')
    name.className = 'combine-name'
    const strong = document.createElement('strong')
    strong.textContent = file.name
    strong.title = file.path
    const detail = document.createElement('small')
    detail.textContent = !used ? 'Not used for this' : file.note || (action() === 'rename' ? file.problem || (file.next && file.next !== file.name ? `→ ${file.next}` : 'Keeps its name') : sizeOf(file.size))
    detail.classList.toggle('tool-problem', used && (file.state === 'failed' || Boolean(action() === 'rename' && file.problem)))
    name.append(strong, detail)
    const remove = document.createElement('button')
    remove.className = 'text-button'
    remove.textContent = '×'
    remove.title = `Remove ${file.name} from this list`
    remove.setAttribute('aria-label', remove.title)
    remove.disabled = working
    remove.addEventListener('click', () => { files.splice(files.indexOf(file), 1); void changed() })
    row.append(name, remove)
    file.row = index
    return row
  }

  function render() {
    const chosen = action()
    for (const element of dialog.querySelectorAll('[data-for]')) element.hidden = element.dataset.for === 'new' ? chosen === 'rename' : element.dataset.for !== chosen
    part('hint').textContent = chosen === 'rename' ? ACTIONS.rename.hint : `${ACTIONS[chosen].hint} New files are made; yours stay as they are.`
    part('list').replaceChildren(...files.map(rowOf))
    part('list').hidden = !files.length
    part('empty').hidden = files.length > 0
    const count = usable().length
    part('count').textContent = files.length ? (count === files.length ? plural(count) : `${count} of ${plural(files.length)}`) : ''
    const run = part('run')
    run.textContent = working ? 'Stop' : ACTIONS[chosen].button
    run.disabled = !working && (!count || (chosen === 'rename' && !files.some((file) => file.next && file.next !== file.name)) || (chosen === 'rename' && files.some((file) => file.problem)))
    for (const control of dialog.querySelectorAll('.tool-options select, .tool-options input, .tool-options button, #batch-add, #batch-add-folder')) control.disabled = working
    part('path').textContent = folder || 'The folder of each file'
    part('path').title = folder || ''
    part('beside').hidden = !folder
    part('extra').hidden = !extra || working
    part('extra').textContent = extra?.label || ''
  }

  let previews = 0
  /** After the list or a choice changed: new names are asked for again, and old results go. */
  async function changed() {
    for (const file of files) { file.state = file.note = file.next = file.problem = null }
    extra = null
    if (action() === 'rename' && files.length) {
      const turn = previews += 1
      try {
        const { names } = await tool('names', { paths: files.map((file) => file.path), options: renaming() })
        if (turn !== previews) return
        names.forEach((name, index) => { if (files[index]) Object.assign(files[index], name) })
      } catch (error) { message(cleanMessage(error, 'These names cannot be used.'), 'error') }
    }
    render()
  }

  const renaming = () => ({ pattern: part('pattern').value, find: part('find').value, replace: part('replace').value, start: Number(part('start').value) })

  async function add(request) {
    if (working) return
    try {
      const result = await request
      const known = new Set(files.map((file) => file.path))
      const fresh = result.files.filter((file) => !known.has(file.path))
      const room = Math.max(0, 2000 - files.length)
      files.push(...fresh.slice(0, room))
      const left = (result.left || 0) + Math.max(0, fresh.length - room)
      message(left ? `${plural(left)} not added: the limit is 2000 at a time.` : '', left ? 'error' : 'ok')
      await changed()
    } catch (error) { message(cleanMessage(error, 'Could not add these files.'), 'error') }
  }

  function payload() {
    const [dpi, quality] = part('dpi').value.split(':').map(Number)
    return {
      action: action(), folder, paths: usable().map((file) => file.path),
      options: action() === 'rename' ? renaming()
        : action() === 'pictures' ? { format: part('format').value, maxSide: Number(part('side').value), quality: 88, dpi: 200 }
          : action() === 'smaller' ? { dpi, quality }
            : action() === 'protect' ? { password: part('password').value } : {},
    }
  }

  let current = []
  let made = []
  window.simpleLauncher.onToolProgress('batch', (progress) => {
    if (!working) return
    if (progress.output) { made.push(progress.output); return }
    if (progress.done) {
      const file = current[progress.done.index]
      if (!file) return
      const { state, message: why, outputs = [], before, after } = progress.done
      file.state = state
      file.outputs = outputs
      const first = outputs[0]?.split(/[\\/]/).pop()
      file.note = state === 'done' ? (after ? `${sizeOf(before)} → ${sizeOf(after)}` : outputs.length > 1 ? `${outputs.length} files made` : `→ ${first}`) : why
      const old = part('list').children[files.indexOf(file)]
      if (old) { const row = rowOf(file, file.row); old.replaceWith(row); row.scrollIntoView({ block: 'nearest' }) }
      part('progress').value = progress.done.index + 1
    } else if (progress.pages) message(`${current[progress.index]?.name}: page ${progress.page} of ${progress.pages}`)
    else message(`${progress.index + 1} of ${progress.total}: ${progress.name}`)
  })

  async function run() {
    if (working) { void window.simpleLauncher.tool('batch', 'stop'); message('Stopping…'); return }
    if (action() === 'protect') {
      if (!part('password').value) { message('Enter a password first.', 'error'); part('password').focus(); return }
      if (part('password').value !== part('again').value) { message('The two passwords are different. Type them again.', 'error'); part('again').focus(); return }
    }
    const chosen = action()
    const job = payload()
    current = usable()
    for (const file of files) { file.state = file.note = null; file.outputs = [] }
    working = true
    made = []
    extra = null
    part('progress').max = current.length
    part('progress').value = 0
    part('progress').hidden = chosen === 'rename'
    message('')
    render()
    let failure = null
    let result = null
    try { result = await tool('run', job) } catch (error) { failure = error }
    working = false
    part('progress').hidden = true
    if (chosen === 'rename' && result) {
      files = (await tool('describe', result.paths)).files
      extra = result.made ? { label: 'Undo', act: undo } : null
      message(`Renamed ${plural(result.made)}.`)
      part('pattern').value = '{name}'
      part('find').value = part('replace').value = ''
    } else {
      const first = made[0]
      if (first) extra = { label: 'Show in folder', act: () => tool('reveal', first) }
      if (failure) message(failure.code === 'CANCELED' ? `Stopped. ${made.length ? `${plural(made.length, 'new file')} ${made.length === 1 ? 'was finished and stays' : 'were finished and stay'}.` : 'Nothing was made.'}` : cleanMessage(failure, 'This did not work. Your files are unchanged.'), failure.code === 'CANCELED' ? 'ok' : 'error')
      else {
        const saved = result.before && result.after ? ` ${sizeOf(result.before)} became ${sizeOf(result.after)}.` : ''
        const rest = [result.skipped && `${plural(result.skipped)} left out`, result.failed && `${plural(result.failed)} failed`].filter(Boolean).join(', ')
        message(`Made ${plural(result.made, 'new file')}.${saved}${rest ? ` ${rest[0].toUpperCase()}${rest.slice(1)}; the list says why.` : ''}`, result.failed ? 'error' : 'ok')
      }
      if (chosen === 'protect' && !failure) part('password').value = part('again').value = ''
    }
    render()
    part('list').children[files.findIndex((file) => file.state === 'failed')]?.scrollIntoView({ block: 'nearest' })
    if (!dialog.open) showStatus(part('message').textContent, part('message').dataset.kind)
  }

  async function undo() {
    try {
      const { paths } = await tool('undo')
      files = (await tool('describe', paths)).files
      await changed()
      message('The old names are back.')
    } catch (error) { message(cleanMessage(error, 'This could not be undone.'), 'error') }
  }

  part('action').addEventListener('change', () => { message(''); void changed() })
  let typing = 0
  for (const name of ['pattern', 'find', 'replace', 'start']) part(name).addEventListener('input', () => { clearTimeout(typing); typing = setTimeout(() => void changed(), 150) })
  part('add').addEventListener('click', () => void add(tool('pick', {})))
  part('add-folder').addEventListener('click', () => void add(tool('pick', { folder: true })))
  part('folder').addEventListener('click', async () => { const result = await tool('target').catch(() => null); if (result?.folder) { folder = result.folder; render() } })
  part('beside').addEventListener('click', () => { folder = null; render() })
  part('extra').addEventListener('click', () => void extra?.act())
  part('run').addEventListener('click', () => void run())
  part('close').addEventListener('click', () => dialog.close())
  dialog.addEventListener('close', () => { part('password').value = part('again').value = '' })
  dialog.addEventListener('dragover', (event) => event.preventDefault())
  dialog.addEventListener('drop', (event) => {
    event.preventDefault()
    const paths = Array.from(event.dataTransfer.files, (file) => window.simpleLauncher.pathForFile(file)).filter(Boolean)
    if (paths.length) void add(tool('describe', paths))
  })
  const button = document.querySelector('#batch')
  button.hidden = false
  button.addEventListener('click', () => { render(); dialog.showModal(); part('action').focus() })
}
