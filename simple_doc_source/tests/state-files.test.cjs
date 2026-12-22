const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs/promises')
const os = require('node:os')
const path = require('node:path')
const { createRecentFiles, createRecoveryStore } = require('../electron/state-files.cjs')
const { chooseSaveTarget } = require('../electron/save-target.cjs')

async function workspace(t) {
  const root = await fs.mkdtemp(path.join(os.tmpdir(), 'simple-docs-state-'))
  t.after(() => fs.rm(root, { recursive: true, force: true }))
  const slowly = () => new Promise((resolve) => setTimeout(resolve, 2))
  const json = (name) => ({
    read: async () => { await slowly(); return fs.readFile(path.join(root, name), 'utf8').then(JSON.parse, () => []) },
    write: async (value) => { await slowly(); await fs.writeFile(path.join(root, name), JSON.stringify(value)) },
  })
  const folder = path.join(root, 'recovery')
  return { root, folder, json, recovery: () => createRecoveryStore({ ...json('recoveries.json'), directory: () => folder, writeFile: fs.writeFile }) }
}

test('windows saving recovery copies at the same time keep every entry', async (t) => {
  const { recovery } = await workspace(t)
  const store = recovery()
  await Promise.all(['a', 'b', 'c', 'd'].map((id) => store.save({ id, title: id, data: 'x' })))
  assert.deepEqual((await store.list()).map((item) => item.id).sort(), ['a', 'b', 'c', 'd'])
  await Promise.all([store.clear('a'), store.save({ id: 'e', title: 'e', data: 'x' })])
  assert.deepEqual((await store.list()).map((item) => item.id).sort(), ['b', 'c', 'd', 'e'])
})

test('the recovery list is rebuilt from the folder', async (t) => {
  const { recovery, folder, json } = await workspace(t)
  const store = recovery()
  await store.save({ id: 'kept', title: 'Letter', sourcePath: '/tmp/letter.docx', data: 'x' })
  await fs.writeFile(path.join(folder, 'orphan-1.docx'), 'y')
  await fs.writeFile(path.join(folder, 'half.docx.tmp'), 'y')
  const both = await store.list()
  assert.deepEqual(both.map((item) => item.id).sort(), ['kept', 'orphan-1'])
  assert.equal(both.find((item) => item.id === 'kept').title, 'Letter')
  assert.equal(String((await store.load('orphan-1')).bytes), 'y')
  await fs.rm(path.join(folder, 'kept.docx'))
  assert.deepEqual((await store.list()).map((item) => item.id), ['orphan-1'])
  await json('recoveries.json').write({ broken: true })
  assert.deepEqual((await store.list()).map((item) => item.id), ['orphan-1'])
})

test('a recovery copy pushed out by the limit is deleted', async (t) => {
  const { recovery, folder } = await workspace(t)
  const store = recovery()
  for (let index = 0; index < 12; index += 1) {
    await store.save({ id: `s${index}`, title: 's', data: 'x' })
    await new Promise((resolve) => setTimeout(resolve, 2))
  }
  const ids = (await store.list()).map((item) => item.id).sort()
  assert.equal(ids.length, 10)
  assert.deepEqual((await fs.readdir(folder)).map((name) => name.replace('.docx', '')).sort(), ids)
  assert.ok(!ids.includes('s0') && !ids.includes('s1'))
})

test('recent files opened together are all remembered', async (t) => {
  const { root, json } = await workspace(t)
  const recents = createRecentFiles(json('recent-files.json'))
  const files = ['one.docx', 'two.docx', 'three.docx'].map((name) => path.join(root, name))
  await Promise.all(files.map((filePath) => fs.writeFile(filePath, 'x')))
  await Promise.all(files.map((filePath) => recents.add(filePath)))
  assert.deepEqual((await recents.list()).map((item) => item.path).sort(), [...files].sort())
  await fs.rm(files[0])
  await recents.remove(files[1])
  assert.deepEqual((await recents.list()).map((item) => item.path), [files[2]])
})

test('adding the extension never replaces another file without asking', async () => {
  const folder = path.resolve('/documents')
  const existing = path.join(folder, 'Report.docx')
  const run = async (names, answers) => {
    const asked = []
    const shown = []
    const target = await chooseSaveTarget({
      options: { defaultPath: 'Untitled.docx' },
      extension: '.docx',
      showSaveDialog: async (options) => { shown.push(options.defaultPath); const name = names.shift(); return name ? { canceled: false, filePath: path.join(folder, name) } : { canceled: true } },
      showMessageBox: async (options) => { asked.push(options.message); return { response: answers.shift() } },
      exists: async (filePath) => filePath === existing,
    })
    return { target, asked: asked.length, shown }
  }
  assert.deepEqual(await run(['Report'], [0]), { target: existing, asked: 1, shown: ['Untitled.docx'] })
  assert.deepEqual(await run(['Report', 'Other'], [1]), { target: path.join(folder, 'Other.docx'), asked: 1, shown: ['Untitled.docx', existing] })
  assert.deepEqual(await run(['Report'], [1]), { target: null, asked: 1, shown: ['Untitled.docx', existing] })
  // The system dialog has already asked about a name that was typed in full.
  assert.deepEqual(await run(['Report.docx'], []), { target: existing, asked: 0, shown: ['Untitled.docx'] })
})
