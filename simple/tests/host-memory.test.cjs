'use strict'

// A workspace that ends leaves nothing behind in the shared process: libraries
// bundled into it wrap process.cwd/chdir (graceful-fs) and listen for 'exit'
// (tmp) every time it is loaded, and each leftover kept its whole code alive.

const test = require('node:test')
const assert = require('node:assert/strict')
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const Module = require('node:module')
const { EventEmitter } = require('node:events')

const WORKSPACE = `'use strict'
const { app, BrowserWindow } = require('electron')
const cwd = process.cwd
process.cwd = () => cwd.call(process)
const chdir = process.chdir
process.chdir = (folder) => chdir.call(process, folder)
Object.setPrototypeOf(process.chdir, chdir)
process.on('exit', () => { globalThis.simpleHostTest.exits += 1 })
globalThis.simpleHostTest.loads += 1
app.whenReady().then(() => { new BrowserWindow({}) })
`

function fakeElectron() {
  const windows = []
  class BrowserWindow extends EventEmitter {
    constructor() {
      super()
      this.webContents = { id: windows.push(this), isDestroyed: () => false }
    }
    close() { this.emit('closed') }
    destroy() { this.emit('closed') }
    static getAllWindows() { return windows }
    static getFocusedWindow() { return null }
  }
  const app = new EventEmitter()
  Object.assign(app, { isPackaged: true, whenReady: async () => {}, quit: () => { app.quits = (app.quits || 0) + 1 }, getName: () => 'simple', getPath: () => os.tmpdir(), commandLine: { getSwitchValue: () => '' } })
  const protocol = { registerSchemesAsPrivileged() {}, handle() {}, unhandle() {}, isProtocolHandled: () => false }
  return { electron: { app, BrowserWindow, ipcMain: Object.assign(new EventEmitter(), { handle() {} }), protocol, session: { fromPath: () => ({ protocol }) } }, windows }
}

test('opening and closing a workspace again and again leaves no wrapper, listener or module behind', async (t) => {
  const root = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-host-memory-'))
  t.after(() => fs.rmSync(root, { recursive: true, force: true }))
  for (const mode of ['calc', 'docs']) {
    fs.mkdirSync(path.join(root, 'modules', mode, 'electron'), { recursive: true })
    fs.writeFileSync(path.join(root, 'modules', mode, 'electron', 'main.cjs'), WORKSPACE)
  }
  const { electron, windows } = fakeElectron()
  const load = Module._load
  const argv = process.argv
  Module._load = function fake(request, ...rest) { return request === 'electron' ? electron : load.call(this, request, ...rest) }
  t.after(() => { Module._load = load; process.argv = argv; delete globalThis.simpleHostTest })
  globalThis.simpleHostTest = { loads: 0, exits: 0 }

  const before = { cwd: process.cwd, chdir: process.chdir, exit: process.listenerCount('exit') }
  const hostFile = require.resolve('../electron/host.cjs')
  delete require.cache[hostFile]
  const { createHost } = require(hostFile)
  const host = createHost({ appRoot: root, stateRoot: root, log: () => {} })
  host.install()

  await host.open('docs')
  const docsWindow = windows.at(-1)
  for (let index = 0; index < 5; index += 1) {
    await host.open('calc')
    assert.deepEqual(host.modes().sort(), ['calc', 'docs'])
    windows.at(-1).close()
    // What app.on('window-all-closed') normally does: no listener means the workspace ends.
    assert.deepEqual(host.modes(), ['docs'])
  }
  assert.equal(globalThis.simpleHostTest.loads, 6)
  assert.equal(globalThis.simpleHostTest.exits, 5, "a workspace's own exit work runs when it ends")
  assert.equal(process.listenerCount('exit'), before.exit + 1, 'only the open workspace still listens')
  assert.equal(process.cwd, before.cwd)
  assert.equal(process.chdir, before.chdir)
  const held = require.cache[hostFile].children.filter((child) => child.filename.startsWith(path.join(root, 'modules', 'calc')))
  assert.deepEqual(held, [], 'no old copy of its code is held by the host module')

  docsWindow.close()
  assert.equal(process.listenerCount('exit'), before.exit)
  assert.equal(electron.app.quits, 1)
})
