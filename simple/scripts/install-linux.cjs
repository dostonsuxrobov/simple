'use strict'

/**
 * Rebuilds simple for Linux and installs it over the copy the desktop uses.
 *
 *   npm run install:linux                 rebuild every module, then install
 *   npm run install:linux -- --modes=pdf  rebuild only the PDF module
 *   npm run install:linux -- --skip-sync  package and install modules/ as they are
 *
 * The launcher (~/.local/bin/simple), the .desktop entry and the default-app
 * settings all point at the install folder, so only its resources/ (the app
 * code) is replaced. New file types are then added to the .desktop entry
 * (scripts/desktop-entry.cjs). The Electron binaries and the root-owned chrome-sandbox
 * stay; that is only valid while the build uses the same Electron version,
 * which is checked first. A build that fails its self-test is never
 * installed, and an install that fails its self-test is rolled back.
 *
 * Install folder: SIMPLE_INSTALL_DIR, default ~/Documents/simple/app.
 */
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { spawn, spawnSync } = require('node:child_process')
const { updateDesktop } = require('./desktop-entry.cjs')

const ROOT = path.resolve(__dirname, '..')
const INSTALL_DIR = path.resolve(process.env.SIMPLE_INSTALL_DIR || path.join(ROOT, '..', '..', 'app'))
const BACKUP_PARENT = path.dirname(INSTALL_DIR)
const BACKUP_PREFIX = 'app-resources-backup-'
const BACKUPS_KEPT = 2
const BUILD_DIR = path.join(ROOT, 'release', 'linux-unpacked')
const args = process.argv.slice(2)

function step(message) {
  console.log(`\n==> ${message}`)
}

function fail(message) {
  console.error(`\ninstall:linux stopped: ${message}`)
  process.exit(1)
}

function run(command, commandArgs) {
  return new Promise((resolve, reject) => {
    const child = spawn(command, commandArgs, { cwd: ROOT, stdio: 'inherit' })
    child.once('error', reject)
    child.once('exit', (code) => (code === 0 ? resolve() : reject(new Error(`${path.basename(command)} exited with code ${code}`))))
  })
}

/** The Electron version compiled into an app binary ("43.4.1"), or null. */
function electronVersion(binary) {
  try {
    const match = /Electron\/(\d+\.\d+\.\d+)/.exec(fs.readFileSync(binary).toString('latin1'))
    return match ? match[1] : null
  } catch {
    return null
  }
}

/** Process ids whose executable is `binary`. */
function processesOf(binary) {
  const ids = []
  for (const entry of fs.readdirSync('/proc')) {
    if (!/^\d+$/.test(entry)) continue
    try {
      if (fs.readlinkSync(`/proc/${entry}/exe`) === binary) ids.push(Number(entry))
    } catch { /* gone, or another user's process */ }
  }
  return ids
}

/** Runs the app's built-in self-test with a throwaway profile. */
function selfTest(binary, extraArgs = []) {
  const profile = fs.mkdtempSync(path.join(os.tmpdir(), 'simple-self-test-'))
  try {
    const result = spawnSync(binary, [...extraArgs, `--user-data-dir=${profile}`, '--simple-self-test'], {
      encoding: 'utf8',
      timeout: 120000,
      env: { ...process.env, SIMPLE_FORCE_GPU: '1' },
    })
    const line = String(result.stdout || '').trim().split('\n').reverse().find((text) => text.startsWith('{'))
    let report = null
    try { report = JSON.parse(line) } catch { /* no report */ }
    return { healthy: result.status === 0 && Boolean(report?.healthy), report, stderr: String(result.stderr || '').trim() }
  } finally {
    fs.rmSync(profile, { recursive: true, force: true })
  }
}

function describeFailure(test) {
  if (test.report) return JSON.stringify(test.report)
  return test.stderr.split('\n').slice(-5).join('\n') || 'no self-test report'
}

function timestamp() {
  const now = new Date()
  const pad = (value) => String(value).padStart(2, '0')
  return `${now.getFullYear()}-${pad(now.getMonth() + 1)}-${pad(now.getDate())}-${pad(now.getHours())}${pad(now.getMinutes())}${pad(now.getSeconds())}`
}

function pruneBackups() {
  const backups = fs.readdirSync(BACKUP_PARENT)
    .filter((name) => name.startsWith(BACKUP_PREFIX))
    .map((name) => ({ name, time: fs.statSync(path.join(BACKUP_PARENT, name)).mtimeMs }))
    .sort((a, b) => b.time - a.time)
  for (const old of backups.slice(BACKUPS_KEPT)) {
    fs.rmSync(path.join(BACKUP_PARENT, old.name), { recursive: true, force: true })
    console.log(`Removed old backup ${old.name}`)
  }
}

async function main() {
  if (process.platform !== 'linux') fail('this installs the Linux build; use npm run build on Windows.')
  const installedBinary = path.join(INSTALL_DIR, 'simple')
  const installedResources = path.join(INSTALL_DIR, 'resources')
  if (!fs.existsSync(installedBinary) || !fs.existsSync(installedResources)) {
    fail(`no installed app at ${INSTALL_DIR}. Set SIMPLE_INSTALL_DIR to the folder that holds the "simple" binary.`)
  }
  if (processesOf(installedBinary).length) fail('simple is running. Close every simple window and run this again.')

  if (!args.includes('--skip-sync')) {
    step('Rebuilding modules')
    await run(process.execPath, [path.join(ROOT, 'scripts', 'sync-build.cjs'), ...args.filter((arg) => arg.startsWith('--modes='))])
  }

  step('Packaging the Linux build')
  fs.rmSync(BUILD_DIR, { recursive: true, force: true })
  await run(path.join(ROOT, 'node_modules', '.bin', 'electron-builder'), ['--linux', 'dir', '--x64', '-c.linux.icon=build/icon.png'])
  const builtBinary = path.join(BUILD_DIR, 'simple')

  const builtVersion = electronVersion(builtBinary)
  const installedVersion = electronVersion(installedBinary)
  if (!builtVersion || builtVersion !== installedVersion) {
    fail(`the build uses Electron ${builtVersion || '?'} but the installed app has ${installedVersion || '?'}. `
      + `Replacing only the app code is not safe; copy all of ${BUILD_DIR} over ${INSTALL_DIR}, then run `
      + `"sudo chown root:root ${INSTALL_DIR}/chrome-sandbox && sudo chmod 4755 ${INSTALL_DIR}/chrome-sandbox".`)
  }

  step('Self-testing the new build')
  // The fresh build's chrome-sandbox is not setuid root, so test it unsandboxed.
  const built = selfTest(builtBinary, ['--no-sandbox'])
  if (!built.healthy) fail(`the new build failed its self-test, so nothing was installed.\n${describeFailure(built)}`)
  console.log(`Healthy (${built.report.checks} checks).`)

  if (processesOf(installedBinary).length) fail('simple was started during the build. Close it and run this again.')

  step(`Installing into ${INSTALL_DIR}`)
  const backup = path.join(BACKUP_PARENT, `${BACKUP_PREFIX}${timestamp()}`)
  const staged = path.join(INSTALL_DIR, 'resources.new')
  fs.rmSync(staged, { recursive: true, force: true })
  fs.cpSync(path.join(BUILD_DIR, 'resources'), staged, { recursive: true })
  fs.renameSync(installedResources, backup)
  fs.renameSync(staged, installedResources)
  console.log(`Previous app code backed up to ${backup}`)

  step('Self-testing the installed app')
  const installed = selfTest(installedBinary)
  if (!installed.healthy) {
    fs.rmSync(installedResources, { recursive: true, force: true })
    fs.renameSync(backup, installedResources)
    fail(`the installed app failed its self-test, so the previous version was put back.\n${describeFailure(installed)}`)
  }
  console.log(`Healthy (${installed.report.checks} checks).`)

  pruneBackups()

  step('Updating file types and icons')
  // The app is installed and healthy by now; a desktop that can't be updated is only reported.
  try { for (const line of updateDesktop()) console.log(line) } catch (error) { console.log(`Not updated: ${error.message}`) }
  console.log('\nDone. The next time simple opens, it runs the new build.')
}

main().catch((error) => fail(error.message))
