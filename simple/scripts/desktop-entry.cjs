'use strict'

/**
 * Keeps the Linux desktop's idea of Simple in step with what Simple opens.
 * install-linux.cjs runs it after an update: file types missing from
 * simple.desktop are added (none is ever removed), and Simple's file icons are
 * refreshed where they were added before (scripts/file-icons.cjs --install).
 * Chosen default apps (mimeapps.list) are not touched.
 */
const fs = require('node:fs')
const os = require('node:os')
const path = require('node:path')
const { execFileSync } = require('node:child_process')
const icons = require('./file-icons.cjs')

/** The MIME types of everything Simple opens, by the names this computer uses. */
function desktopTypes(globs) {
  const { formats } = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'shared', 'electron', 'formats.json'), 'utf8'))
  const known = icons.mimesByExtension(globs)
  return [...new Set(formats
    .filter((format) => (format.status || 'active') === 'active' && format.route?.length)
    .flatMap((format) => format.extensions.flatMap((extension) => known.get(extension) || [format.mime])))]
}

/** The entry with the missing types added; `added` names them. */
function withTypes(entry, types) {
  const line = /^MimeType=(.*)$/m.exec(entry)
  const have = line ? line[1].split(';').map((type) => type.trim()).filter(Boolean) : []
  const added = types.filter((type) => !have.includes(type))
  if (!added.length) return { text: entry, added }
  const next = `MimeType=${[...have, ...added].join(';')};`
  // Only the main group: a desktop entry can have further groups (actions) below it.
  return { text: line ? entry.replace(/^MimeType=.*$/m, () => next) : entry.replace(/^\[Desktop Entry\][^\n]*$/m, (group) => `${group}\n${next}`), added }
}

/** @returns {string[]} what was done, in plain words */
function updateDesktop(data = process.env.XDG_DATA_HOME || path.join(os.homedir(), '.local', 'share')) {
  const done = []
  const target = path.join(data, 'applications', 'simple.desktop')
  if (fs.existsSync(target)) {
    const { text, added } = withTypes(fs.readFileSync(target, 'utf8'), desktopTypes(icons.readGlobs(data)))
    if (added.length) {
      const temporary = `${target}.new`
      fs.writeFileSync(temporary, text, { mode: fs.statSync(target).mode })
      fs.renameSync(temporary, target)
      try { execFileSync('update-desktop-database', [path.dirname(target)], { stdio: 'ignore' }) } catch { /* the desktop reads the entry itself */ }
      done.push(`Added to "Open with": ${added.join(', ')}`)
    } else done.push('Every file type is in "Open with" already.')
  }
  if (icons.isInstalled(data)) { icons.install(); done.push('File icons refreshed.') }
  return done
}

module.exports = { desktopTypes, updateDesktop, withTypes }

if (require.main === module) for (const line of updateDesktop()) console.log(line)
