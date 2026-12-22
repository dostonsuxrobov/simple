'use strict'
const fs = require('node:fs/promises')
const path = require('node:path')

function ensureExtension(filePath, extension) {
  return filePath.toLowerCase().endsWith(extension) ? filePath : `${filePath}${extension}`
}

/**
 * The save dialog, plus the question it cannot ask. The system dialog confirms replacing
 * the name as typed; when Simple adds the extension the file is another one, so an
 * existing file there needs its own confirmation. Refusing returns to the dialog.
 */
async function chooseSaveTarget({ options, extension, showSaveDialog, showMessageBox, exists }) {
  const present = exists || ((filePath) => fs.access(filePath).then(() => true, () => false))
  let defaultPath = options.defaultPath
  for (;;) {
    // GTK's own dialog replaces without a question unless this property is set.
    const result = await showSaveDialog({ ...options, defaultPath, properties: [...new Set([...(options.properties || []), 'showOverwriteConfirmation'])] })
    if (result.canceled || !result.filePath) return null
    const chosen = path.resolve(result.filePath)
    const target = ensureExtension(chosen, extension)
    if (target === chosen || !await present(target)) return target
    const answer = await showMessageBox({
      type: 'warning',
      buttons: ['Replace', 'Cancel'],
      defaultId: 1,
      cancelId: 1,
      noLink: true,
      message: `“${path.basename(target)}” already exists.`,
      detail: `Replacing it overwrites the file in “${path.basename(path.dirname(target)) || path.dirname(target)}”.`,
    })
    if (answer.response === 0) return target
    defaultPath = target
  }
}

module.exports = { chooseSaveTarget, ensureExtension }
