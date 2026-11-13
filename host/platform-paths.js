// One identity rule for document lookup, media keys and undo snapshots.
// Windows preserves its historic case-insensitive, slash-normalized key format.
// POSIX keeps case and literal backslashes, which can identify distinct files.
import { resolve } from 'node:path'
import { pathToFileURL } from 'node:url'

export function canonicalDocumentPath(filePath) {
  const absolute = resolve(filePath)
  return process.platform === 'win32' ? absolute.replace(/\\/g, '/').toLowerCase() : absolute
}

export function sameDocumentPath(value, expected) {
  if (typeof value !== 'string' || value === '') return false
  return canonicalDocumentPath(value) === canonicalDocumentPath(expected)
}

/** A file URL must encode Unicode, spaces, # and % according to the current OS. */
export function profileFileUrl(directory) {
  return pathToFileURL(directory).href
}
