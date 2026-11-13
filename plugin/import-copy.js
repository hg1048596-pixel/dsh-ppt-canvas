// Durable imports are editable copies; uploaded bytes never identify a source path.
import { createHash, randomUUID } from 'node:crypto'
import { existsSync, lstatSync, mkdirSync, mkdtempSync, readFileSync, renameSync, rmSync, writeFileSync } from 'node:fs'
import { homedir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import { readDeck } from './pptx-read.js'
import { sameDocumentPath } from './platform-paths.js'

export const MAX_IMPORT_BYTES = 80 * 1024 * 1024
const META_FILE = 'import.json'
const SAFE_ID = /^[A-Za-z0-9_-]{1,128}$/
const SHA256 = /^[a-f0-9]{64}$/
const createdReceipts = new WeakMap()

function fail(code, message, cause) {
  const error = new Error(message)
  error.code = code
  if (cause !== undefined) error.details = { cause: String(cause?.message ?? cause) }
  return error
}

function importsRoot() {
  const configured = process.env.DSH_PPT_DATA_ROOT
  const dataRoot = typeof configured === 'string' && configured.trim() !== ''
    ? resolve(configured) : join(homedir(), '.dsh', 'ppt-canvas')
  return resolve(dataRoot, 'imports')
}

function normalizeName(name) {
  if (name === undefined) name = 'upload.pptx'
  if (typeof name !== 'string' || name === '' || name.length > 4096) throw fail('badRequest', '导入文件名必须是有效的 .pptx 名称。')
  // File.name is normally a basename. Strip both OS path styles when a caller
  // supplies a path, so neither the display name nor destination leaks a path.
  const originalName = name.replace(/\\/g, '/').split('/').at(-1)
  if (Buffer.byteLength(originalName, 'utf8') > 4096) throw fail('badRequest', '导入文件名过长，请缩短名称后重试。')
  if (!/\.pptx$/i.test(originalName)) throw fail('badRequest', '当前只支持 .pptx，请先将旧版 .ppt 另存为 .pptx。')
  let stem = originalName.slice(0, -5).replace(/[\\/:*?"<>|\x00-\x1f\x7f]/g, '_').replace(/[ .]+$/g, '')
  if (!stem || /^\.+$/.test(stem)) stem = 'upload'
  if (/^(con|prn|aux|nul|com[1-9]|lpt[1-9])(?:\.|$)/i.test(stem)) stem = `_${stem}`
  let shortStem = ''
  let usedBytes = 5 // .pptx
  for (const point of stem) {
    const bytes = Buffer.byteLength(point, 'utf8')
    if (usedBytes + bytes > 200) break
    shortStem += point
    usedBytes += bytes
  }
  const fileName = `${shortStem || 'upload'}.pptx`
  return { originalName, fileName }
}

function regularDirectory(path) {
  const stat = lstatSync(path)
  if (stat.isSymbolicLink() || !stat.isDirectory()) throw fail('importConflict', '导入目录不是可安全使用的普通目录。')
  return stat
}

function regularFile(path) {
  const stat = lstatSync(path)
  if (stat.isSymbolicLink() || !stat.isFile()) throw fail('importConflict', '导入副本或记录不是普通文件。')
  return stat
}

function publicInfo(metadata) {
  return { kind: 'copy', originalName: metadata.originalName, importedAt: metadata.importedAt }
}

function readRecord(directory, root, expectedId) {
  if (!sameDocumentPath(dirname(directory), root)) throw fail('importConflict', '导入目录不在托管位置。')
  regularDirectory(root)
  regularDirectory(directory)
  const metadataPath = join(directory, META_FILE)
  regularFile(metadataPath)
  const metadata = JSON.parse(readFileSync(metadataPath, 'utf8'))
  if (!metadata || metadata.kind !== 'copy' || !SAFE_ID.test(metadata.importId ?? '')
    || (expectedId !== undefined && metadata.importId !== expectedId)
    || !sameDocumentPath(join(root, metadata.importId), directory)
    || typeof metadata.originalName !== 'string' || typeof metadata.fileName !== 'string'
    || !SHA256.test(metadata.sha256 ?? '') || typeof metadata.importedAt !== 'string'
    || !Number.isFinite(Date.parse(metadata.importedAt))) throw fail('importConflict', '导入记录不完整，不能安全重试。')
  const normalized = normalizeName(metadata.originalName)
  if (normalized.originalName !== metadata.originalName || normalized.fileName !== metadata.fileName) {
    throw fail('importConflict', '导入记录的文件名不匹配。')
  }
  const filePath = join(directory, metadata.fileName)
  regularFile(filePath)
  return { metadata, filePath }
}

function reuse(directory, root, importId, originalName, sha256) {
  let record
  try { record = readRecord(directory, root, importId) } catch (error) {
    if (error?.code === 'importConflict') throw error
    throw fail('importConflict', '该导入标识已有文件，但导入记录无法验证；请重新导入。', error)
  }
  if (record.metadata.originalName !== originalName || record.metadata.sha256 !== sha256) {
    throw fail('importConflict', '该导入标识已用于其他文件，已保留现有副本。')
  }
  // The working copy may already contain edits. Its bytes intentionally are not
  // compared with the original upload and are never replaced during a retry.
  return { filePath: record.filePath, info: publicInfo(record.metadata), created: false }
}

function removeStage(path, root) {
  if (!path || !sameDocumentPath(dirname(path), root) || !basename(path).startsWith('.import-')) return
  try {
    regularDirectory(path)
    rmSync(path, { recursive: true, force: true, maxRetries: 3, retryDelay: 50 })
  } catch { /* A failed cleanup never risks a different managed import. */ }
}

/** Validate first, then atomically publish a uniquely identified durable copy. */
export function prepareImportedCopy(bytes, name, options = {}) {
  if (!(bytes instanceof Uint8Array) || bytes.byteLength === 0) throw fail('badRequest', '上传的演示文稿为空或格式无效。')
  if (bytes.byteLength > MAX_IMPORT_BYTES) throw fail('badRequest', '演示文稿不能超过 80 MiB。')
  if (!options || typeof options !== 'object' || Array.isArray(options)) throw fail('badRequest', '导入参数无效。')
  const { originalName, fileName } = normalizeName(name)
  const importId = options.importId === undefined ? `picked_${randomUUID()}` : options.importId
  if (typeof importId !== 'string' || !SAFE_ID.test(importId)) throw fail('badRequest', 'importId 必须是最多 128 位字母、数字、下划线或短横线。')
  const root = importsRoot()
  const directory = join(root, importId)
  const filePath = join(directory, fileName)
  const buffer = Buffer.isBuffer(bytes) ? bytes : Buffer.from(bytes.buffer, bytes.byteOffset, bytes.byteLength)
  const sha256 = createHash('sha256').update(buffer).digest('hex')
  if (existsSync(directory)) return reuse(directory, root, importId, originalName, sha256)
  try { readDeck(buffer, filePath) } catch (error) {
    throw fail('badRequest', '无法读取这份 .pptx，文件可能已损坏或不是有效演示文稿。', error)
  }
  let stage
  try {
    mkdirSync(root, { recursive: true })
    regularDirectory(root)
    if (existsSync(directory)) return reuse(directory, root, importId, originalName, sha256)
    stage = mkdtempSync(join(root, '.import-'))
    const metadata = { kind: 'copy', importId, originalName, fileName, importedAt: new Date().toISOString(), sha256 }
    writeFileSync(join(stage, fileName), buffer, { flag: 'wx' })
    writeFileSync(join(stage, META_FILE), JSON.stringify(metadata, null, 2) + '\n', { encoding: 'utf8', flag: 'wx' })
    // A competing successful import publishes a non-empty directory. Renaming
    // onto that directory fails, then the metadata comparison handles retries.
    if (existsSync(directory)) return reuse(directory, root, importId, originalName, sha256)
    try { renameSync(stage, directory); stage = undefined } catch (error) {
      if (existsSync(directory)) return reuse(directory, root, importId, originalName, sha256)
      throw error
    }
    const identity = regularDirectory(directory)
    const receipt = { filePath, info: publicInfo(metadata), created: true }
    createdReceipts.set(receipt, { root, directory, device: identity.dev, inode: identity.ino, sha256, importId })
    return receipt
  } catch (error) {
    if (['badRequest', 'importConflict', 'ioFailed'].includes(error?.code)) throw error
    throw fail('ioFailed', '无法保存导入副本，请检查存储位置和磁盘空间。', error)
  } finally { removeStage(stage, root) }
}

/** Only genuine imports under the managed root receive a copy badge. */
export function readImportInfo(filePath) {
  try {
    if (typeof filePath !== 'string') return null
    const absolute = resolve(filePath)
    const directory = dirname(absolute)
    const root = importsRoot()
    if (!sameDocumentPath(dirname(directory), root) || !SAFE_ID.test(basename(directory))) return null
    const record = readRecord(directory, root)
    return sameDocumentPath(record.filePath, absolute) ? publicInfo(record.metadata) : null
  } catch { return null }
}

/** Roll back only the exact directory created by this receipt in this process. */
export function discardCreatedImport(receipt) {
  const record = receipt && createdReceipts.get(receipt)
  if (!record || receipt.created !== true) return false
  createdReceipts.delete(receipt)
  if (!sameDocumentPath(dirname(record.directory), record.root) || !SAFE_ID.test(basename(record.directory))) return false
  try {
    const current = regularDirectory(record.directory)
    if (current.dev !== record.device || current.ino !== record.inode) return false
    const existing = readRecord(record.directory, record.root, record.importId)
    if (existing.metadata.sha256 !== record.sha256 || !sameDocumentPath(existing.filePath, receipt.filePath)) return false
    rmSync(record.directory, { recursive: true, force: true, maxRetries: 3, retryDelay: 50 })
    return true
  } catch { return false }
}
