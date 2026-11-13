import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, readdirSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Readable } from 'node:stream'

const workspace = mkdtempSync(join(tmpdir(), 'dsh-import-host-'))
const priorRoot = process.env.DSH_PPT_DATA_ROOT
process.env.DSH_PPT_DATA_ROOT = join(workspace, 'persistent-data')
const fixturePath = join(dirname(fileURLToPath(import.meta.url)), 'fixtures', 'demo.pptx')
const fixture = readFileSync(fixturePath)
const sourceHash = createHash('sha256').update(fixture).digest('hex')
const stores = []
let passed = 0
let failed = 0
const { DeckStore } = await import('../host/deck-store.js')
const { handleRequest } = await import('../host/api.js')
const { MAX_IMPORT_BYTES } = await import('../host/import-copy.js')
const { applyPatch } = await import('../host/pptx-write.js')
const { readDeck } = await import('../host/pptx-read.js')
const newStore = () => { const store = new DeckStore(); stores.push(store); return store }
const importsRoot = join(process.env.DSH_PPT_DATA_ROOT, 'imports')
const folders = () => existsSync(importsRoot) ? readdirSync(importsRoot).sort() : []

async function check(name, run) {
  try { await run(); passed++; console.log(`PASS ${name}`) }
  catch (error) { failed++; console.error(`FAIL ${name}: ${error.stack}`) }
}

async function api(store, body, raw) {
  const req = Readable.from(raw ?? [Buffer.from(JSON.stringify(body))])
  req.method = 'POST'; req.url = '/dsh-ppt/api/files'
  req.headers = { host: '127.0.0.1:19488', 'content-type': 'application/json' }
  const result = {}
  await handleRequest(req, {
    setHeader() {}, writeHead(status) { result.status = status }, end(bytes) { result.payload = JSON.parse(bytes.toString()) },
  }, store, { emit() {} }, { warn() {} })
  return result
}

const payload = (name = '季度汇报.pptx', importId) => ({ files: [{ name, content: fixture.toString('base64') }], ...(importId ? { importId } : {}) })

try {
  await check('import: bad base64, data URLs, whitespace and noncanonical pad bits fail before opening files', async () => {
    const before = folders()
    let calls = 0
    const store = { openBytes() { calls++; throw new Error('must not decode/open malformed input') } }
    for (const content of ['', 'a===', 'abc', 'a b=', 'data:application/zip;base64,AAAA', 'AB==', 'Zm9=', '____', 'AAAA\n']) {
      const result = await api(store, { files: [{ name: 'test.pptx', content }] })
      assert.equal(result.status, 400, content)
    }
    assert.equal(calls, 0)
    assert.deepEqual(folders(), before)
  })

  await check('import: exactly one pptx file is required and old ppt is explicitly unsupported', async () => {
    const store = newStore()
    for (const files of [[], [payload().files[0], payload().files[0]], [null], [{ name: 'old.ppt', content: fixture.toString('base64') }], [{ name: 123, content: fixture.toString('base64') }]]) {
      assert.equal((await api(store, { files })).status, 400)
    }
    assert.equal(store.current, null)
  })

  await check('import: 80MiB limit is enforced before PPT parsing or filesystem creation', async () => {
    assert.equal(MAX_IMPORT_BYTES, 80 * 1024 * 1024)
    const store = newStore()
    const before = folders()
    await assert.rejects(store.openBytes(new Uint8Array(MAX_IMPORT_BYTES + 1), 'oversize.pptx'), error => error.code === 'badRequest' && /80|83886080/.test(error.message))
    assert.deepEqual(folders(), before)
  })

  await check('import: encoded oversize request is rejected before base64 decoding/openBytes', async () => {
    let calls = 0
    const oversizedChars = Math.ceil(MAX_IMPORT_BYTES / 3) * 4 + 4
    const chunk = Buffer.alloc(1024 * 1024, 65)
    function * chunks() {
      yield Buffer.from('{"files":[{"name":"oversize.pptx","content":"')
      for (let remaining = oversizedChars; remaining > 0; remaining -= chunk.length) yield chunk.subarray(0, Math.min(chunk.length, remaining))
      yield Buffer.from('"}]}')
    }
    const result = await api({ openBytes() { calls++; throw new Error('oversize must fail first') } }, null, chunks())
    assert.equal(result.status, 400)
    assert.match(result.payload.error.message, /80 MiB/)
    assert.equal(calls, 0)
  })

  await check('import: damaged PPTX creates no persistent or staging garbage and preserves current document', async () => {
    const store = newStore()
    const original = join(workspace, 'original-current.pptx')
    copyFileSync(fixturePath, original)
    await store.open(original)
    const before = folders()
    for (const bytes of [Buffer.alloc(0), Buffer.from('not a zip'), fixture.subarray(0, 100)]) {
      await assert.rejects(store.openBytes(bytes, 'broken.pptx'), error => ['badRequest', 'ioFailed'].includes(error.code))
    }
    assert.deepEqual(folders(), before)
    assert.equal(store.current.filePath, original)
    assert.deepEqual(readFileSync(original), fixture)
  })

  await check('import: persistent copy keeps original name and trustworthy sidecar metadata', async () => {
    const store = newStore()
    const result = await api(store, payload('季度汇报.pptx', 'import-metadata'))
    assert.equal(result.status, 200)
    const deck = result.payload.value
    assert.equal(dirname(dirname(deck.file)), importsRoot)
    assert.equal(basename(dirname(deck.file)), 'import-metadata')
    assert(basename(deck.file).includes('季度汇报'))
    assert.equal(deck.importInfo.kind, 'copy')
    assert.equal(deck.importInfo.originalName, '季度汇报.pptx')
    assert(Number.isFinite(Date.parse(deck.importInfo.importedAt)))
    const sidecar = JSON.parse(readFileSync(join(dirname(deck.file), 'import.json'), 'utf8'))
    assert.equal(sidecar.sha256, sourceHash)
    assert.equal(sidecar.kind, 'copy')
    assert.equal(sidecar.originalName, '季度汇报.pptx')
    assert.deepEqual(readFileSync(deck.file), fixture)
  })

  await check('import: missing filename stays backward compatible with upload.pptx default', async () => {
    const result = await api(newStore(), { files: [{ content: fixture.toString('base64') }] })
    assert.equal(result.status, 200)
    assert.equal(result.payload.value.importInfo.originalName, 'upload.pptx')
    assert(result.payload.value.file.includes('picked'))
  })

  await check('import: same filenames create separate copies without overwriting prior imports', async () => {
    const store = newStore()
    const first = await store.openBytes(fixture, 'same.pptx')
    const second = await store.openBytes(fixture, 'same.pptx')
    assert.notEqual(first.file, second.file)
    assert.deepEqual(readFileSync(first.file), fixture)
    assert.deepEqual(readFileSync(second.file), fixture)
  })

  await check('import: retry is idempotent after editing and does not reset live history or replace saved bytes', async () => {
    const store = newStore()
    const first = await store.openBytes(fixture, 'edited.pptx', { importId: 'retry-edited' })
    const importedAt = first.importInfo.importedAt
    const edit = await store.apply({ summary: 'change copy', ops: [{ op: 'setFill', id: 's1:2', color: '#112233' }] })
    const edited = readFileSync(first.file)
    const open = store.current
    assert.equal(edit.deck.importInfo.kind, 'copy')
    assert.equal(edit.deck.importInfo.originalName, 'edited.pptx')
    const retried = await api(store, payload('edited.pptx', 'retry-edited'))
    assert.equal(retried.status, 200)
    assert.equal(retried.payload.value.file, first.file)
    assert.equal(retried.payload.value.rev, 1)
    assert.equal(retried.payload.value.importInfo.importedAt, importedAt)
    assert.equal(store.current, open)
    assert.equal(store.historyStatus().entries.length, 1)
    assert.deepEqual(readFileSync(first.file), edited)
    await store.undo()
    assert.deepEqual(readFileSync(first.file), fixture)
    assert.equal(store.view().importInfo.kind, 'copy')
  })

  await check('import: persisted idempotency survives new store instances without overwriting a changed copy', async () => {
    const first = newStore()
    const copy = await first.openBytes(fixture, 'persistent.pptx', { importId: 'restart-retry' })
    await first.apply({ summary: 'persist edit', ops: [{ op: 'move', id: 's1:3', dx: 4, dy: 0 }] })
    const expected = readFileSync(copy.file)
    const second = newStore()
    const reopened = await second.openBytes(fixture, 'persistent.pptx', { importId: 'restart-retry' })
    assert.equal(reopened.file, copy.file)
    assert.equal(reopened.importInfo.kind, 'copy')
    assert.deepEqual(readFileSync(copy.file), expected)
  })

  await check('import: editing an imported file leaves the uploaded source fixture untouched', async () => {
    const source = join(workspace, '用户原始演示文稿.pptx')
    copyFileSync(fixturePath, source)
    const store = newStore()
    const imported = await store.openBytes(readFileSync(source), basename(source), { importId: 'source-protected' })
    await store.apply({ summary: 'edit imported copy', ops: [{ op: 'move', id: 's1:3', dx: 9, dy: 0 }] })
    assert.notDeepEqual(readFileSync(imported.file), fixture)
    assert.deepEqual(readFileSync(source), fixture)
  })

  await check('import: failed adoption removes only its newly created folder and preserves existing retry files', async () => {
    const store = newStore()
    const copy = await store.openBytes(fixture, 'keep.pptx', { importId: 'keep-on-failure' })
    const before = folders()
    store.open = async () => { throw new Error('simulated adoption failure') }
    await assert.rejects(store.openBytes(fixture, 'new.pptx', { importId: 'failed-new-copy' }), /simulated adoption failure/)
    assert.deepEqual(folders(), before)
    await assert.rejects(store.openBytes(fixture, 'keep.pptx', { importId: 'keep-on-failure' }), /simulated adoption failure/)
    assert.deepEqual(readFileSync(copy.file), fixture)
    assert.deepEqual(folders(), before)
  })

  await check('import: the same ID with different original name or content is a conflict', async () => {
    const store = newStore()
    const original = await store.openBytes(fixture, 'a.pptx', { importId: 'conflict-id' })
    const changed = applyPatch(fixture, readDeck(fixture, original.file), original.file, { summary: 'other bytes', ops: [{ op: 'move', id: 's1:3', dx: 1, dy: 0 }] }).buffer
    await assert.rejects(store.openBytes(fixture, 'b.pptx', { importId: 'conflict-id' }), error => error.code === 'importConflict')
    await assert.rejects(store.openBytes(changed, 'a.pptx', { importId: 'conflict-id' }), error => error.code === 'importConflict')
    assert.equal((await api(store, payload('different.pptx', 'conflict-id'))).status, 409)
    assert.deepEqual(readFileSync(original.file), fixture)
  })

  await check('import: concurrent same-ID uploads share one managed copy', async () => {
    const first = newStore(), second = newStore()
    const copies = await Promise.all([first.openBytes(fixture, 'race.pptx', { importId: 'race-import' }), second.openBytes(fixture, 'race.pptx', { importId: 'race-import' })])
    assert.equal(copies[0].file, copies[1].file)
    assert.deepEqual(readFileSync(copies[0].file), fixture)
    assert.equal(folders().filter(name => name === 'race-import').length, 1)
  })

  await check('import: reopening a managed file restores copy metadata, source paths never gain a copy label', async () => {
    const first = newStore()
    const imported = await first.openBytes(fixture, 'reopen.pptx', { importId: 'reopen-copy' })
    const second = newStore()
    const reopened = await second.open(imported.file)
    assert.deepEqual(reopened.importInfo, imported.importInfo)
    const source = join(workspace, 'real-source.pptx')
    copyFileSync(fixturePath, source)
    writeFileSync(join(workspace, 'import.json'), JSON.stringify({ kind: 'copy', originalName: 'fake.pptx', importedAt: new Date().toISOString(), sha256: sourceHash }))
    const original = await second.open(source)
    assert.equal(original.importInfo, undefined)
    await second.apply({ summary: 'edit actual source fixture', ops: [{ op: 'move', id: 's1:3', dx: 2, dy: 0 }] })
    assert.equal(second.view().importInfo, undefined)
  })

  await check('import: Windows and POSIX names are sanitized without losing the original basename for display', async () => {
    const store = newStore()
    for (const name of ['C:\\Users\\Han\\项目\\报告.pptx', '/Users/han/项目/季度 #100%.pptx', '../../traversal.pptx', 'CON.pptx', '报告:*?"<>|.pptx', '长'.repeat(150) + '.pptx']) {
      const copy = await store.openBytes(fixture, name)
      const safe = basename(copy.file)
      assert.equal(dirname(dirname(copy.file)), importsRoot)
      assert(!/[\\/:*?"<>|\u0000-\u001f]/.test(safe))
      assert(Buffer.byteLength(safe, 'utf8') <= 205)
      assert(!/^(?:CON|PRN|AUX|NUL|COM[1-9]|LPT[1-9])\./i.test(safe))
      assert.equal(copy.importInfo.originalName, name.replace(/\\/g, '/').split('/').at(-1))
    }
  })

  await check('import: unsafe IDs cannot escape the managed root or overwrite the source fixture', async () => {
    const store = newStore()
    for (const importId of ['../escape', 'a/b', 'a\\b', '', '..', '.', 'x'.repeat(129), 123]) {
      await assert.rejects(store.openBytes(fixture, 'safe.pptx', { importId }), error => error.code === 'badRequest')
    }
    assert.deepEqual(readFileSync(fixturePath), fixture)
    assert(!existsSync(join(workspace, 'escape')))
  })

  await check('import: pathological display names cannot create huge sidecars or expensive filename truncation', async () => {
    const store = newStore()
    const before = folders()
    await assert.rejects(store.openBytes(fixture, '长'.repeat(2000) + '.pptx'), error => error.code === 'badRequest')
    assert.deepEqual(folders(), before)
  })
} finally {
  for (const store of stores) {
    for (const path of store.decks.keys()) store.history.forget(path)
    store.contexts.clear()
  }
  if (priorRoot === undefined) delete process.env.DSH_PPT_DATA_ROOT
  else process.env.DSH_PPT_DATA_ROOT = priorRoot
  assert.equal(dirname(resolve(workspace)), resolve(tmpdir()))
  assert(basename(workspace).startsWith('dsh-import-host-'))
  rmSync(workspace, { recursive: true, force: true })
}
console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
process.exitCode = failed ? 1 : 0
