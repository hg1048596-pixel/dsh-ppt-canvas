// Pure file-intake tests: real browser File/FileReader via jsdom; no DSH,
// native profile, model call or filesystem write is required.
import assert from 'node:assert/strict'
import { JSDOM } from 'jsdom'
import { createPptImport } from '../client/import.js'

const windows = []
let passed = 0, failed = 0
async function check(name, run) {
  try { await run(); passed++; console.log(`PASS import client: ${name}`) }
  catch (failure) { failed++; console.error(`FAIL import client: ${name}: ${failure.stack}`) }
}
function browser() {
  const dom = new JSDOM('<!doctype html><body></body>', { url: 'http://127.0.0.1/' })
  windows.push(dom.window)
  return { win: dom.window, doc: dom.window.document }
}
const fileOf = (win, bytes = Buffer.from('actual PPTX bytes'), name = '中文 演示.pptx') => new win.File([bytes], name, { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' })
const transfer = (files = [], values = {}, items = []) => ({ files, items, types: files.length || items.length ? ['Files'] : Object.keys(values), getData: type => values[type] ?? '' })
const eventOf = dataTransfer => ({ dataTransfer, prevented: 0, stopped: 0, preventDefault() { this.prevented++ }, stopPropagation() { this.stopped++ } })
function storeOf(initial = {}) {
  let state = { open: false, dragDepth: 0, askPath: false, error: null, deck: { file: 'existing.pptx' }, annotations: [{ instruction: 'keep this requirement' }], ...initial }
  return { get: () => state, set: patch => { state = { ...state, ...(typeof patch === 'function' ? patch(state) : patch) } } }
}

try {
  await check('a real File without any path produces an importable byte target', () => {
    const env = browser(), intake = createPptImport(env), file = fileOf(env.win)
    assert.equal(file.path, undefined)
    assert.equal(intake.resolveFilePath(file), null)
    assert.equal(intake.extractDroppedPath({ dataTransfer: transfer([file]) }), null)
    const list = [file], snapshot = intake.snapshotDrop({ dataTransfer: transfer(list) })
    list.length = 0
    assert.equal(snapshot.files[0], file, 'drop access must be snapshotted before async work')
    assert.deepEqual(intake.validateDrop(snapshot), { kind: 'bytes', file, name: file.name })
  })

  await check('the Desktop host-path bridge receives the actual File and overrides legacy metadata', () => {
    const env = browser(), intake = createPptImport(env), file = fileOf(env.win)
    Object.defineProperty(file, 'path', { value: 'C:/legacy/wrong.pptx' })
    let received
    env.win.__DSH_HOST_PATHS__ = { pathFor(value) { received = value; return '/Users/han/工作 项目/报告.pptx' } }
    const result = intake.validateDrop({ files: [file], paths: [] })
    assert.equal(received, file)
    assert.equal(result.kind, 'path'); assert.equal(result.path, '/Users/han/工作 项目/报告.pptx')
  })

  await check('a failed or invalid native bridge falls back to a valid legacy path, then to bytes', () => {
    const env = browser(), intake = createPptImport(env), legacy = fileOf(env.win), web = fileOf(env.win)
    Object.defineProperty(legacy, 'path', { value: 'D:/工作/deck.pptx' })
    env.win.__DSH_HOST_PATHS__ = { pathFor() { throw new Error('no native backing File') } }
    assert.equal(intake.resolveFilePath(legacy), 'D:/工作/deck.pptx')
    assert.equal(intake.validateDrop({ files: [web], paths: [] }).kind, 'bytes')
    env.win.__DSH_HOST_PATHS__ = { pathFor: () => 'a-relative-name.pptx' }
    assert.equal(intake.resolveFilePath(legacy), 'D:/工作/deck.pptx')
    assert.equal(intake.resolveFilePath(web), null)
  })

  await check('names, browser fakepath and relative paths cannot be mistaken for a real location', () => {
    const env = browser(), intake = createPptImport(env), file = fileOf(env.win, Buffer.from('file'), 'C:/invented/name.pptx')
    Object.defineProperty(file, 'path', { value: 'C:/fakepath/name.pptx' })
    assert.equal(intake.resolveFilePath(file), null)
    assert.equal(intake.validateDrop({ files: [file], paths: [] }).kind, 'bytes')
    for (const value of ['deck.pptx', 'folder/deck.pptx', 'https://example.com/deck.pptx', 'http://localhost/C:/deck.pptx']) {
      assert.equal(intake.extractDroppedPath({ dataTransfer: transfer([], { 'text/plain': value }) }), null)
    }
  })

  await check('Windows, UNC, Mac file URLs and raw POSIX paths retain encoded Unicode and spaces correctly', () => {
    const intake = createPptImport(browser()), bs = String.fromCharCode(92)
    const cases = [
      ['file:///C:/%E5%B7%A5%E4%BD%9C/deck%20one.pptx', 'C:/工作/deck one.pptx'],
      ['file://localhost/Users/han/%E6%8A%A5%E5%91%8A%20%23100%25.pptx', '/Users/han/报告 #100%.pptx'],
      ['file:///Users/han/工作%20项目/报告.pptx', '/Users/han/工作 项目/报告.pptx'],
      ['file://server/share/%E6%8A%A5%E5%91%8A%20one.pptx', bs + bs + 'server' + bs + 'share' + bs + '报告 one.pptx'],
      [bs + bs + 'server' + bs + 'share' + bs + '报告.pptx', bs + bs + 'server' + bs + 'share' + bs + '报告.pptx'],
      ['/Users/han/工作 项目/报告.pptx', '/Users/han/工作 项目/报告.pptx'],
    ]
    for (const [raw, expected] of cases) {
      const result = intake.extractDroppedPath({ dataTransfer: transfer([], { 'text/uri-list': raw }) })
      assert.equal(result?.path, expected, raw)
      assert.equal(intake.validateDrop({ files: [], paths: [result] }).kind, 'path')
    }
  })

  await check('URI-list comments are ignored and duplicate Windows representations count as one file', () => {
    const intake = createPptImport(browser()), bs = String.fromCharCode(92)
    const snapshot = intake.snapshotDrop({ dataTransfer: transfer([], {
      'text/uri-list': '# native file drag\r\nfile:///C:/Work/deck%20one.pptx\r\n',
      'text/plain': 'c:' + bs + 'work' + bs + 'deck one.pptx',
    }) })
    assert.equal(snapshot.paths.length, 1)
    assert.equal(intake.validateDrop(snapshot).path, 'C:/Work/deck one.pptx')
  })

  await check('untrusted drag text cannot replace or add to a real File', () => {
    const env = browser(), intake = createPptImport(env), file = fileOf(env.win)
    const snapshot = intake.snapshotDrop({ dataTransfer: transfer([file], { 'text/uri-list': 'file:///Users/other/secret.pptx' }) })
    assert.equal(snapshot.paths.length, 0)
    assert.equal(intake.validateDrop(snapshot).file, file)
  })

  await check('DataTransfer.items provides real File fallback and detects a directory without reading it', () => {
    const env = browser(), intake = createPptImport(env), file = fileOf(env.win)
    const snapshot = intake.snapshotDrop({ dataTransfer: transfer([], {}, [{ kind: 'file', getAsFile: () => file }]) })
    assert.equal(intake.validateDrop(snapshot).file, file)
    const folder = intake.snapshotDrop({ dataTransfer: transfer([], {}, [{ kind: 'file', webkitGetAsEntry: () => ({ isDirectory: true, name: 'folder.pptx' }), getAsFile: () => null }]) })
    assert.throws(() => intake.validateDrop(folder), failure => failure.code === 'directoryNotSupported')
  })

  await check('multiple real files or URI-list entries are rejected as a whole', () => {
    const env = browser(), intake = createPptImport(env), files = [fileOf(env.win), fileOf(env.win, Buffer.from('two'), 'two.pptx')]
    assert.throws(() => intake.validateDrop({ files, paths: [] }), failure => failure.code === 'multipleFiles')
    const snapshot = intake.snapshotDrop({ dataTransfer: transfer([], { 'text/uri-list': 'file:///Users/a.pptx\nfile:///Users/b.pptx' }) })
    assert.throws(() => intake.validateDrop(snapshot), failure => failure.code === 'multipleFiles')
  })

  await check('old PPT, unsupported, empty and oversized files fail before any file read', async () => {
    const env = browser(), intake = createPptImport(env)
    const cases = [['old.ppt', 20, 'oldPpt'], ['image.png', 20, 'unsupportedFile'], ['empty.pptx', 0, 'emptyFile'], ['huge.pptx', intake.MAX_FILE_BYTES + 1, 'fileTooLarge']]
    for (const [name, size, code] of cases) {
      const file = { name, size, arrayBuffer() { throw new Error('must not read') } }
      assert.throws(() => intake.validateDrop({ files: [file], paths: [] }), failure => failure.code === code)
      await assert.rejects(intake.readFile(file), failure => failure.code === code)
    }
    assert.equal(intake.validateDrop({ files: [{ name: 'limit.PPTX', size: intake.MAX_FILE_BYTES }], paths: [] }).kind, 'bytes')
  })

  await check('FileReader imports the exact binary bytes with canonical base64', async () => {
    const env = browser(), intake = createPptImport(env), bytes = Buffer.from([0, 255, 18, 128, 10, 13, 65, 0, 191])
    const file = fileOf(env.win, bytes)
    assert.deepEqual(await intake.readFile(file), { name: file.name, content: bytes.toString('base64') })
  })

  await check('arrayBuffer fallback uses bounded chunks and retains all bytes across chunk boundaries', async () => {
    const bytes = Buffer.from(Array.from({ length: 90001 }, (_, i) => i % 256))
    const file = { name: 'chunked.pptx', size: bytes.length, arrayBuffer: async () => bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.length) }
    const intake = createPptImport({ win: { btoa: globalThis.btoa } })
    assert.deepEqual(await intake.readFile(file), { name: file.name, content: bytes.toString('base64') })
  })

  await check('FileReader errors, cancellation and invalid/truncated base64 reject with actionable errors', async () => {
    const env = browser(), file = fileOf(env.win, Buffer.from([0, 0]))
    for (const mode of ['error', 'abort', 'bad-format', 'truncated', 'noncanonical']) {
      const Reader = class {
        readAsDataURL() { queueMicrotask(() => {
          if (mode === 'error') return this.onerror?.()
          if (mode === 'abort') return this.onabort?.()
          this.result = mode === 'bad-format' ? 'not-an-image-or-file' : mode === 'truncated' ? 'data:application/octet-stream;base64,AA==' : 'data:application/octet-stream;base64,AAB='
          this.onload?.()
        }) }
      }
      const intake = createPptImport({ win: { FileReader: Reader } })
      await assert.rejects(intake.readFile(file), failure => failure.code === (mode === 'abort' ? 'readAborted' : 'readFailed'))
    }
  })

  await check('the file picker returns a real File immediately and removes its hidden input', async () => {
    const env = browser(), file = fileOf(env.win), create = env.doc.createElement.bind(env.doc)
    env.doc.createElement = tag => {
      const node = create(tag)
      node.click = () => { Object.defineProperty(node, 'files', { value: [file] }); node.dispatchEvent(new env.win.Event('change')) }
      return node
    }
    const intake = createPptImport(env)
    assert.deepEqual(await intake.pickFile(), { file, name: file.name })
    assert.equal(env.doc.querySelectorAll('input[type=file]').length, 0)
  })

  await check('native picker cancellation resolves null and cleans the DOM', async () => {
    const env = browser(), create = env.doc.createElement.bind(env.doc)
    env.doc.createElement = tag => { const node = create(tag); node.click = () => node.dispatchEvent(new env.win.Event('cancel')); return node }
    assert.equal(await createPptImport(env).pickFile(), null)
    assert.equal(env.doc.querySelectorAll('input[type=file]').length, 0)
  })

  await check('focus fallback handles both cancellation and a selected File without racing file decoding', async () => {
    for (const hasFile of [false, true]) {
      const env = browser(), file = fileOf(env.win), timers = [], cleared = [], create = env.doc.createElement.bind(env.doc)
      env.win.setTimeout = fn => { timers.push(fn); return timers.length }
      env.win.clearTimeout = id => cleared.push(id)
      env.doc.createElement = tag => {
        const node = create(tag)
        Object.defineProperty(node, 'files', { value: hasFile ? [file] : [] })
        node.click = () => env.win.dispatchEvent(new env.win.Event('focus'))
        return node
      }
      const pending = createPptImport(env).pickFile()
      assert.equal(timers.length, 1)
      timers[0]()
      assert.deepEqual(await pending, hasFile ? { file, name: file.name } : null)
      assert(cleared.includes(1))
      assert.equal(env.doc.querySelectorAll('input[type=file]').length, 0)
      env.win.dispatchEvent(new env.win.Event('focus'))
      assert.equal(timers.length, 1, 'the focus listener must be removed after completion')
    }
  })

  await check('unavailable native picker fails without leaving an input or unresolved promise', async () => {
    const intake = createPptImport({ win: {}, doc: { createElement() { throw new Error('DOM denied') } } })
    await assert.rejects(intake.pickFile(), failure => failure.code === 'pickerUnavailable')
  })

  await check('protected file drags are accepted without accessing bytes or promising a filename', () => {
    const env = browser(), intake = createPptImport(env), store = storeOf(), handlers = intake.useDropSurface({ store })
    let accessed = false
    const protectedDrag = { files: [], types: ['Files'], items: [{ kind: 'file', getAsFile() { accessed = true; throw new Error('protected') } }], getData: () => '' }
    const enter = eventOf(protectedDrag), over = eventOf(protectedDrag)
    handlers.onDragEnter(enter); handlers.onDragOver(over)
    assert.equal(accessed, false)
    assert.equal(enter.prevented, 1); assert.equal(enter.stopped, 1)
    assert.equal(store.get().dragDepth, 1); assert.equal(store.get().dropHint, null)
    assert.equal(protectedDrag.dropEffect, 'copy')
    handlers.onDragLeave(eventOf(protectedDrag)); assert.equal(store.get().dragDepth, 0)
  })

  await check('an expanded or collapsed surface queues the same real File without opening a path dialog', () => {
    for (const open of [false, true]) {
      const env = browser(), intake = createPptImport(env), file = fileOf(env.win)
      const store = storeOf({ open, askPath: true, pptPrompt: { text: 'old prompt' } }), before = store.get()
      const event = eventOf(transfer([file]))
      intake.useDropSurface({ store }).onDrop(event)
      assert.equal(event.prevented, 1); assert.equal(event.stopped, 1)
      assert.equal(store.get().open, true); assert.equal(store.get().askPath, false); assert.equal(store.get().pptPrompt, null)
      assert.equal(store.get().pendingImport.files[0], file)
      assert.equal(store.get().deck, before.deck); assert.equal(store.get().annotations, before.annotations)
    }
  })

  await check('invalid drops show an error and expand without losing the current deck or requirements', () => {
    const env = browser(), intake = createPptImport(env), store = storeOf(), before = store.get()
    intake.useDropSurface({ store }).onDrop(eventOf(transfer([fileOf(env.win, Buffer.from('old'), 'old.ppt')])))
    assert.equal(store.get().open, true); assert.match(store.get().error, /旧版.*另存为/)
    assert.equal(store.get().pendingImport, undefined); assert.equal(store.get().askPath, false)
    assert.equal(store.get().deck, before.deck); assert.equal(store.get().annotations, before.annotations)
  })

  await check('AI batches, waiting, saves and in-flight opens reject a new drop without replacing queued work', () => {
    const env = browser(), intake = createPptImport(env), file = fileOf(env.win)
    for (const busy of [{ annotationBatch: { id: 'batch' } }, { pendingRequestId: 'request' }, { sending: true }, { proposal: { status: 'ready' } }, { saving: true }, { loading: true }, { pendingImport: { files: ['already queued'], paths: [] } }]) {
      const store = storeOf(busy), before = store.get()
      intake.useDropSurface({ store }).onDrop(eventOf(transfer([file])))
      assert.equal(store.get().open, true); assert(store.get().error)
      assert.equal(store.get().pendingImport, before.pendingImport)
      assert.equal(store.get().deck, before.deck); assert.equal(store.get().annotations, before.annotations)
      for (const key of Object.keys(busy)) assert.equal(store.get()[key], before[key])
    }
  })

  await check('ordinary text and web URLs are left to the host; pending edits are delegated to the import action', () => {
    const env = browser(), intake = createPptImport(env), store = storeOf({ editingId: 'text-id', geometryPreview: { id: 'shape' } })
    const handlers = intake.useDropSurface({ store })
    for (const raw of ['ordinary selected text', 'https://example.com/deck.pptx', 'deck.pptx']) {
      const event = eventOf(transfer([], { 'text/plain': raw }))
      handlers.onDragEnter(event); handlers.onDragOver(event); handlers.onDrop(event)
      assert.equal(event.prevented, 0); assert.equal(event.stopped, 0)
      assert.equal(store.get().pendingImport, undefined)
    }
    const file = fileOf(env.win)
    handlers.onDrop(eventOf(transfer([file])))
    assert.equal(store.get().pendingImport.files[0], file)
    assert.equal(store.get().editingId, 'text-id', 'only the owning import action can commit or reject an editor draft')
  })
} finally { for (const win of windows) win.close() }

console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
process.exitCode = failed ? 1 : 0
