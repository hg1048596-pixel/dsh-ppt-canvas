import assert from 'node:assert/strict'
import { copyFileSync, mkdtempSync, readFileSync, rmSync, utimesSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Readable } from 'node:stream'
import { DeckStore } from '../host/deck-store.js'
import { handleRequest } from '../host/api.js'
import { registerTools } from '../host/tools.js'
import { loadPackage, readDeck } from '../host/pptx-read.js'
import { applyPatch } from '../host/pptx-write.js'
import { promoteSlide, renderContentHash, renderSlidePng, findSoffice } from '../host/render.js'
import { readZip, writeZip } from '../host/zip.js'
import { childrenOf, childOf, getAttr, parseXml, serializeXml } from '../host/xml.js'

const fixture = join(dirname(fileURLToPath(import.meta.url)), 'fixtures', 'demo.pptx')
const root = mkdtempSync(join(tmpdir(), 'dsh-region-host-'))
const stores = []
let sequence = 0
let passed = 0
let failed = 0

async function check(name, run) {
  try { await run(); passed++; console.log(`PASS ${name}`) }
  catch (error) { failed++; console.error(`FAIL ${name}: ${error.stack}`) }
}

async function fresh() {
  const file = join(root, `deck-${sequence++}.pptx`)
  copyFileSync(fixture, file)
  const store = new DeckStore()
  stores.push(store)
  await store.open(file)
  return store
}

function request(store, extra = {}) {
  const deck = store.view()
  return {
    selectionMode: 'region', region: { x: 60, y: 180, w: 300, h: 100 },
    slideIndex: 0, deckFile: deck.file, deckRev: deck.rev, deckFingerprint: deck.deckFingerprint, requiresApproval: true,
    instruction: '将框内正文文字改为蓝色',
    screenshot: { mime: 'image/png', width: 1600, height: 900, region: { x: 75, y: 225, w: 375, h: 125 }, renderedBy: 'libreoffice' },
    ...extra,
  }
}

const patch = { summary: '将正文改为蓝色', ops: [{ op: 'setTextStyle', id: 's1:4', color: '#1234AB' }] }

async function http(store, path, body, { method = body === undefined ? 'GET' : 'POST', headers = {} } = {}) {
  const req = Readable.from(body === undefined ? [] : [Buffer.from(JSON.stringify(body))])
  req.method = method
  req.url = `/dsh-ppt/${path}`
  req.headers = { host: '127.0.0.1:19488', 'content-type': 'application/json', ...headers }
  const data = { headers: {}, status: 0, buffer: null }
  const res = {
    setHeader(name, value) { data.headers[name] = value },
    writeHead(status, headers) { data.status = status; Object.assign(data.headers, headers) },
    end(buffer) { data.buffer = buffer },
  }
  await handleRequest(req, res, store, { emit() {} }, { warn() {} })
  if (data.headers['content-type']?.includes('application/json')) data.json = JSON.parse(data.buffer.toString())
  return data
}

try {
  await check('region: derives intersecting elements and canonical slide/image coordinates', async () => {
    const store = await fresh()
    const payload = request(store, { selectedIds: ['s1:6'], elements: [{ id: 's1:6', text: 'forged' }] })
    const context = store.putContext(payload)
    assert.deepEqual(context.selectedIds, ['s1:4'])
    assert.equal(context.elements[0].id, 's1:4')
    assert.equal(context.region.slideWidth, 1280)
    assert.equal(context.region.slideHeight, 720)
    assert.equal(context.region.unit, 'px')
    assert.equal(context.region.normalized.x, 60 / 1280)
    payload.region.x = 999
    context.selectedIds.push('s1:6')
    assert.deepEqual(store.getContext(context.requestId).context.selectedIds, ['s1:4'])
  })

  await check('region: rejects invalid bounds, nonfinite coordinates, wrong document/page and image mapping', async () => {
    const store = await fresh()
    for (const extra of [
      { region: { x: -1, y: 0, w: 20, h: 20 } },
      { region: { x: 0, y: 0, w: 0, h: 20 } },
      { region: { x: 1200, y: 0, w: 100, h: 20 } },
      { region: { x: NaN, y: 0, w: 20, h: 20 } },
      { slideIndex: 1.5 }, { slideIndex: 99 }, { deckFile: join(root, 'other.pptx') },
      { screenshot: { ...request(store).screenshot, region: { x: 0, y: 0, w: 100, h: 100 } } },
      { screenshot: { ...request(store).screenshot, renderedBy: 'dom' } },
    ]) assert.throws(() => store.putContext(request(store, extra)), error => error.code === 'badRequest')
    assert.throws(() => store.putContext(request(store, { deckRev: 44 })), error => error.code === 'staleRev')
    assert.throws(() => store.putContext(request(store, { deckFingerprint: 'old-image-content' })), error => error.code === 'staleRev')
    assert.throws(() => store.putContext(request(store, { instruction: 'x'.repeat(600 * 1024) })), error => error.code === 'badRequest')
  })

  await check('region: rejects cross-region ops, mixed align scope, and unknown request IDs', async () => {
    const store = await fresh()
    const context = store.putContext(request(store))
    await assert.rejects(store.apply({ summary: 'bad', ops: [{ op: 'setFill', id: 's1:6', color: '#123456' }] }, { source: 'ai', requestId: context.requestId }), error => error.code === 'validationFailed')
    await assert.rejects(store.apply({ summary: 'bad', ops: [{ op: 'align', ids: ['s1:4', 's1:6'], mode: 'left' }] }, { source: 'ai', requestId: context.requestId }), error => error.code === 'validationFailed')
    await assert.rejects(store.apply(patch, { source: 'ai' }), error => error.code === 'badRequest')
    await assert.rejects(store.apply(patch, { requestId: 'unknown' }), error => error.code === 'notFound')
  })

  await check('region: candidate leaves original and undo unchanged; confirm writes identical preview bytes once', async () => {
    const store = await fresh()
    const original = readFileSync(store.current.filePath)
    const context = store.putContext(request(store))
    assert.equal(store.proposalView(context.requestId).status, 'waiting')
    const staged = await store.apply(patch, { source: 'ai', requestId: context.requestId })
    assert.equal(staged.pendingApproval, true)
    assert.equal(staged.applied, false)
    assert.deepEqual(readFileSync(store.current.filePath), original)
    assert.equal(store.historyStatus().canUndo, false)
    const proposal = store.proposalView(context.requestId)
    assert.equal(proposal.status, 'ready')
    assert.equal(proposal.baseRev, 0)
    assert.equal(proposal.deck.rev, 1)
    assert.equal(proposal.deck.slides[0].shapes.find(shape => shape.id === 's1:4').text.color, '#1234AB')
    const expected = Buffer.from(store.contexts.get(context.requestId).proposal.buffer)
    const [first, second] = await Promise.all([store.confirmProposal(context.requestId), store.confirmProposal(context.requestId)])
    assert.equal(first.rev, 1)
    assert.equal(second.rev, 1)
    assert.deepEqual(readFileSync(store.current.filePath), expected)
    assert.equal(store.historyStatus().entries.length, 1)
    assert.equal(store.proposalView(context.requestId).status, 'applied')
    await store.undo()
    assert.deepEqual(readFileSync(store.current.filePath), original)
    await store.redo()
    assert.deepEqual(readFileSync(store.current.filePath), expected)
  })

  await check('region: cancellation before/after candidate cannot later write the file', async () => {
    const store = await fresh()
    const original = readFileSync(store.current.filePath)
    const first = store.putContext(request(store))
    await store.apply(patch, { source: 'ai', requestId: first.requestId })
    assert.equal((await store.discardProposal(first.requestId)).status, 'discarded')
    await assert.rejects(store.confirmProposal(first.requestId), error => error.code === 'staleRev')
    const second = store.putContext(request(store))
    await store.discardProposal(second.requestId)
    await assert.rejects(store.apply(patch, { source: 'ai', requestId: second.requestId }), error => error.code === 'staleRev')
    assert.deepEqual(readFileSync(store.current.filePath), original)
  })

  await check('region: switching presentation rejects candidate even when revisions and shape IDs match', async () => {
    const store = await fresh()
    const context = store.putContext(request(store))
    await store.apply(patch, { source: 'ai', requestId: context.requestId })
    const other = join(root, `other-${sequence++}.pptx`)
    copyFileSync(fixture, other)
    await store.open(other)
    assert.equal(store.view().rev, 0)
    await assert.rejects(store.confirmProposal(context.requestId), error => error.code === 'staleRev')
    assert.equal(store.proposalView(context.requestId).status, 'stale')
    assert.deepEqual(readFileSync(other), readFileSync(fixture))
  })

  await check('region: undo and new branch invalidate old proposals despite revision reuse', async () => {
    const store = await fresh()
    await store.apply({ summary: 'first', ops: [{ op: 'setFill', id: 's1:2', color: '#112233' }] })
    const context = store.putContext(request(store))
    await store.apply(patch, { source: 'ai', requestId: context.requestId })
    await store.undo()
    await store.apply({ summary: 'branch', ops: [{ op: 'setFill', id: 's1:2', color: '#334455' }] })
    assert.equal(store.view().rev, context.deckRev)
    await assert.rejects(store.confirmProposal(context.requestId), error => error.code === 'staleRev')
  })

  await check('region: expired context cannot produce or confirm a proposal', async () => {
    const store = await fresh()
    const context = store.putContext(request(store))
    store.contexts.get(context.requestId).createdAt -= 31 * 60 * 1000
    await assert.rejects(store.apply(patch, { requestId: context.requestId }), error => error.code === 'staleRev')
    assert.throws(() => store.getContext(context.requestId), error => error.code === 'staleRev')
    assert.equal(store.proposalView(context.requestId).status, 'stale')
  })

  await check('region: screenshot fingerprint rejects a new branch before context is captured', async () => {
    const store = await fresh()
    await store.apply({ summary: 'first', ops: [{ op: 'setFill', id: 's1:2', color: '#112233' }] })
    const screenshotContext = request(store)
    const status = await http(store, 'api/status')
    assert.equal(status.json.value.deckFingerprint, screenshotContext.deckFingerprint)
    assert.match(screenshotContext.deckFingerprint, /^[a-f0-9]{64}$/)
    await store.undo()
    await store.apply({ summary: 'branch', ops: [{ op: 'setFill', id: 's1:2', color: '#778899' }] })
    assert.equal(store.view().rev, screenshotContext.deckRev)
    assert.throws(() => store.putContext(screenshotContext), error => error.code === 'staleRev')
  })

  await check('region: external overwrite with unchanged mtime cannot be overwritten by confirmation', async () => {
    const store = await fresh()
    const context = store.putContext(request(store))
    await store.apply(patch, { requestId: context.requestId, source: 'ai' })
    const external = applyPatch(store.current.buffer, store.current.deck, store.current.filePath, { summary: 'external', ops: [{ op: 'setFill', id: 's1:2', color: '#ABCDEF' }] }).buffer
    const mtime = store.current.mtimeMs
    writeFileSync(store.current.filePath, external)
    utimesSync(store.current.filePath, new Date(mtime), new Date(mtime))
    await assert.rejects(store.confirmProposal(context.requestId), error => error.code === 'staleFile')
    assert.deepEqual(readFileSync(store.current.filePath), Buffer.from(external))
  })

  await check('region: render source checks exact document/version and abandoned candidates', async () => {
    const store = await fresh()
    assert.throws(() => store.renderSource({ file: join(root, 'wrong.pptx'), rev: 0 }), error => error.code === 'staleDeck')
    assert.throws(() => store.renderSource({ file: store.current.filePath, rev: 99 }), error => error.code === 'staleRev')
    assert.throws(() => store.renderSource({ fingerprint: 'different-document-content' }), error => error.code === 'staleRev')
    const context = store.putContext(request(store))
    await store.apply(patch, { requestId: context.requestId })
    const source = store.renderSource({ requestId: context.requestId, file: store.current.filePath, rev: 0 })
    assert.deepEqual(source.buffer, store.contexts.get(context.requestId).proposal.buffer)
    await store.discardProposal(context.requestId)
    assert.throws(source.validate, error => error.code === 'staleRev')
  })

  await check('region: HTTP proposal/confirm/discard follow review flow and require JSON/allowed origin', async () => {
    const store = await fresh()
    const created = await http(store, 'api/context', request(store))
    assert.equal(created.status, 200)
    const requestId = created.json.value.requestId
    assert.equal((await http(store, `api/proposal?requestId=${requestId}`)).json.value.status, 'waiting')
    const staged = await http(store, 'api/apply', { patch, requestId, source: 'ai' })
    assert.equal(staged.json.value.pendingApproval, true)
    assert.equal((await http(store, `api/proposal?requestId=${requestId}`)).json.value.status, 'ready')
    const forbidden = await http(store, 'api/confirm', { requestId }, { headers: { origin: 'https://example.invalid' } })
    assert.equal(forbidden.status, 403)
    assert.equal((await http(store, 'api/confirm', { requestId }, { headers: { 'content-type': 'text/plain' } })).status, 415)
    assert.equal((await http(store, 'api/confirm', { requestId })).json.value.applied, true)
    assert.equal((await http(store, 'api/confirm', { requestId })).json.value.rev, 1)
    const next = store.putContext(request(store))
    assert.equal((await http(store, 'api/discard', { requestId: next.requestId })).json.value.status, 'discarded')
  })

  await check('region: model apply exposes pending approval and never an approval tool', async () => {
    const store = await fresh()
    const definitions = []
    const events = []
    registerTools({ register(definition) { definitions.push(definition); return () => {} } }, store, { emit(event) { events.push(event) } }, console)
    assert.equal(definitions.length, 4)
    assert(!definitions.some(tool => /confirm|approve/.test(tool.name)))
    const context = store.putContext(request(store))
    const result = await definitions.find(tool => tool.name === 'ppt_canvas_apply').execute({ requestId: context.requestId, patch })
    assert.equal(result.pendingApproval, true)
    assert(events.some(event => event.type === 'proposal-ready'))
    assert(!events.some(event => event.type === 'applied'))
    assert.equal(store.view().rev, 0)
  })

  await check('region: ready proposal count is bounded and older previews become stale', async () => {
    const store = await fresh()
    const ids = []
    for (let i = 0; i < 5; i++) {
      const context = store.putContext(request(store))
      ids.push(context.requestId)
      await store.apply(patch, { requestId: context.requestId })
    }
    assert.equal(store.proposalView(ids[0]).status, 'stale')
    assert.equal([...store.contexts.values()].filter(entry => entry.proposal?.status === 'ready').length, 4)
  })

  await check('region: model cannot bypass waiting/ready review using an old normal context or history', async () => {
    const store = await fresh()
    await store.apply({ summary: 'manual', ops: [{ op: 'setFill', id: 's1:2', color: '#123456' }] })
    const normal = store.putContext({ selectionMode: 'elements', selectedIds: ['s1:4'] })
    const context = store.putContext(request(store))
    const before = readFileSync(store.current.filePath)
    const definitions = []
    registerTools({ register(definition) { definitions.push(definition); return () => {} } }, store, { emit() {} }, console)
    const aiApply = definitions.find(tool => tool.name === 'ppt_canvas_apply')
    const aiHistory = definitions.find(tool => tool.name === 'ppt_canvas_history')
    assert.equal(store.hasPendingRegion(), true)
    await assert.rejects(aiApply.execute({ patch, requestId: normal.requestId }), error => error.code === 'badRequest')
    await assert.rejects(aiHistory.execute({ action: 'undo' }), error => error.code === 'badRequest')
    await assert.rejects(aiHistory.execute({ action: 'redo' }), error => error.code === 'badRequest')
    assert.equal((await aiHistory.execute({ action: 'status' })).rev, 1)
    assert.deepEqual(readFileSync(store.current.filePath), before)
    assert.equal((await aiApply.execute({ patch, requestId: context.requestId })).pendingApproval, true)
    await assert.rejects(aiApply.execute({ patch, requestId: normal.requestId }), error => error.code === 'badRequest')
    await assert.rejects(aiHistory.execute({ action: 'undo' }), error => error.code === 'badRequest')
    assert.equal((await store.confirmProposal(context.requestId)).applied, true)
    assert.equal(store.hasPendingRegion(), false)
    assert.equal((await aiHistory.execute({ action: 'undo' })).rev, 1)
  })

  await check('region: UI undo stays available while model history is blocked', async () => {
    const store = await fresh()
    await store.apply({ summary: 'manual', ops: [{ op: 'setFill', id: 's1:2', color: '#123456' }] })
    const context = store.putContext(request(store))
    assert.equal(store.hasPendingRegion(), true)
    assert.equal((await store.undo()).rev, 0)
    assert.equal(store.proposalView(context.requestId).status, 'stale')
    assert.equal(store.hasPendingRegion(), false)
  })

  await check('region: expired waiting or ready requests can be discarded without locking the UI', async () => {
    const store = await fresh()
    const waiting = store.putContext(request(store))
    store.contexts.get(waiting.requestId).createdAt -= 31 * 60 * 1000
    assert.equal((await store.discardProposal(waiting.requestId)).status, 'discarded')
    assert.equal(store.proposalView(waiting.requestId).status, 'discarded')
    const ready = store.putContext(request(store))
    await store.apply(patch, { requestId: ready.requestId, source: 'ai' })
    store.contexts.get(ready.requestId).createdAt -= 31 * 60 * 1000
    assert.equal((await store.discardProposal(ready.requestId)).status, 'discarded')
    await assert.rejects(store.confirmProposal(ready.requestId), error => error.code === 'staleRev')
    assert.equal(store.hasPendingRegion(), false)
    assert.equal(store.view().rev, 0)
  })

  await check('region: applied result survives TTL and retries never replay saved bytes', async () => {
    const store = await fresh()
    const context = store.putContext(request(store))
    await store.apply(patch, { requestId: context.requestId, source: 'ai' })
    await store.confirmProposal(context.requestId)
    store.contexts.get(context.requestId).createdAt -= 31 * 60 * 1000
    // Creating another request runs the normal TTL sweep; the applied receipt must remain.
    store.putContext(request(store))
    assert.equal(store.proposalView(context.requestId).status, 'applied')
    assert.equal(store.proposalView(context.requestId).deck.rev, 1)
    await store.apply({ summary: 'manual after approval', ops: [{ op: 'setFill', id: 's1:2', color: '#998877' }] })
    const later = readFileSync(store.current.filePath)
    assert.equal((await store.confirmProposal(context.requestId)).rev, 1)
    assert.deepEqual(readFileSync(store.current.filePath), later)
  })

  await check('region: save succeeds with a visible warning when undo history fails', async () => {
    const store = await fresh()
    const context = store.putContext(request(store))
    await store.apply(patch, { requestId: context.requestId, source: 'ai' })
    const expected = Buffer.from(store.contexts.get(context.requestId).proposal.buffer)
    store.history.push = () => { throw new Error('simulated snapshot disk failure') }
    const confirmed = await store.confirmProposal(context.requestId)
    assert.equal(confirmed.applied, true)
    assert.equal(confirmed.rev, 1)
    assert(confirmed.warnings.some(warning => warning.code === 'historyUnavailable'))
    assert.equal(store.historyStatus().canUndo, false)
    assert.equal(store.view().rev, 1)
    assert.equal(store.proposalView(context.requestId).status, 'applied')
    assert.deepEqual(readFileSync(store.current.filePath), expected)
    assert(store.proposalView(context.requestId).warnings.some(warning => warning.code === 'historyUnavailable'))
    assert.equal((await store.confirmProposal(context.requestId)).rev, 1)
    assert.deepEqual(readFileSync(store.current.filePath), expected)
  })

  await check('render: truly reordered presentation promotes into its displayed first part', async () => {
    const entries = readZip(readFileSync(fixture))
    const presentation = parseXml(Buffer.from(entries.get('ppt/presentation.xml')).toString('utf8'))
    const list = childOf(presentation, 'p:sldIdLst')
    const slides = childrenOf(list, 'p:sldId')
    list.children = [slides[2], slides[0], slides[1]]
    entries.set('ppt/presentation.xml', Buffer.from(serializeXml(presentation)))
    const bytes = writeZip([...entries].map(([name, data]) => ({ name, data })))
    const pkg = loadPackage(bytes)
    assert.deepEqual(pkg.slideParts, ['ppt/slides/slide3.xml', 'ppt/slides/slide1.xml', 'ppt/slides/slide2.xml'])
    const promoted = promoteSlide(pkg.entries, 2, pkg.slideParts)
    assert.deepEqual(promoted.entries.get(pkg.slideParts[0]), pkg.entries.get(pkg.slideParts[1]))
    assert.deepEqual(promoted.entries.get('ppt/presentation.xml'), pkg.entries.get('ppt/presentation.xml'))
    if (findSoffice()) {
      const file = join(root, 'reordered-render.pptx')
      const actual = await renderSlidePng({ file, entries: pkg.entries, page: 2, width: 451, slideParts: pkg.slideParts, rawOf: pkg.rawOf })
      const originalPkg = loadPackage(readFileSync(fixture))
      const expected = await renderSlidePng({ file: `${file}.reference`, entries: originalPkg.entries, page: 1, width: 451, slideParts: originalPkg.slideParts, rawOf: originalPkg.rawOf })
      assert.deepEqual(actual.buffer, expected.buffer, 'reordered page 2 must render the original slide 1')
    }
  })

  await check('render: theme/media/relationships affect cache identity without changing slide XML', async () => {
    const entries = readZip(readFileSync(fixture))
    const base = renderContentHash(entries)
    for (const name of ['ppt/theme/theme1.xml', 'ppt/slides/_rels/slide1.xml.rels', [...entries.keys()].find(key => key.startsWith('ppt/media/'))]) {
      const changed = new Map(entries)
      changed.set(name, Buffer.concat([Buffer.from(changed.get(name)), Buffer.from('changed')]))
      assert.notEqual(renderContentHash(changed), base)
      assert.deepEqual(changed.get('ppt/slides/slide1.xml'), entries.get('ppt/slides/slide1.xml'))
    }
  })
} finally {
  for (const store of stores) {
    for (const file of store.decks.keys()) store.history.forget(file)
    store.current = null
    store.contexts.clear()
  }
  rmSync(root, { recursive: true, force: true })
}

console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
process.exitCode = failed ? 1 : 0
