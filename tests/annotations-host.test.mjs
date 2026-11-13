import assert from 'node:assert/strict'
import { copyFileSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join } from 'node:path'
import { fileURLToPath } from 'node:url'
import { Readable } from 'node:stream'
import { DeckStore } from '../host/deck-store.js'
import { handleRequest } from '../host/api.js'
import { registerTools } from '../host/tools.js'
import { shapeBounds } from '../host/region-context.js'
import { readZip, writeZip } from '../host/zip.js'
import { parseXml, childOf, childrenOf, serializeXml } from '../host/xml.js'

const fixture = join(dirname(fileURLToPath(import.meta.url)), 'fixtures', 'demo.pptx')
const directory = mkdtempSync(join(tmpdir(), 'dsh-annotations-'))
const stores = []
let sequence = 0
let passed = 0
let failed = 0
async function check(name, run) {
  try { await run(); passed++; console.log(`PASS ${name}`) }
  catch (error) { failed++; console.error(`FAIL ${name}: ${error.stack}`) }
}
async function fresh() {
  const file = join(directory, `deck-${sequence++}.pptx`)
  copyFileSync(fixture, file)
  const store = new DeckStore()
  stores.push(store)
  await store.open(file)
  return store
}
function annotation(store, index, slideIndex = 0, target) {
  const slide = store.view().slides[slideIndex]
  return { annotationId: `annotation-${index}`, number: index, slideId: slide.id, instruction: `修改第 ${index} 处`,
    target: target ?? { kind: 'element', elementId: slide.shapes.find(shape => shape.kind === 'text').id }, screenshotId: `shot-${slide.id}` }
}
function request(store, annotations = [annotation(store, 1), annotation(store, 2, 1)]) {
  const deck = store.view()
  const screenshots = new Map()
  for (const item of annotations) {
    const slide = deck.slides.find(slide => slide.id === item.slideId)
    let bounds = item.target.rect
    if (item.target.kind === 'element') {
      bounds = shapeBounds(slide.shapes.find(shape => shape.id === item.target.elementId))
      const right = Math.min(deck.slideWidth, bounds.x + bounds.w)
      const bottom = Math.min(deck.slideHeight, bounds.y + bounds.h)
      bounds = { x: Math.max(0, bounds.x), y: Math.max(0, bounds.y), w: right - Math.max(0, bounds.x), h: bottom - Math.max(0, bounds.y) }
    }
    if (!screenshots.has(item.screenshotId)) screenshots.set(item.screenshotId, { screenshotId: item.screenshotId, slideId: item.slideId,
      imageIndex: screenshots.size + 1, width: 1600, height: 900, mime: 'image/png', renderedBy: 'libreoffice', markers: [] })
    screenshots.get(item.screenshotId).markers.push({ annotationId: item.annotationId, number: item.number,
      rect: { x: bounds.x * 1600 / deck.slideWidth, y: bounds.y * 900 / deck.slideHeight, w: bounds.w * 1600 / deck.slideWidth, h: bounds.h * 900 / deck.slideHeight } })
  }
  return { selectionMode: 'annotations', deckFile: deck.file, deckRev: deck.rev, deckFingerprint: deck.deckFingerprint,
    annotations, screenshots: [...screenshots.values()] }
}
function patchFor(context, changes) {
  return { summary: '整批批注修改', ops: changes ?? context.annotations.map(item => ({ op: 'setTextStyle', id: item.target.elementId, color: '#1234AB', annotationId: item.annotationId })),
    annotationResults: context.annotations.map(item => ({ annotationId: item.annotationId, status: 'changed' })) }
}
async function http(store, path, body) {
  const req = Readable.from(body === undefined ? [] : [Buffer.from(JSON.stringify(body))])
  req.method = body === undefined ? 'GET' : 'POST'
  req.url = `/dsh-ppt/${path}`
  req.headers = { host: '127.0.0.1:19488', 'content-type': 'application/json' }
  const data = { headers: {}, events: [] }
  await handleRequest(req, { setHeader(name, value) { data.headers[name] = value },
    writeHead(status, headers) { data.status = status; Object.assign(data.headers, headers) }, end(buffer) { data.payload = JSON.parse(buffer.toString()) } }, store,
  { emit(event) { data.events.push(event) } }, { warn() {} })
  return data
}

try {
  await check('annotations: cross-page canonical context derives per-item scope and deduplicates elements', async () => {
    const store = await fresh()
    const input = request(store)
    input.selectedIds = ['forged']
    input.elements = [{ id: 'forged' }]
    input.annotations[0].selectedIds = [input.annotations[1].target.elementId]
    const context = store.putContext(input)
    assert.equal(context.requiresApproval, true)
    assert.deepEqual(context.annotations.map(item => item.slideId), ['s1', 's2'])
    assert.deepEqual(context.annotations[0].selectedIds, [input.annotations[0].target.elementId])
    assert.equal(context.elements.length, 2)
    const repeated = store.putContext(request(store, [annotation(store, 10), annotation(store, 11)]))
    assert.equal(repeated.elements.length, 1)
    assert.equal(repeated.screenshots.length, 1)
    assert.equal(repeated.annotations.length, 2)
    context.annotations[0].selectedIds.push('forged')
    assert(!store.getContext(context.requestId).context.annotations[0].selectedIds.includes('forged'))
  })

  await check('annotations: stable slide IDs survive presentation reordering', async () => {
    const store = await fresh()
    const entries = readZip(store.current.buffer)
    const tree = parseXml(Buffer.from(entries.get('ppt/presentation.xml')).toString('utf8'))
    const list = childOf(tree, 'p:sldIdLst')
    const pages = childrenOf(list, 'p:sldId')
    list.children = [pages[2], pages[0], pages[1]]
    entries.set('ppt/presentation.xml', Buffer.from(serializeXml(tree)))
    writeFileSync(store.current.filePath, writeZip([...entries].map(([name, data]) => ({ name, data }))))
    await store.reload()
    const context = store.putContext(request(store))
    assert.equal(context.annotations[0].slideId, 's3')
    assert.equal(context.annotations[0].slideIndex, 0)
    assert.equal(context.annotations[1].slideId, 's1')
  })

  await check('annotations: region targeting and pixel markers use authoritative slide geometry', async () => {
    const store = await fresh()
    const input = request(store, [annotation(store, 1, 0, { kind: 'region', rect: { x: 60, y: 180, w: 300, h: 100 } })])
    const context = store.putContext(input)
    assert.deepEqual(context.annotations[0].selectedIds, ['s1:4'])
    assert.deepEqual(context.annotations[0].bounds, { x: 60, y: 180, w: 300, h: 100 })
    input.screenshots[0].markers[0].rect.x += 10
    assert.throws(() => store.putContext(input), error => error.code === 'badRequest')
  })

  await check('annotations: malformed IDs, markers, targets and screenshot bytes are rejected', async () => {
    const store = await fresh()
    const changes = [
      body => { body.annotations[1].annotationId = body.annotations[0].annotationId },
      body => { body.annotations[1].number = body.annotations[0].number },
      body => { body.annotations[0].instruction = '  ' },
      body => { body.annotations[0].slideId = 's999' },
      body => { body.annotations[0].target.elementId = body.annotations[1].target.elementId },
      body => { body.annotations[0].target.point = { x: -100, y: 0 } },
      body => { body.screenshots[0].markers = [] },
      body => { body.screenshots[0].markers[0].number = 100 },
      body => { body.screenshots[0].imageIndex = 0 },
      body => { body.screenshots[0].width = Infinity },
      body => { body.screenshots[0].data = 'base64-image-must-not-go-here' },
      body => { body.screenshots[0].renderedBy = 'dom' },
    ]
    for (const change of changes) {
      const body = request(store)
      change(body)
      assert.throws(() => store.putContext(body), error => error.code === 'badRequest')
    }
  })

  await check('annotations: image count and 512KiB budget remain bounded without a small annotation-count cap', async () => {
    const store = await fresh()
    const many = store.putContext(request(store, Array.from({ length: 100 }, (_, index) => annotation(store, index + 1))))
    assert.equal(many.annotations.length, 100)
    assert.equal(many.elements.length, 1)
    const tooLarge = request(store)
    tooLarge.annotations[0].instruction = 'x'.repeat(512 * 1024)
    assert.throws(() => store.putContext(tooLarge), error => error.code === 'badRequest')
    const tooManyImages = request(store)
    tooManyImages.screenshots = Array.from({ length: 5 }, (_, index) => ({ ...tooManyImages.screenshots[0], screenshotId: `extra-${index}` }))
    assert.throws(() => store.putContext(tooManyImages), error => error.code === 'badRequest')
  })

  await check('annotations: per-item ownership rejects using another annotation from the global union', async () => {
    const store = await fresh()
    const context = store.putContext(request(store))
    const patch = patchFor(context)
    patch.ops[0].id = patch.ops[1].id
    await assert.rejects(store.apply(patch, { requestId: context.requestId, source: 'ai' }), error => error.code === 'validationFailed')
    assert.equal(store.view().rev, 0)
    assert.equal(store.historyStatus().canUndo, false)
  })

  await check('annotations: missing ownership or incomplete/duplicate result reports cannot create candidates', async () => {
    const store = await fresh()
    const context = store.putContext(request(store))
    for (const change of [
      patch => { delete patch.ops[0].annotationId },
      patch => { patch.ops[0].annotationId = 'unknown' },
      patch => { patch.annotationResults.pop() },
      patch => { patch.annotationResults[1] = patch.annotationResults[0] },
      patch => { patch.annotationResults[0].status = 'unchanged' },
    ]) {
      const patch = patchFor(context)
      change(patch)
      await assert.rejects(store.apply(patch, { requestId: context.requestId, source: 'ai' }), error => error.code === 'validationFailed')
    }
  })

  await check('annotations: cross-page preview changes nothing until one idempotent confirmation and one byte-exact undo', async () => {
    const store = await fresh()
    const original = readFileSync(store.current.filePath)
    const context = store.putContext(request(store))
    const pending = await store.apply(patchFor(context), { requestId: context.requestId, source: 'ai' })
    assert.equal(pending.pendingApproval, true)
    assert.deepEqual(pending.affectedSlideIds, ['s1', 's2'])
    assert.equal(pending.annotationResults.length, 2)
    assert.deepEqual(readFileSync(store.current.filePath), original)
    assert.equal(store.historyStatus().canUndo, false)
    const view = store.proposalView(context.requestId)
    assert.equal(view.status, 'ready')
    assert.equal(view.ops[0].annotationId, context.annotations[0].annotationId)
    const candidate = Buffer.from(store.contexts.get(context.requestId).proposal.buffer)
    const results = await Promise.all([store.confirmProposal(context.requestId), store.confirmProposal(context.requestId)])
    assert(results.every(result => result.rev === 1 && result.annotationResults.length === 2))
    assert.deepEqual(readFileSync(store.current.filePath), candidate)
    assert.equal(store.historyStatus().entries.length, 1)
    assert.equal(store.proposalView(context.requestId).annotationResults.length, 2)
    await store.undo()
    assert.deepEqual(readFileSync(store.current.filePath), original)
    await store.redo()
    assert.deepEqual(readFileSync(store.current.filePath), candidate)
  })

  await check('annotations: different absolute attributes of one overlapping object can combine', async () => {
    const store = await fresh()
    const context = store.putContext(request(store, [annotation(store, 1), annotation(store, 2)]))
    const id = context.annotations[0].target.elementId
    const patch = patchFor(context, [
      { op: 'setTextStyle', id, color: '#112233', annotationId: 'annotation-1' },
      { op: 'setTextStyle', id, fontSize: 32, annotationId: 'annotation-2' },
    ])
    assert.equal((await store.apply(patch, { requestId: context.requestId })).pendingApproval, true)
  })

  await check('annotations: identical absolute settings can coexist', async () => {
    const store = await fresh()
    const context = store.putContext(request(store, [annotation(store, 1), annotation(store, 2)]))
    const patch = patchFor(context)
    assert.equal((await store.apply(patch, { requestId: context.requestId })).pendingApproval, true)
  })

  await check('annotations: many conflicts keep diagnostic payload bounded without permitting partial writes', async () => {
    const store = await fresh()
    const context = store.putContext(request(store, Array.from({ length: 100 }, (_, index) => annotation(store, index + 1))))
    const patch = patchFor(context)
    patch.ops.forEach((op, index) => { op.color = `#${index.toString(16).padStart(6, '0')}` })
    const blocked = await store.apply(patch, { requestId: context.requestId })
    assert.equal(blocked.status, 'blocked')
    assert.equal(blocked.issues.length, 64)
    assert.equal(blocked.annotationResults.length, 100)
    assert.equal(store.view().rev, 0)
  })

  await check('annotations: conflicting absolute settings block the whole batch, with cancellation and regeneration', async () => {
    const store = await fresh()
    const original = readFileSync(store.current.filePath)
    const context = store.putContext(request(store, [annotation(store, 1), annotation(store, 2)]))
    const patch = patchFor(context)
    patch.ops[1].color = '#EE0000'
    const blocked = await store.apply(patch, { requestId: context.requestId, source: 'ai' })
    assert.equal(blocked.status, 'blocked')
    assert.equal(blocked.pendingApproval, false)
    assert.equal(blocked.deck, null)
    assert(blocked.issues.some(issue => issue.annotationIds.includes('annotation-1') && issue.annotationIds.includes('annotation-2')))
    assert.equal(store.proposalView(context.requestId).status, 'blocked')
    await assert.rejects(store.confirmProposal(context.requestId), error => error.code === 'staleRev')
    assert.deepEqual(readFileSync(store.current.filePath), original)
    assert.equal((await store.apply(patchFor(context), { requestId: context.requestId })).pendingApproval, true)
    assert.equal((await store.discardProposal(context.requestId)).status, 'discarded')
  })

  await check('annotations: relative geometry, align dependencies and destructive overlap block atomically', async () => {
    for (const pair of [
      [{ op: 'move', dx: 10, dy: 0 }, { op: 'setGeometry', x: 80 }],
      [{ op: 'resize', dw: 10, dh: 0 }, { op: 'move', dx: 10, dy: 0 }],
      [{ op: 'align', mode: 'left' }, { op: 'setGeometry', w: 500 }],
      [{ op: 'remove' }, { op: 'setTextStyle', color: '#123456' }],
      [{ op: 'duplicate', dx: 10, dy: 10 }, { op: 'setTextStyle', color: '#123456' }],
    ]) {
      const store = await fresh()
      const first = pair[0].op === 'align' ? annotation(store, 1, 0, { kind: 'region', rect: { x: 0, y: 0, w: 1280, h: 150 } }) : annotation(store, 1)
      const context = store.putContext(request(store, [first, annotation(store, 2)]))
      const id = context.annotations[1].target.elementId
      const operations = pair.map((op, index) => ({ ...op, ...(op.op === 'align' ? { ids: context.annotations[0].selectedIds } : { id }), annotationId: `annotation-${index + 1}` }))
      assert.equal((await store.apply(patchFor(context, operations), { requestId: context.requestId })).status, 'blocked')
      assert.equal(store.historyStatus().canUndo, false)
    }
  })

  await check('annotations: same-page z-order changes across different objects are structural conflicts', async () => {
    const store = await fresh()
    const context = store.putContext(request(store, [annotation(store, 1), annotation(store, 2, 0, { kind: 'element', elementId: 's1:4' })]))
    const ops = context.annotations.map(item => ({ op: 'bringToFront', id: item.target.elementId, annotationId: item.annotationId }))
    assert.equal((await store.apply(patchFor(context, ops), { requestId: context.requestId })).status, 'blocked')
  })

  await check('annotations: unsupported and all-unchanged reports provide blocked issues without a partial candidate', async () => {
    const store = await fresh()
    const context = store.putContext(request(store))
    const patch = patchFor(context)
    patch.ops.pop()
    patch.annotationResults[1] = { annotationId: 'annotation-2', status: 'unsupported', reason: '图片中的文字不可直接改写' }
    const result = await store.apply(patch, { requestId: context.requestId })
    assert.equal(result.status, 'blocked')
    assert.equal(result.issues[0].code, 'unsupportedAnnotation')
    assert.equal(store.view().rev, 0)
    const noChanges = { summary: '无需修改', ops: [], annotationResults: context.annotations.map(item => ({ annotationId: item.annotationId, status: 'unchanged' })) }
    assert.equal((await store.apply(noChanges, { requestId: context.requestId })).issues[0].code, 'noChanges')
  })

  await check('annotations: dry-run validates ownership and conflicts without storing any proposal', async () => {
    const store = await fresh()
    const context = store.putContext(request(store))
    const result = await store.apply(patchFor(context), { requestId: context.requestId, dryRun: true })
    assert.equal(result.dryRun, true)
    assert.equal(result.annotationResults.length, 2)
    assert.equal(store.proposalView(context.requestId).status, 'waiting')
  })

  await check('annotations: stale content, cross-document reuse and old-request/history bypass remain forbidden', async () => {
    const store = await fresh()
    const legacy = store.putContext({ selectedIds: ['s1:3'] })
    const context = store.putContext(request(store))
    const tools = []
    registerTools({ register(tool) { tools.push(tool); return () => {} } }, store, { emit() {} }, console)
    await assert.rejects(store.apply({ summary: 'bypass', ops: [{ op: 'setTextStyle', id: 's1:3', color: '#123456' }] }, { requestId: legacy.requestId, source: 'ai' }), error => error.code === 'badRequest')
    await assert.rejects(tools.find(tool => tool.name === 'ppt_canvas_history').execute({ action: 'undo' }), error => error.code === 'badRequest')
    await store.apply(patchFor(context), { requestId: context.requestId })
    const other = join(directory, `other-${sequence++}.pptx`)
    copyFileSync(fixture, other)
    await store.open(other)
    await assert.rejects(store.confirmProposal(context.requestId), error => error.code === 'staleRev')
    assert.equal(store.proposalView(context.requestId).status, 'stale')
  })

  await check('annotations: HTTP and model blocked results never announce an applied write', async () => {
    const store = await fresh()
    const context = store.putContext(request(store, [annotation(store, 1), annotation(store, 2)]))
    const patch = patchFor(context)
    patch.ops[1].color = '#CC0000'
    const result = await http(store, 'api/apply', { patch, requestId: context.requestId, source: 'ai' })
    assert.equal(result.status, 200)
    assert.equal(result.payload.value.status, 'blocked')
    assert(result.events.some(event => event.type === 'proposal-blocked'))
    assert(!result.events.some(event => event.type === 'applied'))
    const status = await http(store, `api/proposal?requestId=${context.requestId}`)
    assert.equal(status.payload.value.annotationResults.length, 2)
    assert.equal(status.payload.value.deck, null)
    const tools = []
    const events = []
    registerTools({ register(tool) { tools.push(tool); return () => {} } }, store, { emit(event) { events.push(event) } }, console)
    const applied = tools.find(tool => tool.name === 'ppt_canvas_apply')
    assert.equal(applied.parameters.properties.patch.properties.ops.items.properties.annotationId.type, 'string')
    assert.equal((await applied.execute({ patch, requestId: context.requestId })).status, 'blocked')
    assert(!events.some(event => event.type === 'applied'))
  })

  await check('annotations: old non-annotation patch format keeps working', async () => {
    const store = await fresh()
    const result = await store.apply({ summary: 'legacy', ops: [{ op: 'setFill', id: 's1:2', color: '#334455' }] })
    assert.equal(result.applied, true)
    assert.equal(result.rev, 1)
  })
} finally {
  for (const store of stores) {
    for (const file of store.decks.keys()) store.history.forget(file)
    store.contexts.clear()
  }
  rmSync(directory, { recursive: true, force: true })
}
console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
process.exitCode = failed ? 1 : 0
