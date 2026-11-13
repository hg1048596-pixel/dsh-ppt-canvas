import assert from 'node:assert/strict'
import { createAnnotationWorkflow } from '../client/annotations.js'

let passed = 0, failed = 0
function fixture(file = 'C:\\文稿\\报告.pptx') {
  const data = new Map()
  const deck = { file, rev: 0, deckFingerprint: 'base', slideWidth: 960, slideHeight: 540,
    slides: Array.from({ length: 6 }, (_, i) => ({ id: `s${i}`, shapes: [{ id: `e${i}`, kind: 'text', name: 'title', text: { plain: '标题' }, geometry: { x: 40, y: 40, w: 200, h: 80, rotation: 0 } }] })) }
  let state = { deck, annotations: [], nextAnnotationNumber: 1, annotationArchives: [], sending: false, annotationBatch: null }
  const store = { get: () => state, set: patch => { state = { ...state, ...(typeof patch === 'function' ? patch(state) : patch) } } }
  const flow = createAnnotationWorkflow({ store, win: { localStorage: { getItem: k => data.get(k) ?? null, setItem: (k, v) => data.set(k, v) } },
    doc: {}, callApi: async () => { throw new Error('must not send') }, promptTo: async () => { throw new Error('must not prompt') }, timeout: () => () => {}, describeError: e => e.message })
  const add = i => flow.actions.createAnnotation({ slideId: `s${i}`, target: { kind: 'element', elementId: `e${i}` } })
  return { store, flow, data, deck, add }
}
async function check(name, body) {
  try { await body(); passed++; console.log(`PASS annotations-client: ${name}`) }
  catch (error) { failed++; console.error(`FAIL annotations-client: ${name}: ${error.stack}`) }
}
await check('stable IDs, gap-preserving numbers and repeated object focus', () => {
  const { flow, store, add } = fixture()
  const a = add(0); flow.actions.updateAnnotation(a, { instruction: '改标题' }); flow.actions.finishAnnotation(a)
  const b = add(1); flow.actions.updateAnnotation(b, { instruction: '改颜色' }); flow.actions.finishAnnotation(b)
  assert.equal(add(0), a)
  flow.actions.removeAnnotation(a)
  const c = add(2)
  assert.deepEqual(store.get().annotations.map(n => n.number), [2, 3])
  assert.notEqual(b, c)
  flow.actions.undoAnnotationDelete()
  assert.deepEqual(store.get().annotations.map(n => n.number), [1, 2, 3])
})
await check('finishing a note preserves multiline input without sending; empty transient is removed', () => {
  const { flow, store, add } = fixture()
  const a = add(0); flow.actions.updateAnnotation(a, { instruction: '第一行\n第二行' }); flow.actions.finishAnnotation(a)
  flow.actions.finishAnnotation(add(1))
  assert.equal(store.get().annotations.length, 1)
  assert.equal(store.get().annotations[0].instruction, '第一行\n第二行')
})
await check('document-isolated drafts survive restore and preserve IDs and numbering', () => {
  const { flow, store, deck, add } = fixture()
  const id = add(0); flow.actions.updateAnnotation(id, { instruction: '保存本机草稿' }); flow.persist()
  const saved = flow.restore(deck)
  assert.equal(saved.annotations[0].annotationId, id)
  assert.equal(saved.annotations[0].instruction, '保存本机草稿')
  assert.equal(saved.nextAnnotationNumber, 2)
  assert.equal(flow.restore({ ...deck, file: 'D:\\另一份.pptx' }).annotations.length, 0)
  store.set(saved)
  assert.equal(add(1) !== id, true)
})
await check('Windows file aliases share drafts while POSIX paths remain case-sensitive', () => {
  const a = fixture(); const id = a.add(0); a.flow.actions.updateAnnotation(id, { instruction: 'Windows' }); a.flow.persist()
  assert.equal(a.flow.restore({ ...a.deck, file: 'c:/文稿/报告.pptx' }).annotations.length, 1)
  const b = fixture('/Users/Han/报告.pptx'); b.flow.actions.updateAnnotation(b.add(0), { instruction: 'Mac' }); b.flow.persist()
  assert.equal(b.flow.restore({ ...b.deck, file: '/Users/han/报告.pptx' }).annotations.length, 0)
})
await check('object movement and page reorder preserve anchors; changed content requires review', () => {
  const { flow, store, deck, add } = fixture(); const id = add(0)
  flow.actions.updateAnnotation(id, { instruction: '精简文字' })
  const moved = structuredClone(deck); moved.slides[0].shapes[0].geometry.x += 20; moved.slides.reverse()
  assert.equal(flow.reconcile(moved, store.get().annotations)[0].status, 'draft')
  moved.slides.find(s => s.id === 's0').shapes[0].text.plain = '新标题'
  assert.equal(flow.reconcile(moved, store.get().annotations)[0].status, 'review')
  moved.slides = moved.slides.filter(s => s.id !== 's0')
  assert.equal(flow.reconcile(moved, store.get().annotations)[0].status, 'unanchored')
})
await check('reanchor is atomic and keeps the independent requirement and number', () => {
  const { flow, store, add } = fixture(); const id = add(0)
  flow.actions.updateAnnotation(id, { instruction: '改成蓝色' }); flow.actions.reanchorAnnotation(id)
  assert.equal(store.get().annotations[0].target.elementId, 'e0')
  flow.actions.createAnnotation({ slideId: 's1', target: { kind: 'region', rect: { x: 5, y: 10, w: 80, h: 50 } } })
  const note = store.get().annotations[0]
  assert.equal(note.annotationId, id); assert.equal(note.number, 1); assert.equal(note.instruction, '改成蓝色')
  assert.equal(note.slideId, 's1'); assert.equal(note.target.kind, 'region')
})
await check('over-budget cross-page drafts are retained with explicit range selection', async () => {
  const { flow, store, add } = fixture()
  for (let i = 0; i < 5; i++) flow.actions.updateAnnotation(add(i), { instruction: `修改第${i + 1}页` })
  await flow.actions.sendAnnotations()
  assert.match(store.get().error, /5 页.*最多 4 页/)
  assert.equal(store.get().annotations.length, 5)
  assert.equal(store.get().annotationBatch, null)
})
await check('frozen batches cannot be edited, deleted or retargeted', () => {
  const { flow, store, add } = fixture(); const id = add(0)
  flow.actions.updateAnnotation(id, { instruction: '冻结要求' })
  store.set({ annotationBatch: { id: 'batch' } })
  flow.actions.updateAnnotation(id, { instruction: '不能修改' }); flow.actions.removeAnnotation(id); add(1)
  assert.equal(store.get().annotations.length, 1); assert.equal(store.get().annotations[0].instruction, '冻结要求')
})
await check('empty transient editors are omitted from durable drafts while nonempty requirements survive', () => {
  const { flow, store, deck, add } = fixture()
  const first = add(0); flow.actions.updateAnnotation(first, { instruction: '保留这条要求' })
  const empty = add(1); flow.persist()
  assert.deepEqual(flow.restore(deck).annotations.map(n => n.annotationId), [first])
  flow.actions.focusAnnotation(first)
  assert(!store.get().annotations.some(n => n.annotationId === empty))
})
await check('locating is read-only and repeated explicit edit requests have distinct focus sequences', () => {
  const { flow, store, add } = fixture()
  const id = add(0)
  flow.actions.updateAnnotation(id, { instruction: '保持一份编辑草稿' })
  flow.actions.finishAnnotation(id)
  flow.actions.focusAnnotation(id, { edit: false })
  const first = store.get().annotationFocusRequest.seq
  assert.equal(store.get().editingAnnotationId, null)
  assert.equal(store.get().activeAnnotationId, id)
  flow.actions.focusAnnotation(id, { edit: false })
  assert(store.get().annotationFocusRequest.seq > first)
  flow.actions.editAnnotation(id)
  assert.equal(store.get().editingAnnotationId, id)
  assert.equal(store.get().annotationFocusRequest.edit, true)
  store.set({ annotationBatch: { id: 'frozen' } })
  flow.actions.editAnnotation(id)
  assert.equal(store.get().editingAnnotationId, null)
  assert.equal(store.get().annotationFocusRequest.edit, false)
})
console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
if (failed) process.exitCode = 1
