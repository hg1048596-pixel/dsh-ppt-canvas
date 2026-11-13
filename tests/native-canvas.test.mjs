// Actual React/Chromium gestures against the disposable Host fixture. Mac key
// events and DPR 2 are simulated explicitly; no user's profile or PPTX is used.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { createMacHarness, settleReact } from './helpers/mac-browser.mjs'

let harness, passed = 0, failed = 0
const failures = []
async function step(name, body) {
  try { await harness.withPage(body); passed++; console.log(`PASS native canvas: ${name}`) }
  catch (error) { failed++; failures.push(`${name}: ${error.stack}`); console.error(`FAIL native canvas: ${name}: ${error.message}`) }
}
const model = (page, id = 's1:4') => page.evaluate(id => window.__store.get().deck.slides.flatMap(slide => slide.shapes).find(shape => shape.id === id), id)
async function ready(page) {
  await page.locator('.dsh-ppt-native-canvas').waitFor()
  await page.evaluate(() => window.__store.set({ selectionTool: 'select', rightOpen: false }))
  await settleReact(page)
}
async function location(page, shape, fraction = [.2, .2]) {
  return page.evaluate(({ shape, fraction }) => {
    const box = document.querySelector('.dsh-ppt-native-canvas').getBoundingClientRect()
    const zoom = window.__store.get().zoom
    return { x: box.left + (shape.geometry.x + shape.geometry.w * fraction[0]) * zoom,
      y: box.top + (shape.geometry.y + shape.geometry.h * fraction[1]) * zoom, zoom }
  }, { shape, fraction })
}
async function choose(page, id) {
  await page.evaluate(id => window.__store.set({ selectedIds: [id], selectionTool: 'select' }), id)
  await settleReact(page)
}

try {
  harness = await createMacHarness()
  console.log(`Native canvas gesture simulation: real Chromium ${harness.version}, real Host API, Mac Meta events, DPR 2.`)

  await step('single click selects; double click and F2 edit; Escape does not write', async (page, fixture) => {
    await ready(page)
    const shape = await model(page), at = await location(page, shape)
    await page.mouse.click(at.x, at.y)
    assert.deepEqual(await page.evaluate(() => window.__store.get().selectedIds), [shape.id])
    assert.equal(await page.locator('.dsh-ppt-native-textedit').count(), 0)
    await page.mouse.dblclick(at.x, at.y)
    const editor = page.getByLabel('编辑幻灯片文字')
    await editor.waitFor()
    await editor.fill('这段输入要取消')
    await editor.press('Escape')
    assert.equal(await editor.count(), 0)
    await page.locator('.dsh-ppt-native-canvas').focus()
    await page.keyboard.press('F2')
    await editor.waitFor()
    assert.equal(await editor.inputValue(), shape.text.plain)
    await editor.press('Escape')
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/apply')).length, 0)
  })

  await step('real object content follows the pointer before release; Escape restores without a write', async (page, fixture) => {
    await ready(page)
    const shape = await model(page), at = await location(page, shape)
    const element = page.locator(`.dsh-ppt-native-artwork [data-shape-id="${shape.id}"]`)
    const before = await element.boundingBox()
    await page.keyboard.down('Alt')
    await page.mouse.move(at.x, at.y); await page.mouse.down()
    await page.mouse.move(at.x + 64, at.y + 32, { steps: 6 })
    await settleReact(page)
    const during = await element.boundingBox()
    assert(Math.abs(during.x - before.x - 64) < 1.1, 'material text layer, not just the selection outline, must move')
    assert(Math.abs(during.y - before.y - 32) < 1.1)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    await page.keyboard.press('Escape'); await page.mouse.up(); await page.keyboard.up('Alt')
    await settleReact(page)
    const after = await element.boundingBox()
    assert(Math.abs(after.x - before.x) < 1.1)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/apply')).length, 0)
  })

  await step('one completed drag writes exactly once and keeps the new content position', async (page, fixture) => {
    await ready(page)
    const shape = await model(page), at = await location(page, shape)
    await page.keyboard.down('Alt')
    await page.mouse.move(at.x, at.y); await page.mouse.down()
    await page.mouse.move(at.x + 40, at.y + 20, { steps: 4 }); await page.mouse.up(); await page.keyboard.up('Alt')
    await page.waitForFunction(() => window.__store.get().deck.rev === 1)
    await settleReact(page)
    const after = await model(page)
    assert(Math.abs(after.geometry.x - shape.geometry.x - 40 / at.zoom) < .02)
    assert(Math.abs(after.geometry.y - shape.geometry.y - 20 / at.zoom) < .02)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/apply')).length, 1)
    assert.notDeepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    const visual = await page.locator(`.dsh-ppt-native-artwork [data-shape-id="${shape.id}"]`).evaluate(node => parseFloat(node.style.left))
    assert(Math.abs(visual - after.geometry.x) < .02, 'the visual layer must not jump back while the Host response is adopted')
  })

  await step('Shift axis-lock and Meta multi-selection move one group in one transaction', async (page, fixture) => {
    await ready(page)
    const shapes = await page.evaluate(() => window.__store.get().deck.slides[0].shapes.filter(shape => shape.text?.plain).slice(0, 2))
    await page.evaluate(ids => window.__store.set({ selectedIds: ids }), shapes.map(s => s.id))
    await settleReact(page)
    const at = await location(page, shapes[1])
    await page.keyboard.down('Shift'); await page.keyboard.down('Alt')
    await page.mouse.move(at.x, at.y); await page.mouse.down()
    await page.mouse.move(at.x + 60, at.y + 15, { steps: 5 }); await page.mouse.up()
    await page.keyboard.up('Alt'); await page.keyboard.up('Shift')
    await page.waitForFunction(() => window.__store.get().deck.rev === 1)
    const body = fixture.requests.find(r => r.path.endsWith('/apply'))?.body
    assert.equal(body.patch.ops.length, 2)
    assert(body.patch.ops.every(op => op.op === 'move' && op.dy === 0))
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/apply')).length, 1)
  })

  await step('image corner resize preserves aspect ratio and exposes eight real handles', async (page, fixture) => {
    await ready(page)
    const found = await page.evaluate(() => {
      const state = window.__store.get()
      const slideIndex = state.deck.slides.findIndex(slide => slide.shapes.some(shape => shape.kind === 'image'))
      const shape = state.deck.slides[slideIndex].shapes.find(shape => shape.kind === 'image')
      window.__store.set({ slideIndex, selectedIds: [shape.id], selectionTool: 'select' })
      return shape
    })
    await settleReact(page)
    const selection = page.locator('.dsh-ppt-native-selection')
    assert.equal(await selection.locator('[data-handle]').count(), 8)
    const handle = await selection.locator('[data-handle="se"]').boundingBox()
    await page.mouse.move(handle.x + 8, handle.y + 8); await page.mouse.down()
    await page.mouse.move(handle.x + 68, handle.y + 23, { steps: 5 }); await page.mouse.up()
    await page.waitForFunction(() => window.__store.get().deck.rev === 1)
    const after = await model(page, found.id)
    assert(after.geometry.w > found.geometry.w)
    assert(Math.abs(after.geometry.w / after.geometry.h - found.geometry.w / found.geometry.h) < .001)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/apply')).length, 1)
  })

  await step('rotation previews actual content, cancels cleanly and uses Shift 15-degree steps', async (page, fixture) => {
    await ready(page)
    const shape = await model(page)
    await choose(page, shape.id)
    const knob = await page.locator('[data-rotate-handle]').boundingBox()
    const center = await location(page, shape, [.5, .5])
    await page.keyboard.down('Shift')
    await page.mouse.move(knob.x + 8, knob.y + 8); await page.mouse.down()
    await page.mouse.move(center.x + 80, center.y - 30, { steps: 5 })
    await settleReact(page)
    const transform = await page.locator(`.dsh-ppt-native-artwork [data-shape-id="${shape.id}"]`).evaluate(node => node.style.transform)
    const angle = Number(/rotate\(([-.\d]+)deg\)/.exec(transform)?.[1])
    assert(Number.isFinite(angle) && angle % 15 === 0 && angle !== 0)
    await page.keyboard.press('Escape'); await page.mouse.up(); await page.keyboard.up('Shift')
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/apply')).length, 0)
  })

  await step('object and region annotations keep independent anchors and Ctrl-Meta Enter only completes one note', async (page, fixture) => {
    await ready(page)
    await page.evaluate(() => window.__store.set({ selectionTool: 'annotate' }))
    const shape = await model(page), at = await location(page, shape)
    await page.mouse.click(at.x, at.y)
    const first = page.getByLabel('批注 1 的修改要求', { exact: true })
    await first.waitFor(); await first.fill('第一处改成蓝色')
    await first.press('Meta+Enter')
    assert.equal(await page.locator('.dsh-ppt-annotation-editor').count(), 0)
    const box = await page.locator('.dsh-ppt-native-canvas').boundingBox()
    await page.mouse.move(box.x + 450, box.y + 350); await page.mouse.down()
    await page.mouse.move(box.x + 650, box.y + 450, { steps: 5 }); await page.mouse.up()
    const second = page.getByLabel('批注 2 的修改要求', { exact: true })
    await second.waitFor(); await second.fill('第二处的间距加大'); await second.press('Control+Enter')
    const notes = await page.evaluate(() => window.__store.get().annotations)
    assert.equal(notes.length, 2)
    assert.equal(notes[0].target.kind, 'element'); assert.equal(notes[0].target.elementId, shape.id)
    assert.equal(notes[1].target.kind, 'region')
    assert.equal(notes[0].instruction, '第一处改成蓝色'); assert.equal(notes[1].instruction, '第二处的间距加大')
    assert.equal(await page.evaluate(() => window.__prompts.length), 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('region annotation adjustment is local; pointer cancellation keeps the original region', async (page, fixture) => {
    await ready(page)
    await page.evaluate(() => {
      window.__store.set({ selectionTool: 'annotate' })
      const id = window.__app.__forTests.actions.createAnnotation({ slideId: window.__store.get().deck.slides[0].id, target: { kind: 'region', rect: { x: 400, y: 250, w: 200, h: 100 } } })
      window.__app.__forTests.actions.updateAnnotation(id, { instruction: '保留这个区域' })
      window.__app.__forTests.actions.finishAnnotation(id)
    })
    await settleReact(page)
    const handle = await page.locator('.dsh-ppt-annotation-outline [data-handle="se"]').boundingBox()
    assert(handle)
    await page.mouse.move(handle.x + 8, handle.y + 8); await page.mouse.down()
    await page.mouse.move(handle.x + 88, handle.y + 48, { steps: 5 })
    await settleReact(page)
    const width = await page.locator('.dsh-ppt-annotation-outline').evaluate(node => parseFloat(node.style.width))
    assert(width > 200 * await page.evaluate(() => window.__store.get().zoom))
    await page.keyboard.press('Escape'); await page.mouse.up()
    assert.deepEqual(await page.evaluate(() => window.__store.get().annotations[0].target.rect), { x: 400, y: 250, w: 200, h: 100 })
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('continuous Meta-wheel keeps the pointed slide coordinate stationary', async page => {
    await ready(page)
    for (const initial of [.8, 2]) {
    await page.evaluate(initial => window.__store.set({ canvasCommand: { type: 'zoom', zoom: initial, seq: Date.now() } }), initial)
    await settleReact(page)
    const view = await page.locator('.dsh-ppt-native-viewport').boundingBox()
    const at = { x: view.x + view.width * .55, y: view.y + view.height * .55 }
    const before = await page.evaluate(at => {
      const b = document.querySelector('.dsh-ppt-native-canvas').getBoundingClientRect(), zoom = window.__store.get().zoom
      return { x: (at.x - b.left) / zoom, y: (at.y - b.top) / zoom, zoom }
    }, at)
    await page.mouse.move(at.x, at.y); await page.keyboard.down('Meta'); await page.mouse.wheel(0, -70); await page.keyboard.up('Meta')
    await page.waitForFunction(zoom => window.__store.get().zoom > zoom, before.zoom)
    await settleReact(page)
    const drift = await page.evaluate(({ at, before }) => {
      const b = document.querySelector('.dsh-ppt-native-canvas').getBoundingClientRect(), zoom = window.__store.get().zoom
      return { x: b.left + before.x * zoom - at.x, y: b.top + before.y * zoom - at.y, zoom }
    }, { at, before })
    assert(Math.hypot(drift.x, drift.y) <= 1, `pointer anchor drift ${JSON.stringify(drift)}`)
    assert(drift.zoom > initial && drift.zoom < initial * 1.25)
    }
  })

  await step('Space-pan preserves selection and each slide restores its own zoom and scroll', async (page, fixture) => {
    await ready(page)
    await choose(page, 's1:4')
    await page.evaluate(() => window.__store.set({ canvasCommand: { type: 'zoom', zoom: 2, seq: 1 } }))
    await settleReact(page)
    const view = await page.locator('.dsh-ppt-native-viewport').boundingBox()
    const initial = await page.locator('.dsh-ppt-native-viewport').evaluate(node => ({ x: node.scrollLeft, y: node.scrollTop }))
    await page.locator('.dsh-ppt-native-canvas').focus()
    await page.keyboard.down('Space'); await page.mouse.move(view.x + 500, view.y + 350); await page.mouse.down()
    await page.mouse.move(view.x + 370, view.y + 280, { steps: 5 }); await page.mouse.up(); await page.keyboard.up('Space')
    await settleReact(page)
    const before = await page.locator('.dsh-ppt-native-viewport').evaluate(node => ({ x: node.scrollLeft, y: node.scrollTop }))
    assert(Math.abs(before.x - initial.x - 130) <= 1 && Math.abs(before.y - initial.y - 70) <= 1, 'Space-drag must pan the real viewport by the pointer delta')
    assert.deepEqual(await page.evaluate(() => window.__store.get().selectedIds), ['s1:4'])
    await page.evaluate(() => window.__store.set({ slideIndex: 1 })); await settleReact(page)
    await page.evaluate(() => window.__store.set({ slideIndex: 0 })); await settleReact(page)
    const after = await page.locator('.dsh-ppt-native-viewport').evaluate(node => ({ x: node.scrollLeft, y: node.scrollTop }))
    assert.equal(await page.evaluate(() => window.__store.get().zoom), 2)
    assert(Math.abs(after.x - before.x) <= 1.1 && Math.abs(after.y - before.y) <= 1.1)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('failed text save keeps entered content, error and focus; no file is modified', async (page, fixture) => {
    await ready(page)
    await page.route('**/dsh-ppt/api/apply', route => route.fulfill({ status: 500, contentType: 'application/json', body: JSON.stringify({ ok: false, error: { code: 'ioFailed', message: 'fixture write denied' } }) }))
    const shape = await model(page), at = await location(page, shape)
    await page.mouse.dblclick(at.x, at.y)
    const input = page.getByLabel('编辑幻灯片文字')
    await input.fill('这段输入必须在保存失败后保留')
    await input.press('Meta+Enter')
    await page.getByRole('button', { name: '重试保存', exact: true }).waitFor()
    assert.equal(await input.inputValue(), '这段输入必须在保存失败后保留')
    assert.equal(await input.evaluate(node => node === document.activeElement), true)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    await input.press('Escape')
  })

  await step('geometry inspector preview updates material content without writing', async (page, fixture) => {
    await ready(page)
    const shape = await model(page)
    await page.evaluate(shape => window.__store.set({ geometryPreview: { id: shape.id, geometry: { ...shape.geometry, x: shape.geometry.x + 75 } } }), shape)
    await settleReact(page)
    const displayed = await page.locator(`.dsh-ppt-native-artwork [data-shape-id="${shape.id}"]`).evaluate(node => parseFloat(node.style.left))
    assert(Math.abs(displayed - shape.geometry.x - 75) < .02)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    await page.evaluate(() => window.__store.set({ geometryPreview: null }))
    await settleReact(page)
    assert(Math.abs(await page.locator(`.dsh-ppt-native-artwork [data-shape-id="${shape.id}"]`).evaluate(node => parseFloat(node.style.left)) - shape.geometry.x) < .02)
  })

  await step('candidate PNG failure cannot enable confirmation; explicit retry loads a request-bound exact preview', async (page, fixture) => {
    await ready(page)
    const deck = fixture.store.view()
    const context = fixture.store.putContext({ selectionMode: 'region', deckFile: deck.file, deckRev: deck.rev, deckFingerprint: deck.deckFingerprint,
      slideIndex: 0, region: { x: 60, y: 180, w: 300, h: 100 }, instruction: '预览绑定测试',
      screenshot: { mime: 'image/png', width: 1600, height: 900, region: { x: 75, y: 225, w: 375, h: 125 }, renderedBy: 'libreoffice' } })
    await fixture.store.apply({ summary: '候选文字颜色', ops: [{ op: 'setTextStyle', id: 's1:4', color: '#1234AB' }] }, { source: 'ai', requestId: context.requestId })
    const proposal = fixture.store.proposalView(context.requestId)
    let rejectImage = true
    const candidateRequests = []
    await page.route('**/dsh-ppt/api/render*', async route => {
      const url = new URL(route.request().url())
      if (url.searchParams.get('requestId') !== context.requestId) { await route.continue(); return }
      candidateRequests.push(url)
      if (rejectImage) await route.fulfill({ status: 500, contentType: 'application/json', body: '{"ok":false}' })
      else await route.continue()
    })
    await page.evaluate(({ proposal, fingerprint }) => window.__store.set({ proposal, annotationBatch: { id: 'canvas-preview-test', fingerprint, annotations: [] }, pendingRequestId: proposal.requestId, previewMode: 'after', previewReady: true, renderMode: 'dom' }), { proposal, fingerprint: deck.deckFingerprint })
    await page.waitForFunction(() => Boolean(window.__store.get().previewError))
    assert.equal(await page.evaluate(() => window.__store.get().previewReady), false)
    assert.equal(await page.locator('.dsh-ppt-native-artwork [data-shape-id]').count(), 0, 'a candidate must not masquerade as an exact preview via DOM fallback')
    rejectImage = false
    await page.getByRole('button', { name: '重新加载预览', exact: true }).click()
    await page.waitForFunction(() => window.__store.get().previewReady === true, null, { timeout: 45000 })
    assert.equal(await page.evaluate(() => window.__store.get().previewError), null)
    assert(candidateRequests.length >= 2)
    assert(candidateRequests.every(url => url.searchParams.get('fp') === deck.deckFingerprint && Number(url.searchParams.get('rev')) === deck.rev))
    assert(candidateRequests.at(-1).searchParams.has('canvasAttempt'))
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('toolbar Hand and H mode pan across objects and stage without moving or writing them', async (page, fixture) => {
    await ready(page)
    const shape = await model(page)
    await choose(page, shape.id)
    await page.getByTestId('tool-hand').click()
    await settleReact(page)
    assert.equal(await page.evaluate(() => window.__store.get().selectionTool), 'hand')
    assert.equal(await page.locator('.dsh-ppt-native-canvas').evaluate(node => getComputedStyle(node).cursor), 'grab')
    assert.equal(await page.locator('.dsh-ppt-native-selection [data-handle]').count(), 0)
    const at = await location(page, shape)
    const viewport = page.locator('.dsh-ppt-native-viewport')
    const start = await viewport.evaluate(node => ({ x: node.scrollLeft, y: node.scrollTop }))
    await page.mouse.move(at.x, at.y); await page.mouse.down()
    await page.mouse.move(at.x - 60, at.y - 35, { steps: 5 }); await page.mouse.up()
    await settleReact(page)
    const afterObject = await viewport.evaluate(node => ({ x: node.scrollLeft, y: node.scrollTop }))
    assert(Math.abs(afterObject.x - start.x - 60) <= 1 && Math.abs(afterObject.y - start.y - 35) <= 1)
    assert.equal(await page.locator('.dsh-ppt-native-hover').count(), 0)
    await page.locator('.dsh-ppt-native-canvas').focus(); await page.keyboard.press('v'); await page.keyboard.press('h')
    assert.equal(await page.evaluate(() => window.__store.get().selectionTool), 'hand')
    const box = await viewport.boundingBox()
    await page.mouse.move(box.x + 15, box.y + 15); await page.mouse.down()
    await page.mouse.move(box.x - 20, box.y - 5, { steps: 4 }); await page.mouse.up()
    await settleReact(page)
    const afterStage = await viewport.evaluate(node => ({ x: node.scrollLeft, y: node.scrollTop }))
    assert(Math.abs(afterStage.x - afterObject.x - 35) <= 1 && Math.abs(afterStage.y - afterObject.y - 20) <= 1)
    assert.deepEqual(await page.evaluate(() => window.__store.get().selectedIds), [shape.id])
    assert.deepEqual((await model(page)).geometry, shape.geometry)
    assert.equal(fixture.requests.filter(request => request.path.endsWith('/apply')).length, 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('Escape cancels reanchoring before clearing selection and tool shortcuts ignore outside focus', async (page, fixture) => {
    await ready(page)
    const id = await page.evaluate(() => {
      const actions = window.__app.__forTests.actions, state = window.__store.get()
      const id = actions.createAnnotation({ slideId: state.deck.slides[0].id, target: { kind: 'element', elementId: 's1:4' } })
      actions.updateAnnotation(id, { instruction: '要求不能因为取消定位而丢失' }); actions.finishAnnotation(id)
      window.__store.set({ selectedIds: ['s1:4'] }); actions.reanchorAnnotation(id)
      return id
    })
    await settleReact(page)
    const original = await page.evaluate(id => window.__store.get().annotations.find(note => note.annotationId === id), id)
    await page.locator('.dsh-ppt-native-canvas').focus(); await page.keyboard.press('Escape')
    const state = await page.evaluate(() => window.__store.get())
    assert.equal(state.reanchorAnnotationId, null)
    assert.deepEqual(state.selectedIds, ['s1:4'])
    assert.deepEqual(state.annotations.find(note => note.annotationId === id).target, original.target)
    assert.equal(state.annotations[0].instruction, original.instruction)
    await page.evaluate(() => { const button = document.createElement('button'); button.id = 'outside-workspace-focus'; button.textContent = 'Outside host action'; document.body.appendChild(button) })
    await page.locator('#outside-workspace-focus').focus()
    const mode = await page.evaluate(() => window.__store.get().selectionTool)
    await page.keyboard.press('a'); await page.keyboard.press('h')
    assert.equal(await page.evaluate(() => window.__store.get().selectionTool), mode)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })
  await step('grab and rotated resize cursors reflect the active gesture and unchanged keyboard edits return focus', async (page, fixture) => {
    await ready(page)
    await page.evaluate(() => {
      const state = window.__store.get(), shape = state.deck.slides[0].shapes.find(shape => shape.id === 's1:4')
      window.__store.set({ selectedIds: [shape.id], deck: { ...state.deck, slides: [{ ...state.deck.slides[0], shapes: state.deck.slides[0].shapes.map(item => item.id === shape.id ? { ...item, geometry: { ...item.geometry, rotation: 45 } } : item) }, ...state.deck.slides.slice(1)] } })
    })
    await settleReact(page)
    const handle = page.locator('.dsh-ppt-native-selection [data-handle="se"]')
    assert.equal(await handle.evaluate(node => getComputedStyle(node).cursor), 'ns-resize')
    const at = await handle.boundingBox()
    await page.mouse.move(at.x + at.width / 2, at.y + at.height / 2); await page.mouse.down()
    await settleReact(page)
    assert.equal(await page.locator('.dsh-ppt-native-canvas').evaluate(node => getComputedStyle(node).cursor), 'ns-resize')
    await page.keyboard.press('Escape'); await page.mouse.up()
    await page.getByTestId('tool-hand').click()
    const viewport = page.locator('.dsh-ppt-native-viewport'), box = await viewport.boundingBox()
    await page.mouse.move(box.x + 25, box.y + 25); await page.mouse.down()
    await settleReact(page)
    assert.equal(await viewport.evaluate(node => getComputedStyle(node).cursor), 'grabbing')
    await page.mouse.up(); await settleReact(page)
    assert.equal(await viewport.evaluate(node => getComputedStyle(node).cursor), 'grab')
    await page.locator('.dsh-ppt-native-canvas').focus(); await page.keyboard.press('v'); await page.keyboard.press('F2')
    const editor = page.getByLabel('编辑幻灯片文字'); await editor.waitFor(); await editor.press('Meta+Enter')
    await settleReact(page)
    assert.equal(await editor.count(), 0)
    assert.equal(await page.locator('.dsh-ppt-native-canvas').evaluate(node => node === document.activeElement), true)
    assert.equal(fixture.requests.filter(request => request.path.endsWith('/apply')).length, 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('fine trackpad deltas accumulate within and across frames without a zoom dead zone', async (page, fixture) => {
    await ready(page)
    const scales = []
    for (const mode of ['one', 'burst', 'frames']) {
      await page.evaluate(() => window.__store.set({ canvasCommand: { type: 'zoom', zoom: .8, seq: Math.random() } }))
      await settleReact(page)
      const result = await page.evaluate(async mode => {
        const wrap = document.querySelector('.dsh-ppt-native-viewport'), canvas = document.querySelector('.dsh-ppt-native-canvas')
        const frame = () => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))
        const bounds = wrap.getBoundingClientRect(), cx = bounds.left + wrap.clientWidth * .56, cy = bounds.top + wrap.clientHeight * .54
        const before = canvas.getBoundingClientRect(), z = window.__store.get().zoom, world = { x: (cx - before.left) / z, y: (cy - before.top) / z }
        let count = 0
        const wheel = deltaY => { count++; wrap.dispatchEvent(new WheelEvent('wheel', { deltaY, ctrlKey: true, clientX: cx, clientY: cy, bubbles: true, cancelable: true })) }
        if (mode === 'one') wheel(-100)
        else for (let i = 0; i < 100; i++) { wheel(-1); if (mode === 'frames') await frame() }
        await frame()
        const after = canvas.getBoundingClientRect(), zoom = window.__store.get().zoom
        return { count, zoom, drift: Math.hypot(after.left + world.x * zoom - cx, after.top + world.y * zoom - cy) }
      }, mode)
      assert.equal(result.count, mode === 'one' ? 1 : 100)
      assert(Math.abs(result.zoom - .8 * Math.exp(.15)) < 1e-10, `${mode} lost wheel input: ${JSON.stringify(result)}`)
      assert(result.drift <= 1, `${mode} pointer anchor drift ${result.drift}px`)
      scales.push(result.zoom)
    }
    assert(Math.max(...scales) - Math.min(...scales) < 1e-10)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('thin lines and unfilled contours use screen-pixel hit tolerance at every zoom', async (page, fixture) => {
    await ready(page)
    await page.evaluate(() => {
      const state = window.__store.get(), base = state.deck.slides[0].shapes[0]
      const make = (id, kind, geometry, style, z) => ({ ...base, id, name: id, kind, geometry: { rotation: 0, ...geometry }, style, text: null, z })
      const shapes = [make('backdrop', 'text', { x: 0, y: 0, w: state.deck.slideWidth, h: state.deck.slideHeight }, { fill: { type: 'solid', color: '#FFFFFF' } }, 0),
        make('thin-line', 'line', { x: 100, y: 100, w: 200, h: 100 }, { line: { color: '#123456', width: 1 } }, 3),
        make('ellipse', 'text', { x: 600, y: 100, w: 400, h: 300 }, { prst: 'ellipse', fill: { type: 'solid', color: '#BBCCDD' } }, 2),
        make('empty-rect', 'text', { x: 100, y: 350, w: 200, h: 100 }, { fill: { type: 'none' }, line: { color: '#123456', width: 1 } }, 4)]
      window.__store.set({ deck: { ...state.deck, slides: [{ ...state.deck.slides[0], shapes }, ...state.deck.slides.slice(1)] }, selectedIds: [] })
    })
    for (const zoom of [.2, 1, 4]) {
      await page.evaluate(zoom => window.__store.set({ canvasCommand: { type: 'zoom', zoom, seq: Math.random() } }), zoom)
      await settleReact(page)
      const click = async (x, y, expected, normal = 0) => {
        const at = await page.evaluate(({ x, y, normal }) => {
          const wrap = document.querySelector('.dsh-ppt-native-viewport'), canvas = document.querySelector('.dsh-ppt-native-canvas'), z = window.__store.get().zoom
          let box = canvas.getBoundingClientRect(), bounds = wrap.getBoundingClientRect()
          wrap.scrollLeft += box.left + x * z - bounds.left - wrap.clientWidth / 2
          wrap.scrollTop += box.top + y * z - bounds.top - wrap.clientHeight / 2
          box = canvas.getBoundingClientRect()
          return { x: box.left + x * z - normal / Math.sqrt(5), y: box.top + y * z + normal * 2 / Math.sqrt(5) }
        }, { x, y, normal })
        await page.mouse.move(at.x, at.y); await settleReact(page)
        assert.equal(await page.evaluate(() => window.__store.get().hoverId), expected, `hover at zoom ${zoom}`)
        await page.mouse.click(at.x, at.y)
        assert.deepEqual(await page.evaluate(() => window.__store.get().selectedIds), [expected], `selection at zoom ${zoom}`)
      }
      await click(200, 150, 'thin-line', 5)
      await page.evaluate(() => window.__store.set({ selectedIds: [] }))
      await click(200, 150, 'backdrop', 9)
      await page.evaluate(() => window.__store.set({ selectedIds: [] }))
      await click(601, 101, 'backdrop')
      await page.evaluate(() => window.__store.set({ selectedIds: [] }))
      await click(800, 250, 'ellipse')
      await page.evaluate(() => window.__store.set({ selectedIds: [] }))
      await click(200, 400, 'backdrop')
    }
    assert.equal(fixture.requests.filter(request => request.path.endsWith('/apply')).length, 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('successful delayed blur save keeps the focus and typing in the clicked numeric field', async (page, fixture) => {
    await ready(page)
    await page.evaluate(() => window.__store.set({ rightOpen: true, rightTab: 'properties' }))
    await settleReact(page)
    let release
    const pending = new Promise(resolve => { release = resolve })
    await page.route('**/dsh-ppt/api/apply', async route => { await pending; await route.continue() })
    try {
      const shape = await model(page), at = await location(page, shape)
      await page.mouse.dblclick(at.x, at.y)
      await page.getByLabel('编辑幻灯片文字').fill('成功保存也不能抢走下一控件的焦点')
      const numeric = page.locator('.dsh-ppt-numfield').filter({ has: page.locator('.dsh-ppt-numlabel').filter({ hasText: /^X$/ }) }).locator('input')
      await numeric.click()
      await page.waitForFunction(() => window.__store.get().saving)
      assert.equal(await numeric.evaluate(node => node === document.activeElement), true)
      release()
      await page.waitForFunction(() => window.__store.get().deck.rev === 1 && !window.__store.get().saving)
      await settleReact(page)
      assert.equal(await numeric.evaluate(node => node === document.activeElement), true)
      await numeric.press('End'); await page.keyboard.type('7')
      assert((await numeric.inputValue()).endsWith('7'))
      await numeric.press('Escape')
      assert.equal(fixture.requests.filter(request => request.path.endsWith('/apply')).length, 1)
    } finally { release() }
  })

  await step('double-click selects the word under the pointer and editing never duplicates the old text layer', async (page, fixture) => {
    await ready(page)
    await page.evaluate(() => {
      const state = window.__store.get(), shape = state.deck.slides[0].shapes.find(shape => shape.id === 's1:4')
      const updated = { ...shape, geometry: { x: 100, y: 100, w: 650, h: 130, rotation: 0 }, text: { ...shape.text, plain: 'Alpha Bravo Charlie', fontSize: 24, fontFamily: 'Arial', anchor: 'top', align: 'left', paragraphs: [{ runs: [{ text: 'Alpha Bravo Charlie', fontSize: 24, fontFamily: 'Arial' }] }] } }
      window.__store.set({ deck: { ...state.deck, slides: [{ ...state.deck.slides[0], shapes: [updated] }, ...state.deck.slides.slice(1)] } })
    })
    await settleReact(page)
    const at = await page.locator('.dsh-ppt-native-artwork [data-shape-id="s1:4"] .dsh-ppt-text').evaluate(node => {
      const walker = document.createTreeWalker(node, NodeFilter.SHOW_TEXT)
      let text
      while ((text = walker.nextNode())) if (text.textContent.includes('Bravo')) {
        const start = text.textContent.indexOf('Bravo'), range = document.createRange(); range.setStart(text, start); range.setEnd(text, start + 5)
        const box = range.getBoundingClientRect(); return { x: box.x + box.width / 2, y: box.y + box.height / 2 }
      }
      throw new Error('Visible fixture word missing')
    })
    await page.mouse.dblclick(at.x, at.y)
    const editor = page.getByLabel('编辑幻灯片文字')
    await editor.waitFor()
    assert.equal(await editor.evaluate(node => node.value.slice(node.selectionStart, node.selectionEnd)), 'Bravo')
    assert.equal(await page.locator('.dsh-ppt-native-artwork [data-shape-id="s1:4"] .dsh-ppt-text').innerText(), '')
    await editor.press('Escape')
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('page views retain the document centre after another page changes the window and sidebar size', async (page, fixture) => {
    await ready(page)
    await page.evaluate(() => window.__store.set({ canvasCommand: { type: 'zoom', zoom: 2, seq: 1 } }))
    await settleReact(page)
    const centre = () => page.evaluate(() => {
      const wrap = document.querySelector('.dsh-ppt-native-viewport'), canvas = document.querySelector('.dsh-ppt-native-canvas'), a = wrap.getBoundingClientRect(), b = canvas.getBoundingClientRect(), z = window.__store.get().zoom
      return { x: (a.left + wrap.clientWidth / 2 - b.left) / z, y: (a.top + wrap.clientHeight / 2 - b.top) / z, zoom: z }
    })
    await page.locator('.dsh-ppt-native-viewport').evaluate(node => { node.scrollLeft += 151; node.scrollTop += 93 })
    await settleReact(page)
    const before = await centre()
    await page.evaluate(() => window.__store.set({ slideIndex: 1 }))
    await settleReact(page)
    await page.setViewportSize({ width: 1280, height: 900 })
    await page.evaluate(() => window.__store.set({ rightOpen: true, rightTab: 'annotations' }))
    await settleReact(page)
    await page.evaluate(() => window.__store.set({ slideIndex: 0 }))
    await settleReact(page)
    const after = await centre()
    assert.equal(after.zoom, before.zoom)
    const drift = Math.hypot((after.x - before.x) * after.zoom, (after.y - before.y) * after.zoom)
    assert(drift <= 1, `remembered document centre drift ${drift}px: ${JSON.stringify({ before, after })}`)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })
} catch (error) {
  failed++; failures.push(error.stack ?? String(error)); console.error(`FAIL native canvas infrastructure: ${error.message}`)
} finally { if (harness) await harness.close() }

console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
for (const failure of failures) console.error(failure)
process.exitCode = failed ? 1 : 0
