import assert from 'node:assert/strict'
import { mkdirSync, writeFileSync, readFileSync } from 'node:fs'
import { createHash } from 'node:crypto'
import { join, resolve } from 'node:path'
import { createMacHarness, settleReact } from './helpers/mac-browser.mjs'

let passed = 0, failed = 0
const failures = [], metrics = []
const artifacts = process.env.DSH_PPT_TEST_ARTIFACTS ? resolve(process.env.DSH_PPT_TEST_ARTIFACTS) : null
if (artifacts) mkdirSync(artifacts, { recursive: true })
const harness = await createMacHarness()
async function check(name, body, settings) {
  try { await harness.withPage(body, settings); passed++; console.log(`PASS workbench: ${name}`) }
  catch (error) { failed++; failures.push(`${name}: ${error.stack}`); console.error(`FAIL workbench: ${name}: ${error.message}`) }
}
try {
  for (const [width, height] of [[1280, 800], [1440, 900], [1920, 1080]]) {
    for (const colorScheme of ['light', 'dark']) for (const dpr of [1, 2]) {
      await check(`${width}×${height} ${colorScheme} DPR ${dpr} chrome and content remain separate`, async page => {
        const layout = await page.evaluate(() => {
          const rect = selector => { const r = document.querySelector(selector).getBoundingClientRect(); return { x: r.x, y: r.y, w: r.width, h: r.height } }
          return { header: rect('.dsh-ppt-workspace-header'), toolbar: rect('.dsh-ppt-workspace-toolbar'), footer: rect('.dsh-ppt-workspace-status'), side: rect('.dsh-ppt-workspace-side'), thumbs: rect('.dsh-ppt-thumbs'), viewport: rect('.dsh-ppt-native-viewport'),
            family: getComputedStyle(document.querySelector('.dsh-ppt-workspace')).fontFamily, background: getComputedStyle(document.querySelector('.dsh-ppt-workspace')).backgroundColor }
        })
        assert.equal(layout.header.h, 48); assert.equal(layout.toolbar.h, 40); assert.equal(layout.footer.h, 28)
        assert.equal(layout.side.w, 300); assert.equal(layout.thumbs.w, 176)
        assert(layout.viewport.w > 600); assert(layout.viewport.h > 600)
        assert.match(layout.family, /system-ui|Segoe|apple/)
        const before = await page.evaluate(() => getComputedStyle(document.querySelector('.dsh-ppt-native-artwork .dsh-ppt-el')).fontSize)
        await page.getByRole('tab', { name: /批注/ }).click(); await settleReact(page)
        assert.equal(await page.evaluate(() => getComputedStyle(document.querySelector('.dsh-ppt-native-artwork .dsh-ppt-el')).fontSize), before)
        if (artifacts && dpr === 1) await page.screenshot({ path: join(artifacts, `workbench-${width}-${colorScheme}.png`) })
      }, { viewport: { width, height }, deviceScaleFactor: dpr, colorScheme, platform: 'Win32' })
    }
  }
  for (const colorScheme of ['light', 'dark']) await check(`${colorScheme} precise page preview preserves annotation overlay and document bytes`, async (page, fixture) => {
    await page.evaluate(() => {
      const actions = window.__app.__forTests.actions, s = window.__store.get()
      const first = actions.createAnnotation({ slideId: s.deck.slides[0].id, target: { kind: 'element', elementId: s.deck.slides[0].shapes.find(shape => shape.text).id } })
      actions.updateAnnotation(first, { instruction: '把标题精简为「第三季度复盘」，保留原有字号和对齐方式。' }); actions.finishAnnotation(first)
      const second = actions.createAnnotation({ slideId: s.deck.slides[1].id, target: { kind: 'region', rect: { x: 80, y: 140, w: 500, h: 260 } } })
      actions.updateAnnotation(second, { instruction: '突出关键增长数据，统一使用品牌蓝。' }); actions.finishAnnotation(second)
      window.__store.set({ renderMode: 'fitted', slideIndex: 0, rightTab: 'annotations', rightOpen: true, activeAnnotationId: first })
    })
    await page.waitForFunction(() => window.__store.get().canvasRenderStatus === 'precise', undefined, { timeout: 65000 })
    assert.equal(await page.locator('.dsh-ppt-annotation-pin').count(), 1)
    assert.equal(await page.getByTestId('send-annotations').isEnabled(), true)
    const background = await page.locator('.dsh-ppt-workspace').evaluate(node => getComputedStyle(node).backgroundColor)
    const intensity = Number(background.match(/\d+/)[0]); assert(colorScheme === 'dark' ? intensity < 70 : intensity > 220)
    const { readFileSync } = await import('node:fs')
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    if (artifacts) await page.screenshot({ path: join(artifacts, `workspace-presentation-${colorScheme}.png`) })
  }, { viewport: { width: 1440, height: 900 }, colorScheme, deviceScaleFactor: 1, platform: 'Win32', fileName: '季度业务复盘.pptx' })
  await check('responsive layout follows container width and right drawer does not change manual zoom', async page => {
    await page.evaluate(() => window.__store.set({ canvasCommand: { type: 'zoom', zoom: 1.2, seq: Date.now() } }))
    await settleReact(page)
    await page.evaluate(() => { const root = document.querySelector('.dsh-ppt-workspace'); root.style.width = '1080px' })
    await settleReact(page)
    assert.equal(await page.locator('.dsh-ppt-thumbs').isVisible(), false)
    await page.evaluate(() => { document.querySelector('.dsh-ppt-workspace').style.width = '780px' })
    await settleReact(page)
    assert.equal(await page.evaluate(() => getComputedStyle(document.querySelector('.dsh-ppt-workspace-side')).position), 'absolute')
    assert.equal(await page.evaluate(() => window.__store.get().zoom), 1.2)
    await page.getByTestId('workspace-side-panel').getByRole('button', { name: '收起侧栏', exact: true }).click(); await settleReact(page)
    assert.equal(await page.evaluate(() => window.__store.get().zoom), 1.2)
    if (artifacts) await page.screenshot({ path: join(artifacts, 'workbench-narrow.png') })
  }, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 2 })

  await check('multiline annotations survive reload, page changes and panel collapse with stable identity', async page => {
    await page.evaluate(() => {
      const a = window.__app.__forTests.actions, s = window.__store.get()
      const id = a.createAnnotation({ slideId: s.deck.slides[0].id, target: { kind: 'element', elementId: s.deck.slides[0].shapes[0].id } })
      a.updateAnnotation(id, { instruction: '标题更简洁\n保留原有配色' }); a.finishAnnotation(id)
      window.__originalNote = id
    })
    const id = await page.evaluate(() => window.__originalNote)
    await page.waitForTimeout(250)
    await page.evaluate(() => window.__store.set({ open: false })); await settleReact(page)
    await page.getByRole('button', { name: 'PPT 画布', exact: true }).click(); await settleReact(page)
    await page.reload(); await page.waitForFunction(() => window.__ready)
    await page.waitForFunction(() => window.__store.get().annotations.length === 1)
    assert.equal(await page.evaluate(() => window.__store.get().annotations[0].annotationId), id)
    assert.equal(await page.evaluate(() => window.__store.get().annotations[0].instruction), '标题更简洁\n保留原有配色')
  })

  await check('numeric fields preview, reject empty values, cancel and commit exactly one history step', async (page, fixture) => {
    const shape = await page.evaluate(() => window.__store.get().deck.slides[0].shapes.find(s => s.geometry.w > 50))
    await page.evaluate(id => window.__store.set({ selectedIds: [id], rightTab: 'properties' }), shape.id)
    await settleReact(page)
    const input = page.locator('.dsh-ppt-numfield').filter({ has: page.locator('.dsh-ppt-numlabel').filter({ hasText: /^X$/ }) }).locator('input')
    await input.fill(''); await input.blur(); await settleReact(page)
    assert.equal(await input.getAttribute('aria-invalid'), 'true')
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/apply')).length, 0)
    await input.fill(String(shape.geometry.x + 20)); await settleReact(page)
    assert.equal(await page.evaluate(() => window.__store.get().geometryPreview.geometry.x), shape.geometry.x + 20)
    await input.press('Escape'); await settleReact(page)
    assert.equal(await page.evaluate(() => window.__store.get().geometryPreview), null)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/apply')).length, 0)
    await input.fill(String(shape.geometry.x + 10)); await input.press('Enter')
    await page.waitForFunction(() => window.__store.get().deck.rev === 1)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/apply')).length, 1)
    assert.equal(await page.evaluate(id => window.__store.get().deck.slides[0].shapes.find(s => s.id === id).geometry.x, shape.id), shape.geometry.x + 10)
  })

  await check('overlapping numbered annotations stay distinct and outside chat focus owns no document keys', async (page, fixture) => {
    await page.evaluate(() => {
      const a = window.__app.__forTests.actions, s = window.__store.get()
      for (let i = 0; i < 3; i++) { const id = a.createAnnotation({ slideId: s.deck.slides[0].id, target: { kind: 'region', rect: { x: 80, y: 100, w: 200, h: 100 } } }); a.updateAnnotation(id, { instruction: `第${i + 1}条` }); a.finishAnnotation(id) }
      const input = document.createElement('textarea'); input.setAttribute('aria-label', '宿主聊天输入'); document.body.append(input); input.focus()
    })
    await settleReact(page)
    const boxes = await page.locator('.dsh-ppt-annotation-pin').evaluateAll(nodes => nodes.map(node => { const b = node.getBoundingClientRect(); return { x: b.x, y: b.y, w: b.width, h: b.height } }))
    assert.equal(boxes.length, 3)
    for (let i = 0; i < boxes.length; i++) for (let j = i + 1; j < boxes.length; j++) assert(boxes[i].x + boxes[i].w <= boxes[j].x || boxes[j].x + boxes[j].w <= boxes[i].x || boxes[i].y + boxes[i].h <= boxes[j].y || boxes[j].y + boxes[j].h <= boxes[i].y)
    const external = page.getByLabel('宿主聊天输入'); await external.press('Meta+z'); await external.press('a'); await external.press('ArrowRight')
    await page.evaluate(() => { const outside = document.createElement('button'); outside.textContent = '宿主外部控件'; document.body.append(outside); outside.focus() })
    await page.keyboard.press('a'); await page.keyboard.press('h')
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/undo') || r.path.endsWith('/apply')).length, 0)
    assert.equal(await page.evaluate(() => window.__store.get().selectionTool), 'select')
  })

  await check('100-page / 5,000-object input benchmark and pointer anchored zoom drift', async (page, fixture) => {
    await page.evaluate(() => {
      window.__store.set({ slideIndex: 0, renderMode: 'fitted', selectionTool: 'select', selectedIds: [], rightOpen: false })
    })
    await settleReact(page)
    const measurements = await page.evaluate(async () => {
      const store = window.__store, canvas = document.querySelector('.dsh-ppt-native-canvas'), wrap = document.querySelector('.dsh-ppt-native-viewport')
      const targetId = store.get().deck.slides[0].shapes[0].id
      const material = () => canvas.querySelector('[data-shape-id="' + targetId + '"]')
      store.set({ canvasCommand: { type: 'zoom', zoom: .8, seq: Date.now() } }); await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))
      let box = canvas.getBoundingClientRect(), z = store.get().zoom
      const x = box.left + 70 * z, y = box.top + 70 * z
      const dispatch = (type, px, py) => canvas.dispatchEvent(new PointerEvent(type, { pointerId: 9, pointerType: 'mouse', button: 0, buttons: type === 'pointerup' ? 0 : 1, clientX: px, clientY: py, altKey: true, bubbles: true }))
      dispatch('pointerdown', x, y)
      // Cross the deliberate 3 CSS px gesture threshold before measuring
      // continuous manipulation; sub-threshold movement must remain a click.
      dispatch('pointermove', x + 8, y + 5)
      await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))
      const samples = [], visible = [], intervals = []; let previous = performance.now()
      for (let i = 1; i <= 60; i++) {
        const previousLeft = material().style.left
        const started = performance.now(); dispatch('pointermove', x + 8 + i * .5, y + 5 + i * .2)
        await new Promise(resolve => {
          const observe = new MutationObserver(() => { if (material()?.style.left !== previousLeft) { observe.disconnect(); resolve() } })
          observe.observe(canvas, { attributes: true, childList: true, subtree: true }); setTimeout(() => { observe.disconnect(); resolve() }, 100)
        })
        samples.push(performance.now() - started)
        await new Promise(r => requestAnimationFrame(r)); const now = performance.now(); visible.push(now - started); intervals.push(now - previous); previous = now
      }
      window.dispatchEvent(new KeyboardEvent('keydown', { key: 'Escape', bubbles: true }))
      box = canvas.getBoundingClientRect(); z = store.get().zoom
      const cx = box.left + 330 * z, cy = box.top + 200 * z, before = { x: (cx - box.left) / z, y: (cy - box.top) / z }
      wrap.dispatchEvent(new WheelEvent('wheel', { deltaY: -73, clientX: cx, clientY: cy, ctrlKey: true, bubbles: true, cancelable: true }))
      await new Promise(r => requestAnimationFrame(() => requestAnimationFrame(r)))
      box = canvas.getBoundingClientRect(); z = store.get().zoom
      const drift = Math.hypot(box.left + before.x * z - cx, box.top + before.y * z - cy)
      const p95 = list => list.sort((a, b) => a - b)[Math.floor(list.length * .95)]
      return { pages: store.get().deck.slides.length, objects: store.get().deck.slides.reduce((n, s) => n + s.shapes.length, 0), inputToDomP95: p95(samples), inputToVisibleP95: p95(visible), frameIntervalP95: p95(intervals), zoomDriftCssPx: drift, samples: samples.length, dpr: devicePixelRatio }
    })
    const report = { ...measurements, fixture: 'benchmark-100x50.pptx', fixtureBytes: fixture.originalBytes.length, fixtureSha256: createHash('sha256').update(fixture.originalBytes).digest('hex'), backgroundRendererRequested: fixture.requests.some(r => r.path.endsWith('/render')) }
    metrics.push(report); console.log(`METRICS ${JSON.stringify(report)}`)
    assert.equal(measurements.pages, 100); assert.equal(measurements.objects, 5000)
    assert(measurements.inputToDomP95 <= 33, `P95 ${measurements.inputToDomP95}ms exceeds 33ms`)
    assert(measurements.inputToVisibleP95 <= 33, `visible P95 ${measurements.inputToVisibleP95}ms exceeds 33ms`)
    assert(measurements.zoomDriftCssPx <= 1, `zoom drift ${measurements.zoomDriftCssPx}px exceeds 1px`)
    assert.equal(report.backgroundRendererRequested, true, 'LibreOffice rendering must run concurrently with gestures')
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  }, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, platform: 'Win32', benchmark: true, fileName: '100页性能样例.pptx' })
} finally { await harness.close() }
if (artifacts) writeFileSync(join(artifacts, 'workbench-metrics.json'), JSON.stringify({ generatedAt: new Date().toISOString(), metrics }, null, 2))
console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
for (const failure of failures) console.error(failure)
if (failed) process.exitCode = 1
