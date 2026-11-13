// Real React/Chromium, disposable PPTX files and the actual Host renderer.
// Platform input and DPR are simulated; this is not a native macOS run.
import assert from 'node:assert/strict'
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { createHash } from 'node:crypto'
import { readZip, writeZip } from '../host/zip.js'
import { parseXml, serializeXml, findAll, childOf, getAttr, setAttr, removeChildren, appendChild } from '../host/xml.js'
import { createMacHarness, settleReact } from './helpers/mac-browser.mjs'

const artifacts = resolve(process.env.DSH_PPT_TEST_ARTIFACTS ?? 'test-artifacts/polish')
mkdirSync(artifacts, { recursive: true })
const measurements = [], failures = []
const filter = process.argv.find(argument => argument.startsWith('--filter='))?.slice('--filter='.length)
let passed = 0, failed = 0
const harness = await createMacHarness()
const editorSelector = '.dsh-ppt-annotation-input, .dsh-ppt-annotation-card textarea'
const numeric = (page, label) => page.locator('.dsh-ppt-numfield').filter({ has: page.locator('.dsh-ppt-numlabel').filter({ hasText: new RegExp(`^${label}$`) }) }).locator('input')
const unchanged = fixture => assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
async function check(name, body, settings = {}) {
  if (filter && !name.includes(filter)) return
  try { await harness.withPage(body, { fileName: settings.benchmark ? '100页性能样例.pptx' : '季度业务复盘.pptx', ...settings }); passed++; console.log(`PASS polish: ${name}`) }
  catch (error) { failed++; failures.push(`${name}: ${error.stack}`); console.error(`FAIL polish: ${name}: ${error.message}`) }
}
async function prepare(page, extra = {}) {
  await page.evaluate(extra => window.__store.set({ renderMode: 'dom', rightOpen: true, rightTab: 'properties', selectionTool: 'select', ...extra }), extra)
  await settleReact(page)
}
async function addNote(page, { slideIndex = 0, target = { kind: 'element', elementId: 's1:4' }, instruction = '保留稳定的批注要求与光标位置' } = {}) {
  return page.evaluate(({ slideIndex, target, instruction }) => {
    const actions = window.__app.__forTests.actions, deck = window.__store.get().deck
    const id = actions.createAnnotation({ slideId: deck.slides[slideIndex].id, target })
    actions.updateAnnotation(id, { instruction }); actions.finishAnnotation(id)
    return id
  }, { slideIndex, target, instruction })
}
async function realPng(page) {
  await page.waitForFunction(() => {
    const image = document.querySelector('.dsh-ppt-native-artwork > .dsh-ppt-rendered')
    return image?.complete && image.naturalWidth > 0 && getComputedStyle(image).display !== 'none'
  }, undefined, { timeout: 65000 })
  await settleReact(page)
}
async function documentLocation(page, id, fx = .2, fy = .2) {
  return page.evaluate(({ id, fx, fy }) => {
    const state = window.__store.get(), shape = state.deck.slides[state.slideIndex].shapes.find(item => item.id === id)
    const box = document.querySelector('.dsh-ppt-native-canvas').getBoundingClientRect()
    return { x: box.left + (shape.geometry.x + shape.geometry.w * fx) * state.zoom,
      y: box.top + (shape.geometry.y + shape.geometry.h * fy) * state.zoom }
  }, { id, fx, fy })
}
async function saveScreenshot(page, name) {
  // Drawer/popover entry transitions last 180ms. Capture their settled visual
  // state; gesture latency measurements deliberately do not use this helper.
  await page.waitForTimeout(220); await settleReact(page)
  await page.screenshot({ path: join(artifacts, `${name}.png`) })
}
async function sampleArtwork(page, points) {
  const screenshot = await page.locator('.dsh-ppt-native-artwork').screenshot()
  return page.evaluate(async ({ png, points }) => {
    const image = new Image(); image.src = `data:image/png;base64,${png}`; await image.decode()
    const canvas = document.createElement('canvas'); canvas.width = image.width; canvas.height = image.height
    const context = canvas.getContext('2d'); context.drawImage(image, 0, 0)
    return points.map(point => {
      const x = Math.round(point.x * image.width), y = Math.round(point.y * image.height), pixels = context.getImageData(x - 1, y - 1, 3, 3).data
      return [0, 1, 2].map(channel => { let sum = 0; for (let i = channel; i < pixels.length; i += 4) sum += pixels[i]; return Math.round(sum / 9) })
    })
  }, { png: screenshot.toString('base64'), points })
}

try {
  console.log(`Polish simulation: Chromium ${harness.version}; actual Host + LibreOffice; isolated files.`)
  for (const platform of ['MacIntel', 'Win32']) await check(`${platform} subpixel wheel deltas equal one aggregate event without rounding dead zones`, async (page, fixture) => {
    await prepare(page, { rightOpen: false })
    const result = await page.evaluate(async platform => {
      const frame = () => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve)))
      const store = window.__store, wrap = document.querySelector('.dsh-ppt-native-viewport'), canvas = document.querySelector('.dsh-ppt-native-canvas')
      const bounds = wrap.getBoundingClientRect(), at = { x: bounds.left + bounds.width * .61, y: bounds.top + bounds.height * .44 }
      const ctrl = platform === 'Win32', meta = !ctrl
      const reset = async () => { store.set({ canvasCommand: { type: 'zoom', zoom: .8, seq: Math.random() } }); await frame() }
      const coordinate = () => { const b = canvas.getBoundingClientRect(); return { x: (at.x - b.left) / store.get().zoom, y: (at.y - b.top) / store.get().zoom } }
      const send = deltaY => wrap.dispatchEvent(new WheelEvent('wheel', { bubbles: true, cancelable: true, deltaY, clientX: at.x, clientY: at.y, ctrlKey: ctrl, metaKey: meta }))
      const measure = async (count, delta, separated) => {
        await reset(); const point = coordinate()
        for (let i = 0; i < count; i++) { send(delta); if (separated) await frame() }
        await frame(); const b = canvas.getBoundingClientRect(), zoom = store.get().zoom
        return { zoom, drift: Math.hypot(b.left + point.x * zoom - at.x, b.top + point.y * zoom - at.y) }
      }
      return { sameFrame: await measure(200, -.125, false), separateFrames: await measure(25, -1, true), aggregate: await measure(1, -25, false), expected: .8 * Math.exp(25 * .0015), dpr: devicePixelRatio }
    }, platform)
    for (const [name, value] of Object.entries(result).filter(([, value]) => typeof value === 'object')) {
      assert(Math.abs(value.zoom - result.expected) < 1e-11, `${name} zoom ${value.zoom} != ${result.expected}`)
      assert(value.drift <= 1, `${name} pointer drift ${value.drift}px`)
    }
    assert.equal(fixture.requests.filter(item => /\/(apply|undo|redo)$/.test(item.path)).length, 0)
    unchanged(fixture); measurements.push({ kind: 'micro-wheel', platform, ...result })
  }, { viewport: { width: 1440, height: 900 }, platform, deviceScaleFactor: platform === 'MacIntel' ? 2 : 1 })

  await check('an in-flight X save cannot clear the newer Y preview or steal its focus', async (page, fixture) => {
    await prepare(page, { selectedIds: ['s1:4'] })
    const shape = await page.evaluate(() => window.__store.get().deck.slides[0].shapes.find(shape => shape.id === 's1:4'))
    let release, entered
    const waiting = new Promise(resolve => { entered = resolve })
    const gate = new Promise(resolve => { release = resolve })
    let first = true
    await page.route('**/dsh-ppt/api/apply', async route => {
      if (first) { first = false; entered(); await gate }
      await route.continue()
    })
    try {
      await numeric(page, 'X').fill(String(shape.geometry.x + 20)); await numeric(page, 'X').press('Enter')
      await waiting
      await numeric(page, 'Y').fill(String(shape.geometry.y + 35))
      assert.equal(await page.evaluate(() => window.__store.get().geometryPreview.geometry.y), shape.geometry.y + 35)
      release(); await page.waitForFunction(() => window.__store.get().deck.rev === 1); await settleReact(page)
      assert.equal(await numeric(page, 'Y').evaluate(node => node === document.activeElement), true)
      assert.equal(await page.evaluate(() => window.__store.get().geometryPreview.geometry.y), shape.geometry.y + 35)
      const material = await page.locator('.dsh-ppt-native-artwork [data-shape-id="s1:4"]').evaluate(node => ({ x: parseFloat(node.style.left), y: parseFloat(node.style.top) }))
      assert(Math.abs(material.x - shape.geometry.x - 20) < .02); assert(Math.abs(material.y - shape.geometry.y - 35) < .02)
      await numeric(page, 'Y').press('Enter')
      await page.waitForFunction(() => window.__store.get().deck.rev === 2); await settleReact(page)
      assert.equal(fixture.requests.filter(item => item.path.endsWith('/apply')).length, 2)
      assert.equal(await page.evaluate(() => window.__store.get().geometryPreview), null)
      assert.equal(await page.evaluate(() => window.__store.get().deck.slides[0].shapes.find(shape => shape.id === 's1:4').geometry.y), shape.geometry.y + 35)
    } finally { release() }
  }, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1 })

  await check('saving text on blur respects the property input the user just clicked', async (page, fixture) => {
    await prepare(page, { selectedIds: ['s1:4'] })
    const at = await documentLocation(page, 's1:4')
    await page.mouse.dblclick(at.x, at.y)
    const editor = page.getByLabel('编辑幻灯片文字', { exact: true }); await editor.fill('保存文字后继续调整 X 坐标')
    await numeric(page, 'X').click()
    await page.waitForFunction(() => window.__store.get().deck.rev === 1); await settleReact(page)
    assert.equal(await numeric(page, 'X').evaluate(node => node === document.activeElement), true)
    assert.equal(await editor.count(), 0)
    assert.equal(await page.evaluate(() => window.__store.get().deck.slides[0].shapes.find(shape => shape.id === 's1:4').text.plain), '保存文字后继续调整 X 坐标')
    assert.equal(fixture.requests.filter(item => item.path.endsWith('/apply')).length, 1)
  }, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1 })

  await check('one annotation editor migrates to the narrow sidebar and back with text, selection and focus intact', async (page, fixture) => {
    await prepare(page)
    const id = await addNote(page)
    await page.getByRole('button', { name: '编辑批注 1', exact: true }).click(); await settleReact(page)
    let editor = page.locator(editorSelector)
    assert.equal(await editor.count(), 1)
    await editor.fill('第一行要求：品牌蓝\n第二行要求：保持原有字号')
    await editor.evaluate(node => { node.focus(); node.setSelectionRange(3, 10, 'backward'); node.dispatchEvent(new Event('select', { bubbles: true })) })
    await page.setViewportSize({ width: 820, height: 900 }); await settleReact(page)
    await page.waitForFunction(() => window.__store.get().annotationEditorPlacement === 'sidebar')
    editor = page.locator(editorSelector)
    assert.equal(await editor.count(), 1)
    assert.equal(await editor.evaluate(node => node === document.activeElement), true)
    assert.deepEqual(await editor.evaluate(node => ({ start: node.selectionStart, end: node.selectionEnd, direction: node.selectionDirection })), { start: 3, end: 10, direction: 'backward' })
    await saveScreenshot(page, 'annotation-narrow-selection')
    await page.setViewportSize({ width: 1920, height: 1080 }); await settleReact(page)
    await page.waitForFunction(() => window.__store.get().annotationEditorPlacement === 'canvas')
    assert.equal(await page.locator(editorSelector).count(), 1)
    assert.equal(await page.locator(editorSelector).evaluate(node => node === document.activeElement), true)
    assert.equal(await page.locator(editorSelector).inputValue(), '第一行要求：品牌蓝\n第二行要求：保持原有字号')
    assert.equal(await page.evaluate(id => window.__store.get().editingAnnotationId === id, id), true)
    await page.locator(editorSelector).press('Meta+Enter'); await settleReact(page)
    assert.equal(await page.locator(editorSelector).count(), 0)
    assert.equal(await page.locator('.dsh-ppt-annotation-card textarea').count(), 0)
    unchanged(fixture)
  }, { viewport: { width: 1920, height: 1080 }, deviceScaleFactor: 2 })

  await check('repeated Locate reveals the same offscreen target without reopening its editor or changing manual zoom', async (page, fixture) => {
    await prepare(page)
    const id = await addNote(page, { slideIndex: 2, target: { kind: 'element', elementId: 's3:5' } })
    await page.evaluate(id => window.__app.__forTests.actions.focusAnnotation(id, { edit: false }), id)
    await settleReact(page)
    await page.evaluate(() => window.__store.set({ canvasCommand: { type: 'zoom', zoom: 1.6, seq: Math.random() } })); await settleReact(page)
    const card = page.locator(`[data-annotation-id="${id}"]`)
    for (let attempt = 0; attempt < 2; attempt++) {
      await page.locator('.dsh-ppt-native-viewport').evaluate(node => { node.scrollLeft = 0; node.scrollTop = 0 })
      await settleReact(page)
      await card.locator('.dsh-ppt-annotation-locate').click(); await settleReact(page)
      const visibility = await page.evaluate(() => {
        const root = document.querySelector('.dsh-ppt-native-canvas').getBoundingClientRect(), view = document.querySelector('.dsh-ppt-native-viewport').getBoundingClientRect(), state = window.__store.get()
        const g = state.deck.slides[2].shapes.find(shape => shape.id === 's3:5').geometry
        return { x: root.left + g.x * state.zoom, y: root.top + g.y * state.zoom, right: root.left + (g.x + g.w) * state.zoom, bottom: root.top + (g.y + g.h) * state.zoom, view: { left: view.left, top: view.top, right: view.right, bottom: view.bottom }, zoom: state.zoom }
      })
      assert(visibility.x >= visibility.view.left + 23 && visibility.right <= visibility.view.right - 23, JSON.stringify(visibility))
      assert(visibility.y >= visibility.view.top + 23 && visibility.bottom <= visibility.view.bottom - 23, JSON.stringify(visibility))
      assert.equal(visibility.zoom, 1.6); assert.equal(await page.locator(editorSelector).count(), 0)
    }
    unchanged(fixture)
  }, { viewport: { width: 1920, height: 1080 }, deviceScaleFactor: 1 })

  for (const colorScheme of ['light', 'dark']) for (const deviceScaleFactor of [1, 2]) await check(`${colorScheme} DPR ${deviceScaleFactor} workspace/popover bounds and typography remain usable`, async (page, fixture) => {
    await prepare(page)
    await addNote(page)
    await page.getByRole('button', { name: '编辑批注 1', exact: true }).click(); await settleReact(page)
    const bounds = await page.evaluate(selector => {
      const box = node => { const r = node.getBoundingClientRect(); return { left: r.left, top: r.top, right: r.right, bottom: r.bottom, width: r.width, height: r.height } }
      const editor = document.querySelector(selector), root = document.querySelector('.dsh-ppt-workspace'), style = getComputedStyle(editor)
      const popover = editor.closest('.dsh-ppt-annotation-editor'), title = popover?.querySelector('strong')
      const rgb = color => color.match(/[\d.]+/g).slice(0, 3).map(Number)
      const luminance = color => rgb(color).map(c => c / 255).map(c => c <= .04045 ? c / 12.92 : ((c + .055) / 1.055) ** 2.4).reduce((sum, c, i) => sum + c * [.2126, .7152, .0722][i], 0)
      const foreground = title ? getComputedStyle(title).color : style.color, background = popover ? getComputedStyle(popover).backgroundColor : style.backgroundColor
      const a = luminance(foreground), b = luminance(background), contrast = (Math.max(a, b) + .05) / (Math.min(a, b) + .05)
      return { editor: box(editor), workspace: box(root), focus: editor === document.activeElement, count: document.querySelectorAll(selector).length, font: parseFloat(style.fontSize), dpr: devicePixelRatio, foreground, background, contrast }
    }, editorSelector)
    assert.equal(bounds.count, 1); assert.equal(bounds.focus, true); assert(bounds.font >= 12)
    assert(bounds.contrast >= 4.5, `popover title contrast ${bounds.contrast.toFixed(2)}:1 < 4.5:1 (${bounds.foreground} on ${bounds.background})`)
    assert(bounds.editor.left >= bounds.workspace.left && bounds.editor.right <= bounds.workspace.right)
    assert(bounds.editor.top >= bounds.workspace.top && bounds.editor.bottom <= bounds.workspace.bottom)
    await saveScreenshot(page, `workspace-${colorScheme}-dpr${deviceScaleFactor}`)
    measurements.push({ kind: 'editor-layout', colorScheme, ...bounds }); unchanged(fixture)
  }, { viewport: { width: 1440, height: 900 }, colorScheme, deviceScaleFactor })

  for (const [slideIndex, ids] of [[0, ['s1:4', 's1:5', 's1:8']], [1, ['s2:3', 's2:6']], [2, ['s3:4']]]) await check(`page ${slideIndex + 1} common objects preserve placement through exact PNG → DOM → exact PNG`, async (page, fixture) => {
    await prepare(page, { renderMode: 'fitted', rightOpen: false, slideIndex })
    await realPng(page)
    const source = await page.locator('.dsh-ppt-native-artwork > .dsh-ppt-rendered').getAttribute('src')
    const before = await page.locator('.dsh-ppt-native-artwork').screenshot()
    await saveScreenshot(page, `continuity-page${slideIndex + 1}-png-before`)
    for (const id of ids) {
      await page.evaluate(id => {
        const state = window.__store.get(), shape = state.deck.slides[state.slideIndex].shapes.find(shape => shape.id === id)
        window.__store.set({ selectedIds: [id], geometryPreview: { id, geometry: { ...shape.geometry } } })
      }, id)
      await settleReact(page)
      assert.equal(await page.locator('.dsh-ppt-native-artwork > .dsh-ppt-rendered').isVisible(), false)
      const geometry = await page.locator(`.dsh-ppt-native-artwork [data-shape-id="${id}"]`).evaluate(node => {
        const state = window.__store.get(), shape = state.deck.slides[state.slideIndex].shapes.find(shape => shape.id === node.dataset.shapeId)
        const root = document.querySelector('.dsh-ppt-native-canvas').getBoundingClientRect(), box = node.getBoundingClientRect()
        return { id: shape.id, kind: shape.kind, delta: { x: box.left - root.left - shape.geometry.x * state.zoom, y: box.top - root.top - shape.geometry.y * state.zoom, w: box.width - shape.geometry.w * state.zoom, h: box.height - Math.max(shape.geometry.h, 1) * state.zoom } }
      })
      for (const [axis, error] of Object.entries(geometry.delta)) assert(Math.abs(error) <= 1, `${id} ${axis} drift ${error}px`)
      const image = page.locator(`.dsh-ppt-native-artwork [data-shape-id="${id}"] img`)
      if (await image.count()) assert.equal(await image.evaluate(node => node.complete && node.naturalWidth > 0), true)
      await saveScreenshot(page, `continuity-${id.replace(':', '-')}-dom`)
      measurements.push({ kind: 'png-dom-geometry', ...geometry })
    }
    await page.evaluate(() => window.__store.set({ geometryPreview: null, selectedIds: [] })); await realPng(page)
    assert.equal(await page.locator('.dsh-ppt-native-artwork > .dsh-ppt-rendered').getAttribute('src'), source)
    const after = await page.locator('.dsh-ppt-native-artwork').screenshot()
    assert.deepEqual(after, before, 'returning to the same exact PNG must reproduce identical artwork pixels')
    await saveScreenshot(page, `continuity-page${slideIndex + 1}-png-after`)
    assert.equal(fixture.requests.filter(item => item.path.endsWith('/apply')).length, 0); unchanged(fixture)
  }, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, platform: 'Win32' })

  await check('white text on blue retains its fill while dragging and the in-place editor keeps that fill', async (page, fixture) => {
    await fixture.store.apply({ summary: '临时颜色样例', ops: [ { op: 'setFill', id: 's1:4', color: '#1746A2' }, { op: 'setTextStyle', id: 's1:4', color: '#FFFFFF' } ] }, { source: 'user' })
    const bytes = readFileSync(fixture.filePath)
    await page.reload(); await page.waitForFunction(() => window.__ready); await prepare(page, { renderMode: 'fitted', rightOpen: false })
    await realPng(page)
    const at = await documentLocation(page, 's1:4'), material = page.locator('.dsh-ppt-native-artwork [data-shape-id="s1:4"]')
    await page.keyboard.down('Alt'); await page.mouse.move(at.x, at.y); await page.mouse.down(); await page.mouse.move(at.x + 35, at.y + 20, { steps: 4 }); await settleReact(page)
    const color = await material.evaluate(node => getComputedStyle(node).backgroundColor)
    assert.equal(color, 'rgb(23, 70, 162)')
    await saveScreenshot(page, 'blue-white-drag-dom')
    await page.keyboard.press('Escape'); await page.mouse.up(); await page.keyboard.up('Alt'); await realPng(page)
    await page.mouse.dblclick(at.x, at.y)
    const editor = page.getByLabel('编辑幻灯片文字', { exact: true }); await editor.waitFor()
    const fillPoint = await page.evaluate(() => {
      const state = window.__store.get(), g = state.deck.slides[0].shapes.find(shape => shape.id === 's1:4').geometry
      return { x: (g.x + g.w * .8) / state.deck.slideWidth, y: (g.y + g.h * .8) / state.deck.slideHeight }
    })
    assert.deepEqual(await sampleArtwork(page, [fillPoint]), [[23, 70, 162]], 'editing must preserve the visible blue fill without a white cover or duplicate alpha fill')
    await saveScreenshot(page, 'blue-white-text-editor'); await editor.press('Escape')
    assert.deepEqual(readFileSync(fixture.filePath), bytes)
  }, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1 })

  const gradientVariants = process.argv.includes('--diagnose-gradient') ? ['opaque', 'uniform', 'solid'] : ['varying']
  for (const gradientVariant of gradientVariants) await check(`real OOXML gradient stop alpha and outline survive the DOM bridge (${gradientVariant})`, async (page, fixture) => {
    const entries = readZip(readFileSync(fixture.filePath))
    const tree = parseXml(Buffer.from(entries.get('ppt/slides/slide1.xml')).toString('utf8'))
    const shape = findAll(tree, 'p:sp').find(node => getAttr(childOf(childOf(node, 'p:nvSpPr'), 'p:cNvPr'), 'id') === '5')
    const properties = childOf(shape, 'p:spPr')
    // The demo's theme effectRef=2 adds an inherited LO shadow underneath a
    // translucent fill. Theme effects exceed the documented DOM preview's
    // scope; isolate fill interpolation here, while retaining an explicit
    // diagnostic mode and screenshots for that separate renderer limitation.
    const isolateAlpha = !process.argv.includes('--with-theme-shadow')
    if (isolateAlpha) setAttr(childOf(childOf(shape, 'p:style'), 'a:effectRef'), 'idx', '0')
    for (const tag of ['a:solidFill', 'a:gradFill', 'a:noFill', 'a:ln']) removeChildren(properties, tag)
    const firstAlpha = gradientVariant === 'opaque' ? '100000' : '50000', lastAlpha = gradientVariant === 'varying' ? '80000' : firstAlpha
    appendChild(properties, parseXml(gradientVariant === 'solid' ? '<a:solidFill><a:srgbClr val="1746A2"><a:alpha val="50000"/></a:srgbClr></a:solidFill>'
      : `<a:gradFill><a:gsLst><a:gs pos="0"><a:srgbClr val="1746A2"><a:alpha val="${firstAlpha}"/></a:srgbClr></a:gs><a:gs pos="100000"><a:srgbClr val="D72B74"><a:alpha val="${lastAlpha}"/></a:srgbClr></a:gs></a:gsLst><a:lin ang="5400000" scaled="1"/></a:gradFill>`))
    appendChild(properties, parseXml('<a:ln w="38100"><a:solidFill><a:srgbClr val="16A34A"><a:alpha val="75000"/></a:srgbClr></a:solidFill><a:prstDash val="solid"/></a:ln>'))
    entries.set('ppt/slides/slide1.xml', Buffer.from(serializeXml(tree)))
    const bytes = writeZip([...entries].map(([name, data]) => ({ name, data })))
    writeFileSync(fixture.filePath, bytes); await fixture.store.open(fixture.filePath, { force: true })
    await page.reload(); await page.waitForFunction(() => window.__ready); await prepare(page, { renderMode: 'fitted', rightOpen: false })
    await realPng(page)
    const points = await page.evaluate(() => {
      const deck = window.__store.get().deck, g = deck.slides[0].shapes.find(shape => shape.id === 's1:5').geometry
      return [...[.2, .55, .9].map(fraction => ({ x: (g.x + g.w * .95) / deck.slideWidth, y: (g.y + g.h * fraction) / deck.slideHeight })), { x: .5, y: .9 }]
    })
    const pngColors = await sampleArtwork(page, points)
    await saveScreenshot(page, `gradient-${gradientVariant}${isolateAlpha ? '-isolated' : ''}-alpha-outline-png`)
    await page.evaluate(() => {
      const shape = window.__store.get().deck.slides[0].shapes.find(shape => shape.id === 's1:5')
      window.__store.set({ selectedIds: ['s1:5'], geometryPreview: { id: shape.id, geometry: { ...shape.geometry } } })
    }); await settleReact(page)
    const style = await page.locator('.dsh-ppt-native-artwork [data-shape-id="s1:5"]').evaluate(node => {
      const style = getComputedStyle(node)
      const stroke = node.querySelector('.dsh-ppt-shape-stroke rect'), outline = stroke && getComputedStyle(stroke)
      return { background: style.backgroundImage, borderWidth: style.borderTopWidth, outlineColor: outline?.stroke, outlineWidth: outline?.strokeWidth, outlineOpacity: outline?.strokeOpacity }
    })
    if (gradientVariant !== 'solid') {
      assert.match(style.background, /linear-gradient/)
      assert.match(style.background, gradientVariant === 'opaque' ? /rgb\(23, 70, 162\)/ : /rgba\(23, 70, 162, 0\.5\)/)
      assert.match(style.background, gradientVariant === 'opaque' ? /rgb\(215, 43, 116\)/ : gradientVariant === 'varying' ? /rgba\(215, 43, 116, 0\.8\)/ : /rgba\(215, 43, 116, 0\.5\)/)
    }
    assert.equal(style.outlineColor, 'rgb(22, 163, 74)'); assert.equal(style.outlineWidth, '4px'); assert.equal(style.outlineOpacity, '0.75')
    assert.equal(style.borderWidth, '0px', 'the outline must not consume the text layout box')
    const domColors = await sampleArtwork(page, points)
    const channelDrift = Math.max(...domColors.flatMap((color, i) => color.map((channel, j) => Math.abs(channel - pngColors[i][j]))))
    await saveScreenshot(page, `gradient-${gradientVariant}${isolateAlpha ? '-isolated' : ''}-alpha-outline-dom`)
    const report = { kind: 'gradient-alpha', variant: gradientVariant, isolateAlpha, ...style, pngColors, domColors, channelDrift }
    measurements.push(report); console.log(`GRADIENT ${JSON.stringify(report)}`)
    assert(channelDrift <= 8, `gradient color jumps between exact PNG and DOM by ${channelDrift}/255: ${JSON.stringify({ pngColors, domColors })}`)
    assert.deepEqual(readFileSync(fixture.filePath), bytes)
    await page.evaluate(() => window.__store.set({ selectedIds: [], geometryPreview: null })); await realPng(page)
    assert.deepEqual(await sampleArtwork(page, points), pngColors)
  }, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 2 })

  await check('real 100-page / 5,000-object PPTX pan and zoom latency remain bounded during background rendering', async (page, fixture) => {
    await prepare(page, { rightOpen: false, renderMode: 'fitted', selectionTool: 'hand' })
    const result = await page.evaluate(async () => {
      const store = window.__store, canvas = document.querySelector('.dsh-ppt-native-canvas'), wrap = document.querySelector('.dsh-ppt-native-viewport')
      const frame = () => new Promise(resolve => requestAnimationFrame(resolve))
      store.set({ canvasCommand: { type: 'zoom', zoom: 1.2, seq: Math.random() } }); await frame(); await frame()
      const box = wrap.getBoundingClientRect(), at = { x: box.left + box.width * .55, y: box.top + box.height * .5 }
      const pan = [], zoom = [], panVisible = [], zoomVisible = [], frameIntervals = []
      let previousFrame = performance.now()
      const pointer = (type, x, y) => wrap.dispatchEvent(new PointerEvent(type, { pointerId: 29, pointerType: 'mouse', button: 0, buttons: type === 'pointerup' ? 0 : 1, clientX: x, clientY: y, bubbles: true, cancelable: true }))
      pointer('pointerdown', at.x, at.y)
      for (let i = 1; i <= 60; i++) {
        const before = wrap.scrollLeft, started = performance.now(); pointer('pointermove', at.x - i * 2, at.y - i)
        for (let frameCount = 0; wrap.scrollLeft === before && frameCount < 8; frameCount++) await frame()
        pan.push(performance.now() - started)
        await frame(); const now = performance.now(); panVisible.push(now - started); frameIntervals.push(now - previousFrame); previousFrame = now
      }
      pointer('pointerup', at.x - 120, at.y - 60)
      const b = canvas.getBoundingClientRect(), initialZoom = store.get().zoom
      const anchor = { x: (at.x - b.left) / initialZoom, y: (at.y - b.top) / initialZoom }
      for (let i = 0; i < 60; i++) {
        const before = store.get().zoom, started = performance.now()
        wrap.dispatchEvent(new WheelEvent('wheel', { deltaY: -.5, ctrlKey: true, clientX: at.x, clientY: at.y, bubbles: true, cancelable: true }))
        for (let frameCount = 0; store.get().zoom === before && frameCount < 8; frameCount++) await frame()
        zoom.push(performance.now() - started)
        await frame(); const now = performance.now(); zoomVisible.push(now - started); frameIntervals.push(now - previousFrame); previousFrame = now
      }
      await frame(); await frame()
      const end = canvas.getBoundingClientRect(), p95 = values => [...values].sort((a, b) => a - b)[Math.floor(values.length * .95)]
      return { pages: store.get().deck.slides.length, objects: store.get().deck.slides.reduce((n, slide) => n + slide.shapes.length, 0), panInputToDomP95: p95(pan), zoomInputToDomP95: p95(zoom), panInputToVisibleFrameP95: p95(panVisible), zoomInputToVisibleFrameP95: p95(zoomVisible), frameIntervalP95: p95(frameIntervals), zoomDriftCssPx: Math.hypot(end.left + anchor.x * store.get().zoom - at.x, end.top + anchor.y * store.get().zoom - at.y), panSamples: pan.length, zoomSamples: zoom.length, dpr: devicePixelRatio }
    })
    result.fixtureBytes = fixture.originalBytes.length; result.fixtureSha256 = createHash('sha256').update(fixture.originalBytes).digest('hex')
    result.backgroundRendererRequested = fixture.requests.some(item => item.path.endsWith('/render'))
    measurements.push({ kind: '100x50-pan-zoom', ...result }); console.log(`METRICS ${JSON.stringify(result)}`)
    assert.equal(result.pages, 100); assert.equal(result.objects, 5000)
    assert(result.panInputToDomP95 <= 33, `pan P95 ${result.panInputToDomP95}ms > 33ms`)
    assert(result.zoomInputToDomP95 <= 33, `zoom P95 ${result.zoomInputToDomP95}ms > 33ms`)
    assert(result.panInputToVisibleFrameP95 <= 33, `visible pan P95 ${result.panInputToVisibleFrameP95}ms > 33ms`)
    assert(result.zoomInputToVisibleFrameP95 <= 33, `visible zoom P95 ${result.zoomInputToVisibleFrameP95}ms > 33ms`)
    assert(result.zoomDriftCssPx <= 1, `zoom pointer drift ${result.zoomDriftCssPx}px`)
    assert.equal(result.backgroundRendererRequested, true); unchanged(fixture)
  }, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, platform: 'Win32', benchmark: true })
} finally {
  await harness.close()
  writeFileSync(join(artifacts, 'polish-metrics.json'), JSON.stringify({ generatedAt: new Date().toISOString(), passed, failed, measurements, failures }, null, 2))
}
console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
for (const failure of failures) console.error(failure)
process.exitCode = failed ? 1 : 0
