// Real React + Chromium + actual host files. Platform input is simulated;
// LibreOffice is used only where the test explicitly checks the exact PNG.
import assert from 'node:assert/strict'
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { readDeck, pxToEmu } from '../host/pptx-read.js'
import { readZip, writeZip } from '../host/zip.js'
import { parseXml, serializeXml, childOf, findAll, getAttr, setAttr } from '../host/xml.js'
import { createMacHarness, settleReact } from './helpers/mac-browser.mjs'

const artifacts = process.env.DSH_PPT_TEST_ARTIFACTS ? resolve(process.env.DSH_PPT_TEST_ARTIFACTS) : null
if (artifacts) mkdirSync(artifacts, { recursive: true })
const harness = await createMacHarness()
const failures = []
const filter = process.argv.find(argument => argument.startsWith('--filter='))?.slice('--filter='.length)
let passed = 0, failed = 0
const numeric = (page, label) => page.locator('.dsh-ppt-numfield').filter({ has: page.locator('.dsh-ppt-numlabel').filter({ hasText: new RegExp(`^${label}$`) }) }).locator('input')
const diskShape = (fixture, id) => readDeck(readFileSync(fixture.filePath), fixture.filePath, fixture.store.view().rev).slides.flatMap(slide => slide.shapes).find(shape => shape.id === id)
async function check(name, body, settings = {}) {
  if (filter && !name.includes(filter)) return
  try {
    await harness.withPage(body, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, platform: 'Win32', ...settings })
    passed++; console.log(`PASS edit-continuity: ${name}`)
  } catch (error) { failed++; failures.push(`${name}: ${error.stack}`); console.error(`FAIL edit-continuity: ${name}: ${error.message}`) }
}
async function prepare(page, extra = {}) {
  await page.evaluate(extra => window.__store.set({ renderMode: 'dom', selectedIds: ['s1:4'], rightOpen: true, rightTab: 'properties', selectionTool: 'select', ...extra }), extra)
  await settleReact(page)
}
async function reload(page, extra = {}) {
  await page.reload(); await page.waitForFunction(() => window.__ready)
  await prepare(page, extra)
}
async function pointAt(page, id, fx = .25, fy = .2) {
  return page.evaluate(({ id, fx, fy }) => {
    const state = window.__store.get(), shape = state.deck.slides[state.slideIndex].shapes.find(shape => shape.id === id)
    const box = document.querySelector('.dsh-ppt-native-canvas').getBoundingClientRect()
    return { x: box.left + (shape.geometry.x + shape.geometry.w * fx) * state.zoom, y: box.top + (shape.geometry.y + shape.geometry.h * fy) * state.zoom }
  }, { id, fx, fy })
}
async function exactPng(page) {
  await page.waitForFunction(() => {
    const image = document.querySelector('.dsh-ppt-native-artwork > .dsh-ppt-rendered')
    return image?.complete && image.naturalWidth > 0 && getComputedStyle(image).display !== 'none'
  }, undefined, { timeout: 65000 })
  await settleReact(page)
}
async function sample(page, points) {
  const bounds = await page.locator('.dsh-ppt-native-artwork').evaluate(node => {
    const box = node.getBoundingClientRect(); return { x: box.left, y: box.top, w: box.width, h: box.height, viewportWidth: innerWidth }
  })
  // A locator screenshot can scroll the unscaled artwork's layout box. Keep the
  // current viewport fixed and sample its transformed, visible artwork instead.
  const png = await page.screenshot()
  return page.evaluate(async ({ data, points, bounds }) => {
    const image = new Image(); image.src = `data:image/png;base64,${data}`; await image.decode()
    const canvas = document.createElement('canvas'); canvas.width = image.width; canvas.height = image.height
    const context = canvas.getContext('2d'); context.drawImage(image, 0, 0)
    const scale = image.width / bounds.viewportWidth
    return points.map(point => {
      const pixels = context.getImageData(Math.round((bounds.x + point.x * bounds.w) * scale) - 1, Math.round((bounds.y + point.y * bounds.h) * scale) - 1, 3, 3).data
      return [0, 1, 2].map(channel => { let total = 0; for (let i = channel; i < pixels.length; i += 4) total += pixels[i]; return Math.round(total / 9) })
    })
  }, { data: png.toString('base64'), points, bounds })
}
async function screenshot(page, name) {
  if (!artifacts) return
  await page.evaluate(() => Promise.all(document.getAnimations().filter(animation => animation.effect?.getTiming().iterations !== Infinity).map(animation => animation.finished.catch(() => {}))))
  await page.screenshot({ path: join(artifacts, `${name}.png`) })
}

try {
  await check('zoom rejects invalid Enter without changing the view, Escape cancels, and a valid Enter applies', async (page, fixture) => {
    await prepare(page)
    const zoom = await page.evaluate(() => window.__store.get().zoom), input = page.getByLabel('画布缩放百分比', { exact: true })
    await input.fill('abc'); await input.press('Enter'); await settleReact(page)
    assert.equal(await input.inputValue(), 'abc'); assert.equal(await input.getAttribute('aria-invalid'), 'true')
    assert.match(await page.locator('.dsh-ppt-zoom-error').textContent(), /20–400/)
    assert.equal(await page.evaluate(() => window.__store.get().zoom), zoom)
    await input.press('Escape'); await settleReact(page)
    assert.equal(await input.inputValue(), String(Math.round(zoom * 100))); assert.equal(await input.getAttribute('aria-invalid'), 'false')
    await input.fill('125'); await input.press('Enter'); await settleReact(page)
    assert.equal(await page.evaluate(() => window.__store.get().zoom), 1.25)
    assert.equal(await page.locator('.dsh-ppt-zoom-error').count(), 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await check('same field can return to its original value while an earlier save is pending, with two undo entries', async (page, fixture) => {
    await prepare(page)
    const original = diskShape(fixture, 's1:4').geometry.x
    let release, entered, requests = 0
    const gate = new Promise(resolve => { release = resolve }), waiting = new Promise(resolve => { entered = resolve })
    await page.route('**/dsh-ppt/api/apply', async route => {
      requests++
      if (requests === 1) { entered(); await gate }
      await route.continue()
    })
    try {
      await numeric(page, 'X').fill(String(original + 40)); await numeric(page, 'X').press('Enter'); await waiting
      await numeric(page, 'X').fill(String(original)); await numeric(page, 'X').press('Enter')
      assert.equal(await page.evaluate(() => window.__store.get().saving), true)
      release()
      await page.waitForFunction(() => window.__store.get().deck.rev === 2 && !window.__store.get().saving)
      assert.equal(requests, 2); assert.equal(fixture.store.historyStatus().entries.length, 2)
      assert.equal(diskShape(fixture, 's1:4').geometry.x, original)
      assert.equal(await numeric(page, 'X').inputValue(), String(original))
      assert.equal(await page.evaluate(() => window.__store.get().geometryPreview), null)
    } finally { release() }
  })

  for (const leave of ['close sidebar', 'select another object']) await check(`failed numeric preview is removed when leaving by ${leave} and never returns after a later save`, async (page, fixture) => {
    await prepare(page)
    const originalA = diskShape(fixture, 's1:4').geometry.x, originalB = diskShape(fixture, 's1:6').geometry.x
    let first = true
    await page.route('**/dsh-ppt/api/apply', route => {
      if (first) { first = false; return route.fulfill({ status: 503, contentType: 'application/json', body: JSON.stringify({ ok: false, error: { code: 'ioFailed', message: '测试：数值暂时无法保存' } }) }) }
      return route.continue()
    })
    await numeric(page, 'X').fill(String(originalA + 60)); await numeric(page, 'X').press('Enter')
    await page.waitForFunction(() => document.querySelector('.dsh-ppt-numfield input[aria-invalid="true"]'))
    assert.equal(await page.evaluate(() => window.__store.get().geometryPreview.geometry.x), originalA + 60)
    assert.equal(await page.getByRole('button', { name: '重试保存', exact: true }).count(), 0, 'local numeric errors must not create a global duplicate retry')
    if (leave === 'close sidebar') { await page.getByTestId('workspace-side-panel').getByRole('button', { name: '收起侧栏', exact: true }).click(); await settleReact(page) }
    const at = await pointAt(page, 's1:6')
    await page.mouse.click(at.x, at.y); await settleReact(page)
    assert.deepEqual(await page.evaluate(() => window.__store.get().selectedIds), ['s1:6'])
    if (leave === 'close sidebar') await page.getByRole('button', { name: '展开侧栏', exact: true }).click()
    await settleReact(page)
    assert.equal(await page.evaluate(() => window.__store.get().geometryPreview), null)
    await numeric(page, 'X').fill(String(originalB + 12)); await numeric(page, 'X').press('Enter')
    await page.waitForFunction(() => window.__store.get().deck.rev === 1 && !window.__store.get().saving)
    assert.equal(await page.evaluate(() => window.__store.get().geometryPreview), null)
    assert.equal(diskShape(fixture, 's1:4').geometry.x, originalA)
    assert.equal(diskShape(fixture, 's1:6').geometry.x, originalB + 12)
  })

  await check('global style failure stays visible with one retry and retry saves then clears the error', async (page, fixture) => {
    await prepare(page)
    let attempts = 0
    await page.route('**/dsh-ppt/api/apply', route => {
      attempts++
      if (attempts <= 2) return route.fulfill({ status: 503, contentType: 'application/json', body: JSON.stringify({ ok: false, error: { code: 'ioFailed', message: '测试：文件被占用，稍后重试' } }) })
      return route.continue()
    })
    await page.evaluate(() => window.__app.__forTests.actions.manual([{ op: 'setFill', id: 's1:4', color: '#123456' }], '设置填充色'))
    await page.getByRole('button', { name: '重试保存', exact: true }).waitFor()
    const banner = page.locator('.dsh-ppt-errorbar')
    assert.match(await banner.textContent(), /文件被占用/)
    assert.match(await page.locator('.dsh-ppt-save-state').textContent(), /待处理/)
    const retry = page.getByRole('button', { name: '重试保存', exact: true })
    assert.equal(await retry.count(), 1); assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    await retry.click(); await page.waitForFunction(() => !window.__store.get().saving)
    assert.equal(await retry.count(), 1); assert.equal(fixture.store.historyStatus().entries.length, 0)
    await retry.click(); await page.waitForFunction(() => window.__store.get().deck.rev === 1 && !window.__store.get().saving)
    assert.equal(attempts, 3); assert.equal(await retry.count(), 0); assert.equal(await banner.count(), 0)
    assert.equal(diskShape(fixture, 's1:4').style.fill.color, '#123456')
    assert.equal(fixture.store.historyStatus().entries.length, 1)
  })

  await check('a four pixel outline does not move the text origin or change available width when entering the editor', async (page, fixture) => {
    await fixture.store.apply({ summary: '描边文本框测试', ops: [{ op: 'setLine', id: 's1:4', color: '#1E40AF', width: 4 }] }, { source: 'user' })
    const bytes = readFileSync(fixture.filePath)
    await reload(page, { rightOpen: false })
    const material = page.locator('.dsh-ppt-native-artwork [data-shape-id="s1:4"]')
    const before = await material.evaluate(node => {
      const text = node.querySelector('.dsh-ppt-text'), box = text.getBoundingClientRect(), style = getComputedStyle(text), zoom = window.__store.get().zoom
      const stroke = node.querySelector('.dsh-ppt-shape-stroke')
      return { box: { left: box.left, top: box.top, width: box.width, height: box.height },
        origin: { x: box.left + parseFloat(style.paddingLeft) * zoom, y: box.top + parseFloat(style.paddingTop) * zoom },
        innerWidth: (text.clientWidth - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight)) * zoom,
        border: getComputedStyle(node).borderLeftWidth, strokeWidth: stroke.querySelector('rect').getAttribute('stroke-width'), pointerEvents: getComputedStyle(stroke).pointerEvents }
    })
    assert.equal(before.border, '0px'); assert.equal(before.strokeWidth, '4'); assert.equal(before.pointerEvents, 'none')
    await screenshot(page, 'outline-text-dom')
    const at = await pointAt(page, 's1:4'); await page.mouse.dblclick(at.x, at.y)
    const editor = page.getByLabel('编辑幻灯片文字', { exact: true }); await editor.waitFor()
    const after = await editor.evaluate(node => {
      const box = node.getBoundingClientRect(), style = getComputedStyle(node)
      return { box: { left: box.left, top: box.top, width: box.width, height: box.height }, origin: { x: box.left + parseFloat(style.paddingLeft), y: box.top + parseFloat(style.paddingTop) }, innerWidth: box.width - parseFloat(style.paddingLeft) - parseFloat(style.paddingRight) }
    })
    for (const axis of ['left', 'top', 'width', 'height']) assert(Math.abs(before.box[axis] - after.box[axis]) <= 1, `${axis} jumps: ${JSON.stringify({ before, after })}`)
    for (const axis of ['x', 'y']) assert(Math.abs(before.origin[axis] - after.origin[axis]) <= 1, `text origin ${axis} jumps`)
    assert(Math.abs(before.innerWidth - after.innerWidth) <= 1, 'outline must not narrow the text content box')
    await screenshot(page, 'outline-text-editor'); await editor.press('Escape')
    assert.deepEqual(readFileSync(fixture.filePath), bytes)
  })

  await check('an explicit noFill line disappears in exact PNG and DOM and no longer captures clicks', async (page, fixture) => {
    await fixture.store.apply({ summary: '可见线条测试', ops: [{ op: 'setLine', id: 's1:8', color: '#000000', width: 6 }] }, { source: 'user' })
    await reload(page, { renderMode: 'fitted', selectedIds: [] }); await exactPng(page)
    const point = await page.evaluate(() => {
      const state = window.__store.get(), g = state.deck.slides[0].shapes.find(shape => shape.id === 's1:8').geometry
      return { x: (g.x + g.w * .5) / state.deck.slideWidth, y: g.y / state.deck.slideHeight }
    })
    const dark = (await sample(page, [point]))[0]
    await screenshot(page, 'no-fill-line-visible-control')
    assert(Math.max(...dark) < 70, `visible black line must establish the test control: ${dark}`)
    await page.evaluate(() => window.__store.set({ selectedIds: ['s1:8'] })); await settleReact(page)
    await page.getByRole('button', { name: '无边框', exact: true }).click()
    await page.waitForFunction(() => window.__store.get().deck.rev === 2 && !window.__store.get().saving)
    await page.evaluate(() => window.__store.set({ selectedIds: [], hoverId: null })); await exactPng(page)
    const pngColor = (await sample(page, [point]))[0]
    assert(Math.min(...pngColor) > 180, `noFill exact PNG must remove the black line: ${pngColor}`)
    await screenshot(page, 'no-fill-line-png')
    await prepare(page, { selectedIds: [], rightOpen: false }); await settleReact(page)
    const domColor = (await sample(page, [point]))[0]
    assert(domColor.every((value, index) => Math.abs(value - pngColor[index]) <= 3), `noFill DOM must match PNG: ${JSON.stringify({ pngColor, domColor })}`)
    const paint = page.locator('.dsh-ppt-native-artwork [data-shape-id="s1:8"] line')
    if (await paint.count()) {
      const stroke = await paint.getAttribute('stroke'), width = Number(await paint.getAttribute('stroke-width'))
      assert(stroke === 'none' || width === 0, `noFill must not paint a visible stroke: ${stroke}/${width}`)
    }
    assert.equal(diskShape(fixture, 's1:8').style.line.type, 'none')
    const at = await pointAt(page, 's1:8', .5, 0)
    await page.mouse.click(at.x, at.y); await settleReact(page)
    assert(!((await page.evaluate(() => window.__store.get().selectedIds)).includes('s1:8')), 'invisible line must not intercept selection')
    await screenshot(page, 'no-fill-line-dom')
  })

  await check('flipped SVG triangle paint agrees with contour hit testing', async (page, fixture) => {
    const entries = readZip(readFileSync(fixture.filePath)), tree = parseXml(Buffer.from(entries.get('ppt/slides/slide1.xml')).toString('utf8'))
    const node = findAll(tree, 'p:sp').find(node => getAttr(childOf(childOf(node, 'p:nvSpPr'), 'p:cNvPr'), 'id') === '5')
    const properties = childOf(node, 'p:spPr'), xfrm = childOf(properties, 'a:xfrm')
    setAttr(xfrm, 'flipH', '1'); setAttr(childOf(properties, 'a:prstGeom'), 'prst', 'rtTriangle')
    setAttr(childOf(xfrm, 'a:off'), 'x', String(pxToEmu(800))); setAttr(childOf(xfrm, 'a:off'), 'y', String(pxToEmu(530)))
    setAttr(childOf(xfrm, 'a:ext'), 'cx', String(pxToEmu(300))); setAttr(childOf(xfrm, 'a:ext'), 'cy', String(pxToEmu(140)))
    entries.set('ppt/slides/slide1.xml', Buffer.from(serializeXml(tree)))
    writeFileSync(fixture.filePath, writeZip([...entries].map(([name, data]) => ({ name, data }))))
    await fixture.store.open(fixture.filePath, { force: true })
    await fixture.store.apply({ summary: '三角形命中测试', ops: [{ op: 'setFill', id: 's1:5', color: '#00AA44' }, { op: 'setLine', id: 's1:5', color: null }] }, { source: 'user' })
    const bytes = readFileSync(fixture.filePath)
    await reload(page, { rightOpen: false, selectedIds: [] })
    const shape = diskShape(fixture, 's1:5')
    assert.equal(shape.geometry.flipH, true); assert.equal(shape.style.prst, 'rtTriangle')
    assert.equal(await page.locator('.dsh-ppt-native-artwork [data-shape-id="s1:5"] polygon').getAttribute('fill'), '#00AA44')
    const points = [.1, .9].map(fx => ({ x: (800 + 300 * fx) / 1280, y: (530 + 140 * .2) / 720 }))
    const colors = await sample(page, points)
    assert(Math.min(...colors[0]) > 180, `unpainted triangle corner: ${colors[0]}`)
    assert(colors[1][1] > colors[1][0] + 80 && colors[1][1] > colors[1][2] + 60, `flipped painted corner: ${colors[1]}`)
    const outside = await pointAt(page, 's1:5', .1, .2); await page.mouse.click(outside.x, outside.y); await settleReact(page)
    assert(!((await page.evaluate(() => window.__store.get().selectedIds)).includes('s1:5')))
    const inside = await pointAt(page, 's1:5', .9, .2); await page.mouse.click(inside.x, inside.y); await settleReact(page)
    assert.deepEqual(await page.evaluate(() => window.__store.get().selectedIds), ['s1:5'])
    await screenshot(page, 'flipped-triangle-hit')
    assert.deepEqual(readFileSync(fixture.filePath), bytes)
  })
} finally { await harness.close() }

console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
for (const failure of failures) console.error(failure)
if (failed) process.exitCode = 1
