// macOS interaction simulation: Mac UA + MacIntel + DPR 2, real React/Chromium
// on the current OS, real HTTP API and disposable PPTX files. No paid model,
// real macOS native runtime, Safari, or native file dialog is exercised.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { createMacHarness, settleReact } from './helpers/mac-browser.mjs'

let harness
let passed = 0
let failed = 0
const failures = []

async function step(name, body) {
  try {
    await harness.withPage(body)
    passed += 1
    console.log(`PASS mac-sim: ${name}`)
  } catch (error) {
    failed += 1
    failures.push(`${name}: ${error.stack ?? error}`)
    console.error(`FAIL mac-sim: ${name}: ${error.message}`)
  }
}

async function textShapes(page) {
  return page.evaluate(() => window.__store.get().deck.slides[0].shapes
    .filter(shape => shape.text?.plain?.trim() && shape.geometry?.w > 30 && shape.geometry?.h > 20)
    .map(shape => ({ id: shape.id, geometry: shape.geometry })))
}

async function clickShape(page, id) {
  const box = await page.locator(`.dsh-ppt-canvas [data-shape-id="${id}"]`).boundingBox()
  await page.keyboard.down('Meta')
  await page.mouse.click(box.x + 14, box.y + 14)
  await page.keyboard.up('Meta')
  await settleReact(page)
}

try {
  harness = await createMacHarness()
  console.log(`macOS FRONTEND SIMULATION · Chromium ${harness.version} · real React/Host API · MacIntel/Mac UA/DPR 2`)

  await step('Mac browser identity and Retina-like pixel ratio are explicit simulation settings', async page => {
    const identity = await page.evaluate(() => ({ platform: navigator.platform, userAgent: navigator.userAgent, dpr: devicePixelRatio }))
    assert.equal(identity.platform, 'MacIntel')
    assert.match(identity.userAgent, /Macintosh; Intel Mac OS X 14_0/)
    assert.equal(identity.dpr, 2)
  })

  await step('Cmd-click adds and toggles element selection without text editing or writes', async (page, fixture) => {
    const shapes = await textShapes(page)
    assert(shapes.length >= 2, 'fixture must contain two text elements')
    await clickShape(page, shapes[0].id)
    await clickShape(page, shapes[1].id)
    assert.deepEqual(await page.evaluate(() => window.__store.get().selectedIds), [shapes[0].id, shapes[1].id])
    assert.equal(await page.locator('.dsh-ppt-textedit').count(), 0)
    await clickShape(page, shapes[1].id)
    assert.deepEqual(await page.evaluate(() => window.__store.get().selectedIds), [shapes[0].id])
    assert.equal(await page.evaluate(() => window.__inputEvents.filter(event => event.type === 'pointerdown' && event.metaKey && !event.ctrlKey).length), 3)
    assert.equal(fixture.requests.filter(request => request.path.endsWith('/apply')).length, 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('Cmd-wheel changes slide zoom using Meta rather than Control', async page => {
    await page.evaluate(() => {
      // A deliberate user zoom exits auto-fit; setting the raw preference alone
      // would still allow a pending container resize to recompute the fit value.
      window.__store.set({ canvasCommand: { type: 'zoom', zoom: .75, seq: Date.now() } })
      window.__macWheelDeltas = []
      document.addEventListener('wheel', event => window.__macWheelDeltas.push({
        deltaX: event.deltaX, deltaY: event.deltaY, deltaMode: event.deltaMode,
        metaKey: event.metaKey, ctrlKey: event.ctrlKey,
      }), { capture: true })
    })
    await page.waitForFunction(() => window.__store.get().zoom === .75)
    await settleReact(page)
    const box = await page.locator('.dsh-ppt-canvas').boundingBox()
    const pointer = { x: box.x + 100, y: box.y + 100 }, coordinate = { x: 100 / .75, y: 100 / .75 }
    const assertAnchor = async () => {
      await settleReact(page)
      const drift = await page.evaluate(({ pointer, coordinate }) => {
        const box = document.querySelector('.dsh-ppt-canvas').getBoundingClientRect(), zoom = window.__store.get().zoom
        return Math.hypot(box.left + coordinate.x * zoom - pointer.x, box.top + coordinate.y * zoom - pointer.y)
      }, { pointer, coordinate })
      assert(drift <= 1, `Mac Meta-wheel pointer anchor drift ${drift}px exceeds 1 CSS px`)
    }
    await page.mouse.move(pointer.x, pointer.y)
    await page.keyboard.down('Meta')
    await page.mouse.wheel(0, -100)
    await page.keyboard.up('Meta')
    await page.waitForFunction(() => window.__macWheelDeltas.length === 1)
    const first = await page.evaluate(() => window.__macWheelDeltas[0])
    // Chromium/CDP can convert physical wheel input to CSS-pixel deltas at
    // DPR 2. The production contract consumes the actual DOM delta, not -100.
    assert(Number.isFinite(first.deltaY) && first.deltaY < 0)
    assert.equal(first.deltaX, 0); assert.equal(first.deltaMode, 0)
    assert(first.metaKey && !first.ctrlKey)
    // Hardware deltas retain their full precision; only the displayed percent
    // is rounded. A tiny tolerance covers floating point multiplication.
    const expectedIn = .75 * Math.exp(-first.deltaY * .0015)
    await page.waitForFunction(expected => Math.abs(window.__store.get().zoom - expected) < 1e-10, expectedIn)
    assert(expectedIn > .75, 'negative wheel delta must zoom in continuously')
    await assertAnchor()
    await page.keyboard.down('Meta')
    await page.mouse.wheel(0, 100)
    await page.keyboard.up('Meta')
    await page.waitForFunction(() => window.__macWheelDeltas.length === 2)
    const second = await page.evaluate(() => window.__macWheelDeltas[1])
    assert.equal(second.deltaY, -first.deltaY)
    assert.equal(second.deltaX, 0); assert.equal(second.deltaMode, 0)
    assert(second.metaKey && !second.ctrlKey)
    const expectedOut = expectedIn * Math.exp(-second.deltaY * .0015)
    await page.waitForFunction(expected => Math.abs(window.__store.get().zoom - expected) < 1e-10, expectedOut)
    assert(Math.abs(expectedOut - .75) < 1e-10)
    await assertAnchor()
    const wheels = await page.evaluate(() => window.__inputEvents.filter(event => event.type === 'wheel'))
    assert.equal(wheels.length, 2)
    assert(wheels.every(event => event.metaKey && !event.ctrlKey))
    console.log(`mac-sim wheel deltas=${first.deltaY},${second.deltaY} zoom=.75→${expectedIn}→${expectedOut}`)
  })

  await step('Cmd-Z and Cmd-Shift-Z call real undo/redo APIs and restore exact PPTX bytes', async (page, fixture) => {
    const shape = (await textShapes(page))[0]
    assert(shape)
    await page.evaluate(async id => {
      await window.__app.__forTests.actions.manual([{ op: 'move', id, dx: 8, dy: 0 }], 'Mac command history fixture')
    }, shape.id)
    await page.waitForFunction(() => window.__store.get().deck.rev === 1)
    const edited = readFileSync(fixture.filePath)
    assert.notDeepEqual(edited, fixture.originalBytes, 'the preparation must really write the disposable PPTX')
    await page.locator('.dsh-ppt-canvas').focus()
    await page.keyboard.press('Meta+z')
    await page.waitForFunction(() => window.__store.get().deck.rev === 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    assert.equal(fixture.requests.filter(request => request.method === 'POST' && request.path.endsWith('/undo')).length, 1)
    await page.keyboard.press('Meta+Shift+z')
    await page.waitForFunction(() => window.__store.get().deck.rev === 1)
    assert.deepEqual(readFileSync(fixture.filePath), edited)
    assert.equal(fixture.requests.filter(request => request.method === 'POST' && request.path.endsWith('/redo')).length, 1)
    const keys = await page.evaluate(() => window.__inputEvents.filter(event => event.type === 'keydown' && event.key?.toLowerCase() === 'z'))
    assert.equal(keys.length, 2)
    assert(keys.every(event => event.metaKey && !event.ctrlKey))
    assert.equal(keys[0].shiftKey, false)
    assert.equal(keys[1].shiftKey, true)
  })

  await step('Chinese IME Enter on the simulated Mac does not send, queue or write', async (page, fixture) => {
    const shape = (await textShapes(page))[0]
    await page.getByTestId('tool-annotate').click()
    await clickShape(page, shape.id)
    const input = page.getByLabel('批注 1 的修改要求', { exact: true })
    await input.fill('修改中文标题，候选词确认中')
    await input.evaluate(node => {
      node.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '标' }))
      node.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 229, isComposing: true, bubbles: true }))
      node.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '标题' }))
    })
    await settleReact(page)
    assert.equal(await input.inputValue(), '修改中文标题，候选词确认中')
    assert.equal(await page.evaluate(() => window.__prompts.length), 0)
    assert.equal(await page.evaluate(() => window.__store.get().drafts.length), 0)
    assert.equal(fixture.requests.filter(request => request.method === 'POST').length, 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await step('file:///Users URI decodes Chinese names and spaces into a POSIX path', async page => {
    const result = await page.evaluate(() => window.__app.extractDroppedPath({
      dataTransfer: {
        files: [],
        getData: type => type === 'text/uri-list' ? 'file:///Users/han/%E5%B7%A5%E4%BD%9C%20%E9%A1%B9%E7%9B%AE/%E6%8A%A5%E5%91%8A%20%E4%B8%80.pptx' : '',
      },
    }))
    assert.equal(result.path, '/Users/han/工作 项目/报告 一.pptx')
    assert.equal(result.from, 'text/uri-list')
  })

} catch (error) {
  failed += 1
  failures.push(error.stack ?? String(error))
  console.error(`FAIL mac-sim infrastructure: ${error.message}`)
} finally {
  if (harness) await harness.close()
}

console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
for (const failure of failures) console.error(failure)
if (failed > 0) process.exitCode = 1
