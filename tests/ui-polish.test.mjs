// Real React + local Chromium, isolated host fixtures. These checks exercise
// workspace chrome, not native macOS, real DSH, or model output quality.
import assert from 'node:assert/strict'
import { mkdirSync, readFileSync } from 'node:fs'
import { join, resolve } from 'node:path'
import { createMacHarness, settleReact } from './helpers/mac-browser.mjs'

const artifacts = process.env.DSH_PPT_TEST_ARTIFACTS ? resolve(process.env.DSH_PPT_TEST_ARTIFACTS) : null
if (artifacts) mkdirSync(artifacts, { recursive: true })
const harness = await createMacHarness()
let passed = 0, failed = 0
const failures = []
async function check(name, body, settings = {}) {
  try {
    await harness.withPage(body, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, platform: 'Win32', fileName: '季度业务复盘.pptx', ...settings })
    passed++; console.log(`PASS ui-polish: ${name}`)
  } catch (error) { failed++; failures.push(`${name}: ${error.stack}`); console.error(`FAIL ui-polish: ${name}: ${error.message}`) }
}
async function notes(page, count = 2) {
  const ids = await page.evaluate(count => {
    const actions = window.__app.__forTests.actions, state = window.__store.get(), ids = []
    for (let index = 0; index < count; index++) {
      const slide = state.deck.slides[index % state.deck.slides.length]
      const shape = slide.shapes.find(shape => shape.text?.plain?.trim()) || slide.shapes[0]
      const id = actions.createAnnotation({ slideId: slide.id, target: { kind: 'element', elementId: shape.id } })
      actions.updateAnnotation(id, { instruction: `第 ${index + 1} 处要求：保留布局，精简这段文字。` }); actions.finishAnnotation(id); ids.push(id)
    }
    actions.focusAnnotation(ids[0], { edit: false })
    window.__store.set({ rightTab: 'annotations', rightOpen: true })
    return ids
  }, count)
  await settleReact(page)
  return ids
}
async function settleAnimations(page) {
  await page.evaluate(() => Promise.all(document.getAnimations().filter(animation => animation.effect?.getTiming().iterations !== Infinity).map(animation => animation.finished.catch(() => {}))))
}
async function snapshot(page, name) {
  if (!artifacts) return
  await settleAnimations(page)
  await page.screenshot({ path: join(artifacts, name) })
}
function contrast(foreground, background) {
  const luminance = value => {
    const rgb = value.match(/[\d.]+/g).slice(0, 3).map(Number).map(v => {
      const n = v / 255; return n <= .04045 ? n / 12.92 : ((n + .055) / 1.055) ** 2.4
    })
    return .2126 * rgb[0] + .7152 * rgb[1] + .0722 * rgb[2]
  }
  const a = luminance(foreground), b = luminance(background)
  return (Math.max(a, b) + .05) / (Math.min(a, b) + .05)
}

try {
  await check('floating controls stay on screen after restoring an off-screen box, dragging and resizing', async page => {
    await page.evaluate(() => window.__store.set({ workspaceMode: 'floating' }))
    const panel = page.locator('.dsh-ppt-float'), header = panel.locator('header')
    const exit = panel.getByRole('button', { name: '返回 DSH' })
    const more = panel.getByRole('button', { name: '更多操作', exact: true })
    const toolbar = panel.getByRole('toolbar')
    for (const width of [700, 600, 320]) {
      await page.setViewportSize({ width, height: 480 })
      await settleReact(page)
      const box = await panel.boundingBox()
      assert(box.x >= 0 && box.y >= 0 && box.x + box.width <= width && box.y + box.height <= 480, JSON.stringify(box))
      for (const button of [exit, more, toolbar.getByRole('button', { name: '展开页面列表' }), toolbar.getByRole('button', { name: /侧栏/ })]) {
        assert(await button.evaluate(node => {
          const r = node.getBoundingClientRect()
          return node.contains(document.elementFromPoint(r.x + r.width / 2, r.y + r.height / 2))
        }), await button.getAttribute('aria-label'))
      }
    }
    await toolbar.getByRole('button', { name: '展开页面列表' }).click()
    await panel.locator('.dsh-ppt-thumb').nth(1).click()
    assert.equal(await page.evaluate(() => window.__store.get().slideIndex), 1)
    assert.equal(await panel.locator('.dsh-ppt-thumbs').isVisible(), false)
    await page.setViewportSize({ width: 800, height: 640 })
    const beforeResize = await panel.boundingBox()
    const grip = await page.locator('.dsh-ppt-resize').boundingBox()
    await page.mouse.move(grip.x + 8, grip.y + 8); await page.mouse.down()
    await page.mouse.move(grip.x + 108, grip.y + 48); await page.mouse.up()
    await settleReact(page)
    const resized = await panel.boundingBox()
    assert.equal(resized.width, beforeResize.width + 100)
    assert.equal(resized.x, beforeResize.x)
    const start = await header.boundingBox()
    await page.mouse.move(start.x + 18, start.y + 16); await page.mouse.down()
    await page.mouse.move(790, 570); await page.mouse.up()
    await settleReact(page)
    const moved = await panel.boundingBox()
    assert(moved.x > start.x && moved.x + moved.width <= 800 && moved.y + moved.height <= 640)
    await exit.click()
    await page.locator('.dsh-ppt-launcher').click()
    await panel.locator('.dsh-ppt-native-canvas').focus()
    await page.keyboard.press('Escape')
    await page.locator('.dsh-ppt-launcher').waitFor()
    assert.equal(await panel.isVisible(), false)
  }, { floating: true, savedGeometry: { x: 2200, y: 1200, width: 1180, height: 760 } })

  await check('a close while a text write is pending returns to DSH and keeps failed input for retry', async (page, fixture) => {
    await page.evaluate(() => window.__store.set({ selectedIds: ['s1:4'] }))
    const canvas = page.locator('.dsh-ppt-native-canvas')
    await canvas.press('F2')
    const text = page.getByLabel('编辑幻灯片文字'), replacement = '关闭后仍保留的编辑'
    await text.fill(replacement)
    let release
    const pending = new Promise(resolve => { release = resolve })
    const routePattern = '**/dsh-ppt/api/apply'
    await page.route(routePattern, async route => {
      await pending
      await route.fulfill({ status: 409, contentType: 'application/json', body: JSON.stringify({ ok: false, error: { code: 'ioFailed', message: '写盘失败' } }) })
    })
    try {
      await page.getByRole('button', { name: '返回 DSH' }).click()
      await page.locator('.dsh-ppt-launcher').waitFor()
    } finally { release() }
    await page.waitForFunction(() => !window.__store.get().saving)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    await page.unroute(routePattern)
    await page.locator('.dsh-ppt-launcher').click()
    assert.equal(await text.inputValue(), replacement)
    await page.getByRole('button', { name: '重试保存' }).click()
    await page.waitForFunction(() => !window.__store.get().editingId)
    assert.equal(fixture.store.view().slides[0].shapes.find(s => s.id === 's1:4').text.plain, replacement)
    await canvas.press('Escape')
    assert.equal(await page.evaluate(() => window.__store.get().open), true)
    await canvas.press('Escape')
    await page.locator('.dsh-ppt-launcher').waitFor()
  }, { floating: true })

  await check('an opening error on the empty workbench leaves the exit accessible', async page => {
    await page.evaluate(() => window.__store.set({ error: '无法打开这份文稿' }))
    assert.match(await page.getByRole('alert').innerText(), /无法打开这份文稿/)
    await page.getByRole('button', { name: '返回 DSH' }).click()
    await page.locator('.dsh-ppt-launcher').waitFor()
  }, { floating: true, empty: true })

  await check('completed annotations become readable summaries with human target labels', async (page, fixture) => {
    const ids = await notes(page, 3)
    assert.equal(await page.locator('.dsh-ppt-annotation-summary').count(), 3)
    assert.equal(await page.locator('.dsh-ppt-annotation-requirement,.dsh-ppt-annotation-input').count(), 0)
    const label = await page.getByTestId('annotation-card-1').locator('.dsh-ppt-annotation-locate').textContent()
    assert.match(label, /文字 · /); assert.doesNotMatch(label, /Rectangle|TextBox/)
    await page.getByTestId('annotation-card-2').locator('.dsh-ppt-annotation-summary').click(); await settleReact(page)
    assert.equal(await page.evaluate(() => window.__store.get().editingAnnotationId), null)
    assert.equal(await page.evaluate(() => window.__store.get().activeAnnotationId), ids[1])
    assert.equal(await page.locator('.dsh-ppt-annotation-input').count(), 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    await snapshot(page, 'polish-annotation-summaries.png')
  })

  await check('sidebar editor exists only for the explicitly placed active edit and preserves selection', async page => {
    const [id] = await notes(page)
    await page.evaluate(id => {
      window.__store.set({ annotationEditorSelection: { annotationId: id, start: 2, end: 6, direction: 'backward' } })
      window.__app.__forTests.actions.editAnnotation(id)
    }, id)
    await settleReact(page)
    assert.equal(await page.locator('.dsh-ppt-annotation-requirement').count(), 1)
    assert.equal(await page.locator('.dsh-ppt-annotation-input').count(), 0)
    assert.deepEqual(await page.locator('.dsh-ppt-annotation-requirement').evaluate(node => ({ start: node.selectionStart, end: node.selectionEnd, direction: node.selectionDirection })), { start: 2, end: 6, direction: 'backward' })
    await page.locator('.dsh-ppt-annotation-requirement').press('Control+Enter'); await settleReact(page)
    assert.equal(await page.locator('.dsh-ppt-annotation-requirement').count(), 0)
    assert.equal(await page.locator('.dsh-ppt-annotation-summary').count(), 2)
    assert.equal(await page.evaluate(() => window.__store.get().editingAnnotationId), null)
  }, { viewport: { width: 780, height: 800 } })

  await check('finishing a blank temporary annotation removes it and exits editing', async page => {
    await page.evaluate(() => {
      const state = window.__store.get()
      window.__app.__forTests.actions.createAnnotation({ slideId: state.deck.slides[0].id, target: { kind: 'region', rect: { x: 100, y: 100, w: 120, h: 100 } } })
    })
    await page.locator('.dsh-ppt-annotation-requirement').waitFor()
    const finish = page.getByTestId('annotation-card-1').getByRole('button', { name: '完成', exact: true })
    assert.equal(await finish.isEnabled(), true)
    await finish.click(); await settleReact(page)
    assert.equal(await page.locator('.dsh-ppt-annotation-requirement,.dsh-ppt-annotation-input').count(), 0)
    assert.equal(await page.evaluate(() => window.__store.get().annotations.length), 0)
  }, { viewport: { width: 780, height: 800 } })

  await check('note menu keeps secondary actions out of summaries and supports keyboard dismissal', async page => {
    await notes(page)
    const card = page.getByTestId('annotation-card-1')
    assert.equal(await card.getByRole('button', { name: '重新定位', exact: true }).count(), 0)
    const trigger = card.getByRole('button', { name: '批注 1 更多操作' })
    await trigger.click()
    assert.equal(await card.getByRole('menuitem').count(), 2)
    await page.keyboard.press('ArrowDown'); assert.equal(await page.evaluate(() => document.activeElement.textContent), '删除批注')
    await page.keyboard.press('Escape'); assert.equal(await card.getByRole('menu').count(), 0)
    assert.equal(await trigger.evaluate(node => node === document.activeElement), true)
  })

  await check('More is shallow, constrained to workbench, and restores keyboard position', async page => {
    await page.evaluate(() => { const root = document.querySelector('.dsh-ppt-workspace'); root.style.height = '280px'; root.style.width = '780px' })
    const trigger = page.getByRole('button', { name: '更多操作', exact: true })
    await trigger.click(); await settleReact(page)
    const menu = page.getByRole('menu', { name: '工作台更多操作' })
    assert((await menu.getByRole('menuitem').count()) <= 8)
    await menu.getByRole('menuitem', { name: '视图', exact: true }).focus(); await page.keyboard.press('ArrowRight')
    await page.getByRole('menu', { name: '视图', exact: true }).waitFor()
    await page.keyboard.press('ArrowLeft')
    assert.equal(await page.evaluate(() => document.activeElement.textContent), '视图')
    await page.getByRole('menuitem', { name: /AI 连接/ }).click(); await settleReact(page)
    const bounds = await page.getByRole('menu', { name: 'AI 连接', exact: true }).evaluate(node => ({ menuBottom: node.getBoundingClientRect().bottom, panelBottom: node.closest('.dsh-ppt-panel').getBoundingClientRect().bottom }))
    assert(bounds.menuBottom <= bounds.panelBottom - 7, JSON.stringify(bounds))
    await page.keyboard.press('Escape'); await page.keyboard.press('Escape')
    assert.equal(await page.getByRole('menu').count(), 0)
    assert.equal(await trigger.evaluate(node => node === document.activeElement), true)
    if (artifacts) { await trigger.click(); await snapshot(page, 'polish-menu-narrow.png') }
  })

  await check('tabs use a single keyboard stop and diagnostic dialog contains then restores focus', async page => {
    const properties = page.getByRole('tab', { name: '属性', exact: true })
    await properties.focus(); await page.keyboard.press('ArrowRight')
    const annotations = page.getByRole('tab', { name: '批注', exact: true })
    assert.equal(await annotations.getAttribute('aria-selected'), 'true')
    assert.equal(await properties.getAttribute('tabindex'), '-1')
    assert.equal(await annotations.evaluate(node => node === document.activeElement), true)
    await page.keyboard.press('Home'); assert.equal(await properties.getAttribute('aria-selected'), 'true')
    const trigger = page.getByRole('button', { name: '更多操作', exact: true })
    await trigger.click(); await page.getByRole('menuitem', { name: '高级与帮助', exact: true }).click()
    await page.getByRole('menuitem', { name: '诊断与操作记录', exact: true }).click()
    const dialog = page.getByRole('dialog', { name: '诊断与操作记录' })
    await dialog.waitFor(); await settleReact(page)
    assert.equal(await dialog.evaluate(node => node.contains(document.activeElement)), true)
    for (let i = 0; i < 8; i++) { await page.keyboard.press('Tab'); assert.equal(await dialog.evaluate(node => node.contains(document.activeElement)), true) }
    await page.keyboard.press('Escape'); await settleReact(page)
    assert.equal(await dialog.count(), 0); assert.equal(await trigger.evaluate(node => node === document.activeElement), true)
  })

  for (const colorScheme of ['light', 'dark']) await check(`${colorScheme} import feedback is legible and header never claims saved while loading`, async page => {
    await page.evaluate(() => window.__store.set({ loading: true, loadingFile: '年度规划 中文.pptx', loadingLabel: '正在读取文稿…' }))
    await settleReact(page)
    assert.equal(await page.locator('.dsh-ppt-save-state').textContent(), '正在读取文稿…')
    assert.equal(await page.locator('.dsh-ppt-progress-card b').textContent(), '年度规划 中文.pptx')
    const colors = await page.locator('.dsh-ppt-progress-card').evaluate(node => ({ bg: getComputedStyle(node).backgroundColor, title: getComputedStyle(node.querySelector('b')).color, phase: getComputedStyle(node.querySelector('p')).color, height: node.getBoundingClientRect().height }))
    assert(contrast(colors.title, colors.bg) >= 4.5); assert(contrast(colors.phase, colors.bg) >= 4.5)
    await page.evaluate(() => window.__store.set({ loadingLabel: '正在解析演示文稿…' })); await settleReact(page)
    assert.equal(await page.locator('.dsh-ppt-progress-card').evaluate(node => node.getBoundingClientRect().height), colors.height)
    await snapshot(page, `polish-import-${colorScheme}.png`)
  }, { colorScheme })

  await check('review counts and next/previous navigation identify each note without editing', async page => {
    await notes(page, 3)
    // The proposal state is supplied explicitly: this suite checks review chrome,
    // while host validation and real PNG candidate rendering have separate suites.
    await page.route('**/render?**', route => route.abort())
    await page.evaluate(() => {
      const state = window.__store.get(), annotations = state.annotations
      window.__store.set({ annotationBatch: { annotations, fingerprint: 'chrome-only-review' }, previewMode: 'before', previewReady: false,
        proposal: { requestId: 'chrome-only-review', status: 'ready', annotationResults: annotations.map((note, i) => ({ annotationId: note.annotationId, status: i === 1 ? 'unchanged' : 'changed', reason: '已生成该处建议' })) } })
    })
    await settleReact(page)
    assert.match(await page.locator('.dsh-ppt-result-counts').textContent(), /2 条已处理 · 1 条无需修改/)
    assert.equal(await page.getByRole('button', { name: '确认整批修改', exact: true }).count(), 1)
    assert.equal(await page.locator('.dsh-ppt-review-navigation>span').textContent(), '1 / 3')
    await page.getByRole('button', { name: '下一处修改', exact: true }).click(); await settleReact(page)
    assert.equal(await page.locator('.dsh-ppt-review-navigation>span').textContent(), '2 / 3')
    assert.equal(await page.evaluate(() => window.__store.get().slideIndex), 1)
    assert.equal(await page.evaluate(() => window.__store.get().editingAnnotationId), null)
    await page.getByRole('button', { name: '上一处修改', exact: true }).click(); await settleReact(page)
    assert.equal(await page.locator('.dsh-ppt-review-navigation>span').textContent(), '1 / 3')
    await snapshot(page, 'polish-review.png')
  })

  for (const [width, colorScheme] of [[1280, 'light'], [1280, 'dark'], [780, 'light']]) await check(`${width}px ${colorScheme} polished workspace preserves fixed chrome and usable canvas`, async page => {
    await notes(page, 3)
    await settleAnimations(page)
    const layout = await page.evaluate(() => {
      const rect = selector => { const node = document.querySelector(selector), r = node.getBoundingClientRect(); return { width: r.width, height: r.height, right: r.right, left: r.left } }
      return { root: rect('.dsh-ppt-workspace'), header: rect('.dsh-ppt-workspace-header'), toolbar: rect('.dsh-ppt-workspace-toolbar'), footer: rect('.dsh-ppt-workspace-status'), side: rect('.dsh-ppt-workspace-side'), canvas: rect('.dsh-ppt-native-viewport'), activeCards: document.querySelectorAll('.dsh-ppt-annotation-card.is-active').length }
    })
    assert.equal(layout.header.height, 48); assert.equal(layout.toolbar.height, 40); assert.equal(layout.footer.height, 28)
    assert.equal(layout.side.width, 300); assert.equal(layout.activeCards, 1)
    assert(layout.canvas.width >= 300); assert(layout.side.right <= layout.root.right)
    await snapshot(page, `polish-workspace-${width}-${colorScheme}.png`)
  }, { viewport: { width, height: 800 }, colorScheme })

  await check('annotation pins keep a quiet circular 20px mark inside 28px hit target and respect reduced motion', async page => {
    await notes(page, 2)
    await page.evaluate(() => {
      const state = window.__store.get(), actions = window.__app.__forTests.actions
      const id = actions.createAnnotation({ slideId: state.deck.slides[0].id, target: { kind: 'region', rect: { x: 100, y: 200, w: 160, h: 100 } } })
      actions.updateAnnotation(id, { instruction: '调整这块区域' }); actions.finishAnnotation(id)
      actions.focusAnnotation(state.annotations[0].annotationId, { edit: false })
    })
    await settleReact(page)
    const pin = page.locator('.dsh-ppt-annotation-pin:not(.is-active)').first()
    const dimensions = await pin.evaluate(node => {
      const dot = node.querySelector('.dsh-ppt-annotation-pin-dot'), style = getComputedStyle(dot), mark = dot.getBoundingClientRect(), hit = node.getBoundingClientRect()
      return { width: mark.width, height: mark.height, radius: style.borderRadius, hitWidth: hit.width, hitHeight: hit.height, bg: getComputedStyle(node).backgroundColor }
    })
    assert.equal(dimensions.width, 20); assert.equal(dimensions.height, 20); assert.equal(dimensions.radius, '50%')
    assert.equal(dimensions.hitWidth, 28); assert.equal(dimensions.hitHeight, 28); assert.equal(dimensions.bg, 'rgba(0, 0, 0, 0)')
    await page.emulateMedia({ reducedMotion: 'reduce' })
    assert.equal(await pin.locator('.dsh-ppt-annotation-pin-dot').evaluate(node => getComputedStyle(node).transitionDuration), '0s')
    const summary = page.getByTestId('annotation-card-1').locator('.dsh-ppt-annotation-summary')
    await summary.focus(); assert.equal(await summary.evaluate(node => getComputedStyle(node).outlineStyle), 'solid')
  })
} finally { await harness.close() }

console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
for (const failure of failures) console.error(failure)
if (failed) process.exitCode = 1
