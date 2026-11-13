// Capture the shipping React components and real LibreOffice-rendered PPTX.
// All source documents, history and render caches are disposable harness files.
// The review candidate below is a fixed simulation; no model or DSH is called.
import assert from 'node:assert/strict'
import { mkdirSync, readFileSync, writeFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createMacHarness, settleReact } from '../tests/helpers/mac-browser.mjs'
import { readZip, writeZip } from '../host/zip.js'
import { parseXml, serializeXml, findAll, getAttr, setAttr } from '../host/xml.js'
import { shapeBounds } from '../host/region-context.js'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const assets = join(root, 'assets')
mkdirSync(assets, { recursive: true })
const fileName = '季度业务复盘.pptx'
const titles = {
  's1:3': '季度复盘标题', 's1:4': '本季度经营概览', 's1:6': '下季度重点行动', 's1:7': '数据说明',
  's2:2': '核心指标', 's2:3': '经营指标表', 's2:5': '增长计划', 's2:7': '指标口径说明',
  's3:3': '致谢', 's3:5': '待办数量', 's3:6': '结论与待办',
}
const text = value => value.split('\n').map(line => ({ runs: [{ text: line }] }))
const sourceText = {
  's1:3': '2026 年第三季度复盘',
  's1:4': '本季度经营概览\n营收稳步增长，核心业务持续向好\n客户续约率提升至 92.4%\n重点项目按计划推进',
  's1:6': '下季度重点行动\n· 重点客户续约跟进\n· 新品上市节奏优化\n· 每月关键指标复盘',
  's1:7': '示例文稿 · 数据仅作演示',
  's2:2': '核心经营指标',
  's2:5': '增长计划\n1. 深耕重点行业\n2. 优化客户旅程\n3. 提升交付效率',
  's2:7': '建立统一的指标口径，按月复盘增长质量。\n关注客户续约、产品使用与重点项目进展。\n示例文稿中的数字仅用于展示编辑体验。',
}
const requirements = [
  { elementId: 's1:4', instruction: '把经营概览精炼成三条结论，保留客户续约率这一关键指标。' },
  { elementId: 's1:6', instruction: '行动项改成动词开头，让表达更明确，保留现有卡片样式。' },
  { elementId: 's1:7', instruction: '页脚补充“经营分析看板 · 截至 2026-09-30”，并保留示例数据说明。' },
]

async function waitPrecise(page, candidate = false) {
  await page.waitForFunction(candidate => {
    const image = document.querySelector('.dsh-ppt-native-artwork > .dsh-ppt-rendered')
    return image?.complete && image.naturalWidth > 0 && getComputedStyle(image).display !== 'none'
      && window.__store.get().canvasRenderStatus === 'precise'
      && (!candidate || window.__store.get().previewReady === true)
  }, candidate, { timeout: 65000 })
  await page.evaluate(() => document.fonts.ready)
  await settleReact(page)
}

async function prepareDocument(page, fixture) {
  // Friendly shape names are stored in the disposable PPTX itself, rather
  // than painted over the UI or substituted in the browser's document model.
  const entries = readZip(readFileSync(fixture.filePath))
  for (let pageIndex = 1; pageIndex <= 3; pageIndex++) {
    const part = `ppt/slides/slide${pageIndex}.xml`
    const xml = parseXml(Buffer.from(entries.get(part)).toString('utf8'))
    for (const identity of findAll(xml, 'p:cNvPr')) {
      const title = titles[`s${pageIndex}:${getAttr(identity, 'id')}`]
      if (title) setAttr(identity, 'name', title)
    }
    entries.set(part, Buffer.from(serializeXml(xml)))
  }
  writeFileSync(fixture.filePath, writeZip([...entries].map(([name, data]) => ({ name, data }))))
  await fixture.store.open(fixture.filePath, { force: true })
  await fixture.store.apply({ summary: '准备截图用示例文稿', ops: Object.entries(sourceText).map(([id, value]) => ({ op: 'setText', id, paragraphs: text(value) })) }, { source: 'user' })
  await page.reload()
  await page.waitForFunction(() => window.__ready || window.__bootError)
  assert.equal(await page.evaluate(() => window.__bootError), undefined)
  await page.waitForFunction(() => Boolean(window.__app?.__forTests?.actions))
  await page.evaluate(() => window.__store.set({ renderMode: 'fitted', rightOpen: true, rightTab: 'annotations', selectionTool: 'annotate', selectedIds: [] }))
  await waitPrecise(page)
  const notes = await page.evaluate(requirements => {
    const actions = window.__app.__forTests.actions, state = window.__store.get()
    return requirements.map(requirement => {
      const id = actions.createAnnotation({ slideId: state.deck.slides[0].id, target: { kind: 'element', elementId: requirement.elementId } })
      actions.updateAnnotation(id, { instruction: requirement.instruction })
      actions.finishAnnotation(id)
      return window.__store.get().annotations.find(note => note.annotationId === id)
    })
  }, requirements)
  await settleReact(page)
  return { notes, bytes: readFileSync(fixture.filePath) }
}

async function capture(page, file, expectedEditors) {
  await waitPrecise(page, file === 'annotation-review.png')
  assert.equal(await page.locator('.dsh-ppt-annotation-input,.dsh-ppt-annotation-card textarea').count(), expectedEditors)
  assert.equal(await page.evaluate(() => window.__prompts.length), 0, 'release screenshots never call a model')
  await page.mouse.move(20, 20)
  await settleReact(page)
  await page.screenshot({ path: join(assets, file), animations: 'disabled', caret: 'hide' })
  const details = await page.evaluate(() => ({ width: innerWidth, height: innerHeight, theme: matchMedia('(prefers-color-scheme: dark)').matches ? 'dark' : 'light', render: window.__store.get().canvasRenderStatus, placement: window.__store.get().annotationEditorPlacement, annotations: window.__store.get().annotations.length }))
  console.log(`CAPTURE ${file} ${JSON.stringify(details)}`)
}

const harness = await createMacHarness()
try {
  console.log(`Release screenshots: Chromium ${harness.version}, real Host and LibreOffice; temporary PPTX, no real model.`)
  for (const colorScheme of ['light', 'dark']) {
    await harness.withPage(async (page, fixture) => {
      const prepared = await prepareDocument(page, fixture)
      await page.evaluate(id => window.__app.__forTests.actions.editAnnotation(id), prepared.notes[2].annotationId)
      await page.waitForFunction(() => window.__store.get().annotationEditorPlacement === 'canvas')
      await page.locator('.dsh-ppt-annotation-input').waitFor()
      await capture(page, `workbench-${colorScheme}.png`, 1)
      assert.deepEqual(readFileSync(fixture.filePath), prepared.bytes)
    }, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, colorScheme, platform: 'Win32', fileName })
  }

  await harness.withPage(async (page, fixture) => {
    const prepared = await prepareDocument(page, fixture), deck = fixture.store.view()
    const image = await page.locator('.dsh-ppt-native-artwork > .dsh-ppt-rendered').evaluate(node => ({ width: node.naturalWidth, height: node.naturalHeight }))
    const screenshotId = 'release-preview-page-1'
    const notes = prepared.notes.map(note => ({ ...note, screenshotId }))
    const context = fixture.store.putContext({ requestId: 'release-fixed-simulation', selectionMode: 'annotations', deckFile: deck.file, deckRev: deck.rev, deckFingerprint: deck.deckFingerprint,
      annotations: notes, screenshots: [{ screenshotId, slideId: deck.slides[0].id, imageIndex: 1, width: image.width, height: image.height, mime: 'image/png', renderedBy: 'libreoffice', markers: notes.map(note => {
        const bounds = shapeBounds(deck.slides[0].shapes.find(shape => shape.id === note.target.elementId))
        return { annotationId: note.annotationId, number: note.number, rect: { x: bounds.x * image.width / deck.slideWidth, y: bounds.y * image.height / deck.slideHeight, w: bounds.w * image.width / deck.slideWidth, h: bounds.h * image.height / deck.slideHeight } }
      }) }] })
    const replacement = [
      '本季度经营概览\n核心业务稳步增长\n客户续约率达 92.4%\n重点项目按计划交付',
      '下季度重点行动\n· 深耕重点客户续约\n· 优化新品上市节奏\n· 按月复盘关键指标',
      '经营分析看板 · 截至 2026-09-30 · 示例数据',
    ]
    await fixture.store.apply({ summary: '固定仿真演示：三条批注整批生成候选，未调用真实模型',
      ops: notes.map((note, index) => ({ op: 'setText', id: note.target.elementId, paragraphs: text(replacement[index]), annotationId: note.annotationId })),
      annotationResults: notes.map((note, index) => ({ annotationId: note.annotationId, status: 'changed', reason: ['固定仿真（未调用模型）：精炼结论。', '固定仿真：统一行动项表达与原有样式。', '固定仿真：补充统计日期与示例数据说明。'][index] })),
    }, { source: 'ai', requestId: context.requestId })
    const proposal = fixture.store.proposalView(context.requestId)
    assert.equal(proposal.status, 'ready')
    await page.evaluate(({ proposal, notes, deck }) => {
      window.__store.set({ proposal, annotationBatch: { id: 'release-fixed-simulation', requestId: proposal.requestId, file: deck.file, rev: deck.rev, fingerprint: deck.deckFingerprint, annotations: notes },
        sending: false, pendingRequestId: proposal.requestId, editingAnnotationId: null, activeAnnotationId: notes[0].annotationId, previewMode: 'after', rightOpen: true, rightTab: 'annotations' })
    }, { proposal, notes, deck })
    await capture(page, 'annotation-review.png', 0)
    assert.deepEqual(readFileSync(fixture.filePath), prepared.bytes, 'candidate preview must not save the source')
  }, { viewport: { width: 1440, height: 900 }, deviceScaleFactor: 1, colorScheme: 'light', platform: 'Win32', fileName })

  await harness.withPage(async (page, fixture) => {
    const prepared = await prepareDocument(page, fixture)
    await page.evaluate(id => window.__app.__forTests.actions.editAnnotation(id), prepared.notes[2].annotationId)
    await page.waitForFunction(() => window.__store.get().annotationEditorPlacement === 'sidebar')
    // A user can pan/zoom the document into the visible area beside the drawer.
    // Use those real controls rather than resizing or hiding product chrome.
    await page.evaluate(() => window.__store.set({ canvasCommand: { type: 'zoom', zoom: .42, seq: 1 } }))
    await settleReact(page)
    await page.evaluate(() => {
      const wrap = document.querySelector('.dsh-ppt-native-viewport'), canvas = document.querySelector('.dsh-ppt-native-canvas')
      const side = document.querySelector('.dsh-ppt-workspace-side').getBoundingClientRect(), viewport = wrap.getBoundingClientRect(), image = canvas.getBoundingClientRect()
      wrap.scrollLeft += image.left + image.width / 2 - (viewport.left + side.left) / 2
      wrap.scrollTop += image.top + image.height / 2 - (viewport.top + viewport.bottom) / 2
    })
    await settleReact(page)
    await capture(page, 'workbench-compact.png', 1)
    assert.deepEqual(readFileSync(fixture.filePath), prepared.bytes)
  }, { viewport: { width: 860, height: 900 }, deviceScaleFactor: 1, colorScheme: 'light', platform: 'Win32', fileName })
} finally { await harness.close() }
