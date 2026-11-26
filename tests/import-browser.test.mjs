// Real File/DataTransfer/FileReader -> actual API -> persistent PPTX -> canvas.
import assert from 'node:assert/strict'
import { readFileSync, readdirSync } from 'node:fs'
import { dirname, join } from 'node:path'
import { createMacHarness, settleReact } from './helpers/mac-browser.mjs'

let passed = 0, failed = 0
const failures = []
const harness = await createMacHarness()
async function check(name, body, settings = {}) {
  try { await harness.withPage(body, settings); passed++; console.log(`PASS import-browser: ${name}`) }
  catch (error) { failed++; failures.push(`${name}: ${error.stack}`); console.error(`FAIL import-browser: ${name}: ${error.message}`) }
}
async function drop(page, fixture, options = {}) {
  const payload = { data: fixture.originalBytes.toString('base64'), name: '季度 复盘.pptx', selector: '.dsh-ppt-panel', ...options }
  return page.evaluate(({ data, name, selector, count = 1, mode = 'file' }) => {
    const target = document.querySelector(selector)
    if (!target) throw new Error('Missing drop target: ' + selector)
    const transfer = new DataTransfer()
    if (mode === 'text') transfer.setData('text/plain', data)
    else {
      const binary = atob(data), bytes = Uint8Array.from(binary, ch => ch.charCodeAt(0))
      for (let i = 0; i < count; i++) transfer.items.add(new File([bytes], name, { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }))
    }
    target.dispatchEvent(new DragEvent('dragenter', { dataTransfer: transfer, bubbles: true, cancelable: true }))
    target.dispatchEvent(new DragEvent('dragover', { dataTransfer: transfer, bubbles: true, cancelable: true }))
    const event = new DragEvent('drop', { dataTransfer: transfer, bubbles: true, cancelable: true })
    target.dispatchEvent(event)
    return event.defaultPrevented
  }, payload)
}
async function imported(page, previousFile) {
  await page.waitForFunction(previous => {
    const s = window.__store.get()
    return s.deck && s.deck.file !== previous && !s.loading && s.deck.importInfo?.kind === 'copy'
  }, previousFile)
  await page.locator('.dsh-ppt-native-canvas').waitFor()
  await settleReact(page)
  return page.evaluate(() => window.__store.get().deck)
}
try {
  await check('download the edited copy and annotation record, then reopen the same copy after reload', async (page, fixture) => {
    await drop(page, fixture)
    const deck = await imported(page, fixture.filePath)
    const instruction = '请缩短第二页的说明。'
    await page.evaluate(async instruction => {
      const a = window.__app.__forTests.actions, deck = window.__store.get().deck
      const note = a.createAnnotation({ slideId: deck.slides[1].id, target: { kind: 'region', rect: { x: 18, y: 24, w: 80, h: 50 } } })
      a.updateAnnotation(note, { instruction }); a.finishAnnotation(note)
      await a.manual([{ op: 'setText', id: 's1:4', paragraphs: [{ runs: [{ text: '保存后的标题' }] }] }], '编辑文字')
    }, instruction)
    const exportFile = async name => {
      await page.getByRole('button', { name: '更多操作', exact: true }).click()
      const [download] = await Promise.all([page.waitForEvent('download'), page.getByRole('menuitem', { name }).click()])
      return { name: download.suggestedFilename(), bytes: readFileSync(await download.path()) }
    }
    const pptx = await exportFile('导出已保存的 PPTX')
    assert.equal(pptx.name, '季度 复盘.pptx')
    assert.deepEqual(pptx.bytes, readFileSync(deck.file))
    assert.notDeepEqual(pptx.bytes, fixture.originalBytes)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    const record = await exportFile('导出批注记录（JSON）')
    assert.equal(record.name, '季度 复盘-批注.json')
    const [note] = JSON.parse(record.bytes.toString('utf8')).drafts
    assert.equal(note.instruction, instruction); assert.equal(note.page, 2)
    assert.deepEqual(note.target.rect, { x: 18, y: 24, w: 80, h: 50 })
    await page.reload()
    await page.getByRole('button', { name: '继续上次文稿' }).click()
    await page.waitForFunction(() => window.__store.get().annotations.length === 1)
    assert.equal(await page.evaluate(() => window.__store.get().deck.file), deck.file)
    assert.equal(await page.evaluate(() => window.__store.get().annotations[0].instruction), instruction)
  }, { empty: true, floating: true, platform: 'Win32' })

  for (const [platform, dpr] of [['Win32', 1], ['MacIntel', 2]]) {
    await check(`${platform} pathless File drops open without manual path selection`, async (page, fixture) => {
      await drop(page, fixture)
      const deck = await imported(page, fixture.filePath)
      assert.equal(deck.importInfo.originalName, '季度 复盘.pptx')
      assert.equal(await page.getByText('导入副本', { exact: true }).count(), 1)
      assert.equal(await page.evaluate(() => window.__store.get().askPath), false)
      assert.equal(await page.evaluate(() => window.__store.get().error), null)
      assert.deepEqual(readFileSync(deck.file), fixture.originalBytes)
      assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
      assert.equal(fixture.requests.filter(r => r.path.endsWith('/files')).length, 1)
      assert.equal(fixture.requests.filter(r => r.path.endsWith('/open')).length, 0)
    }, { platform, deviceScaleFactor: dpr, viewport: { width: 1440, height: 900 } })
  }
  await check('collapsed floating launcher receives a real File and expands the workbench', async (page, fixture) => {
    assert.equal(await page.locator('.dsh-ppt-panel').count(), 0)
    await drop(page, fixture, { selector: '.dsh-ppt-launcher' })
    const deck = await imported(page, fixture.filePath)
    assert.equal(await page.evaluate(() => window.__store.get().open), true)
    assert.equal(await page.locator('.dsh-ppt-float.is-workbench').count(), 1)
    assert.deepEqual(readFileSync(deck.file), fixture.originalBytes)
  }, { floating: true, startOpen: false, empty: true })

  await check('desktop path bridge opens the original path with no content upload', async (page, fixture) => {
    await page.evaluate(path => { window.__bridgeCalls = 0; window.__DSH_HOST_PATHS__ = { pathFor: () => { window.__bridgeCalls++; return path } } }, fixture.filePath)
    await drop(page, fixture)
    await page.waitForFunction(() => !window.__store.get().loading && window.__store.get().pendingImport === null)
    assert.equal(await page.evaluate(() => window.__store.get().deck.file), fixture.filePath)
    assert(await page.evaluate(() => window.__bridgeCalls) >= 1)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/open')).length, 1)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/files')).length, 0)
    assert.equal(await page.getByText('导入副本', { exact: true }).count(), 0)
  })

  await check('throwing desktop bridge falls back to actual File contents', async (page, fixture) => {
    await page.evaluate(() => { window.__DSH_HOST_PATHS__ = { pathFor: () => { throw new Error('no native backing file') } } })
    await drop(page, fixture)
    const deck = await imported(page, fixture.filePath)
    assert.deepEqual(readFileSync(deck.file), fixture.originalBytes)
  })

  await check('native file picker and drag use the same content import flow', async (page, fixture) => {
    await page.getByRole('button', { name: '更多操作', exact: true }).click()
    const chooserPromise = page.waitForEvent('filechooser')
    await page.getByRole('menuitem', { name: '打开本地演示文稿…', exact: true }).click()
    const chooser = await chooserPromise
    await chooser.setFiles({ name: '选取 文件.pptx', mimeType: 'application/vnd.openxmlformats-officedocument.presentationml.presentation', buffer: fixture.originalBytes })
    const deck = await imported(page, fixture.filePath)
    assert.equal(deck.importInfo.originalName, '选取 文件.pptx')
    assert.equal(await page.evaluate(() => window.__store.get().askPath), false)
  })

  await check('multiple files, unsupported formats and old ppt leave the current document untouched', async (page, fixture) => {
    for (const options of [{ count: 2 }, { name: '不是演示文稿.txt' }, { name: '旧版.ppt' }]) {
      await drop(page, fixture, options); await settleReact(page)
      assert.equal(await page.evaluate(() => window.__store.get().deck.file), fixture.filePath)
      assert(await page.evaluate(() => Boolean(window.__store.get().error)))
      assert.equal(await page.evaluate(() => window.__store.get().askPath), false)
    }
    assert.equal(fixture.requests.filter(r => /\/(files|open)$/.test(r.path)).length, 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await check('ordinary text drags remain owned by text editing', async (page, fixture) => {
    const prevented = await drop(page, fixture, { mode: 'text', data: '批注文字不应被文件导入接管' })
    assert.equal(prevented, false)
    assert.equal(await page.evaluate(() => window.__store.get().dragDepth), 0)
    assert.equal(fixture.requests.filter(r => /\/(files|open)$/.test(r.path)).length, 0)
  })

  await check('frozen AI batch rejects a new file and preserves its requirements', async (page, fixture) => {
    await page.evaluate(() => {
      const note = { annotationId: 'preserved-note', instruction: '保留已有要求', number: 1, slideId: 's1', target: { kind: 'region', rect: { x: 1, y: 1, w: 10, h: 10 } }, status: 'draft' }
      window.__store.set({ annotationBatch: { id: 'pending-test', annotations: [note] }, pendingRequestId: 'frozen-request', annotations: [note] })
    })
    await drop(page, fixture); await settleReact(page)
    assert.equal(await page.evaluate(() => window.__store.get().deck.file), fixture.filePath)
    assert.equal(await page.evaluate(() => window.__store.get().annotations[0].instruction), '保留已有要求')
    assert.match(await page.evaluate(() => window.__store.get().error), /AI/)
    assert.equal(fixture.requests.filter(r => /\/(files|open)$/.test(r.path)).length, 0)
  })

  await check('corrupt upload keeps the old document and provides one explicit retry', async (page, fixture) => {
    await drop(page, fixture, { data: Buffer.from('not a PowerPoint package').toString('base64') })
    await page.waitForFunction(() => Boolean(window.__store.get().error) && !window.__store.get().loading)
    assert.equal(await page.evaluate(() => window.__store.get().deck.file), fixture.filePath)
    assert.equal(await page.getByRole('button', { name: '重试打开', exact: true }).count(), 1)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await check('lost upload response retries the same import id without duplicate copies', async (page, fixture) => {
    let dropped = false
    await page.route('**/dsh-ppt/api/files', async route => {
      if (!dropped) { dropped = true; await route.fetch(); await route.abort('failed') }
      else await route.continue()
    })
    await drop(page, fixture)
    const deck = await imported(page, fixture.filePath)
    const uploads = fixture.requests.filter(r => r.path.endsWith('/files'))
    assert.equal(uploads.length, 2)
    assert.equal(uploads[0].body.importId, uploads[1].body.importId)
    assert.deepEqual(readFileSync(deck.file), fixture.originalBytes)
    assert.deepEqual(readdirSync(dirname(deck.file)).sort(), ['import.json', '季度 复盘.pptx'].sort())
  })

  await check('editing and reopening a content import preserves its copy identity and original source', async (page, fixture) => {
    await drop(page, fixture)
    const deck = await imported(page, fixture.filePath)
    await page.evaluate(async () => {
      const shape = window.__store.get().deck.slides[0].shapes.find(s => s.geometry.w > 50)
      await window.__app.__forTests.actions.manual([{ op: 'move', id: shape.id, dx: 10, dy: 0 }], '导入副本验证')
    })
    assert.notDeepEqual(readFileSync(deck.file), fixture.originalBytes)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
    await page.reload(); await page.waitForFunction(() => window.__ready)
    await page.waitForFunction(() => window.__store.get().deck.importInfo?.kind === 'copy')
    assert.equal(await page.getByText('导入副本', { exact: true }).count(), 1)
    assert.equal(await page.evaluate(() => window.__store.get().deck.file), deck.file)
  })

  await check('dropping another deck finishes the current native text edit before switching', async (page, fixture) => {
    const id = await page.evaluate(() => window.__store.get().deck.slides[0].shapes.find(s => s.kind === 'text' && s.text?.plain?.trim()).id)
    await page.evaluate(id => window.__store.set({ selectedIds: [id] }), id)
    await page.locator('.dsh-ppt-canvas').focus(); await page.keyboard.press('F2')
    const input = page.getByRole('textbox', { name: '编辑幻灯片文字', exact: true })
    await input.fill('切换文稿前保存的标题')
    await drop(page, fixture, { name: '下一份.pptx' })
    await imported(page, fixture.filePath)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/apply')).length, 1)
    const { readDeck } = await import('../host/pptx-read.js')
    const saved = readDeck(readFileSync(fixture.filePath), fixture.filePath)
    assert(saved.slides[0].shapes.some(s => s.text?.plain === '切换文稿前保存的标题'))
  })

  await check('failed current text save prevents a dropped deck from replacing unsaved input', async (page, fixture) => {
    const id = await page.evaluate(() => window.__store.get().deck.slides[0].shapes.find(s => s.kind === 'text' && s.text?.plain?.trim()).id)
    await page.evaluate(id => window.__store.set({ selectedIds: [id] }), id)
    await page.locator('.dsh-ppt-canvas').focus(); await page.keyboard.press('F2')
    await page.getByRole('textbox', { name: '编辑幻灯片文字', exact: true }).fill('保存失败也不能丢失')
    await page.route('**/dsh-ppt/api/apply', route => route.fulfill({ status: 409, contentType: 'application/json', body: JSON.stringify({ ok: false, error: { code: 'ioFailed', message: 'simulated write failure' } }) }))
    await drop(page, fixture)
    await page.waitForFunction(() => !window.__store.get().loading && window.__store.get().error?.includes('尚未保存'), undefined, { timeout: 10000 })
    assert.equal(await page.getByRole('textbox', { name: '编辑幻灯片文字', exact: true }).inputValue(), '保存失败也不能丢失')
    assert.equal(await page.evaluate(() => window.__store.get().deck.file), fixture.filePath)
    assert.equal(fixture.requests.filter(r => r.path.endsWith('/files')).length, 0)
    assert.deepEqual(readFileSync(fixture.filePath), fixture.originalBytes)
  })

  await check('switching by drop persists independent annotation drafts for the previous document', async (page, fixture) => {
    await page.evaluate(() => {
      const a = window.__app.__forTests.actions, s = window.__store.get()
      const id = a.createAnnotation({ slideId: s.deck.slides[0].id, target: { kind: 'element', elementId: s.deck.slides[0].shapes[0].id } })
      a.updateAnnotation(id, { instruction: '切换文稿后仍需保留的批注' }); a.finishAnnotation(id)
    })
    await drop(page, fixture)
    await imported(page, fixture.filePath)
    assert.equal(await page.evaluate(() => window.__store.get().annotations.length), 0)
    await page.evaluate(path => window.__app.__forTests.actions.openPath(path), fixture.filePath)
    await page.waitForFunction(() => window.__store.get().annotations.length === 1)
    assert.equal(await page.evaluate(() => window.__store.get().annotations[0].instruction), '切换文稿后仍需保留的批注')
  })
} finally { await harness.close() }
console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
for (const failure of failures) console.error(failure)
if (failed) process.exitCode = 1
