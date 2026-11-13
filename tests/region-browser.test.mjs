// Real React and Chromium interaction tests. The host API is real; the model
// transport is a deterministic recorder and never calls a paid model.
import assert from 'node:assert/strict'
import { createServer } from 'node:http'
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, isAbsolute, join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import { fileURLToPath } from 'node:url'

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const work = mkdtempSync(join(tmpdir(), 'dsh-ppt-region-browser-'))
const artifacts = process.env.DSH_PPT_TEST_ARTIFACTS
if (artifacts) {
  assert(isAbsolute(artifacts), 'DSH_PPT_TEST_ARTIFACTS must be an absolute directory')
  mkdirSync(artifacts, { recursive: true })
}
const priorEnv = {}
for (const [key, value] of Object.entries({
  TEMP: join(work, 'tmp'), TMP: join(work, 'tmp'), TMPDIR: join(work, 'tmp'),
  HOME: join(work, 'home'), USERPROFILE: join(work, 'home'),
  DSH_HOME: join(work, 'home', '.dsh'), DSH_PPT_DATA_ROOT: join(work, 'data'),
  DSH_PPT_CACHE_ROOT: join(work, 'cache'),
})) {
  priorEnv[key] = process.env[key]
  process.env[key] = value
  mkdirSync(value, { recursive: true })
}

let browser
let server
let passed = 0
let failed = 0
const failures = []
const receivedContexts = []
const quiet = { info() {}, debug() {}, warn() {}, error() {} }

function browserExecutable() {
  const candidates = [process.env.DSH_PPT_BROWSER_EXECUTABLE, process.env.CHROMIUM_PATH]
  if (process.platform === 'win32') {
    for (const dir of [process.env.ProgramFiles, process.env['ProgramFiles(x86)'], process.env.LOCALAPPDATA]) {
      if (!dir) continue
      candidates.push(join(dir, 'Google', 'Chrome', 'Application', 'chrome.exe'))
      candidates.push(join(dir, 'Microsoft', 'Edge', 'Application', 'msedge.exe'))
    }
  } else if (process.platform === 'darwin') {
    candidates.push('/Applications/Google Chrome.app/Contents/MacOS/Google Chrome')
    candidates.push('/Applications/Microsoft Edge.app/Contents/MacOS/Microsoft Edge')
  } else {
    candidates.push('/usr/bin/chromium', '/usr/bin/chromium-browser', '/usr/bin/google-chrome')
  }
  return candidates.find(path => typeof path === 'string' && existsSync(path))
}

function closeServer() {
  if (!server) return Promise.resolve()
  server.closeAllConnections?.()
  return new Promise(resolve => server.close(resolve))
}

async function step(name, body) {
  try {
    await body()
    passed += 1
    console.log(`PASS browser: ${name}`)
  } catch (error) {
    failed += 1
    failures.push(`${name}: ${error.stack ?? error}`)
    console.error(`FAIL browser: ${name}: ${error.message}`)
  }
}

try {
  const { chromium } = await import('playwright-core')
  const { DeckStore } = await import('../host/deck-store.js')
  const { handleRequest } = await import('../host/api.js')
  const { findSoffice } = await import('../host/render.js')
  const { readCss, readAppSource } = await import('../tools/build-client.mjs')
  const deckFile = join(work, '区域 browser fixture.pptx')
  copyFileSync(join(ROOT, 'tests', 'fixtures', 'demo.pptx'), deckFile)
  const originalBytes = readFileSync(deckFile)
  const store = new DeckStore()
  await store.open(deckFile)
  const bus = { emit() {}, subscribe() { return () => {} } }
  const reactPath = join(dirname(require.resolve('react/package.json')), 'umd', 'react.development.js')
  const reactDomPath = join(dirname(require.resolve('react-dom/package.json')), 'umd', 'react-dom.development.js')

  const boot = `
    (async () => {
      const deck = await fetch('/test/deck').then(response => response.json());
      localStorage.clear();
      window.__prompts = [];
      window.__autoStage = false;
      window.__deferPrompts = false;
      window.__promptResolvers = [];
      const app = window.createPptApp({
        React: window.React, document, window,
        apiBase: '/dsh-ppt/api', standaloneBase: '/dsh-ppt/api',
        promptTo: async (text, sessionId, images) => {
          const index = window.__prompts.push({text, sessionId, images}) - 1;
          if (window.__deferPrompts) await new Promise(resolve => window.__promptResolvers[index] = resolve);
          if (window.__autoStage) {
            const response = await fetch('/test/model-proposal', {method:'POST'});
            const result = await response.json();
            if (!response.ok) throw new Error(result.error);
          }
          return {ok:true};
        },
      });
      const store = app.createStore({...app.initialState(), open:true, deck,
        sessionId:'region-test-session', connectedSession:true, renderMode:'dom'});
      window.__app = app;
      window.__store = store;
      const root = ReactDOM.createRoot(document.getElementById('root'));
      root.render(React.createElement(app.Panel, {store, sessionIds:['region-test-session']}));
      window.__dispose = () => root.unmount();
      window.__ready = true;
    })().catch(error => { window.__bootError = error.stack; throw error; });
  `

  server = createServer(async (req, res) => {
    try {
      const url = new URL(req.url, 'http://127.0.0.1')
      res.setHeader('cache-control', 'no-store')
      if (url.pathname.startsWith('/dsh-ppt/')) {
        if (url.pathname === '/dsh-ppt/api/context' && req.method === 'POST') {
          const chunks = []
          req.on('data', chunk => chunks.push(chunk))
          req.on('end', () => {
            try { receivedContexts.push(JSON.parse(Buffer.concat(chunks).toString('utf8'))) } catch { /* real API returns the error */ }
          })
        }
        await handleRequest(req, res, store, bus, quiet)
        return
      }
      if (url.pathname === '/test/deck') {
        res.setHeader('content-type', 'application/json')
        res.end(JSON.stringify(store.view()))
        return
      }
      if (url.pathname === '/test/model-proposal') {
        const context = receivedContexts.at(-1)
        if (!context) throw new Error('The model recorder received no selection context')
        const id = context.selectedIds[0]
        const result = await store.apply({ summary: '测试建议：区域元素右移四像素', ops: [{ op: 'move', id, dx: 4, dy: 0 }] },
          { requestId: context.requestId, source: 'ai' })
        res.setHeader('content-type', 'application/json')
        res.end(JSON.stringify(result))
        return
      }
      const scripts = new Map([
        ['/react.js', reactPath], ['/react-dom.js', reactDomPath], ['/app.js', join(ROOT, 'client', 'app.js')],
      ])
      if (scripts.has(url.pathname)) {
        res.setHeader('content-type', 'text/javascript; charset=utf-8')
        const source = url.pathname === '/app.js' ? readAppSource().combined : readFileSync(scripts.get(url.pathname), 'utf8')
        res.end(url.pathname === '/app.js' ? `${source}\nwindow.createPptApp = createPptApp;` : source)
        return
      }
      if (url.pathname === '/boot.js') {
        res.setHeader('content-type', 'text/javascript; charset=utf-8')
        res.end(boot)
        return
      }
      if (url.pathname === '/style.css') {
        res.setHeader('content-type', 'text/css; charset=utf-8')
        res.end(`${readCss()}\nhtml,body,#root { margin:0; width:100%; height:100%; } #root>.dsh-ppt-panel { position:relative; right:auto; bottom:auto; width:100%; height:100%; }`)
        return
      }
      res.setHeader('content-type', 'text/html; charset=utf-8')
      res.end('<!doctype html><html><head><meta charset="utf-8"><link rel="stylesheet" href="/style.css"></head><body><div id="root"></div><script src="/react.js"></script><script src="/react-dom.js"></script><script src="/app.js"></script><script src="/boot.js"></script></body></html>')
    } catch (error) {
      res.statusCode = 500
      res.setHeader('content-type', 'application/json')
      res.end(JSON.stringify({ error: error.message }))
    }
  })
  await new Promise((resolve, reject) => { server.once('error', reject); server.listen(0, '127.0.0.1', resolve) })
  const base = `http://127.0.0.1:${server.address().port}`
  const executablePath = browserExecutable()
  // Windows Chrome needs the real account home to resolve its known-folder
  // defaults. Playwright still supplies an isolated --user-data-dir; it never
  // opens the user's real browser profile. Node/host storage stays isolated.
  const browserHome = process.env.DSH_PPT_BROWSER_HOME ?? priorEnv.USERPROFILE ?? priorEnv.HOME
  const browserEnv = process.platform === 'win32' && browserHome
    ? { ...process.env, USERPROFILE: browserHome, HOME: browserHome }
    : process.env
  browser = await chromium.launch({ headless: true, env: browserEnv, ...(executablePath ? { executablePath } : {}) })
  console.log(`Chromium ${browser.version()} · React 18 · real host API · isolated fixtures`)

  async function withPage(body, { scale = 1 } = {}) {
    const context = await browser.newContext({ viewport: { width: 3200, height: 2000 }, deviceScaleFactor: scale })
    const page = await context.newPage()
    const errors = []
    page.on('pageerror', error => errors.push(error.message))
    try {
      await page.goto(base)
      await page.waitForFunction(() => window.__ready || window.__bootError)
      assert.equal(await page.evaluate(() => window.__bootError), undefined)
      await page.locator('.dsh-ppt-canvas').waitFor()
      await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))
      await body(page)
      assert.deepEqual(errors, [], 'the real React tree must not throw browser errors')
    } finally {
      await context.close()
    }
  }

  async function setZoom(page, zoom) {
    await page.evaluate(value => window.__store.set({ zoom: value }), zoom)
    await page.waitForFunction(value => window.__store.get().zoom === value, zoom)
    await page.evaluate(() => new Promise(resolve => requestAnimationFrame(resolve)))
  }

  async function regionMode(page) {
    if (await page.getByTestId('region-tool').count() === 0) {
      await page.getByRole('button', { name: '更多操作', exact: true }).click()
      await page.getByRole('menuitem', { name: '高级与帮助', exact: true }).click()
    }
    const button = page.getByTestId('region-tool')
    if (await button.getAttribute('aria-pressed') !== 'true') await button.click()
    await page.getByTestId('region-target').waitFor()
  }

  async function drag(page, start, end) {
    const box = await page.locator('.dsh-ppt-canvas').boundingBox()
    const zoom = await page.evaluate(() => window.__store.get().zoom)
    assert(box, 'canvas must have a real layout box')
    const hit = await page.evaluate(({ x, y }) => Boolean(document.elementFromPoint(x, y)?.closest('[data-testid="region-target"]')),
      { x: box.x + start.x * zoom, y: box.y + start.y * zoom })
    assert(hit, 'the drag start must be visible inside the region surface, not clipped by a scroll container')
    await page.mouse.move(box.x + start.x * zoom, box.y + start.y * zoom)
    await page.mouse.down({ button: 'left' })
    await page.mouse.move(box.x + end.x * zoom, box.y + end.y * zoom, { steps: 8 })
    await page.mouse.up({ button: 'left' })
    await page.evaluate(() => new Promise(resolve => requestAnimationFrame(resolve)))
  }

  async function actualRegion(page) {
    return page.evaluate(() => window.__store.get().region)
  }

  function closeRect(actual, expected, tolerance = 1) {
    assert(actual, 'a persistent region must exist after pointerup')
    for (const key of ['x', 'y', 'w', 'h']) {
      assert(Math.abs(actual[key] - expected[key]) <= tolerance, `${key}: expected ${expected[key]}, got ${actual[key]}`)
    }
  }

  await step('left drag starting over an object selects a region without moving it', () => withPage(async page => {
    await setZoom(page, 1)
    await regionMode(page)
    const before = await page.evaluate(() => {
      const shape = window.__store.get().deck.slides[0].shapes.find(item => item.geometry?.w > 40 && item.geometry?.h > 20)
      return { id: shape.id, geometry: shape.geometry }
    })
    const start = { x: before.geometry.x + 10, y: before.geometry.y + 10 }
    const end = { x: start.x + 140, y: start.y + 55 }
    const target = await page.evaluate(({ start }) => {
      const host = document.querySelector('.dsh-ppt-canvas').getBoundingClientRect()
      return document.elementFromPoint(host.left + start.x, host.top + start.y)?.dataset.testid
    }, { start })
    assert.equal(target, 'region-target', 'the transparent region surface must cover existing shapes')
    await drag(page, start, end)
    closeRect(await actualRegion(page), { ...start, w: 140, h: 55 })
    const after = await page.evaluate(id => window.__store.get().deck.slides[0].shapes.find(item => item.id === id).geometry, before.id)
    assert.deepEqual(after, before.geometry)
    assert.deepEqual(readFileSync(deckFile), originalBytes, 'region selection must not write the PPTX')
    assert.equal(await page.locator('.dsh-ppt-textedit').count(), 0, 'region drag must not enter text editing')
  }))

  for (const zoom of [0.5, 2]) {
    await step(`reverse drag preserves original slide coordinates at zoom ${zoom}`, () => withPage(async page => {
      await setZoom(page, zoom)
      await regionMode(page)
      await drag(page, { x: 380, y: 210 }, { x: 80, y: 65 })
      closeRect(await actualRegion(page), { x: 80, y: 65, w: 300, h: 145 })
    }, { scale: zoom === 2 ? 2 : 1 }))
  }

  await step('drag past slide bounds clamps to the slide', () => withPage(async page => {
    await setZoom(page, 0.5)
    await regionMode(page)
    const size = await page.evaluate(() => ({ w: window.__store.get().deck.slideWidth, h: window.__store.get().deck.slideHeight }))
    await drag(page, { x: 50, y: 40 }, { x: size.w + 45, y: size.h + 45 })
    closeRect(await actualRegion(page), { x: 50, y: 40, w: size.w - 50, h: size.h - 40 })
  }))

  await step('switching page clears the previous region and capture', () => withPage(async page => {
    await regionMode(page)
    await drag(page, { x: 40, y: 40 }, { x: 300, y: 160 })
    assert(await actualRegion(page))
    await page.locator('.dsh-ppt-thumb').nth(1).click()
    await page.waitForFunction(() => window.__store.get().slideIndex === 1)
    assert.equal(await actualRegion(page), null)
    assert.equal(await page.evaluate(() => window.__store.get().regionCapture), null)
  }))

  await step('Escape cancels an in-progress gesture and restores the previous rectangle', () => withPage(async page => {
    await regionMode(page)
    await drag(page, { x: 45, y: 45 }, { x: 320, y: 175 })
    const before = await actualRegion(page)
    const box = await page.locator('.dsh-ppt-canvas').boundingBox()
    const zoom = await page.evaluate(() => window.__store.get().zoom)
    await page.mouse.move(box.x + 80 * zoom, box.y + 80 * zoom)
    await page.mouse.down()
    await page.mouse.move(box.x + 400 * zoom, box.y + 240 * zoom, { steps: 5 })
    await page.keyboard.press('Escape')
    await page.mouse.up()
    assert.deepEqual(await actualRegion(page), before)
    assert.equal(await page.evaluate(() => window.__store.get().marquee), null)
  }))

  await step('a click without a drag does not create a valid region', () => withPage(async page => {
    await regionMode(page)
    const box = await page.getByTestId('region-target').boundingBox()
    await page.mouse.click(box.x + 60, box.y + 60)
    assert.equal(await actualRegion(page), null)
  }))

  await step('region mode blocks send until a valid rectangle exists', () => withPage(async page => {
    await regionMode(page)
    await page.getByLabel('AI 修改要求').fill('把这个区域的标题改成红色')
    assert.equal(await page.getByRole('button', { name: '发送给 AI', exact: true }).isDisabled(), true)
    await page.getByLabel('AI 修改要求').press('Enter')
    await page.waitForTimeout(100)
    assert.equal(await page.evaluate(() => window.__prompts.length), 0)
  }))

  await step('Chinese IME Enter does not send or append a draft', () => withPage(async page => {
    await regionMode(page)
    await drag(page, { x: 35, y: 35 }, { x: 360, y: 220 })
    const input = page.getByLabel('AI 修改要求')
    await input.fill('调整这个区域的中文标题')
    await input.evaluate(node => {
      node.dispatchEvent(new CompositionEvent('compositionstart', { bubbles: true, data: '标' }))
      node.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 229, isComposing: true, bubbles: true }))
      node.dispatchEvent(new KeyboardEvent('keydown', { key: 'Enter', code: 'Enter', keyCode: 229, shiftKey: true, isComposing: true, bubbles: true }))
      node.dispatchEvent(new CompositionEvent('compositionend', { bubbles: true, data: '标题' }))
    })
    await page.waitForTimeout(100)
    assert.equal(await page.evaluate(() => window.__prompts.length), 0)
    assert.equal(await page.evaluate(() => window.__store.get().drafts.length), 0)
  }))

  if (findSoffice() === null) {
    console.error('SKIP browser: real render/screenshot and preview checks require LibreOffice')
    process.exitCode = failed > 0 ? 1 : 2
  } else {
    await step('AI receives the instruction, original coordinates and a real slide PNG with red frame', () => withPage(async page => {
      await setZoom(page, 0.5)
      await regionMode(page)
      await drag(page, { x: 40, y: 40 }, { x: 520, y: 200 })
      await page.getByLabel('AI 修改要求').fill('把框内标题改成红色，保留其他内容')
      await page.getByRole('button', { name: '发送给 AI', exact: true }).click()
      await page.waitForFunction(() => window.__prompts.length === 1, undefined, { timeout: 45000 })
      const result = await page.evaluate(async () => {
        const prompt = window.__prompts[0]
        const capture = window.__store.get().regionCapture
        const image = new Image()
        image.src = `data:image/png;base64,${prompt.images[0].data}`
        await image.decode()
        const canvas = document.createElement('canvas')
        canvas.width = image.naturalWidth
        canvas.height = image.naturalHeight
        const context = canvas.getContext('2d')
        context.drawImage(image, 0, 0)
        const pixels = context.getImageData(0, 0, canvas.width, canvas.height).data
        const r = capture.region
        let redEdge = 0
        for (let x = Math.max(0, Math.floor(r.x)); x < Math.min(canvas.width, Math.ceil(r.x + r.w)); x++) {
          for (let y = Math.max(0, Math.floor(r.y) - 5); y < Math.min(canvas.height, Math.ceil(r.y) + 6); y++) {
            const at = (y * canvas.width + x) * 4
            if (pixels[at] > 180 && pixels[at + 1] < 110 && pixels[at + 2] < 110) redEdge++
          }
        }
        return { prompt, capture, redEdge, width: canvas.width, height: canvas.height }
      })
      assert(result.prompt.text.includes('把框内标题改成红色，保留其他内容'))
      assert(result.prompt.text.includes('40') && result.prompt.text.includes('480'), 'prompt must include the original slide rectangle')
      assert.equal(result.prompt.images.length, 1)
      assert.equal(result.prompt.images[0].mediaType, 'image/png')
      assert(!result.prompt.images[0].data.startsWith('data:'), 'DSH image data must be pure base64')
      assert.equal(result.capture.renderedBy, 'libreoffice')
      assert(result.width >= 960 && result.height > 300, 'the attachment must show the complete slide')
      assert(result.redEdge > 40, `expected a visible red top border, got ${result.redEdge} red pixels`)
      if (artifacts) {
        writeFileSync(join(artifacts, 'region-attachment.png'), Buffer.from(result.prompt.images[0].data, 'base64'))
        await page.screenshot({ path: join(artifacts, 'region-workbench.png'), fullPage: true })
      }
      const context = receivedContexts.at(-1)
      assert.equal(context.selectionMode, 'region')
      assert.equal(context.requiresApproval, true)
      closeRect(context.region, { x: 40, y: 40, w: 480, h: 160 })
      assert.deepEqual(readFileSync(deckFile), originalBytes, 'sending a request must not write the presentation')
    }))

    await step('AI proposal is previewed before confirmation and discard leaves original bytes unchanged', () => withPage(async page => {
      await regionMode(page)
      await drag(page, { x: 40, y: 35 }, { x: 620, y: 240 })
      await page.evaluate(() => { window.__autoStage = true })
      await page.getByLabel('AI 修改要求').fill('把框内对象向右移动一点')
      await page.getByRole('button', { name: '发送给 AI', exact: true }).click()
      await page.waitForFunction(() => window.__store.get().proposal?.status === 'ready', undefined, { timeout: 45000 })
      assert.deepEqual(readFileSync(deckFile), originalBytes, 'a ready proposal must not write original bytes')
      const confirm = page.getByRole('button', { name: /确认.*保存|确认.*应用/ })
      assert.equal(await confirm.count(), 1, 'preview must provide an explicit confirmation button')
      const discard = page.getByRole('button', { name: /放弃.*方案|放弃.*修改|取消.*修改|取消.*方案/ })
      assert.equal(await discard.count(), 1, 'preview must provide an explicit discard button')
      if (artifacts) {
        await page.getByRole('dialog', { name: '确认区域修改方案' }).locator('img').evaluateAll(images => Promise.all(images.map(image => image.decode())))
        await page.screenshot({ path: join(artifacts, 'region-review.png'), fullPage: true })
      }
      await discard.click()
      await page.waitForFunction(() => window.__store.get().proposal === null)
      assert.deepEqual(readFileSync(deckFile), originalBytes)
    }))

    await step('a late response from a stopped request cannot replace a newer request', () => withPage(async page => {
      await regionMode(page)
      await drag(page, { x: 40, y: 35 }, { x: 620, y: 240 })
      await page.evaluate(() => { window.__deferPrompts = true })
      const input = page.getByLabel('AI 修改要求')
      await input.fill('请求 A：调整标题')
      await page.getByRole('button', { name: '发送给 AI', exact: true }).click()
      await page.waitForFunction(() => window.__prompts.length === 1)
      const oldRequest = await page.evaluate(() => window.__store.get().pendingRequestId)
      await page.getByRole('button', { name: '停止本次区域请求', exact: true }).click()
      await page.waitForFunction(() => window.__store.get().pendingRequestId === null)
      await input.fill('请求 B：重新调整标题')
      await page.getByRole('button', { name: '发送给 AI', exact: true }).click()
      await page.waitForFunction(() => window.__prompts.length === 2)
      const newRequest = await page.evaluate(() => window.__store.get().pendingRequestId)
      assert(newRequest && oldRequest !== newRequest)
      await page.evaluate(() => window.__promptResolvers[0]())
      await page.waitForTimeout(250)
      assert.equal(await page.evaluate(() => window.__store.get().pendingRequestId), newRequest)
      assert.equal(await page.evaluate(() => window.__store.get().sending), true)
      await page.evaluate(() => window.__promptResolvers[1]())
      await page.getByRole('button', { name: '停止本次区域请求', exact: true }).click()
      await page.waitForFunction(() => window.__store.get().pendingRequestId === null)
      assert.deepEqual(readFileSync(deckFile), originalBytes)
    }))

    await step('only explicit confirmation writes the proposal and one undo restores exact original bytes', () => withPage(async page => {
      await regionMode(page)
      await drag(page, { x: 40, y: 35 }, { x: 620, y: 240 })
      await page.evaluate(() => { window.__autoStage = true })
      await page.getByLabel('AI 修改要求').fill('确认后将区域对象向右移动')
      await page.getByRole('button', { name: '发送给 AI', exact: true }).click()
      await page.waitForFunction(() => window.__store.get().proposal?.status === 'ready', undefined, { timeout: 45000 })
      assert.deepEqual(readFileSync(deckFile), originalBytes)
      await page.getByRole('button', { name: '确认并保存', exact: true }).click()
      await page.waitForFunction(() => window.__store.get().proposal === null && window.__store.get().deck.rev === 1)
      assert.notDeepEqual(readFileSync(deckFile), originalBytes, 'confirmation must commit the candidate')
      await page.getByRole('button', { name: /^撤销（/ }).click()
      await page.waitForFunction(() => window.__store.get().deck.rev === 0)
      assert.deepEqual(readFileSync(deckFile), originalBytes, 'undo must restore the complete original package byte for byte')
    }))

    await step('a lost confirmation response is recovered from the applied proposal without a false failure', () => withPage(async page => {
      let dropped = 0
      let observedApplied = false
      const reads = []
      page.on('response', response => {
        if (/\/dsh-ppt\/api\/proposal\?/.test(response.url())) {
          reads.push(response.json().then(payload => { if (payload.value?.status === 'applied') observedApplied = true }).catch(() => {}))
        }
      })
      // The real server commits first. Every confirmation response is then lost,
      // including transport retries, forcing a GET proposal status recovery.
      await page.route('**/dsh-ppt/api/confirm', async route => {
        const response = await route.fetch()
        assert.equal(response.status(), 200)
        dropped += 1
        await route.abort('failed')
      })
      await regionMode(page)
      await drag(page, { x: 40, y: 35 }, { x: 620, y: 240 })
      await page.evaluate(() => { window.__autoStage = true })
      await page.getByLabel('AI 修改要求').fill('确认响应丢失时仍恢复保存结果')
      await page.getByRole('button', { name: '发送给 AI', exact: true }).click()
      await page.waitForFunction(() => window.__store.get().proposal?.status === 'ready', undefined, { timeout: 45000 })
      await page.getByRole('button', { name: '确认并保存', exact: true }).click()
      await page.waitForFunction(() => {
        const state = window.__store.get()
        return state.proposal === null && state.pendingRequestId === null && state.deck.rev === 1 && state.sending === false && state.history.canUndo
      })
      await Promise.all(reads)
      assert(dropped >= 1, 'the test must really lose a committed confirmation response')
      assert.equal(observedApplied, true, 'the client must recover authoritative status=applied')
      assert.equal(await page.evaluate(() => window.__store.get().error), null)
      assert.equal(await page.evaluate(() => window.__store.get().toasts.some(item => item.title.includes('已保存'))), true)
      assert.notDeepEqual(readFileSync(deckFile), originalBytes)
      await page.getByRole('button', { name: /^撤销（/ }).click()
      await page.waitForFunction(() => window.__store.get().deck.rev === 0)
      assert.deepEqual(readFileSync(deckFile), originalBytes)
    }))

    await step('a timed-out pending request keeps its instruction and region locked until discarded', () => withPage(async page => {
      await regionMode(page)
      await drag(page, { x: 40, y: 35 }, { x: 620, y: 240 })
      await page.evaluate(() => { window.__deferPrompts = true })
      const instruction = '超时后保留这条原始修改要求'
      const input = page.getByLabel('AI 修改要求')
      await input.fill(instruction)
      await page.getByRole('button', { name: '发送给 AI', exact: true }).click()
      await page.waitForFunction(() => window.__prompts.length === 1 && window.__store.get().pendingRequestId)
      // Exercise the timeout UI state without waiting the production two minutes.
      await page.evaluate(() => window.__store.set({ sending: false, aiPhase: '' }))
      await page.evaluate(() => new Promise(resolve => requestAnimationFrame(resolve)))
      assert.equal(await input.isEditable(), false)
      await page.getByRole('button', { name: '更多操作', exact: true }).click()
      await page.getByRole('menuitem', { name: '高级与帮助', exact: true }).click()
      assert.equal(await page.getByTestId('region-tool').isDisabled(), true)
      assert.equal(await page.getByRole('button', { name: '清除框选', exact: true }).isDisabled(), true)
      assert.equal(await input.inputValue(), instruction)
      await page.getByRole('button', { name: '停止本次区域请求', exact: true }).click()
      await page.waitForFunction(() => window.__store.get().pendingRequestId === null && !window.__store.get().sending)
      await page.evaluate(() => window.__promptResolvers[0]())
      await page.waitForTimeout(100)
      assert.equal(await input.isEditable(), true)
      await page.getByRole('button', { name: '更多操作', exact: true }).click()
      await page.getByRole('menuitem', { name: '高级与帮助', exact: true }).click()
      assert.equal(await page.getByTestId('region-tool').isDisabled(), false)
      assert.equal(await page.getByRole('button', { name: '清除框选', exact: true }).isDisabled(), false)
      assert.equal(await input.inputValue(), instruction)
      assert.deepEqual(readFileSync(deckFile), originalBytes)
    }))
  }
} catch (error) {
  failed += 1
  failures.push(error.stack ?? String(error))
  console.error(`FAIL browser infrastructure: ${error.message}`)
} finally {
  if (browser) await browser.close()
  await closeServer()
  for (const [key, value] of Object.entries(priorEnv)) {
    if (value === undefined) delete process.env[key]
    else process.env[key] = value
  }
  try { rmSync(work, { recursive: true, force: true }) } catch { /* browser or Office cleanup can be delayed */ }
}

console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}`)
for (const failure of failures) console.error(failure)
if (failed > 0) process.exitCode = 1
