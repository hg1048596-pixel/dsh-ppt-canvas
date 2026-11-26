// End-to-end DSH integration simulation: unmodified distributed classic bundle
// -> real React and slot renderer -> real promptTo -> simulated DSH sessions
// -> deterministic model -> actual registered tools -> actual API/DeckStore
// -> real LibreOffice previews -> UI confirmation, file write and undo.
// This is explicitly not a real DSH binary, a live model or macOS hardware test.
import assert from 'node:assert/strict'
import { createHash } from 'node:crypto'
import { createServer } from 'node:http'
import { createRequire } from 'node:module'
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync, writeFileSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { basename, dirname, isAbsolute, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { inspectScreenshot } from './helpers/simulation-png.mjs'

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const originalTemp = tmpdir()
const work = mkdtempSync(join(originalTemp, 'dsh-ppt-dsh-simulation-'))
const artifacts = process.env.DSH_PPT_TEST_ARTIFACTS
const originalEnvironment = {}
const browserHome = process.env.DSH_PPT_BROWSER_HOME ?? process.env.USERPROFILE ?? process.env.HOME
for (const [key, value] of Object.entries({
  TEMP: join(work, 'tmp'), TMP: join(work, 'tmp'), TMPDIR: join(work, 'tmp'),
  HOME: join(work, 'home'), USERPROFILE: join(work, 'home'),
  DSH_HOME: join(work, 'home', '.dsh'), DSH_PPT_DATA_ROOT: join(work, 'data'), DSH_PPT_CACHE_ROOT: join(work, 'cache'),
})) {
  originalEnvironment[key] = process.env[key]
  process.env[key] = value
  mkdirSync(value, { recursive: true })
}
if (artifacts) {
  assert(isAbsolute(artifacts), 'DSH_PPT_TEST_ARTIFACTS must be an absolute directory')
  mkdirSync(artifacts, { recursive: true })
}

const quiet = { info() {}, debug() {}, warn() {}, error() {} }
const hash = bytes => createHash('sha256').update(bytes).digest('hex')
let browser
let scenarioSequence = 0
let passed = 0
let failed = 0
let skipped = false
const failures = []

function browserExecutable() {
  const candidates = [process.env.DSH_PPT_BROWSER_EXECUTABLE, process.env.CHROMIUM_PATH]
  if (process.platform === 'win32') {
    for (const parent of [process.env.ProgramFiles, process.env['ProgramFiles(x86)'], process.env.LOCALAPPDATA]) {
      if (!parent) continue
      candidates.push(join(parent, 'Google', 'Chrome', 'Application', 'chrome.exe'))
      candidates.push(join(parent, 'Microsoft', 'Edge', 'Application', 'msedge.exe'))
    }
  } else if (process.platform === 'darwin') {
    candidates.push('/Applications/Google Chrome.app/Contents/MacOS/Google Chrome')
  } else candidates.push('/usr/bin/chromium', '/usr/bin/chromium-browser', '/usr/bin/google-chrome')
  return candidates.find(path => typeof path === 'string' && existsSync(path))
}

async function step(name, body) {
  try { await body(); passed++; console.log(`PASS DSH simulation: ${name}`) }
  catch (error) { failed++; failures.push(`${name}: ${error.stack ?? error}`); console.error(`FAIL DSH simulation: ${name}: ${error.message}`) }
}

async function waitUntil(predicate, message, timeout = 45000) {
  const deadline = Date.now() + timeout
  while (Date.now() < deadline) {
    if (await predicate()) return
    await new Promise(resolve => setTimeout(resolve, 25))
  }
  throw new Error(message)
}

async function readJson(req) {
  const chunks = []
  let length = 0
  for await (const chunk of req) {
    length += chunk.length
    // The adapter budgets decoded PNG bytes; JSON carries their 4/3-size base64.
    if (length > 32 * 1024 * 1024) throw new Error('simulation request exceeds the image budget')
    chunks.push(chunk)
  }
  return JSON.parse(Buffer.concat(chunks).toString('utf8') || '{}')
}

function json(res, value, status = 200) {
  res.writeHead(status, { 'content-type': 'application/json; charset=utf-8', 'cache-control': 'no-store' })
  res.end(JSON.stringify(value))
}

async function inspectAnnotationImage(page, image, metadata) {
  const bytes = Buffer.from(image.data, 'base64')
  assert.equal(bytes.toString('base64'), image.data)
  assert.deepEqual(bytes.subarray(0, 8), Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))
  assert.equal(bytes.readUInt32BE(16), metadata.width)
  assert.equal(bytes.readUInt32BE(20), metadata.height)
  // Decode the actual admitted PNG in Chromium and inspect each expected frame,
  // rather than trusting metadata or substituting a canned screenshot.
  const inspection = await page.evaluate(async ({ data, metadata }) => {
    const image = new Image()
    image.src = `data:image/png;base64,${data}`
    await image.decode()
    const canvas = document.createElement('canvas')
    canvas.width = image.naturalWidth; canvas.height = image.naturalHeight
    const context = canvas.getContext('2d')
    context.drawImage(image, 0, 0)
    const { data: pixels } = context.getImageData(0, 0, canvas.width, canvas.height)
    const markers = metadata.markers.map(marker => {
      const rect = marker.rect
      let coloredPixels = 0
      for (let y = Math.max(0, Math.floor(rect.y) - 2); y < Math.min(canvas.height, Math.ceil(rect.y) + 7); y++) {
        for (let x = Math.max(0, Math.floor(rect.x)); x < Math.min(canvas.width, Math.ceil(rect.x + rect.w)); x++) {
          const at = (y * canvas.width + x) * 4
          if (Math.abs(pixels[at] - 37) <= 8 && Math.abs(pixels[at + 1] - 99) <= 8 && Math.abs(pixels[at + 2] - 235) <= 8) coloredPixels++
        }
      }
      return { annotationId: marker.annotationId, number: marker.number, coloredPixels }
    })
    return { width: canvas.width, height: canvas.height, markers }
  }, { data: image.data, metadata })
  assert.equal(inspection.width, metadata.width)
  assert.equal(inspection.height, metadata.height)
  assert(inspection.width >= 960 && inspection.height >= 300)
  for (const marker of inspection.markers) assert(marker.coloredPixels > 20, `annotation ${marker.number} needs a visible numbered frame in the actual PNG`)
  return { ...inspection, byteLength: bytes.length, hash: hash(bytes) }
}

// DSH itself is simulated. Validate model arguments against the actual schemas
// handed to the registry, then execute the real registered definition unchanged.
function validate(schema, value, path = 'arguments') {
  if (!schema) return
  if (schema.enum) assert(schema.enum.includes(value), `${path} must satisfy its registered enum`)
  if (schema.type === 'object') {
    assert(value !== null && typeof value === 'object' && !Array.isArray(value), `${path} must be an object`)
    for (const key of schema.required ?? []) assert(key in value, `${path}.${key} is required`)
    for (const [key, child] of Object.entries(value)) {
      if (schema.additionalProperties === false) assert(key in (schema.properties ?? {}), `${path}.${key} is not declared`)
      validate(schema.properties?.[key], child, `${path}.${key}`)
    }
  } else if (schema.type === 'array') {
    assert(Array.isArray(value), `${path} must be an array`)
    value.forEach((child, index) => validate(schema.items, child, `${path}[${index}]`))
  } else if (schema.type === 'number' || schema.type === 'integer') {
    assert(Number.isFinite(value), `${path} must be finite`)
    if (schema.type === 'integer') assert(Number.isInteger(value))
  } else if (schema.type === 'null') assert.equal(value, null)
  else if (schema.type) assert.equal(typeof value, schema.type, `${path} must have its registered type`)
}

try {
  const { chromium } = await import('playwright-core')
  // Exercise shipped self-contained modules, not a second test implementation.
  const { DeckStore } = await import('../plugin/deck-store.js')
  const { registerRoutes } = await import('../plugin/api.js')
  const { registerTools } = await import('../plugin/tools.js')
  const { readDeck } = await import('../plugin/pptx-read.js')
  const { findSoffice } = await import('../plugin/render.js')
  const { buildPanelBundle } = await import('../tools/build-client.mjs')
  const bundle = readFileSync(join(ROOT, 'plugin', 'client.js'), 'utf8')
  assert.equal(hash(Buffer.from(bundle)), hash(Buffer.from(buildPanelBundle())), 'build the distributed plugin before running simulation (node tools/sync-plugin.mjs)')
  const bundleHash = hash(Buffer.from(bundle))
  console.log(`DSH simulation scope: unmodified plugin/client.js sha256=${bundleHash}; actual React/Chromium/LibreOffice; simulated DSH and model.`)
  if (!findSoffice()) {
    skipped = true
    console.error('SKIP DSH simulation: LibreOffice is required for actual screenshot and candidate preview verification')
  } else {
    const executablePath = browserExecutable()
    const env = process.platform === 'win32' && browserHome ? { ...process.env, USERPROFILE: browserHome, HOME: browserHome } : process.env
    browser = await chromium.launch({ headless: true, env, ...(executablePath ? { executablePath } : {}) })
    console.log(`Browser ${browser.version()} on ${process.platform}/${process.arch}; no live model calls.`)
    const react = join(dirname(require.resolve('react/package.json')), 'umd', 'react.development.js')
    const reactDom = join(dirname(require.resolve('react-dom/package.json')), 'umd', 'react-dom.development.js')

    async function withScenario(mode, body) {
      const annotationScenario = mode.startsWith('annotations-')
      const number = ++scenarioSequence
      const file = join(work, `DSH 仿真 ${number} ${mode}.pptx`)
      copyFileSync(join(ROOT, 'tests', 'fixtures', 'demo.pptx'), file)
      const original = readFileSync(file)
      const store = new DeckStore()
      await store.open(file)
      const tools = new Map()
      const routes = []
      const toolCalls = []
      const admissions = []
      const modelResults = []
      const modelJobs = new Set()
      const apiJobs = new Set()
      const failuresFromServer = []
      const busEvents = []
      const bus = { emit(event) { busEvents.push(event) }, subscribe() { return () => {} } }
      const undoTools = registerTools({ register(definition) {
        assert(!tools.has(definition.name), 'tool names must be unique')
        assert.equal(definition.parameters.type, 'object', 'registered model arguments must have an explicit object schema')
        tools.set(definition.name, definition)
        return () => tools.delete(definition.name)
      } }, store, bus, quiet)
      const undoRoutes = registerRoutes({ webServer: { register(route) { routes.push(route); return () => {} } } }, store, bus, quiet)
      assert.equal(routes.length, 1)
      assert.deepEqual([...tools.keys()].sort(), ['ppt_canvas_apply', 'ppt_canvas_context', 'ppt_canvas_history', 'ppt_canvas_open'])
      let releaseModel
      const modelGate = new Promise(resolve => { releaseModel = resolve })
      let lastPng

      async function invoke(name, args) {
        const definition = tools.get(name)
        assert(definition, `the model must call a registered tool: ${name}`)
        validate(definition.parameters, args)
        const record = { name, args }
        toolCalls.push(record)
        try { record.value = await definition.execute(args); return record.value }
        catch (error) { record.error = { code: error.code, message: error.message }; throw error }
      }

      async function runModel(admission) {
        const text = admission.content.filter(part => part.type === 'text').map(part => part.text).join('\n')
        const ids = [...text.matchAll(/requestId=(req_[a-z0-9_]+)/g)].map(match => match[1])
        assert(ids.length >= (annotationScenario ? 1 : 2) && ids.every(id => id === ids[0]), 'context/apply instructions must carry the same real requestId')
        const requestId = ids[0]
        const { context } = await invoke('ppt_canvas_context', { requestId })
        if (annotationScenario) {
          assert.equal(context.selectionMode, 'annotations')
          assert.equal(context.requiresApproval, true)
          assert.equal(context.deckFingerprint, hash(original))
          const images = admission.content.filter(part => part.type === 'image')
          assert.equal(images.length, context.screenshots.length)
          lastPng = Buffer.from(images[0].data, 'base64')
          const mapping = text.split('\n').find(line => line.startsWith('截图映射：'))
          assert(mapping, 'the actual batch prompt must identify every page screenshot')
          assert.deepEqual(JSON.parse(mapping.slice('截图映射：'.length)), context.screenshots)
          const inspections = []
          for (const screenshot of context.screenshots) {
            const image = images[screenshot.imageIndex - 1]
            assert.equal(image.mediaType, 'image/png')
            inspections.push(await inspectAnnotationImage(page, image, screenshot))
            const pageIndex = store.view().slides.findIndex(slide => slide.id === screenshot.slideId)
            assert.match(image.name, new RegExp(`page-${pageIndex + 1}\\.png$`))
          }
          const selectedIds = []
          const patch = { summary: '仿真建议：按批注逐处右移六像素', ops: [], annotationResults: [] }
          for (const annotation of context.annotations) {
            assert(text.includes(annotation.instruction), 'each exact per-annotation instruction must reach the model')
            assert(text.includes(annotation.annotationId), 'annotation IDs must survive text admission')
            assert(text.includes(`批注 ${annotation.number}`))
            const selectedId = annotation.selectedIds.find(id => context.elements.find(element => element.id === id)?.kind === 'text') ?? annotation.selectedIds[0]
            assert(selectedId, 'every annotation in this fixture must authorize a real element')
            selectedIds.push(selectedId)
            patch.ops.push({ op: 'move', id: selectedId, dx: 6, dy: 0, annotationId: annotation.annotationId })
            patch.annotationResults.push({ annotationId: annotation.annotationId, status: 'changed', reason: `已按批注 ${annotation.number} 生成右移建议` })
          }
          const result = { requestId, context, inspections, selectedIds }
          modelResults.push(result)
          if (mode === 'annotations-success') {
            assert.equal(new Set(context.annotations.map(annotation => annotation.slideId)).size, 2)
            assert.equal(context.annotations.length, 3)
            assert.equal(context.screenshots[0].markers.length, 2)
            assert.equal(context.screenshots[1].markers.length, 1)
            const invalidPatch = JSON.parse(JSON.stringify(patch))
            invalidPatch.ops[0].id = selectedIds.at(-1)
            await assert.rejects(invoke('ppt_canvas_apply', { requestId, patch: invalidPatch }), error => error.code === 'validationFailed')
            assert.deepEqual(readFileSync(file), original, 'per-item authorization failure cannot write the source')
          }
          result.proposal = await invoke('ppt_canvas_apply', { requestId, patch })
          if (mode === 'annotations-conflict') {
            assert.equal(result.proposal.status, 'blocked')
            assert.equal(result.proposal.pendingApproval, false)
            assert.equal(result.proposal.deck, undefined) // model tool intentionally omits Deck
            assert(result.proposal.issues.some(issue => issue.annotationIds.length >= 2))
          } else {
            assert.equal(result.proposal.pendingApproval, true)
            assert.equal(result.proposal.applied, false)
            assert.equal(result.proposal.annotationResults.length, context.annotations.length)
          }
          assert.deepEqual(readFileSync(file), original, 'a complete model batch still needs explicit UI confirmation')
          return
        }
        assert.equal(context.selectionMode, 'region')
        assert.equal(context.requiresApproval, true)
        assert.equal(context.deckFingerprint, hash(original), 'the screenshot must be bound to the opened source bytes')
        assert(text.includes(context.instruction), 'the model must receive the exact UI instruction')
        const regionLine = text.split('\n').find(line => line.startsWith('框选坐标'))
        const imageLine = text.split('\n').find(line => line.startsWith('截图尺寸与红框像素坐标'))
        assert(regionLine && imageLine, 'both coordinate spaces must be present in the actual prompt text')
        assert.deepEqual(JSON.parse(regionLine.slice(regionLine.indexOf('：') + 1)), context.region)
        assert.deepEqual(JSON.parse(imageLine.slice(imageLine.indexOf('：') + 1)), context.screenshot)
        const images = admission.content.filter(part => part.type === 'image')
        assert.equal(images.length, 1)
        assert.equal(images[0].mediaType, 'image/png')
        const inspection = inspectScreenshot(images[0].data, context.screenshot)
        for (const key of ['x', 'y', 'w', 'h']) {
          const scale = key === 'x' || key === 'w' ? inspection.width / context.region.slideWidth : inspection.height / context.region.slideHeight
          assert(Math.abs(context.screenshot.region[key] - context.region[key] * scale) <= 2)
        }
        lastPng = Buffer.from(images[0].data, 'base64')
        const selectedId = context.selectedIds.find(id => context.elements.find(element => element.id === id)?.geometry)
        assert(selectedId, 'the actual dragged region must authorize an editable element')
        const patch = { summary: '仿真建议：框内正文右移六像素', ops: [{ op: 'move', id: selectedId, dx: 6, dy: 0 }] }
        const result = { requestId, context, inspection, imageHash: hash(lastPng), selectedId }
        modelResults.push(result)
        if (mode === 'late-model') await modelGate
        if (mode === 'out-of-region') {
          const outside = store.view().slides[context.slideIndex].shapes.find(shape => !context.selectedIds.includes(shape.id))
          assert(outside, 'the fixture must include a nonauthorized object')
          await assert.rejects(invoke('ppt_canvas_apply', {
            requestId, patch: { summary: '仿真越区探测', ops: [{ op: 'move', id: outside.id, dx: 80, dy: 0 }] },
          }), error => error.code === 'validationFailed')
          assert.deepEqual(readFileSync(file), original, 'rejecting a cross-region patch must not touch the original')
          result.rejectedOutsideId = outside.id
        }
        if (mode === 'late-model') {
          await assert.rejects(invoke('ppt_canvas_apply', { requestId, patch }), error => error.code === 'staleRev')
          result.staleRejected = true
          return
        }
        result.proposal = await invoke('ppt_canvas_apply', { requestId, patch })
        assert.equal(result.proposal.pendingApproval, true)
        assert.equal(result.proposal.applied, false)
        assert.deepEqual(readFileSync(file), original, 'the registered AI tool must stage a candidate without writing the source')
      }

      const scripts = new Map([
        ['/react.js', react], ['/react-dom.js', reactDom],
        ['/simulation-client.js', join(ROOT, 'tests', 'helpers', 'dsh-simulation-client.js')],
      ])
      const server = createServer(async (req, res) => {
        try {
          const url = new URL(req.url, 'http://127.0.0.1')
          if (url.pathname.startsWith('/dsh-ppt/')) {
            // The real DSH callback intentionally returns void. A response close
            // does not mean its queued LibreOffice task has finished, so track
            // the real handler's eventual end() even after the browser unloads.
            let completed
            const job = new Promise(resolve => { completed = resolve })
            apiJobs.add(job)
            void job.then(() => apiJobs.delete(job))
            const end = res.end.bind(res)
            res.end = (...args) => { try { return end(...args) } finally { completed() } }
            routes[0].handler(req, res)
            return
          }
          if (url.pathname === '/simulation/config') {
            json(res, { initialSession: mode === 'stale-session' ? 'simulation-session-old' : 'simulation-session-valid',
              imageLimits: { maxImageBytes: mode === 'image-limits' ? 1 : 10 * 1024 * 1024, maxMessageImageBytes: 20 * 1024 * 1024,
                maxImagesPerMessage: mode === 'annotations-limit' ? 1 : 4, mediaTypes: ['image/png'] } })
            return
          }
          if (url.pathname === '/simulation/admit' && req.method === 'POST') {
            const admission = await readJson(req)
            admissions.push(admission)
            assert.equal(admission.mode, 'queue')
            const expectedImages = mode === 'annotations-conflict' ? 1 : annotationScenario ? 2 : 1
            assert.equal(admission.content.filter(part => part.type === 'image').length, expectedImages, 'the actual prompt adapter must not drop any page image')
            if (mode === 'vision-rejected') {
              json(res, { ok: false, error: { code: 'session/attachment-invalid', message: 'model does not support images', details: { reason: 'MODEL_DOES_NOT_SUPPORT_IMAGES' } } })
              return
            }
            if (mode === 'stale-session' && admission.sessionId === 'simulation-session-old') {
              json(res, { ok: false, error: { code: 'session/not-found', message: 'session no longer exists' } })
              return
            }
            // Admission and model execution are separate, as in DSH: prompt()
            // acknowledges queueing, while tools run asynchronously afterwards.
            json(res, { ok: true, value: {} })
            const job = Promise.resolve().then(() => runModel(admission)).catch(error => { failuresFromServer.push(error.stack ?? String(error)) })
            modelJobs.add(job)
            void job.finally(() => modelJobs.delete(job))
            return
          }
          if (url.pathname === '/plugin/client.js') {
            res.writeHead(200, { 'content-type': 'text/javascript; charset=utf-8', 'cache-control': 'no-store' })
            res.end(bundle) // byte-for-byte production bundle, without instrumentation
            return
          }
          if (scripts.has(url.pathname)) {
            res.writeHead(200, { 'content-type': 'text/javascript; charset=utf-8' })
            res.end(readFileSync(scripts.get(url.pathname)))
            return
          }
          if (url.pathname === '/') {
            res.writeHead(200, { 'content-type': 'text/html; charset=utf-8' })
            res.end('<!doctype html><html><head><meta charset="utf-8"><title>Isolated DSH simulation</title><style>html,body,#root{margin:0;width:100%;height:100%}</style></head><body><div id="root"></div><script src="/react.js"></script><script src="/react-dom.js"></script><script src="/simulation-client.js"></script><script src="/plugin/client.js"></script><script>window.__dshSimulation.mount().catch(error=>{window.__simulationBootError=error.stack;throw error})</script></body></html>')
            return
          }
          res.writeHead(404); res.end()
        } catch (error) {
          failuresFromServer.push(error.stack ?? String(error))
          if (!res.headersSent) json(res, { ok: false, error: { code: 'simulation-failure', message: error.message } }, 500)
          else res.end()
        }
      })
      await new Promise((resolve, reject) => { server.once('error', reject); server.listen(0, '127.0.0.1', resolve) })
      const base = `http://127.0.0.1:${server.address().port}`
      const context = await browser.newContext({ viewport: { width: 3200, height: 2000 } })
      const unexpectedNetwork = []
      // The unchanged application has a desktop loopback fallback. A harness
      // failure must never let that fallback reach a real running DSH instance
      // or any model endpoint on this machine or the Internet.
      await context.route('**/*', async route => {
        if (new URL(route.request().url()).origin === base) await route.continue()
        else { unexpectedNetwork.push(route.request().url()); await route.abort('blockedbyclient') }
      })
      const page = await context.newPage()
      const pageErrors = []
      page.on('pageerror', error => pageErrors.push(error.message))
      try {
        await page.goto(base)
        await page.waitForFunction(() => window.__simulationReady || window.__simulationBootError)
        assert.equal(await page.evaluate(() => window.__simulationBootError), undefined)
        assert.deepEqual(await page.evaluate(() => window.__dshSimulation.telemetry.loadIds), ['dsh-ppt-canvas'])
        assert.deepEqual(await page.evaluate(() => window.__dshSimulation.telemetry.slotIds), ['ppt-canvas', 'ppt-canvas-panel'])
        await page.getByRole('button', { name: '▦ PPT 画布', exact: true }).click()
        await page.waitForFunction(() => Boolean(window.__simulationApp.__forTests.actions))
        // Existing production action: opens the isolated fixture through the
        // real HTTP route. It does not inject a deck or replace app logic.
        await page.evaluate(file => window.__simulationApp.__forTests.actions.openPath(file), file)
        await page.locator('.dsh-ppt-canvas').waitFor()
        await page.evaluate(annotationScenario => window.__simulationStore.set({ zoom: 1, ...(annotationScenario ? { renderMode: 'fitted', rightTab: 'annotations', rightOpen: true } : {}) }), annotationScenario)
        await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))
        await body({ page, file, original, store, invoke, admissions, modelResults, toolCalls, releaseModel, base, lastPng: () => lastPng, busEvents })
        await Promise.all([...modelJobs])
        assert.deepEqual(failuresFromServer, [], 'the deterministic model and real tools must not hide integration failures')
        assert.deepEqual(pageErrors, [], 'the actual classic bundle and React tree must not throw')
        assert.deepEqual(unexpectedNetwork, [], 'the bundle must use only this isolated random-port simulation')
      } catch (error) {
        const state = await page.evaluate(() => {
          const state = window.__simulationStore?.get()
          return state ? { error: state.error, sending: state.sending, aiPhase: state.aiPhase, selectionTool: state.selectionTool,
            pendingRequestId: state.pendingRequestId, proposalStatus: state.proposal?.status, annotationCount: state.annotations?.length,
            previewReady: state.previewReady, page: state.slideIndex } : { bootError: window.__simulationBootError }
        }).catch(() => null)
        error.message += `\nScenario=${mode}; state=${JSON.stringify(state)}; modelErrors=${JSON.stringify(failuresFromServer)}; pageErrors=${JSON.stringify(pageErrors)}`
        if (artifacts) await page.screenshot({ path: join(artifacts, `dsh-failed-${mode}.png`), fullPage: true }).catch(() => {})
        throw error
      } finally {
        releaseModel()
        await Promise.all([...modelJobs])
        const telemetry = await page.evaluate(() => window.__dshSimulation?.dispose()).catch(() => null)
        await context.close()
        await Promise.all([...apiJobs])
        undoTools(); undoRoutes(); store.close()
        server.closeAllConnections?.()
        await new Promise(resolve => server.close(resolve))
        if (telemetry) {
          assert.equal(telemetry.activeReferences, 0, 'real adapter references must be released when the simulated host unloads')
          assert.equal(telemetry.subscriptions, 0, 'real watchAi subscriptions must be removed')
        }
      }
    }

    async function selectAndSend(page, instruction) {
      // The legacy single-region workflow is retained behind the workbench's
      // More menu. Select its real public state, then keep the actual pointer,
      // text input, prompt adapter, preview and confirmation path unchanged.
      await page.evaluate(() => window.__simulationStore.set({ selectionTool: 'region', rightTab: 'ai', rightOpen: true }))
      await page.getByTestId('region-target').waitFor()
      const box = await page.locator('.dsh-ppt-canvas').boundingBox()
      assert(box)
      await page.mouse.move(box.x + 60, box.y + 180)
      await page.mouse.down({ button: 'left' })
      await page.mouse.move(box.x + 360, box.y + 280, { steps: 8 })
      await page.mouse.up({ button: 'left' })
      await page.waitForFunction(() => window.__simulationStore.get().region?.w === 300)
      await page.getByLabel('AI 修改要求').fill(instruction)
      await page.getByRole('button', { name: '发送给 AI', exact: true }).click()
    }

    async function waitReady(page) {
      await page.waitForFunction(() => window.__simulationStore.get().proposal?.status === 'ready', undefined, { timeout: 60000 })
      const confirm = page.getByRole('button', { name: /^确认(?:整批修改|并保存)$/ })
      await confirm.waitFor()
      return confirm
    }

    async function createAnnotations(page, conflict = false) {
      return page.evaluate(conflict => {
        const actions = window.__simulationApp.__forTests.actions
        if (typeof actions.createAnnotation !== 'function' || typeof actions.sendAnnotations !== 'function') throw new Error('Build the new annotation workflow before running DSH batch simulation')
        const specs = conflict ? [
          { slideId: 's1', target: { kind: 'region', rect: { x: 60, y: 180, w: 300, h: 100 } }, instruction: '把这一处正文右移六像素' },
          { slideId: 's1', target: { kind: 'region', rect: { x: 65, y: 185, w: 290, h: 90 } }, instruction: '把重叠区域内的同一正文再右移六像素' },
        ] : [
          { slideId: 's1', target: { kind: 'element', elementId: 's1:3', point: { x: 80, y: 45 } }, instruction: '第一条要求：把标题右移六像素' },
          { slideId: 's1', target: { kind: 'region', rect: { x: 60, y: 180, w: 300, h: 100 } }, instruction: '第二条要求：把框内正文右移六像素' },
          { slideId: 's2', target: { kind: 'element', elementId: window.__simulationStore.get().deck.slides.find(slide => slide.id === 's2').shapes.find(shape => shape.kind === 'text').id }, instruction: '第三条要求：把第二页标题右移六像素' },
        ]
        for (const spec of specs) {
          const id = actions.createAnnotation({ slideId: spec.slideId, target: spec.target })
          actions.updateAnnotation(id, { instruction: spec.instruction })
          actions.finishAnnotation(id)
        }
        window.__simulationStore.set({ selectionTool: 'annotate', rightTab: 'annotations', rightOpen: true })
        return window.__simulationStore.get().annotations
      }, conflict)
    }

    async function sendAnnotations(page) {
      await page.getByTestId('send-annotations').click()
    }

    const undoButton = page => page.getByRole('button', { name: /^(?:↶\s*)?撤销(?:\s|$|（|\()/ }).first()

    await step('collapsed sidebar entry imports a real File through the distributed bundle without a model call', () => withScenario('success', async ({ page, original, file, admissions }) => {
      await page.getByRole('button', { name: '返回 DSH', exact: true }).click()
      await page.waitForFunction(() => !window.__simulationStore.get().open)
      await page.evaluate(data => {
        const transfer = new DataTransfer()
        const bytes = Uint8Array.from(atob(data), ch => ch.charCodeAt(0))
        transfer.items.add(new File([bytes], '侧栏拖入.pptx', { type: 'application/vnd.openxmlformats-officedocument.presentationml.presentation' }))
        const button = document.querySelector('.dsh-ppt-footbtn')
        button.dispatchEvent(new DragEvent('dragenter', { dataTransfer: transfer, bubbles: true, cancelable: true }))
        button.dispatchEvent(new DragEvent('drop', { dataTransfer: transfer, bubbles: true, cancelable: true }))
      }, original.toString('base64'))
      await page.waitForFunction(() => window.__simulationStore.get().deck.importInfo?.originalName === '侧栏拖入.pptx' && !window.__simulationStore.get().loading)
      await page.locator('.dsh-ppt-canvas').waitFor()
      const result = await page.evaluate(() => ({ open: window.__simulationStore.get().open, deck: window.__simulationStore.get().deck, askPath: window.__simulationStore.get().askPath }))
      assert.equal(result.open, true); assert.equal(result.askPath, false)
      assert.equal(result.deck.importInfo.kind, 'copy')
      assert.equal(await page.getByText('导入副本', { exact: true }).count(), 1)
      assert.deepEqual(readFileSync(result.deck.file), original)
      assert.deepEqual(readFileSync(file), original)
      assert.equal(admissions.length, 0)
    }))

    await step('actual classic entry -> text+PNG -> registered tools -> preview -> UI save -> UI undo', () => withScenario('success', async scenario => {
      const { page, original, file, store, modelResults, toolCalls, admissions } = scenario
      const before = readDeck(original, file, 0)
      await selectAndSend(page, '把红框内的正文向右移动六像素，保留其他内容')
      const confirm = await waitReady(page)
      assert.deepEqual(readFileSync(file), original)
      assert.equal(store.historyStatus().canUndo, false)
      await waitUntil(() => modelResults[0]?.proposal, 'registered model tools did not produce a pending proposal')
      assert.deepEqual(toolCalls.map(call => call.name), ['ppt_canvas_context', 'ppt_canvas_apply'])
      assert.equal(admissions.length, 1)
      assert.equal(modelResults[0].inspection.redPixels > 40, true)
      await page.waitForFunction(() => window.__simulationStore.get().ai.messages.some(message => message.role === 'assistant'))
      if (artifacts) {
        await confirm.waitFor({ state: 'visible' })
        await page.getByRole('dialog', { name: '确认区域修改方案' }).locator('img').evaluateAll(images => Promise.all(images.map(image => image.decode())))
        writeFileSync(join(artifacts, 'dsh-simulation-attachment.png'), scenario.lastPng())
        await page.screenshot({ path: join(artifacts, 'dsh-simulation-review.png'), fullPage: true })
      }
      await confirm.click({ timeout: 60000 })
      await page.waitForFunction(() => window.__simulationStore.get().deck?.rev === 1 && !window.__simulationStore.get().sending)
      assert.notEqual(hash(readFileSync(file)), hash(original))
      const after = readDeck(readFileSync(file), file, 1)
      const id = modelResults[0].selectedId
      assert.equal(after.slides[0].shapes.find(shape => shape.id === id).geometry.x,
        before.slides[0].shapes.find(shape => shape.id === id).geometry.x + 6)
      assert.equal(store.historyStatus().canUndo, true)
      await undoButton(page).click()
      await page.waitForFunction(() => window.__simulationStore.get().deck?.rev === 0)
      assert.deepEqual(readFileSync(file), original, 'UI undo must restore the exact original PPTX bytes')
    }))

    await step('visual-model refusal retains instruction and PNG without a text-only retry', () => withScenario('vision-rejected', async ({ page, original, file, admissions, toolCalls }) => {
      const instruction = '保留我的要求：只调整框内文字'
      await selectAndSend(page, instruction)
      await page.waitForFunction(() => !window.__simulationStore.get().sending && /不支持图片/.test(window.__simulationStore.get().error ?? ''), undefined, { timeout: 60000 })
      assert.equal(admissions.length, 1)
      assert.equal(admissions[0].content.filter(part => part.type === 'image').length, 1)
      assert.equal(toolCalls.length, 0, 'a refused image admission must not start the simulated model')
      assert.equal(await page.getByLabel('AI 修改要求').inputValue(), instruction)
      assert(await page.evaluate(() => Boolean(window.__simulationStore.get().regionCapture?.data)))
      assert.equal(await page.evaluate(() => window.__simulationStore.get().pendingRequestId), null)
      assert.deepEqual(readFileSync(file), original)
    }))

    await step('stale DSH session heals through the production adapter without dropping the PNG', () => withScenario('stale-session', async ({ page, original, file, admissions, modelResults }) => {
      await selectAndSend(page, '会话恢复后仍要根据同一张带框截图修改')
      await waitReady(page)
      assert.deepEqual(admissions.map(item => item.sessionId), ['simulation-session-old', 'simulation-session-valid'])
      assert.deepEqual(admissions[0].content, admissions[1].content, 'healing must resend the exact same text+image content')
      assert.equal(await page.evaluate(() => window.__simulationStore.get().sessionId), 'simulation-session-valid')
      assert.equal(modelResults.length, 1)
      await page.getByRole('button', { name: '放弃方案', exact: true }).click()
      await page.waitForFunction(() => window.__simulationStore.get().proposal === null)
      assert.deepEqual(readFileSync(file), original)
    }))

    await step('real registered apply rejects a cross-region proposal before accepting an in-scope candidate', () => withScenario('out-of-region', async ({ page, original, file, toolCalls, modelResults }) => {
      await selectAndSend(page, '只修改框内正文，禁止改动其他元素')
      await waitReady(page)
      assert.deepEqual(toolCalls.map(call => call.name), ['ppt_canvas_context', 'ppt_canvas_apply', 'ppt_canvas_apply'])
      assert.equal(toolCalls[1].error.code, 'validationFailed')
      assert(!modelResults[0].context.selectedIds.includes(modelResults[0].rejectedOutsideId))
      assert.equal(toolCalls[2].value.pendingApproval, true)
      assert.deepEqual(readFileSync(file), original)
      await page.getByRole('button', { name: '放弃方案', exact: true }).click()
      await page.waitForFunction(() => window.__simulationStore.get().proposal === null)
      assert.deepEqual(readFileSync(file), original)
    }))

    await step('an admitted model cannot apply its old screenshot request after a manual document change', () => withScenario('late-model', async ({ page, original, file, base, modelResults, releaseModel, toolCalls }) => {
      await selectAndSend(page, '旧请求不得覆盖随后发生的手工修改')
      await waitUntil(() => modelResults.length === 1, 'the simulated model did not read its registered context')
      const response = await fetch(`${base}/dsh-ppt/api/apply`, {
        method: 'POST', headers: { 'content-type': 'application/json' },
        body: JSON.stringify({ patch: { summary: '仿真并发手工修改', ops: [{ op: 'move', id: 's1:2', dx: 3, dy: 0 }] } }),
      })
      assert.equal(response.status, 200)
      assert.equal((await response.json()).ok, true)
      const manualBytes = readFileSync(file)
      assert.notEqual(hash(manualBytes), hash(original))
      releaseModel()
      await waitUntil(() => modelResults[0].staleRejected, 'the old registered apply was not rejected')
      await page.waitForFunction(() => window.__simulationStore.get().proposal?.status === 'stale', undefined, { timeout: 45000 })
      assert.equal(toolCalls.at(-1).error.code, 'staleRev')
      assert.equal(await page.getByRole('button', { name: '确认并保存', exact: true }).isDisabled(), true)
      assert.deepEqual(readFileSync(file), manualBytes, 'late AI execution must preserve the newer manual bytes')
      await page.getByRole('button', { name: '放弃方案', exact: true }).click()
      await page.waitForFunction(() => window.__simulationStore.get().proposal === null)
      assert.deepEqual(readFileSync(file), manualBytes)
    }))

    await step('real promptTo honors simulated host imageLimits before calling session.prompt', () => withScenario('image-limits', async ({ page, original, file, admissions, toolCalls }) => {
      const instruction = '超出宿主图片预算时保留这条修改要求'
      await selectAndSend(page, instruction)
      await page.waitForFunction(() => !window.__simulationStore.get().sending && /截图过大/.test(window.__simulationStore.get().error ?? ''), undefined, { timeout: 60000 })
      assert.equal(admissions.length, 0, 'host imageLimits must reject before an image prompt is admitted')
      assert.equal(toolCalls.length, 0)
      assert.equal(await page.evaluate(() => window.__dshSimulation.telemetry.prompt.length), 0)
      assert.equal(await page.getByLabel('AI 修改要求').inputValue(), instruction)
      assert.deepEqual(readFileSync(file), original)
    }))

    await step('cross-page annotations use one real multi-image admission, per-item tools, inline preview, one save/archive and one undo', () => withScenario('annotations-success', async scenario => {
      const { page, file, original, store, admissions, modelResults, toolCalls } = scenario
      const notes = await createAnnotations(page)
      assert.equal(notes.length, 3)
      assert.deepEqual(notes.map(note => note.number), [1, 2, 3])
      await sendAnnotations(page)
      const confirm = await waitReady(page)
      await waitUntil(() => modelResults[0]?.proposal, 'the batch model did not submit through registered tools')
      assert.equal(admissions.length, 1)
      assert.equal(admissions[0].content.filter(part => part.type === 'image').length, 2)
      assert.deepEqual(toolCalls.map(call => call.name), ['ppt_canvas_context', 'ppt_canvas_apply', 'ppt_canvas_apply'])
      assert.equal(toolCalls[1].error.code, 'validationFailed')
      assert.equal(modelResults[0].inspections.length, 2)
      assert(modelResults[0].inspections.every(image => image.markers.every(marker => marker.coloredPixels > 20)))
      assert.deepEqual(readFileSync(file), original)
      assert.equal(store.historyStatus().canUndo, false)
      const previewBytes = Buffer.from(store.contexts.get(modelResults[0].requestId).proposal.buffer)
      // Browse both pages of the SAME candidate in the real workbench canvas.
      for (const note of [notes[0], notes[2]]) {
        await page.evaluate(id => window.__simulationApp.__forTests.actions.focusAnnotation(id), note.annotationId)
        await page.waitForFunction(slideId => {
          const state = window.__simulationStore.get()
          return state.deck.slides[state.slideIndex].id === slideId
        }, note.slideId)
        const image = page.locator('.dsh-ppt-rendered[src*="requestId="]').last()
        await image.waitFor({ state: 'attached', timeout: 60000 })
        await image.evaluate(image => image.decode())
        const query = new URL(await image.getAttribute('src'), page.url())
        assert.equal(query.searchParams.get('requestId'), modelResults[0].requestId)
        assert.equal(query.searchParams.get('fp'), hash(original))
      }
      if (artifacts) {
        for (const [index, image] of admissions[0].content.filter(part => part.type === 'image').entries()) {
          writeFileSync(join(artifacts, `dsh-annotations-page-${index + 1}.png`), Buffer.from(image.data, 'base64'))
        }
        await page.screenshot({ path: join(artifacts, 'dsh-annotations-inline-review.png'), fullPage: true })
      }
      await confirm.click({ timeout: 60000 })
      await page.waitForFunction(() => {
        const state = window.__simulationStore.get()
        return state.deck.rev === 1 && !state.sending && !state.annotationBatch
      })
      assert.deepEqual(readFileSync(file), previewBytes)
      assert.equal(store.historyStatus().entries.length, 1)
      const archived = await page.evaluate(() => ({ notes: window.__simulationStore.get().annotations, archives: window.__simulationStore.get().annotationArchives }))
      assert.equal(archived.notes.length, 0)
      assert.equal(archived.archives.length, 1)
      assert.deepEqual(archived.archives[0].annotations.map(note => note.annotationId), notes.map(note => note.annotationId))
      assert.equal(archived.archives[0].results.length, 3)
      await undoButton(page).click()
      await page.waitForFunction(() => window.__simulationStore.get().deck.rev === 0)
      assert.deepEqual(readFileSync(file), original, 'one UI undo must restore the entire multi-page original byte for byte')
    }))

    await step('overlapping annotation conflicts reach blocked UI state without partial writes and return every requirement to drafts', () => withScenario('annotations-conflict', async ({ page, file, original, store, modelResults, admissions, busEvents }) => {
      const notes = await createAnnotations(page, true)
      await sendAnnotations(page)
      await page.waitForFunction(() => window.__simulationStore.get().proposal?.status === 'blocked', undefined, { timeout: 60000 })
      await waitUntil(() => modelResults[0]?.proposal, 'the batch conflict was not reported by the real tools')
      assert.equal(admissions.length, 1)
      assert.equal(admissions[0].content.filter(part => part.type === 'image').length, 1)
      assert.equal(store.proposalView(modelResults[0].requestId).deck, null)
      assert(busEvents.some(event => event.type === 'proposal-blocked'))
      assert(!busEvents.some(event => event.type === 'applied'))
      assert.deepEqual(readFileSync(file), original)
      assert.equal(store.historyStatus().canUndo, false)
      await page.evaluate(() => window.__simulationApp.__forTests.actions.discardAnnotations())
      await page.waitForFunction(() => !window.__simulationStore.get().annotationBatch && !window.__simulationStore.get().proposal)
      const drafts = await page.evaluate(() => window.__simulationStore.get().annotations)
      assert.deepEqual(drafts.map(note => [note.annotationId, note.number, note.instruction]), notes.map(note => [note.annotationId, note.number, note.instruction]))
      assert.deepEqual(readFileSync(file), original)
    }))

    await step('host page-image quota rejects the whole cross-page batch while all drafts survive document switching and restoration', () => withScenario('annotations-limit', async ({ page, file, original, admissions, toolCalls }) => {
      const notes = await createAnnotations(page)
      await sendAnnotations(page)
      await page.waitForFunction(() => {
        const state = window.__simulationStore.get()
        return !state.sending && !state.annotationBatch && /最多.*1|图片.*限制|页.*限制/.test(state.error ?? '')
      }, undefined, { timeout: 60000 })
      assert.equal(admissions.length, 0, 'quota failure must happen before session.prompt admits any pages')
      assert.equal(toolCalls.length, 0)
      assert.equal(await page.evaluate(() => window.__dshSimulation.telemetry.prompt.length), 0)
      await page.waitForFunction(() => Object.keys(localStorage).some(key => key.startsWith('dsh_ppt_annotations_v2:') && JSON.parse(localStorage.getItem(key)).annotations?.length === 3))
      const other = join(work, `DSH 仿真恢复隔离 ${++scenarioSequence}.pptx`)
      copyFileSync(join(ROOT, 'tests', 'fixtures', 'demo.pptx'), other)
      await page.evaluate(path => window.__simulationApp.__forTests.actions.openPath(path), other)
      assert.equal(await page.evaluate(() => window.__simulationStore.get().annotations.length), 0)
      await page.evaluate(path => window.__simulationApp.__forTests.actions.openPath(path), file)
      const restored = await page.evaluate(() => window.__simulationStore.get().annotations)
      assert.deepEqual(restored.map(note => [note.annotationId, note.slideId, note.number, note.instruction]), notes.map(note => [note.annotationId, note.slideId, note.number, note.instruction]))
      assert.deepEqual(readFileSync(file), original)
    }))
  }
} catch (error) {
  failed++
  failures.push(error.stack ?? String(error))
  console.error(`FAIL DSH simulation setup: ${error.stack ?? error}`)
} finally {
  await browser?.close()
  for (const [key, value] of Object.entries(originalEnvironment)) {
    if (value === undefined) delete process.env[key]
    else process.env[key] = value
  }
  // Delete only the exact temporary root allocated above, never a caller path.
  assert.equal(dirname(resolve(work)), resolve(originalTemp))
  assert(basename(work).startsWith('dsh-ppt-dsh-simulation-'))
  // Windows may release LibreOffice profile handles just after soffice exits.
  // Retry only this validated test root; never terminate an unrelated process.
  rmSync(work, { recursive: true, force: true, maxRetries: 20, retryDelay: 100 })
}

console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed}${skipped ? ' SKIPPED dependencies' : ''}`)
for (const failure of failures) console.error(failure)
process.exitCode = failed ? 1 : skipped ? 2 : 0
