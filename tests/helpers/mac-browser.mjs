// macOS frontend simulation on the current machine's Chromium. This harness
// does not emulate macOS filesystems, native dialogs, Safari, or Electron.
import assert from 'node:assert/strict'
import { createServer } from 'node:http'
import { copyFileSync, existsSync, mkdirSync, mkdtempSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { createRequire } from 'node:module'
import { fileURLToPath } from 'node:url'

const ROOT = resolve(dirname(fileURLToPath(import.meta.url)), '../..')
const require = createRequire(import.meta.url)

function executable() {
  const candidates = [process.env.DSH_PPT_BROWSER_EXECUTABLE, process.env.CHROMIUM_PATH]
  if (process.platform === 'win32') {
    for (const dir of [process.env.ProgramFiles, process.env['ProgramFiles(x86)'], process.env.LOCALAPPDATA]) {
      if (!dir) continue
      candidates.push(join(dir, 'Google', 'Chrome', 'Application', 'chrome.exe'))
      candidates.push(join(dir, 'Microsoft', 'Edge', 'Application', 'msedge.exe'))
    }
  } else if (process.platform === 'darwin') {
    candidates.push('/Applications/Google Chrome.app/Contents/MacOS/Google Chrome')
  } else {
    candidates.push('/usr/bin/chromium', '/usr/bin/chromium-browser', '/usr/bin/google-chrome')
  }
  return candidates.find(path => typeof path === 'string' && existsSync(path))
}

export async function createMacHarness() {
  const work = mkdtempSync(join(tmpdir(), 'dsh-ppt-mac-interaction-'))
  const prior = {}
  for (const [key, value] of Object.entries({
    HOME: join(work, 'home'), USERPROFILE: join(work, 'home'),
    TEMP: join(work, 'tmp'), TMP: join(work, 'tmp'), TMPDIR: join(work, 'tmp'),
    DSH_HOME: join(work, 'home', '.dsh'), DSH_PPT_DATA_ROOT: join(work, 'data'),
    DSH_PPT_CACHE_ROOT: join(work, 'cache'),
  })) {
    prior[key] = process.env[key]
    process.env[key] = value
    mkdirSync(value, { recursive: true })
  }

  let browser
  let server
  let current
  let number = 0
  const inFlight = new Set()
  const close = async () => {
    if (browser) await browser.close()
    await Promise.allSettled([...inFlight])
    if (server) {
      server.closeAllConnections?.()
      await new Promise(resolve => server.close(resolve))
    }
    for (const [key, value] of Object.entries(prior)) {
      if (value === undefined) delete process.env[key]
      else process.env[key] = value
    }
    try { rmSync(work, { recursive: true, force: true }) } catch { /* Windows process cleanup may finish later. */ }
  }

  try {
    const { chromium } = await import('playwright-core')
    const { DeckStore } = await import('../../host/deck-store.js')
    const { handleRequest } = await import('../../host/api.js')
    const { readCss, readAppSource } = await import('../../tools/build-client.mjs')
    const quiet = { info() {}, warn() {}, debug() {}, error() {} }
    const bus = { emit() {}, subscribe() { return () => {} } }
    const scripts = new Map([
      ['/react.js', join(dirname(require.resolve('react/package.json')), 'umd', 'react.development.js')],
      ['/react-dom.js', join(dirname(require.resolve('react-dom/package.json')), 'umd', 'react-dom.development.js')],
      ['/app.js', join(ROOT, 'client', 'app.js')],
    ])
    const boot = `
      (async () => {
        const deck = await fetch('/test/deck').then(response => response.json());
        window.__prompts = [];
        window.__inputEvents = [];
        for (const type of ['pointerdown','keydown','wheel']) document.addEventListener(type, event => {
          window.__inputEvents.push({type, key:event.key, metaKey:event.metaKey, ctrlKey:event.ctrlKey, shiftKey:event.shiftKey, isComposing:event.isComposing});
        }, true);
        window.__app = createPptApp({React, document, window,
          apiBase:'/dsh-ppt/api', standaloneBase:'/dsh-ppt/api',
          interval:() => () => {},
          promptTo:async (...args) => { window.__prompts.push(args); return {ok:false,error:{code:'test-recorder',message:'No model is called by this test'}}; },
        });
        const settings = window.__harnessSettings ?? {};
        window.__store = window.__app.createStore({...window.__app.initialState(),
          deck:settings.empty ? null : deck, open:settings.startOpen !== false, renderMode:'dom', sessionId:'mac-simulation', connectedSession:true});
        const root = ReactDOM.createRoot(document.getElementById('root'));
        root.render(React.createElement(settings.floating ? window.__app.FloatingPanel : window.__app.Panel,
          {store:window.__store,sessionIds:['mac-simulation'],openPanel:()=>window.__store.set({open:true}),
           geometry:settings.savedGeometry && {load:()=>settings.savedGeometry,save:()=>{},initial:{width:1180,height:760}}}));
        window.__ready = true;
      })().catch(error => { window.__bootError = error.stack; throw error; });
    `
    server = createServer(async (req, res) => {
      try {
        const url = new URL(req.url, 'http://127.0.0.1')
        res.setHeader('cache-control', 'no-store')
        if (url.pathname.startsWith('/dsh-ppt/')) {
          const item = { method: req.method, path: url.pathname, body: undefined }
          current.requests.push(item)
          if (req.method === 'POST') {
            const chunks = []
            req.on('data', chunk => chunks.push(chunk))
            req.on('end', () => {
              try { item.body = JSON.parse(Buffer.concat(chunks).toString('utf8')) } catch { /* the real API validates JSON */ }
            })
          }
          const operation = handleRequest(req, res, current.store, bus, quiet)
          inFlight.add(operation)
          try { await operation } finally { inFlight.delete(operation) }
          return
        }
        if (url.pathname === '/test/deck') {
          res.setHeader('content-type', 'application/json')
          res.end(JSON.stringify(current.store.view()))
          return
        }
        if (scripts.has(url.pathname)) {
          res.setHeader('content-type', 'text/javascript; charset=utf-8')
          res.end(url.pathname === '/app.js' ? readAppSource().combined : readFileSync(scripts.get(url.pathname), 'utf8'))
          return
        }
        if (url.pathname === '/boot.js') {
          res.setHeader('content-type', 'text/javascript; charset=utf-8')
          res.end(boot)
          return
        }
        if (url.pathname === '/style.css') {
          res.setHeader('content-type', 'text/css; charset=utf-8')
          res.end(`${readCss()}\nhtml,body,#root{width:100%;height:100%;margin:0} #root>.dsh-ppt-panel{position:relative;right:auto;bottom:auto;width:100%;height:100%}`)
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
    const browserHome = process.env.DSH_PPT_BROWSER_HOME ?? prior.USERPROFILE ?? prior.HOME
    const env = process.platform === 'win32' && browserHome
      ? { ...process.env, USERPROFILE: browserHome, HOME: browserHome } : process.env
    const executablePath = executable()
    browser = await chromium.launch({ headless: true, env, ...(executablePath ? { executablePath } : {}) })
    const major = browser.version().split('.')[0]

    return {
      version: browser.version(),
      async withPage(body, settings = {}) {
        number += 1
        const folder = join(work, `case-${number}`)
        mkdirSync(folder)
        const filePath = join(folder, settings.fileName ?? 'macOS 中文 fixture.pptx')
        copyFileSync(join(ROOT, 'tests', 'fixtures', settings.benchmark ? 'benchmark-100x50.pptx' : 'demo.pptx'), filePath)
        current = { store: new DeckStore(), filePath, originalBytes: readFileSync(filePath), requests: [] }
        await current.store.open(filePath)
        const fixture = current
        const context = await browser.newContext({
          viewport: settings.viewport ?? { width: 2560, height: 1600 }, deviceScaleFactor: settings.deviceScaleFactor ?? 2,
          colorScheme: settings.colorScheme ?? 'light',
          userAgent: `Mozilla/5.0 (${settings.platform === 'Win32' ? 'Windows NT 10.0; Win64; x64' : 'Macintosh; Intel Mac OS X 14_0'}) AppleWebKit/537.36 (KHTML, like Gecko) Chrome/${major}.0.0.0 Safari/537.36`,
        })
        await context.addInitScript(platform => {
          Object.defineProperty(Navigator.prototype, 'platform', { configurable: true, get: () => platform })
        }, settings.platform ?? 'MacIntel')
        await context.addInitScript(settings => { window.__harnessSettings = settings }, { floating: settings.floating === true, startOpen: settings.startOpen !== false, empty: settings.empty === true, savedGeometry: settings.savedGeometry })
        const page = await context.newPage()
        const errors = []
        page.on('pageerror', error => errors.push(error.message))
        try {
          await page.goto(base)
          await page.waitForFunction(() => window.__ready || window.__bootError)
          assert.equal(await page.evaluate(() => window.__bootError), undefined)
          if (settings.startOpen === false) await page.locator('.dsh-ppt-launcher').waitFor()
          else {
            if (!settings.empty) await page.locator('.dsh-ppt-canvas').waitFor()
            await page.waitForFunction(() => Boolean(window.__app.__forTests.actions))
          }
          await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))
          await body(page, fixture)
          assert.deepEqual(errors, [], 'real React must not throw browser errors')
        } finally {
          await context.close()
          fixture.store.close()
        }
      },
      close,
    }
  } catch (error) {
    await close()
    throw error
  }
}

export async function settleReact(page) {
  await page.evaluate(() => new Promise(resolve => requestAnimationFrame(() => requestAnimationFrame(resolve))))
}
