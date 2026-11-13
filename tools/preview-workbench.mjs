// The interactive design sample uses the shipping components and real document
// engine, with a disposable demo and an explicitly simulated AI response.
import { createServer } from 'node:http'
import { mkdtempSync, mkdirSync, copyFileSync, readFileSync, rmSync } from 'node:fs'
import { tmpdir } from 'node:os'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { createRequire } from 'node:module'
import { readCss, readAppSource } from './build-client.mjs'

const root = resolve(dirname(fileURLToPath(import.meta.url)), '..')
const require = createRequire(import.meta.url)
const directory = mkdtempSync(join(tmpdir(), 'dsh-ppt-design-'))
for (const [key, subdir] of Object.entries({ DSH_PPT_DATA_ROOT: 'data', DSH_PPT_CACHE_ROOT: 'cache' })) {
  process.env[key] = join(directory, subdir); mkdirSync(process.env[key], { recursive: true })
}
const { DeckStore } = await import('../host/deck-store.js')
const { handleRequest } = await import('../host/api.js')
const store = new DeckStore()
const file = join(directory, '设计样板.pptx')
copyFileSync(join(root, 'tests', 'fixtures', 'demo.pptx'), file)
await store.open(file)
let latestRequest
const scripts = new Map([
  ['/react.js', join(dirname(require.resolve('react/package.json')), 'umd', 'react.development.js')],
  ['/react-dom.js', join(dirname(require.resolve('react-dom/package.json')), 'umd', 'react-dom.development.js')],
])
const server = createServer(async (req, res) => {
  try {
    const path = new URL(req.url, 'http://localhost').pathname
    res.setHeader('cache-control', 'no-store')
    if (path.startsWith('/dsh-ppt/')) {
      if (path.endsWith('/context') && req.method === 'POST') {
        const parts = []; req.on('data', chunk => parts.push(chunk)); req.on('end', () => { try { latestRequest = JSON.parse(Buffer.concat(parts).toString()).requestId } catch {} })
      }
      await handleRequest(req, res, store, { emit() {} }, { warn() {}, info() {} }); return
    }
    if (path === '/sample/deck') { res.setHeader('content-type', 'application/json'); res.end(JSON.stringify(store.view())); return }
    if (path === '/sample/propose' && req.method === 'POST') {
      const context = store.getContext(latestRequest).context
      const used = new Set()
      const ops = [], annotationResults = []
      for (const note of context.annotations) {
        const targets = note.selectedIds.filter(id => !used.has(id))
        for (const id of targets) { used.add(id); ops.push({ op: 'move', id, dx: 12, dy: 0, annotationId: note.annotationId }) }
        annotationResults.push({ annotationId: note.annotationId, status: targets.length ? 'changed' : 'unchanged', reason: targets.length ? '演示响应：目标向右移动 12px，供检查交互' : '演示响应：本项没有独立可编辑对象' })
      }
      await store.apply({ summary: '设计样板的模拟修改', ops, annotationResults }, { requestId: latestRequest, source: 'ai' })
      res.setHeader('content-type', 'application/json'); res.end('{"ok":true}'); return
    }
    if (scripts.has(path)) { res.setHeader('content-type', 'text/javascript'); res.end(readFileSync(scripts.get(path))); return }
    if (path === '/app.js') { res.setHeader('content-type', 'text/javascript'); res.end(readAppSource().combined); return }
    if (path === '/style.css') { res.setHeader('content-type', 'text/css'); res.end(readCss() + '\nhtml,body,#root{width:100%;height:100%;margin:0}#root>.dsh-ppt-panel{position:relative;inset:0;width:100%;height:100%;border:0;border-radius:0}'); return }
    res.setHeader('content-type', 'text/html; charset=utf-8')
    res.end(`<!doctype html><html><head><meta charset="utf-8"><title>PPT 创作工作台 · 交互样板</title><link rel="stylesheet" href="/style.css"></head><body><div id="root"></div><script src="/react.js"></script><script src="/react-dom.js"></script><script src="/app.js"></script><script>
      (async()=>{const deck=await fetch('/sample/deck').then(r=>r.json());const app=createPptApp({React,window,document,apiBase:'/dsh-ppt/api',standaloneBase:'/dsh-ppt/api',storageKey:'dsh-ppt-design-sample',interval:()=>()=>{},promptTo:async()=>{const r=await fetch('/sample/propose',{method:'POST'});return r.ok?{ok:true}:{ok:false,error:{message:'模拟方案失败，请调整目标后重试'}}}});const store=app.createStore({...app.initialState(),open:true,deck,sessionId:'design-simulation',rightTab:'annotations'});ReactDOM.createRoot(document.getElementById('root')).render(React.createElement(app.Panel,{store,sessionIds:['design-simulation']}));})();
    </script></body></html>`)
  } catch (error) { res.writeHead(500, { 'content-type': 'application/json' }); res.end(JSON.stringify({ error: error.message })) }
})
await new Promise(resolve => server.listen(0, '127.0.0.1', resolve))
const url = `http://127.0.0.1:${server.address().port}`
console.log(`交互设计样板：${url}\n使用临时演示文稿；AI 为固定仿真响应（目标右移 12px），不会调用模型。Ctrl+C 关闭。`)
async function close() {
  server.closeAllConnections?.(); await new Promise(resolve => server.close(resolve)); store.close()
  rmSync(directory, { recursive: true, force: true })
}
if (process.argv.includes('--check')) { const response = await fetch(url); if (!response.ok) process.exitCode = 1; await close() }
else { process.once('SIGINT', () => { void close() }); process.once('SIGTERM', () => { void close() }) }
