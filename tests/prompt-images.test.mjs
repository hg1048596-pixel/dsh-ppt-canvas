// Exercise the real plugin boundary against the Session prompt wire contract.
// The app mounting function is substituted so these tests do not depend on a
// generated bundle or fake React hooks; apply(), retain(), prompt(), and release()
// are the production adapter, executed as a classic browser module.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { fileURLToPath } from 'node:url'
import vm from 'node:vm'
import test from 'node:test'

const SOURCE = readFileSync(fileURLToPath(new URL('../client/client.js', import.meta.url)), 'utf8')
const INTAKE_SOURCE = readFileSync(fileURLToPath(new URL('../client/import.js', import.meta.url)), 'utf8').replace(/^export\s*\{[^}]*\}\s*;?\s*$/gm, '')
const PNG = 'iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+jRZkAAAAASUVORK5CYII='
const IMAGE = { mediaType: 'image/png', data: PNG, name: 'PPT-region.png' }

function createAdapter({ prompt, ready, limits, ids = ['session-new'], withSessions = true } = {}) {
  let entry
  let options
  const calls = []
  const retained = []
  const released = []
  const source = SOURCE.replace(/\/\* __DSH_PPT_APP_START__ \*\/[\s\S]*?\/\* __DSH_PPT_APP_END__ \*\//,
    `/* __DSH_PPT_APP_START__ */
    ${INTAKE_SOURCE}
    function createPptApp(options) {
      globalThis.__captureAppOptions(options)
      return { install() { return { store: { set() {} }, openPanel() {} } } }
    }
    /* __DSH_PPT_APP_END__ */`)
  const window = { __ModuleLoader__: { load(spec) { entry = spec.factory(() => ({})) } } }
  const sessions = {
    list: { getSnapshot: () => ({ ids, byId: Object.fromEntries(ids.map(id => [id, { id }])) }) },
    retain(id, config) {
      retained.push({ id, config })
      const session = {
        projections: { faceOf: () => ({ getSnapshot: () => limits }) },
        async prompt(...args) {
          calls.push({ id, args })
          return prompt === undefined ? { ok: true, value: {} } : prompt(id, ...args)
        },
      }
      return {
        ready: ready === undefined ? Promise.resolve({ session }) : Promise.resolve().then(() => ready(id, session)),
        release() { released.push(id) },
      }
    },
  }
  vm.runInNewContext(source, {
    window,
    document: {},
    localStorage: { getItem: () => null, setItem() {} },
    __captureAppOptions(value) { options = value },
    console,
  }, { filename: 'client/client.js' })
  entry.apply({
    get(name) {
      if (name === 'slots') return { inject() {}, register() {} }
      if (name === 'sessions' && withSessions) return sessions
      return undefined
    },
  })
  return { promptTo: options.promptTo, calls, retained, released }
}

const plain = value => JSON.parse(JSON.stringify(value))

test('text-only sends remain compatible with the existing Session wire format', async () => {
  const adapter = createAdapter()
  assert.equal((await adapter.promptTo('把标题改成蓝色', 'session-new')).ok, true)
  assert.deepEqual(plain(adapter.calls[0].args[0]), [{ type: 'text', text: '把标题改成蓝色' }])
  assert.equal(adapter.calls[0].args[1], 'queue')
  assert.match(adapter.calls[0].args[3], /^ppt-/)
  assert.deepEqual(adapter.released, ['session-new'])
})

test('one admission contains the exact instruction and a real base64 image part', async () => {
  const adapter = createAdapter()
  const instruction = '仅修改框内内容；坐标 x=20,y=30,w=160,h=80'
  const result = await adapter.promptTo(instruction, 'session-new', [{ ...IMAGE, ignored: 'not a wire field' }])
  assert.equal(result.ok, true)
  assert.equal(adapter.calls.length, 1)
  assert.deepEqual(plain(adapter.calls[0].args[0]), [
    { type: 'text', text: instruction },
    { type: 'image', ...IMAGE },
  ])
  assert.equal(adapter.calls[0].args[0][1].data, PNG)
  assert.deepEqual(adapter.released, ['session-new'])
})

test('data URLs and malformed base64 are rejected before retaining a session', async () => {
  for (const data of [`data:image/png;base64,${PNG}`, 'a===', 'a b=', 'abc', '']) {
    const adapter = createAdapter()
    const result = await adapter.promptTo('修改', 'session-new', [{ ...IMAGE, data }])
    assert.equal(result.ok, false)
    assert.equal(result.error.code, 'session/attachment-invalid')
    assert.equal(adapter.retained.length, 0)
    assert.equal(adapter.calls.length, 0)
  }
})

test('unsupported image media types are rejected without a text-only fallback', async () => {
  const adapter = createAdapter()
  const result = await adapter.promptTo('修改', 'session-new', [{ ...IMAGE, mediaType: 'image/svg+xml' }])
  assert.equal(result.ok, false)
  assert.equal(result.error.details.reason, 'IMAGE_TYPE_MISMATCH')
  assert.equal(adapter.calls.length, 0)
})

test('oversized images are rejected locally without invoking the host', async () => {
  const adapter = createAdapter()
  const data = 'A'.repeat(Math.ceil((10 * 1024 * 1024 + 3) / 3) * 4)
  const result = await adapter.promptTo('修改', 'session-new', [{ ...IMAGE, data }])
  assert.equal(result.ok, false)
  assert.equal(result.error.details.reason, 'IMAGE_TOO_LARGE')
  assert.equal(adapter.retained.length, 0)
})

test('host image size limits are enforced and retained references are released', async () => {
  const adapter = createAdapter({ limits: { maxImageBytes: 1 } })
  const result = await adapter.promptTo('修改', 'session-new', [IMAGE])
  assert.equal(result.ok, false)
  assert.equal(result.error.details.reason, 'IMAGE_TOO_LARGE')
  assert.equal(adapter.calls.length, 0)
  assert.deepEqual(adapter.released, ['session-new'])
})

test('host image count and media-type limits are respected', async () => {
  for (const [limits, reason] of [
    [{ maxImagesPerMessage: 0 }, 'TOO_MANY_IMAGES'],
    [{ mediaTypes: ['image/jpeg'] }, 'IMAGE_TYPE_MISMATCH'],
  ]) {
    const adapter = createAdapter({ limits })
    const result = await adapter.promptTo('修改', 'session-new', [IMAGE])
    assert.equal(result.error.details.reason, reason)
    assert.equal(adapter.calls.length, 0)
    assert.deepEqual(adapter.released, ['session-new'])
  }
})

test('hosts without image-limit projection still receive supported image parts', async () => {
  const adapter = createAdapter({ ready: (_id, session) => { delete session.projections; return { session } } })
  assert.equal((await adapter.promptTo('修改', 'session-new', [IMAGE])).ok, true)
  assert.deepEqual(plain(adapter.calls[0].args[0][1]), { type: 'image', ...IMAGE })
})

test('visual-model rejection preserves the host reason and is never retried as text', async () => {
  const rejection = { code: 'session/attachment-invalid', message: 'attachment rejected', details: { reason: 'MODEL_DOES_NOT_SUPPORT_IMAGES' } }
  for (const thrown of [false, true]) {
    const adapter = createAdapter({ prompt() {
      if (thrown) throw Object.assign(new Error(rejection.message), rejection)
      return { ok: false, error: rejection }
    } })
    const result = await adapter.promptTo('修改', 'session-new', [IMAGE])
    assert.equal(result.ok, false)
    assert.equal(result.error.code, rejection.code)
    assert.equal(result.error.details.reason, rejection.details.reason)
    assert.match(result.error.message, /不支持图片/)
    assert.equal(adapter.calls.length, 1)
    assert.equal(adapter.calls[0].args[0][1].type, 'image')
    assert.deepEqual(adapter.released, ['session-new'])
  }
})

test('retain-time stale-session healing keeps the exact image and instruction', async () => {
  const adapter = createAdapter({ ready(id, session) {
    if (id === 'session-old') throw new Error('unknown session session-old')
    return { session }
  } })
  const result = await adapter.promptTo('修改框内', 'session-old', [IMAGE])
  assert.equal(result.ok, true)
  assert.deepEqual(adapter.retained.map(item => item.id), ['session-old', 'session-new'])
  assert.equal(adapter.calls.length, 1)
  assert.deepEqual(plain(adapter.calls[0].args[0]), [{ type: 'text', text: '修改框内' }, { type: 'image', ...IMAGE }])
  assert.deepEqual(adapter.released.sort(), ['session-new', 'session-old'])
})

test('structured stale-session refusal heals once and preserves every image', async () => {
  const adapter = createAdapter({ prompt(id) {
    return id === 'session-old'
      ? { ok: false, error: { code: 'session/not-found', message: 'session is gone' } }
      : { ok: true, value: {} }
  } })
  const result = await adapter.promptTo('修改框内', 'session-old', [IMAGE])
  assert.equal(result.ok, true)
  assert.deepEqual(adapter.calls.map(call => call.id), ['session-old', 'session-new'])
  assert.deepEqual(plain(adapter.calls[0].args[0]), plain(adapter.calls[1].args[0]))
  assert.deepEqual(adapter.released.sort(), ['session-new', 'session-old'])
})

test('transport failures return an error, keep attachments, and release the session', async () => {
  const images = [{ ...IMAGE }]
  const adapter = createAdapter({ prompt() { throw new Error('connection lost') } })
  const result = await adapter.promptTo('修改', 'session-new', images)
  assert.equal(result.ok, false)
  assert.match(result.error.message, /connection lost/)
  assert.equal(adapter.calls.length, 1)
  assert.deepEqual(images, [IMAGE])
  assert.deepEqual(adapter.released, ['session-new'])
})

test('missing session services retain the existing disabled-prompt behavior', () => {
  assert.equal(createAdapter({ withSessions: false }).promptTo, null)
})
