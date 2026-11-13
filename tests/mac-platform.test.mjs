// Host-platform simulation: real ESM modules, controlled POSIX filesystem/process boundaries.
// This suite runs on the current host and does not execute macOS or LibreOffice.
import assert from 'node:assert/strict'
import { readFileSync } from 'node:fs'
import { createHash } from 'node:crypto'
import { EventEmitter } from 'node:events'
import { dirname, join, posix, win32 } from 'node:path'
import { fileURLToPath, pathToFileURL } from 'node:url'
import * as vm from 'node:vm'
import * as crypto from 'node:crypto'
import * as zlib from 'node:zlib'
import * as url from 'node:url'
import { loadPackage } from '../host/pptx-read.js'
import { readZip } from '../host/zip.js'

assert.equal(typeof vm.SourceTextModule, 'function', 'Run this simulation with node --experimental-vm-modules tests/mac-platform.test.mjs')

const ROOT = join(dirname(fileURLToPath(import.meta.url)), '..')
const fixture = readFileSync(join(ROOT, 'tests', 'fixtures', 'demo.pptx'))
const pkg = loadPackage(fixture)
const PNG = Buffer.from('iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mNk+A8AAQUBAScY42YAAAAASUVORK5CYII=', 'base64')
let passed = 0
let failed = 0

async function check(name, run) {
  try { await run(); passed++; console.log(`PASS ${name}`) }
  catch (error) { failed++; console.error(`FAIL ${name}: ${error.stack}`) }
}

function platformHarness(platform, options = {}) {
  const paths = platform === 'win32' ? win32 : posix
  const temporary = options.temporary ?? (platform === 'win32'
    ? 'C:\\Users\\测试 用户\\AppData\\Local\\Temp\\场景 #100%'
    : '/private/var/folders/测试 用户/场景 #100%')
  const executable = options.executable ?? (platform === 'win32'
    ? 'C:\\Program Files\\LibreOffice\\program\\soffice.exe'
    : platform === 'darwin' ? '/Applications/LibreOffice.app/Contents/MacOS/soffice' : '/usr/bin/soffice')
  const processShim = { platform, env: { ...options.env } }
  const files = new Map()
  const directories = new Set()
  const probes = []
  const launches = []
  const key = value => platform === 'win32' ? paths.normalize(value).toLowerCase() : paths.normalize(value)
  const storeFile = (name, bytes) => files.set(key(name), { path: name, bytes: Buffer.from(bytes) })
  if (!options.missing) storeFile(executable, Buffer.alloc(0))
  const fs = {
    existsSync(name) {
      probes.push(name)
      if (options.denied?.includes(name)) throw new Error('simulated permission denied')
      return files.has(key(name)) || directories.has(key(name))
    },
    mkdirSync(name) { directories.add(key(name)) },
    readFileSync(name) {
      const value = files.get(key(name))
      if (!value) throw new Error(`virtual file missing: ${name}`)
      return Buffer.from(value.bytes)
    },
    writeFileSync: storeFile,
    renameSync(from, to) {
      const value = fs.readFileSync(from)
      storeFile(to, value)
      files.delete(key(from))
    },
    rmSync(name, opts = {}) {
      files.delete(key(name))
      directories.delete(key(name))
      if (opts.recursive) {
        for (const candidate of files.keys()) if (candidate.startsWith(`${key(name)}${paths.sep}`)) files.delete(candidate)
        for (const candidate of directories) if (candidate.startsWith(`${key(name)}${paths.sep}`)) directories.delete(candidate)
      }
    },
    statSync(name) {
      if (files.has(key(name))) return { size: files.get(key(name)).bytes.length, mtimeMs: 1000, isDirectory: () => false, isFile: () => true }
      if (directories.has(key(name))) return { size: 0, mtimeMs: 1000, isDirectory: () => true, isFile: () => false }
      throw new Error(`virtual stat missing: ${name}`)
    },
    readdirSync(name, opts = {}) {
      const result = []
      for (const value of files.values()) {
        if (key(paths.dirname(value.path)) !== key(name)) continue
        const base = paths.basename(value.path)
        result.push(opts.withFileTypes ? { name: base, isFile: () => true, isDirectory: () => false } : base)
      }
      return result
    },
  }
  const spawn = (file, args, settings) => {
    const child = new EventEmitter()
    child.kill = () => {}
    const staged = args.at(-1)
    const output = args[args.indexOf('--outdir') + 1]
    launches.push({ file, args, settings, staged, output, stagedBytes: fs.readFileSync(staged) })
    storeFile(paths.join(output, `${paths.basename(staged, '.pptx')}.png`), PNG)
    queueMicrotask(() => child.emit('exit', 0))
    return child
  }
  const context = vm.createContext({ process: processShim, Buffer, console, setTimeout, clearTimeout, queueMicrotask })
  const modules = new Map()
  const supplied = {
    'node:fs': fs,
    'node:path': paths,
    'node:os': { tmpdir: () => temporary, homedir: () => platform === 'win32' ? 'C:\\Users\\测试 用户' : '/Users/测试 用户' },
    'node:child_process': { spawn },
    'node:crypto': crypto,
    'node:zlib': zlib,
    // Use Node's standard converter with the simulated OS's path rules.
    'node:url': { ...url, pathToFileURL: name => pathToFileURL(name, { windows: platform === 'win32' }) },
  }

  async function moduleFor(specifier, parent) {
    const identifier = specifier.startsWith('node:') ? specifier : (parent ? join(dirname(parent.identifier), specifier) : join(ROOT, 'host', specifier))
    if (modules.has(identifier)) return modules.get(identifier)
    if (specifier.startsWith('node:')) {
      const values = supplied[specifier]
      assert(values, `unexpected host dependency ${specifier}`)
      const module = new vm.SyntheticModule(Object.keys(values), function () {
        for (const [name, value] of Object.entries(values)) this.setExport(name, value)
      }, { context, identifier })
      modules.set(identifier, module)
      return module
    }
    const module = new vm.SourceTextModule(readFileSync(identifier, 'utf8'), {
      context, identifier,
      importModuleDynamically: async (name, referencing) => {
        const imported = await moduleFor(name, referencing)
        if (imported.status === 'unlinked') await imported.link(moduleFor)
        if (imported.status === 'linked') await imported.evaluate()
        return imported
      },
    })
    modules.set(identifier, module)
    await module.link(moduleFor)
    return module
  }

  return {
    platform, paths, temporary, executable, files, probes, launches, processShim,
    async load(name) {
      const module = await moduleFor(name)
      if (module.status === 'linked') await module.evaluate()
      return module.namespace
    },
    renderOptions: {
      file: platform === 'win32' ? 'C:\\Users\\测试 用户\\报告 #100%.pptx' : '/Users/测试 用户/报告 #100%.pptx',
      entries: pkg.entries, rawOf: pkg.rawOf, slideParts: pkg.slideParts, page: 1, width: 1600,
    },
  }
}

await check('Mac simulation: discovers the actual LibreOffice application executable', async () => {
  const harness = platformHarness('darwin')
  const render = await harness.load('render.js')
  assert.equal(render.findSoffice(), '/Applications/LibreOffice.app/Contents/MacOS/soffice')
  assert(harness.probes.includes('/Applications/LibreOffice.app/Contents/MacOS/soffice'))
})

await check('Mac simulation: missing LibreOffice reports rendererMissing without launching a process', async () => {
  const harness = platformHarness('darwin', { missing: true })
  const render = await harness.load('render.js')
  assert.equal(render.findSoffice(), null)
  await assert.rejects(render.renderSlidePng(harness.renderOptions), error => error.code === 'rendererMissing')
  assert.equal(harness.launches.length, 0)
})

await check('Mac simulation: explicit renderer hide switch remains effective', async () => {
  const harness = platformHarness('darwin', { env: { DSH_PPT_HIDE_LIBREOFFICE: '1' } })
  const render = await harness.load('render.js')
  assert.equal(render.findSoffice(), null)
  assert.equal(harness.probes.length, 0)
})

await check('Mac simulation: inaccessible candidates do not prevent application-path discovery', async () => {
  const harness = platformHarness('darwin', { denied: ['/usr/bin/soffice', '/usr/bin/libreoffice'] })
  const render = await harness.load('render.js')
  assert.equal(render.findSoffice(), harness.executable)
})

for (const platform of ['darwin', 'win32', 'linux']) {
  await check(`${platform} simulation: full renderer passes a correctly escaped profile file URL`, async () => {
    const harness = platformHarness(platform)
    const render = await harness.load('render.js')
    const result = await render.renderSlidePng(harness.renderOptions)
    assert.deepEqual(result.buffer, PNG)
    assert.equal(harness.launches.length, 1)
    const argument = harness.launches[0].args.find(value => value.startsWith('-env:UserInstallation='))
    const actual = argument.slice('-env:UserInstallation='.length)
    const profile = harness.paths.join(harness.temporary, 'dsh-ppt-canvas', 'render', 'profile')
    const expected = pathToFileURL(profile, { windows: platform === 'win32' }).href
    assert.equal(actual, expected)
    assert.equal(new URL(actual).hash, '')
    assert(actual.includes('%20') && actual.includes('%23') && actual.includes('%25'))
    assert(!actual.startsWith('file:////'))
  })
}

await check('Mac simulation: Chinese and spaced paths remain separate argv items and staged OOXML stays valid', async () => {
  const harness = platformHarness('darwin')
  const render = await harness.load('render.js')
  await render.renderSlidePng(harness.renderOptions)
  const launch = harness.launches[0]
  assert.equal(launch.file, harness.executable)
  assert(launch.output.startsWith(harness.temporary))
  assert(launch.staged.startsWith(harness.temporary))
  assert.equal(launch.args.at(-1), launch.staged)
  assert.equal(launch.settings.shell, undefined)
  const staged = readZip(launch.stagedBytes)
  assert.deepEqual(Buffer.from(staged.get('ppt/slides/slide1.xml')), Buffer.from(pkg.entries.get('ppt/slides/slide1.xml')))
  assert.deepEqual(Buffer.from(staged.get('ppt/theme/theme1.xml')), Buffer.from(pkg.entries.get('ppt/theme/theme1.xml')))
  assert(!harness.files.has(launch.staged), 'temporary pptx must be removed after rendering')
  assert.equal([...harness.files.values()].filter(file => file.path.endsWith('.pptx')).length, 0)
})

await check('Mac simulation: a repeated render uses cache and does not relaunch the virtual application', async () => {
  const harness = platformHarness('darwin')
  const render = await harness.load('render.js')
  assert.equal((await render.renderSlidePng(harness.renderOptions)).cached, false)
  assert.equal((await render.renderSlidePng(harness.renderOptions)).cached, true)
  assert.equal(harness.launches.length, 1)
})

await check('Windows simulation: normal drive-profile URL preserves conventional serialization', async () => {
  const harness = platformHarness('win32', { temporary: 'C:\\Temp' })
  const render = await harness.load('render.js')
  await render.renderSlidePng(harness.renderOptions)
  assert(harness.launches[0].args.includes('-env:UserInstallation=file:///C:/Temp/dsh-ppt-canvas/render/profile'))
})

for (const platform of ['darwin', 'linux']) {
  await check(`${platform} simulation: real document identity preserves case and literal POSIX backslashes`, async () => {
    const harness = platformHarness(platform)
    const region = await harness.load('region-context.js')
    assert.equal(region.sameDocumentPath('/Users/测试 用户/报告 Deck.pptx', '/Users/测试 用户/报告 Deck.pptx'), true)
    assert.equal(region.sameDocumentPath('/Users/测试 用户/报告 deck.pptx', '/Users/测试 用户/报告 Deck.pptx'), false)
    assert.equal(region.sameDocumentPath('/Users/测试 用户/项目/../报告 Deck.pptx', '/Users/测试 用户/报告 Deck.pptx'), true)
    assert.equal(region.sameDocumentPath('/Users/测试 用户/a\\b.pptx', '/Users/测试 用户/a/b.pptx'), false)
  })

  await check(`${platform} simulation: differently cased documents receive distinct media and snapshot keys`, async () => {
    const harness = platformHarness(platform)
    const reader = await harness.load('pptx-read.js')
    const history = await harness.load('history.js')
    const upper = '/Users/测试 用户/报告 Deck.pptx'
    const lower = '/Users/测试 用户/报告 deck.pptx'
    assert.notEqual(reader.deckKeyOf(upper), reader.deckKeyOf(lower))
    assert.notEqual(history.snapshotDir(upper), history.snapshotDir(lower))
    const upperDeck = reader.readDeck(fixture, upper)
    const lowerDeck = reader.readDeck(fixture, lower)
    assert.notEqual(upperDeck.media.image1.url, lowerDeck.media.image1.url)
    assert.notEqual(reader.deckKeyOf('/Users/测试 用户/a\\b.pptx'), reader.deckKeyOf('/Users/测试 用户/a/b.pptx'))
  })

  await check(`${platform} simulation: history lookup, snapshots and forget cannot cross case-distinct files`, async () => {
    const harness = platformHarness(platform)
    const { createHistory } = await harness.load('history.js')
    const history = createHistory()
    const upper = '/Users/测试 用户/报告 Deck.pptx'
    const lower = '/Users/测试 用户/报告 deck.pptx'
    history.reset(upper)
    history.reset(lower)
    history.push({ filePath: upper, rev: 1, before: Buffer.alloc(30, 65), after: Buffer.alloc(30, 66), summary: 'upper' })
    history.push({ filePath: lower, rev: 2, before: Buffer.alloc(30, 67), after: Buffer.alloc(30, 68), summary: 'lower' })
    assert.equal(history.size(), 2)
    assert.equal(history.status(upper).rev, 1)
    assert.equal(history.status(lower).rev, 2)
    assert.deepEqual(history.undo(upper).buffer, Buffer.alloc(30, 65))
    assert.deepEqual(history.undo(lower).buffer, Buffer.alloc(30, 67))
    history.forget(upper)
    assert.equal(history.size(), 1)
    assert.equal(history.status(lower).rev, 2)
    assert.deepEqual(history.undo(lower).buffer, Buffer.alloc(30, 67))
  })
}

await check('Mac simulation: canonical region context accepts Chinese paths but rejects case-distinct documents', async () => {
  const harness = platformHarness('darwin')
  const reader = await harness.load('pptx-read.js')
  const region = await harness.load('region-context.js')
  const filePath = '/Users/测试 用户/Documents/报告 Deck.pptx'
  const deck = reader.readDeck(fixture, filePath)
  const fingerprint = createHash('sha256').update(fixture).digest('hex')
  const open = { filePath, deck, rev: 0, fingerprint }
  const payload = {
    selectionMode: 'region', deckFile: filePath, deckRev: 0, deckFingerprint: fingerprint, slideIndex: 0,
    region: { x: 60, y: 180, w: 300, h: 100 },
    screenshot: { mime: 'image/png', width: 1600, height: 900, region: { x: 75, y: 225, w: 375, h: 125 }, renderedBy: 'libreoffice' },
  }
  assert.deepEqual(Array.from(region.canonicalRegionContext(payload, open).selectedIds), ['s1:4'])
  assert.throws(() => region.canonicalRegionContext({ ...payload, deckFile: filePath.replace('Deck', 'deck') }, open), error => error.code === 'badRequest')
})

await check('Windows simulation: case-insensitive identity and pre-existing SHA1 snapshot keys remain compatible', async () => {
  const harness = platformHarness('win32')
  const reader = await harness.load('pptx-read.js')
  const { createHistory, snapshotDir } = await harness.load('history.js')
  const region = await harness.load('region-context.js')
  const upper = 'C:\\Users\\测试 用户\\Documents\\Deck.pptx'
  const lower = 'c:\\users\\测试 用户\\documents\\deck.pptx'
  const previousKey = createHash('sha1').update('c:/users/测试 用户/documents/deck.pptx').digest('hex').slice(0, 12)
  assert.equal(reader.deckKeyOf(upper), previousKey)
  assert.equal(reader.deckKeyOf(lower), previousKey)
  assert(snapshotDir(upper).endsWith(previousKey))
  assert.equal(region.sameDocumentPath(lower, upper), true)
  const history = createHistory()
  history.reset(upper, 7)
  assert.equal(history.status(lower).rev, 7)
  assert.equal(history.size(), 1)
  history.forget(lower)
  assert.equal(history.size(), 0)
})

console.log(`TOTAL ${passed + failed} PASSED ${passed} FAILED ${failed} — simulated platforms only; no macOS executable was run`)
process.exitCode = failed ? 1 : 0
