// dsh-ppt-canvas — Host 侧文档存储
//
// 单一权威：磁盘上的 .pptx 是唯一事实。本模块把所有读写都收敛到一处，
// 保证「选择状态 / AI 结果 / PPT 文档」三方同步时以 Host 的 rev 为准。

import { existsSync, readFileSync, statSync } from 'node:fs'
import { createHash } from 'node:crypto'
import { readFile } from 'node:fs/promises'
import { resolve, basename } from 'node:path'
import { loadPackage, readDeck } from './pptx-read.js'
import { applyPatch } from './pptx-write.js'
import { createHistory, deckKeyOf } from './history.js'
import { ensureDemoDeck } from './demo.js'
import { canonicalRegionContext, sameDocumentPath } from './region-context.js'
import { canonicalAnnotationsContext } from './annotations-context.js'
import { prepareAnnotationsPatch } from './annotations-patch.js'
import { prepareImportedCopy, readImportInfo, discardCreatedImport } from './import-copy.js'

/** 业务错误：带稳定 code，HTTP 层与工具层直接转发。 */
export class DeckError extends Error {
  constructor(code, message, details) {
    super(message)
    this.name = 'DeckError'
    this.code = code
    if (details !== undefined) this.details = details
  }
}

const CONTEXT_TTL_MS = 30 * 60 * 1000
const MAX_CONTEXTS = 64

/** 一个已打开文档的运行时状态。 */
class OpenDeck {
  constructor(filePath, buffer, deck, history) {
    this.filePath = filePath
    this.deckKey = deckKeyOf(filePath)
    this.buffer = buffer
    this.deck = deck
    this.history = history
    this.mtimeMs = safeMtime(filePath)
    this.importInfo = readImportInfo(filePath)
  }

  /** Host 侧权威 rev，来自 history（撤销/重做后也保持一致）。 */
  get rev() {
    return this.history.status(this.filePath).rev
  }

  get fingerprint() {
    if (this.fingerprintBuffer !== this.buffer) {
      this.fingerprintBuffer = this.buffer
      this.fingerprintValue = createHash('sha256').update(this.buffer).digest('hex')
    }
    return this.fingerprintValue
  }
}

function safeMtime(filePath) {
  try { return statSync(filePath).mtimeMs } catch { return 0 }
}

/**
 * 打开文档的中央存储：解析、缓存、补丁、撤销/重做、AI 上下文暂存。
 * 一个 Host 进程一份实例；按绝对路径为键。
 */
export class DeckStore {
  constructor() {
    /** @type {Map<string, OpenDeck>} */
    this.decks = new Map()
    this.history = createHistory()
    this.current = null
    /** @type {Map<string, {payload: object, createdAt: number, consumed: boolean}>} */
    this.contexts = new Map()
    /**
     * 写操作串行化队列。
     *
     * 为什么必须串行：apply 的流程是「读 open.buffer → 计算 → await 写盘 → 更新 open」。
     * 两个 apply 并发时都会基于**同一份旧 buffer** 计算，后写的那次会把先写的改动
     * 整体覆盖（lost update），而且历史里会出现两条相同 rev 的记录。
     * 触发场景：AI 工具调用与客户端提交撞在一起、或两个面板同时编辑。
     */
    this.mutationTail = Promise.resolve()
    /** 可选 logger（由 host/index.js 注入）；测试里通常为 null。 */
    this.logger = null
  }

  /**
   * 已打开文档的 LRU 上限。
   *
   * 每份 OpenDeck 都握着完整 buffer + 解析后的 deck（最大 80MB），
   * 而 `this.decks` 以前只增不减 —— 连续打开多个大文件就能把宿主内存吃满。
   * 保留 current + 少量最近项足够（切换回同一文件可命中缓存）。
   */
  get maxOpenDecks() {
    return 4
  }

  /** 淘汰超出上限的非当前文档（Map 的插入顺序即「最近使用」顺序）。 */
  pruneDecks() {
    if (this.decks.size <= this.maxOpenDecks) return
    for (const [filePath, open] of this.decks) {
      if (this.decks.size <= this.maxOpenDecks) break
      if (open === this.current) continue
      this.invalidateOldContexts(open, true)
      this.decks.delete(filePath)
    }
  }

  /**
   * 取（并缓存）当前文档解析后的包。
   *
   * 之前 media / render 每个请求都 `loadPackage(open.buffer)` —— 8.9MB 的文稿
   * 实测每次约 10ms、解压 9.3MB；一页放 5 张图就是 5 次全包解压。
   * 这里按 **buffer 身份**缓存：写入会替换 open.buffer，缓存自然失效。
   *
   * @param {object} open
   * @returns {ReturnType<typeof loadPackage>}
   */
  packageOf(open) {
    const target = open ?? this.requireCurrent()
    if (target.pkg !== undefined && target.pkgBuffer === target.buffer) return target.pkg
    const pkg = loadPackage(new Uint8Array(target.buffer))
    target.pkg = pkg
    target.pkgBuffer = target.buffer
    return pkg
  }

  /** A screenshot and its patch must refer to the exact opened bytes, including undo branches. */
  assertContextCurrent(entry, { disk = false } = {}) {
    const details = { requestedRev: entry.payload.deckRev, currentRev: this.current?.rev ?? null }
    if (entry.open !== this.current || entry.buffer !== this.current?.buffer) {
      throw new DeckError('staleRev', '文档或版本已经改变，请重新框选并发送。', details)
    }
    if (entry.payload.deckRev !== this.current.rev) {
      throw new DeckError('staleRev', '文档版本已经改变，请重新框选并发送。', details)
    }
    if (disk) this.assertExactOnDisk(entry.open, entry.buffer)
  }

  assertExactOnDisk(open, expected = open.buffer) {
    try {
      if (readFileSync(open.filePath).equals(expected)) return
    } catch { /* A missing or unreadable file is also a conflict. */ }
    throw new DeckError('staleFile', '文件已被其他程序修改或无法读取，请重新载入后再试。')
  }

  contextEntry(requestId, { allowExpired = false } = {}) {
    const entry = this.contexts.get(requestId)
    if (entry === undefined) throw new DeckError('notFound', `no canvas context for requestId ${requestId}`)
    if (Date.now() - entry.createdAt > CONTEXT_TTL_MS && !['applied', 'discarded'].includes(entry.proposal?.status)) {
      entry.proposal = { status: 'stale' }
      entry.buffer = null
      if (!allowExpired) throw new DeckError('staleRev', '框选请求已经过期，请重新发送。')
    }
    return entry
  }

  /** Model tools cannot bypass a live region review through an older unreviewed context. */
  hasPendingRegion(open = this.current) {
    if (!open) return false
    return [...this.contexts.values()].some(entry => ['region', 'annotations'].includes(entry.payload.selectionMode)
      && entry.payload.requiresApproval === true && entry.open === open && entry.buffer === open.buffer
      && Date.now() - entry.createdAt <= CONTEXT_TTL_MS
      && (entry.proposal === undefined || ['waiting', 'ready', 'blocked'].includes(entry.proposal.status)))
  }

  proposalView(requestId) {
    const entry = this.contextEntry(requestId, { allowExpired: true })
    if (entry.payload.requiresApproval !== true) throw new DeckError('badRequest', 'this request does not require approval')
    let proposal = entry.proposal
    if (!proposal || ['ready', 'blocked'].includes(proposal.status)) {
      try {
        this.assertContextCurrent(entry)
        this.assertUnchangedOnDisk(entry.open)
      } catch {
        entry.proposal = proposal = { status: 'stale' }
      }
    }
    return {
      status: proposal?.status ?? 'waiting', requestId,
      baseRev: entry.payload.deckRev,
      summary: proposal?.summary ?? '',
      changedIds: proposal?.changedIds ?? [], ops: proposal?.ops ?? [], warnings: proposal?.warnings ?? [],
      annotationResults: proposal?.annotationResults ?? [], issues: proposal?.issues ?? [],
      affectedSlideIds: proposal?.affectedSlideIds ?? [], slideIds: proposal?.affectedSlideIds ?? [],
      deck: proposal?.status === 'ready' ? proposal.deck : (proposal?.status === 'applied' ? proposal.result.deck : null),
      ...(proposal?.status === 'applied' ? { rev: proposal.result.rev } : {}),
    }
  }

  pendingResult(requestId, proposal) {
    return {
      applied: false, dryRun: false, pendingApproval: true, requestId,
      rev: this.current.rev, summary: proposal.summary,
      changedIds: proposal.changedIds, ops: proposal.ops, warnings: proposal.warnings, deck: null,
      status: 'ready', annotationResults: proposal.annotationResults ?? [], issues: [],
      affectedSlideIds: proposal.affectedSlideIds ?? [], slideIds: proposal.affectedSlideIds ?? [],
    }
  }

  stageBlockedAnnotations(requestId, entry, patch, batch) {
    this.assertContextCurrent(entry, { disk: true })
    if (['discarded', 'stale', 'applied', 'ready'].includes(entry.proposal?.status)) {
      throw new DeckError('staleRev', '此批次已有结果，请先放弃原方案再重新发送。')
    }
    entry.proposal = { status: 'blocked', summary: patch.summary, changedIds: [], ops: [], warnings: [],
      annotationResults: batch.annotationResults, issues: batch.issues, affectedSlideIds: batch.affectedSlideIds }
    return { ...this.proposalView(requestId), applied: false, dryRun: false, pendingApproval: false }
  }

  /** A bounded in-memory candidate; no files or undo entries are changed before confirmation. */
  stageProposal(requestId, entry, patch, result) {
    this.assertContextCurrent(entry, { disk: true })
    if (entry.proposal?.status === 'discarded' || entry.proposal?.status === 'stale' || entry.proposal?.status === 'applied') {
      throw new DeckError('staleRev', '此建议已结束，请重新发送修改要求。')
    }
    const signature = JSON.stringify(patch)
    if (entry.proposal?.status === 'ready') {
      if (entry.proposal.signature !== signature) throw new DeckError('staleRev', '已有待确认建议，请先确认或取消，再重新发送。')
      return this.pendingResult(requestId, entry.proposal)
    }
    const candidate = Buffer.from(result.buffer)
    const readyEntries = [...this.contexts.values()].filter(item => item.proposal?.status === 'ready')
    let totalBytes = readyEntries.reduce((total, item) => total + item.proposal.buffer.length, candidate.length)
    while (readyEntries.length >= 4 || totalBytes > 160 * 1024 * 1024) {
      const oldest = readyEntries.shift()
      if (!oldest) throw new DeckError('badRequest', 'preview exceeds the memory budget')
      totalBytes -= oldest.proposal.buffer.length
      oldest.proposal = { status: 'stale' }
    }
    const deck = readDeck(candidate, entry.open.filePath, entry.open.rev + 1)
    deck.fileMtimeMs = entry.open.mtimeMs
    deck.deckFingerprint = createHash('sha256').update(candidate).digest('hex')
    if (entry.open.importInfo) deck.importInfo = { ...entry.open.importInfo }
    const proposal = {
      status: 'ready', signature, buffer: candidate, deck,
      summary: patch.summary, changedIds: result.changedIds ?? [], ops: result.ops ?? [], warnings: result.warnings ?? [],
      annotationResults: result.annotationResults ?? [], affectedSlideIds: result.affectedSlideIds ?? [], issues: [],
    }
    entry.proposal = proposal
    return this.pendingResult(requestId, proposal)
  }

  async confirmProposal(requestId) {
    const entry = this.contextEntry(requestId)
    if (entry.payload.requiresApproval !== true) throw new DeckError('badRequest', 'this request does not require approval')
    return this.enqueueMutation(async () => {
      this.contextEntry(requestId)
      const proposal = entry.proposal
      if (proposal?.status === 'applied') return proposal.result
      if (proposal?.status !== 'ready') throw new DeckError('staleRev', '没有可确认的建议，请重新发送。')
      try { this.assertContextCurrent(entry, { disk: true }) } catch (error) {
        entry.proposal = { status: 'stale' }
        throw error
      }
      const result = await this.commitCandidate(entry.open, proposal.buffer, proposal, { strict: true })
      entry.proposal = { status: 'applied', result, summary: result.summary, changedIds: result.changedIds, ops: result.ops, warnings: result.warnings,
        annotationResults: result.annotationResults ?? [], affectedSlideIds: result.affectedSlideIds ?? [], issues: [] }
      return result
    })
  }

  discardProposal(requestId) {
    const entry = this.contextEntry(requestId, { allowExpired: true })
    if (entry.payload.requiresApproval !== true) throw new DeckError('badRequest', 'this request does not require approval')
    // A confirmation already queued is resolved in invocation order with discard.
    return this.enqueueMutation(() => {
      if (entry.proposal?.status === 'applied') return this.proposalView(requestId)
      entry.proposal = { status: 'discarded' }
      return this.proposalView(requestId)
    })
  }

  /** Capture the candidate and validate again when the serialized render actually runs. */
  renderSource({ requestId, file, rev, fingerprint } = {}) {
    const open = this.requireCurrent()
    if (file !== undefined && !sameDocumentPath(file, open.filePath)) throw new DeckError('staleDeck', '截图文档已经切换。')
    if (rev !== undefined && (!Number.isInteger(rev) || rev !== open.rev)) throw new DeckError('staleRev', '截图版本已经改变。')
    if (fingerprint !== undefined && fingerprint !== open.fingerprint) throw new DeckError('staleRev', '截图文档内容已经改变。')
    if (requestId !== undefined) {
      const entry = this.contextEntry(requestId)
      this.assertContextCurrent(entry, { disk: true })
      if (entry.proposal?.status !== 'ready') throw new DeckError('staleRev', '该建议已失效或尚未生成。')
      const candidate = entry.proposal
      return {
        open, buffer: candidate.buffer, pkg: loadPackage(candidate.buffer),
        validate: () => {
          this.assertContextCurrent(entry, { disk: true })
          if (entry.proposal !== candidate || candidate.status !== 'ready') throw new DeckError('staleRev', '建议已确认或取消。')
        },
      }
    }
    const buffer = open.buffer
    const validate = () => {
      if (this.current !== open || open.buffer !== buffer) throw new DeckError('staleRev', '截图文档版本已经改变。')
      if (file !== undefined || rev !== undefined || fingerprint !== undefined) this.assertExactOnDisk(open, buffer)
    }
    validate()
    return { open, buffer, pkg: this.packageOf(open), validate }
  }

  /**
   * 把一次写操作排进队列，保证同一时刻只有一个在跑。
   * 前一个失败不会断链（用 `then(ok, err)` 接住两种结果）。
   *
   * @template T
   * @param {() => Promise<T>} run
   * @returns {Promise<T>}
   */
  enqueueMutation(run) {
    const result = this.mutationTail.then(run, run)
    this.mutationTail = result.then(() => undefined, () => undefined)
    return result
  }

  // ---------------------------------------------------------------- 打开 / 读取

  /**
   * 用**内容**打开一份演示文稿：写到托管目录，再当作普通文件打开。
   *
   * 为什么需要它：原生文件对话框（`<input type="file">`）只给出 `File` ——
   * 内容，标准 DOM 下拿不到绝对路径。而本插件按**路径**读写文件，所以这里把内容
   * 落到托管目录再打开。这就是「用普通应用那种打开文件的方式」在插件侧的实现。
   *
   * 每次都以唯一文件名写入：同名旧文件可能正被打开着（画布里有撤销历史），
   * 直接覆盖会破坏那份文档。
   *
   * @param {Uint8Array|Buffer} bytes 文件内容
   * @param {string} [name] 原始文件名（仅用于命名与显示）
   * @returns {Promise<object>} 与 open() 相同的 Deck
   */
  async openBytes(bytes, name, options = {}) {
    return this.enqueueMutation(async () => {
      const receipt = await prepareImportedCopy(bytes, name, options)
      try {
        // Reusing an import must keep its edited bytes and existing undo history.
        return await this.open(receipt.filePath)
      } catch (error) {
        discardCreatedImport(receipt)
        throw error
      }
    })
  }

  /**
   * 打开一个 pptx（已打开且文件未变更时复用缓存）。
   * @param {string} rawPath
   * @returns {Promise<object>} Deck
   */
  async open(rawPath, options = {}) {
    if (typeof rawPath !== 'string' || rawPath.trim() === '') {
      throw new DeckError('badRequest', 'path is required')
    }
    const filePath = resolve(rawPath)
    if (!existsSync(filePath)) {
      throw new DeckError('notFound', `file not found: ${filePath}`)
    }
    const stat = statSync(filePath)
    if (!stat.isFile()) throw new DeckError('badRequest', `not a file: ${filePath}`)
    // 只接受 .pptx：否则插件等于一个「读任意文件」的接口
    // （虽然非 zip 会在解析时失败，但错误信息会泄露路径存在性与内容形态）。
    if (!/\.pptx$/i.test(filePath)) {
      throw new DeckError('badRequest', `only .pptx files can be opened (got ${basename(filePath)})`)
    }
    if (stat.size > 80 * 1024 * 1024) {
      throw new DeckError('badRequest', `presentation is too large (${stat.size} bytes)`)
    }

    const cached = this.decks.get(filePath)
    const mtimeMs = stat.mtimeMs
    if (cached !== undefined && cached.mtimeMs === mtimeMs && options.force !== true) {
      this.current = cached
      return this.view(cached)
    }

    const buffer = await readFile(filePath)
    let deck
    try {
      deck = readDeck(buffer, filePath, 0)
    } catch (error) {
      throw new DeckError('ioFailed', `cannot parse ${filePath}: ${error.message}`)
    }
    const history = cached?.history ?? this.history
    if (cached === undefined) {
      history.reset(filePath, 0, 'open')
    } else {
      // 复用了缓存句柄，但磁盘内容可能已经被**外部程序**换掉了。
      // 此时必须把历史清空：旧快照的 before/after 都属于旧内容，留着它们
      // 会让「撤销一次」把旧快照写回磁盘，**静默覆盖外部修改**。
      // 判据：打开时记录的 mtime 与当前不同，或内容长度变化。
      const drifted = options.force === true || cached.mtimeMs !== mtimeMs
      if (drifted) history.reset(filePath, 0, 'reload')
    }
    const open = new OpenDeck(filePath, buffer, deck, history)
    if (cached !== undefined) this.invalidateOldContexts(cached, true)
    open.mtimeMs = mtimeMs
    open.deck.rev = open.rev
    this.decks.set(filePath, open)
    this.current = open
    this.pruneDecks()
    return this.view(open)
  }

  /** 生成（或复用）内置演示文稿并打开它。 */
  async openDemo(dir) {
    const { filePath, bytes } = await ensureDemoDeck(dir)
    const cached = this.decks.get(filePath)
    if (cached !== undefined && bytes === undefined) return this.view(cached)
    if (bytes !== undefined) {
      // demo.js 已经写好文件；走 open() 的解析路径保证同一条代码路。
      this.decks.delete(filePath)
    }
    return this.open(filePath)
  }

  /** 强制重新读取当前文档（外部程序改过文件时用）。 */
  async reload() {
    const open = this.requireCurrent()
    return this.open(open.filePath, { force: true })
  }

  /** 当前文档的 Deck 视图；没有打开任何文档时抛 noDeck。 */
  view(open = this.current) {
    if (open === null || open === undefined) throw new DeckError('noDeck', 'no presentation is open')
    const deck = open.deck
    deck.rev = open.rev
    // 让客户端能廉价地判断「磁盘上的文件是否被外部程序改过」：
    // 它拿这个值和 /api/status 的 fileMtimeMs 对比即可，不必每次都重解析整包。
    deck.fileMtimeMs = open.mtimeMs
    deck.deckFingerprint = open.fingerprint
    if (open.importInfo) deck.importInfo = { ...open.importInfo }
    else delete deck.importInfo
    return deck
  }

  /**
   * 轻量状态：只读 stat，不解析包。供客户端轮询外部改动用。
   *
   * 为什么需要单独的接口：`/api/deck` 返回整份 Deck（大文档几百 KB JSON），
   * 4 秒一次轮询不划算；而外部改动检测只需要 rev + mtime。
   *
   * @returns {{file: string, rev: number, mtimeMs: number, changed: boolean}}
   */
  status() {
    const open = this.requireCurrent()
    const onDisk = safeMtime(open.filePath)
    return {
      file: open.filePath,
      rev: open.rev,
      deckFingerprint: open.fingerprint,
      mtimeMs: onDisk,
      openedMtimeMs: open.mtimeMs,
      // 磁盘 mtime 与打开时记录的不一致 = 外部改过（保存过 / 被替换）
      changed: onDisk !== 0 && open.mtimeMs !== 0 && onDisk !== open.mtimeMs,
    }
  }

  /**
   * 写入前的护栏：文件是否已被外部程序改动。
   *
   * **不校验会静默丢数据**：apply 用的是内存里的 buffer，若 PowerPoint 在此期间
   * 保存过文件，我们的写入会覆盖掉外部修改（且撤销快照 before 也是旧的）。
   * 实测（tools/probe-external-edit.mjs）：外部覆盖后 /api/deck 仍返回旧内容。
   *
   * @param {object} open
   * @throws {DeckError} code=staleFile
   */
  assertUnchangedOnDisk(open) {
    const onDisk = safeMtime(open.filePath)
    if (onDisk === 0 || open.mtimeMs === 0) return // 拿不到 mtime 时不阻断
    if (onDisk === open.mtimeMs) return
    throw new DeckError(
      'staleFile',
      '文件已被其他程序修改（例如 PowerPoint 保存过），为避免覆盖那部分改动，本次写入已中止。请先重载。',
      { file: open.filePath, openedMtimeMs: open.mtimeMs, currentMtimeMs: onDisk },
    )
  }

  /** 当前打开文档的内部句柄（含 buffer），仅供 API/工具层使用。 */
  requireCurrent() {
    if (this.current === null) throw new DeckError('noDeck', 'no presentation is open')
    return this.current
  }

  /** 按 deckKey 找文档（媒体路由用）。 */
  byKey(deckKey) {
    for (const candidate of this.decks.values()) {
      if (candidate.deckKey === deckKey) return candidate
    }
    return undefined
  }

  // ---------------------------------------------------------------- 补丁 / 历史

  /**
   * 校验并应用一个修改方案。
   * @param {object} patch §5 的 Patch
   * @param {{dryRun?: boolean, source?: string, requestId?: string}} options
   */
  async apply(patch, options = {}) {
    // **入队前**就绑定目标文档：排队期间可能有人 /api/open 切了文档，
    // 那时再 requireCurrent() 会把本次补丁写到**另一份文件**上
    // （两份文稿常有相同的 s1:2 之类 id，校验根本拦不住）。
    const target = this.requireCurrent()
    return this.enqueueMutation(() => {
      if (this.current !== target) {
        throw new DeckError('staleDeck', '文档在排队期间被切换，本次修改已放弃（请重新发送）', {
          expected: target.filePath,
          current: this.current === null ? null : this.current.filePath,
        })
      }
      return this.applyUnlocked(patch, options, target)
    })
  }

  /** apply 的实际实现；只应由 enqueueMutation 调用（保证串行）。 */
  async applyUnlocked(patch, options = {}, bound) {
    const open = bound ?? this.requireCurrent()
    if (this.current !== open) {
      throw new DeckError('staleDeck', '文档已切换，本次修改已放弃')
    }
    if (patch === null || typeof patch !== 'object' || Array.isArray(patch)) {
      throw new DeckError('badRequest', 'patch must be an object')
    }
    const contextEntry = options.requestId !== undefined ? this.contextEntry(options.requestId) : undefined
    if (options.source === 'ai' && this.hasPendingRegion(open) && contextEntry?.payload.requiresApproval !== true) {
      throw new DeckError('badRequest', '当前有待确认的区域请求，AI 只能提交需要用户确认的建议。')
    }
    if (contextEntry !== undefined) this.assertContextCurrent(contextEntry, { disk: contextEntry.payload.requiresApproval === true })
    if (contextEntry?.payload.selectionMode === 'region') {
      const allowed = new Set(contextEntry.payload.selectedIds)
      for (const op of Array.isArray(patch.ops) ? patch.ops : []) {
        const ids = op?.op === 'align' ? op.ids : [op?.id]
        if (!Array.isArray(ids) || ids.length === 0 || ids.some(id => !allowed.has(id))) {
          throw new DeckError('validationFailed', '建议只能修改框选区域内的授权元素。')
        }
      }
    }

    let result
    let batch
    let writerPatch = patch
    try {
      if (contextEntry?.payload.selectionMode === 'annotations') {
        if (['discarded', 'stale', 'applied'].includes(contextEntry.proposal?.status)) throw new DeckError('staleRev', '此批次已结束，请重新发送。')
        batch = prepareAnnotationsPatch(contextEntry.payload, open.deck, patch)
        if (batch.issues.length) {
          if (options.dryRun === true) return { applied: false, dryRun: true, status: 'blocked', pendingApproval: false, deck: null,
            requestId: options.requestId, annotationResults: batch.annotationResults, issues: batch.issues, affectedSlideIds: batch.affectedSlideIds, slideIds: batch.affectedSlideIds }
          return this.stageBlockedAnnotations(options.requestId, contextEntry, patch, batch)
        }
        writerPatch = batch.writerPatch
      }
      result = applyPatch(open.buffer, open.deck, open.filePath, writerPatch, { dryRun: options.dryRun === true })
      if (batch) {
        result.annotationResults = batch.annotationResults
        result.affectedSlideIds = batch.affectedSlideIds
        result.ops = result.ops.map((op, index) => ({ ...op, annotationId: batch.owners[index] }))
      }
    } catch (error) {
      if (error && error.code === 'validationFailed') {
        throw new DeckError('validationFailed', error.message, error.details)
      }
      if (error && typeof error.code === 'string') {
        throw new DeckError(error.code, error.message, error.details)
      }
      throw new DeckError('ioFailed', `patch failed: ${error.message}`)
    }

    const summary = typeof patch.summary === 'string' && patch.summary !== '' ? patch.summary : 'AI 修改'
    if (options.dryRun === true) {
      return {
        applied: false,
        dryRun: true,
        rev: open.rev,
        summary,
        changedIds: result.changedIds ?? [],
        ops: result.ops ?? [],
        warnings: result.warnings ?? [],
        deck: null,
        ...(batch ? { annotationResults: batch.annotationResults, issues: [], affectedSlideIds: batch.affectedSlideIds, slideIds: batch.affectedSlideIds } : {}),
      }
    }
    if ((result.changedIds ?? []).length === 0 && (result.ops ?? []).every(o => o.status === 'skipped')) {
      throw new DeckError('validationFailed', 'the patch changed nothing', { violations: result.ops ?? [] })
    }

    if (contextEntry?.payload.requiresApproval === true) {
      return this.stageProposal(options.requestId, contextEntry, patch, result)
    }
    return this.commitCandidate(open, Buffer.from(result.buffer), { ...result, summary }, { force: options.force === true })
  }

  /** Commit exactly the bytes that were validated and, for approval requests, previewed. */
  async commitCandidate(open, nextBuffer, result, { force = false, strict = false } = {}) {
    const rev = open.rev + 1
    const summary = result.summary
    // A corrupt candidate must never replace the user's file.
    readDeck(nextBuffer, open.filePath, rev)
    const beforeBuffer = open.buffer
    // 落盘前确认磁盘上的文件没被外部程序改过（否则会静默覆盖别人的修改）。
    if (!force) this.assertUnchangedOnDisk(open)
    await writeAtomic(open.filePath, nextBuffer, () => {
      if (this.current !== open || open.buffer !== beforeBuffer) throw new DeckError('staleDeck', '保存期间文档已经切换，请重试。')
      if (!force) this.assertUnchangedOnDisk(open)
      if (strict) this.assertExactOnDisk(open, beforeBuffer)
    })
    // 顺序：先写盘、再记历史。若历史写快照失败（磁盘满/权限），文件已经变了，
    // 内存状态必须跟着更新，否则后续 apply 会被 staleFile 永久卡住。
    let historyWarning
    try {
      this.history.push({
        filePath: open.filePath,
        rev,
        before: open.buffer,
        after: nextBuffer,
        summary,
        ops: result.ops ?? [],
      })
    } catch (error) {
      // 尽力把内存状态同步到"已写盘"的事实，再报错让调用方知道历史不可用。
      open.buffer = nextBuffer
      open.mtimeMs = safeMtime(open.filePath)
      this.history.reset(open.filePath, rev, 'saved without undo history')
      try { open.deck = readDeck(nextBuffer, open.filePath, rev) } catch { /* 保底 */ }
      this.invalidateOldContexts(open)
      if (!strict) {
        throw new DeckError('ioFailed', `patch 已写入文件，但撤销历史记录失败：${error.message}`, {
          file: open.filePath, rev,
        })
      }
      historyWarning = { code: 'historyUnavailable', message: '文件已保存，但本次撤销历史无法记录，暂不能撤销此修改。' }
    }
    open.buffer = nextBuffer
    open.mtimeMs = safeMtime(open.filePath)
    let deck
    try {
      deck = readDeck(nextBuffer, open.filePath, rev)
    } catch (error) {
      // 文件已经写进去了，但读不回来 —— 此时内存里的 deck 还是**旧的**，
      // 若继续用它做校验，后续 apply 会拿旧 deck 校验新 buffer（非常隐蔽的错乱）。
      // 处置：强制从磁盘重载（会清空历史，至少状态自洽），重载也失败就让 current 失效。
      this.logger?.warn?.(`[dsh-ppt-canvas] cannot re-read ${open.filePath} after write: ${error.message}`)
      try {
        await this.open(open.filePath, { force: true })
      } catch {
        this.current = null
        this.decks.delete(open.filePath)
      }
      throw new DeckError('ioFailed', `the written presentation cannot be re-read: ${error.message}`, {
        file: open.filePath,
      })
    }
    open.deck = deck
    this.invalidateOldContexts(open)
    // 与 view() 保持一致：契约声明 Deck 顶层有 fileMtimeMs，
    // 但 apply 这里直接返回 readDeck 的结果，漏了它 → 客户端按契约读会拿到 undefined。
    deck.fileMtimeMs = open.mtimeMs
    deck.deckFingerprint = open.fingerprint
    if (open.importInfo) deck.importInfo = { ...open.importInfo }
    return {
      applied: true,
      dryRun: false,
      rev,
      summary,
      changedIds: result.changedIds ?? [],
      ops: result.ops ?? [],
      warnings: [...(result.warnings ?? []), ...(historyWarning ? [historyWarning] : [])],
      ...(result.annotationResults ? { annotationResults: result.annotationResults, issues: result.issues ?? [], affectedSlideIds: result.affectedSlideIds ?? [], slideIds: result.affectedSlideIds ?? [] } : {}),
      deck,
    }
  }

  /** 撤销 steps 步。 */
  async undo(steps = 1, options = {}) {
    const target = this.requireCurrent()
    return this.enqueueMutation(() => {
      if (this.current !== target) {
        throw new DeckError('staleDeck', '文档在排队期间被切换，本次撤销已放弃')
      }
      if (options.source === 'ai' && this.hasPendingRegion(target)) {
        throw new DeckError('badRequest', '当前区域建议需要先在画布确认或取消，AI 不能直接撤销文件。')
      }
      return this.#restore('undo', steps, target)
    })
  }

  /** 重做 steps 步。 */
  async redo(steps = 1, options = {}) {
    const target = this.requireCurrent()
    return this.enqueueMutation(() => {
      if (this.current !== target) {
        throw new DeckError('staleDeck', '文档在排队期间被切换，本次重做已放弃')
      }
      if (options.source === 'ai' && this.hasPendingRegion(target)) {
        throw new DeckError('badRequest', '当前区域建议需要先在画布确认或取消，AI 不能直接重做文件。')
      }
      return this.#restore('redo', steps, target)
    })
  }

  async #restore(direction, steps, bound) {
    const open = bound ?? this.requireCurrent()
    const count = Number.isFinite(steps) ? Math.max(1, Math.trunc(steps)) : 1
    // **先**校验磁盘没被外部改过，再动历史游标。
    // 顺序反了会出真问题：history.undo() 会立刻推进 cursor 与 rev，若随后
    // assertUnchangedOnDisk 抛 staleFile，文件没写但内存历史已经前进 ——
    // 之后的 undo/redo/rev 全部错乱（表现为"撤销一次跳到更早的状态"）。
    this.assertUnchangedOnDisk(open)
    const outcome = direction === 'undo'
      ? this.history.undo(open.filePath, count)
      : this.history.redo(open.filePath, count)
    if (outcome === null || outcome === undefined) {
      throw new DeckError(
        direction === 'undo' ? 'nothingToUndo' : 'nothingToRedo',
        direction === 'undo' ? 'there is nothing to undo' : 'there is nothing to redo',
        { history: this.history.status(open.filePath) },
      )
    }
    const buffer = Buffer.from(outcome.buffer)
    // Validate before replacing the document, even when the snapshot file exists.
    const deck = readDeck(buffer, open.filePath, outcome.rev)
    await writeAtomic(open.filePath, buffer)
    open.buffer = buffer
    open.mtimeMs = safeMtime(open.filePath)
    // 游标只在**写盘成功之后**推进（history.undo/redo 现在是纯查询）。
    this.history.commitRestore(open.filePath, outcome.rev, outcome.cursorAfter)
    open.deck = deck
    this.invalidateOldContexts(open)
    deck.fileMtimeMs = open.mtimeMs
    deck.deckFingerprint = open.fingerprint
    if (open.importInfo) deck.importInfo = { ...open.importInfo }
    return deck
  }

  /** 历史状态（含 canUndo / canRedo / 条目摘要）。 */
  historyStatus() {
    const open = this.requireCurrent()
    return this.history.status(open.filePath)
  }

  invalidateOldContexts(open, force = false) {
    for (const entry of this.contexts.values()) {
      if (entry.open !== open || (!force && entry.buffer === open.buffer)) continue
      entry.buffer = null
      if (entry.payload.requiresApproval === true && entry.proposal?.status !== 'applied') entry.proposal = { status: 'stale' }
    }
  }

  /**
   * 关闭当前文档。
   *
   * 不只是把 current 置空：还要**释放磁盘上的历史快照**（每步两份完整 pptx，
   * 一份 80MB 的文稿编辑 50 步就有约 8GB）以及内存缓存。
   * 以前 /api/close 只做了 `store.current = null`，快照与 buffer 全都留着。
   */
  close() {
    const open = this.current
    if (open === null) return { closed: true, released: false }
    this.invalidateOldContexts(open, true)
    try {
      this.history.forget(open.filePath)
    } catch { /* 清理失败不影响关闭 */ }
    this.decks.delete(open.filePath)
    this.current = null
    return { closed: true, released: true, file: open.filePath }
  }

  // ---------------------------------------------------------------- AI 上下文

  /**
   * 暂存一次「选区 + 指令」上下文，返回 requestId。
   * 客户端在发指令前调用；模型工具再按 requestId 取回完整上下文。
   */
  putContext(payload) {
    if (payload === null || typeof payload !== 'object') {
      throw new DeckError('badRequest', 'context must be an object')
    }
    const open = this.current
    if (['region', 'annotations'].includes(payload.selectionMode)) {
      if (!open) throw new DeckError('noDeck', 'no presentation is open')
      this.assertExactOnDisk(open)
      if (payload.selectionMode === 'annotations' && Buffer.byteLength(JSON.stringify(payload), 'utf8') > 512 * 1024) throw new DeckError('badRequest', 'annotation context exceeds 512KiB')
      payload = payload.selectionMode === 'annotations' ? canonicalAnnotationsContext(payload, open) : canonicalRegionContext(payload, open)
    }
    const requestId = typeof payload.requestId === 'string' && payload.requestId !== ''
      ? payload.requestId
      : `req_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 6)}`
    // 单份上下文也要限大小：它包含选中元素的完整属性（可含表格单元格、文本段），
    // 64 条 × 128MB 的 body 上限足以吃光内存。这里只做成本极低的 JSON 体积检查。
    let sizeBytes = 0
    try {
      sizeBytes = Buffer.byteLength(JSON.stringify(payload), 'utf8')
    } catch {
      throw new DeckError('badRequest', 'context must be JSON-serializable')
    }
    const MAX_CONTEXT_BYTES = 512 * 1024
    if (sizeBytes > MAX_CONTEXT_BYTES) {
      throw new DeckError('badRequest', `context is too large (${sizeBytes} bytes; limit ${MAX_CONTEXT_BYTES})`)
    }
    if (this.contexts.has(requestId)) throw new DeckError('badRequest', 'requestId is already in use')
    // Snapshot the canonical values so caller-owned objects cannot alter authorization later.
    payload = JSON.parse(JSON.stringify(payload))
    const entry = {
      payload: {
        ...payload,
        requestId,
        deckRev: typeof payload.deckRev === 'number' ? payload.deckRev : (open === null ? 0 : open.rev),
        createdAt: typeof payload.createdAt === 'number' ? payload.createdAt : Date.now(),
      },
      createdAt: Date.now(),
      consumed: false,
      open,
      buffer: open?.buffer,
    }
    this.#pruneContexts()
    this.contexts.set(requestId, entry)
    return JSON.parse(JSON.stringify(entry.payload))
  }

  /** 取回上下文（不消费）。 */
  getContext(requestId) {
    const entry = this.contextEntry(requestId)
    if (['region', 'annotations'].includes(entry.payload.selectionMode)) this.assertContextCurrent(entry)
    return { context: JSON.parse(JSON.stringify(entry.payload)), consumed: entry.consumed }
  }

  /** 取回并标记已消费（模型的第一次读取算消费，便于审计“AI 是否真的读了选区”）。 */
  consumeContext(requestId) {
    const { context } = this.getContext(requestId)
    const entry = this.contexts.get(requestId)
    entry.consumed = true
    return context
  }

  #pruneContexts() {
    const now = Date.now()
    for (const [id, entry] of this.contexts) {
      if (now - entry.createdAt > CONTEXT_TTL_MS && entry.proposal?.status !== 'applied') this.contexts.delete(id)
    }
    while (this.contexts.size >= MAX_CONTEXTS) {
      const oldest = this.contexts.keys().next().value
      if (oldest === undefined) break
      this.contexts.delete(oldest)
    }
  }
}

/** 原子写盘：同目录临时文件 + rename，避免半个文件。 */
async function writeAtomic(filePath, buffer, beforeReplace) {
  const { writeFile, rename, unlink } = await import('node:fs/promises')
  const tmp = `${filePath}.dsh-ppt-${process.pid}-${Date.now().toString(36)}.tmp`
  try {
    await writeFile(tmp, buffer)
    beforeReplace?.()
    await rename(tmp, filePath)
  } catch (error) {
    try { await unlink(tmp) } catch { /* temp file may not exist */ }
    if (error instanceof DeckError) throw error
    throw new DeckError('ioFailed', `cannot write ${filePath}: ${error.message}`, { cause: String(error) })
  }
}

export { deckKeyOf }
