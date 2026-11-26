/* Local annotation drafts are independent of PowerPoint comments. IDs, rather
 * than display numbers, bind each requirement to its server-authorized scope. */
function createAnnotationWorkflow(deps) {
  const { store, win, doc, callApi, renderUrl, timeout, promptTo, connectNewSession,
    sessionIdRef, ensureInWorkspace, savePrefs, describeError, adoptDeck, refreshHistory } = deps
  const prefix = 'dsh_ppt_annotations_v2:'
  let epoch = 0
  let focusSequence = 0
  const clone = value => JSON.parse(JSON.stringify(value))
  const key = file => prefix + (/^[a-z]:[\\/]|^\\\\/i.test(file) ? file.replace(/\\/g, '/').toLowerCase() : file)
  const shapeOf = (deck, note) => deck?.slides.find(slide => slide.id === note.slideId)?.shapes.find(shape => shape.id === note.target.elementId)
  function signature(deck, note) {
    const slide = deck?.slides.find(item => item.id === note.slideId)
    if (!slide) return null
    if (note.target.kind === 'region') return JSON.stringify(slide.shapes)
    const shape = shapeOf(deck, note)
    if (!shape) return null
    const { geometry, ...content } = shape
    return JSON.stringify(content)
  }
  function reconcile(deck, notes) {
    return notes.map(note => {
      const current = signature(deck, note)
      return { ...note, status: current === null ? 'unanchored' : note.anchorSignature && note.anchorSignature !== current ? 'review' : (note.status === 'unanchored' ? 'review' : note.status ?? 'draft'), anchorSignature: note.anchorSignature ?? current }
    })
  }
  function persist() {
    const state = store.get()
    if (!state.deck) return
    try {
      win.localStorage.setItem(key(state.deck.file), JSON.stringify({ version: 2,
        fingerprint: state.deck.deckFingerprint, annotations: state.annotations.filter(note => note.instruction.trim()),
        nextNumber: state.nextAnnotationNumber, archives: state.annotationArchives,
        batch: state.annotationBatch, pendingRequestId: state.annotationBatch ? state.pendingRequestId : null,
      }))
      if (state.draftStorageError) store.set({ draftStorageError: null })
    } catch {
      if (!state.draftStorageError) store.set({ draftStorageError: '批注草稿暂时无法写入本机存储，可从“更多操作”导出批注记录。' })
    }
  }
  function restore(deck) {
    try {
      const saved = JSON.parse(win.localStorage.getItem(key(deck.file)) ?? 'null')
      if (saved?.version === 2 && Array.isArray(saved.annotations)) return {
        annotations: reconcile(deck, saved.annotations), nextAnnotationNumber: Math.max(saved.nextNumber ?? 1, ...saved.annotations.map(n => n.number + 1)),
        annotationArchives: saved.archives ?? [], annotationBatch: saved.batch ?? null,
        pendingRequestId: saved.pendingRequestId ?? null,
      }
    } catch { /* A damaged draft never blocks opening a presentation. */ }
    return { annotations: [], nextAnnotationNumber: 1, annotationArchives: [], annotationBatch: null, pendingRequestId: null }
  }
  const editable = () => !store.get().annotationBatch && !store.get().sending
  function update(id, patch) {
    if (!editable()) return
    store.set(s => ({ annotations: s.annotations.map(n => n.annotationId === id ? { ...n, ...patch } : n) }))
  }
  function finish(id) {
    if (!editable()) return
    store.set(s => ({ annotations: s.annotations.filter(n => n.annotationId !== id || n.instruction.trim()), editingAnnotationId: null, annotationEditorSelection: null }))
    persist()
  }
  function annotationBounds(deck, note) {
    if (note.target.kind === 'region') return note.target.rect
    const shape = shapeOf(deck, note)
    if (!shape) throw new Error(`批注 ${note.number} 的对象已失效，请重新定位`)
    const g = shape.geometry
    const radians = (g.rotation ?? 0) * Math.PI / 180
    const w = Math.abs(g.w * Math.cos(radians)) + Math.abs(g.h * Math.sin(radians))
    const h = Math.abs(g.w * Math.sin(radians)) + Math.abs(g.h * Math.cos(radians))
    const left = Math.max(0, g.x + g.w / 2 - w / 2), top = Math.max(0, g.y + g.h / 2 - h / 2)
    return { x: left, y: top, w: Math.max(1, Math.min(deck.slideWidth, g.x + g.w / 2 + w / 2) - left), h: Math.max(1, Math.min(deck.slideHeight, g.y + g.h / 2 + h / 2) - top) }
  }
  async function capturePage(deck, slideId, notes, fingerprint, index) {
    const page = deck.slides.findIndex(s => s.id === slideId) + 1
    const width = Math.max(320, Math.round(deck.slideWidth * Math.min(2, 1600 / Math.max(deck.slideWidth, deck.slideHeight))))
    const controller = new win.AbortController()
    const cancel = timeout(() => controller.abort(), 65000)
    let url
    try {
      const response = await win.fetch(renderUrl({ page, width, rev: deck.rev, file: deck.file, fingerprint }), { signal: controller.signal, cache: 'no-store' })
      if (!response.ok || !(response.headers.get('content-type') ?? '').startsWith('image/png')) throw new Error(`第 ${page} 页截图失败，请检查渲染组件后重试`)
      url = win.URL.createObjectURL(await response.blob())
      const image = new win.Image()
      await new Promise((resolve, reject) => {
        image.onload = resolve; image.onerror = () => reject(new Error('截图无法读取'))
        controller.signal.addEventListener('abort', () => reject(new Error('截图超时，请重试')), { once: true }); image.src = url
      })
      const canvas = doc.createElement('canvas'); canvas.width = image.naturalWidth; canvas.height = image.naturalHeight
      const ctx = canvas.getContext('2d')
      if (!ctx) throw new Error('当前环境无法标记截图')
      ctx.drawImage(image, 0, 0)
      const sx = canvas.width / deck.slideWidth, sy = canvas.height / deck.slideHeight
      const markers = [], labels = []
      for (const note of notes) {
        const bounds = annotationBounds(deck, note)
        const rect = { x: bounds.x * sx, y: bounds.y * sy, w: bounds.w * sx, h: bounds.h * sy }
        markers.push({ annotationId: note.annotationId, number: note.number, rect })
        ctx.lineWidth = 2; ctx.strokeStyle = '#2563eb'; ctx.fillStyle = 'rgba(37,99,235,.045)'
        ctx.fillRect(rect.x, rect.y, rect.w, rect.h)
        ctx.strokeRect(rect.x + 1, rect.y + 1, Math.max(0, rect.w - 2), Math.max(0, rect.h - 2))
        let x = Math.min(canvas.width - 26, Math.max(0, rect.x)), y = Math.max(0, rect.y - 26)
        while (labels.some(p => Math.abs(p.x - x) < 28 && Math.abs(p.y - y) < 28)) { x += 28; if (x > canvas.width - 26) { x = Math.max(0, rect.x); y = Math.min(canvas.height - 26, y + 28) } }
        labels.push({ x, y }); ctx.fillStyle = '#2563eb'; ctx.fillRect(x, y, 24, 24)
        ctx.fillStyle = '#fff'; ctx.font = 'bold 14px sans-serif'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText(String(note.number), x + 12, y + 12)
      }
      const data = canvas.toDataURL('image/png').split(',')[1]
      const bytes = data.length / 4 * 3 - (data.endsWith('==') ? 2 : data.endsWith('=') ? 1 : 0)
      if (bytes > 10 * 1024 * 1024) throw new Error('单页截图超过 10 MiB，请降低文稿图片大小后重试')
      return { metadata: { screenshotId: `page_${slideId}`, slideId, imageIndex: index, width: canvas.width, height: canvas.height, mime: 'image/png', renderedBy: 'libreoffice', markers }, image: { mediaType: 'image/png', data, name: `ppt-annotations-page-${page}.png` }, bytes }
    } finally { cancel(); if (url) win.URL.revokeObjectURL(url) }
  }
  async function saved(result) {
    const state = store.get(), batch = state.annotationBatch
    const deck = result.deck ?? await callApi('deck')
    const included = new Set(batch?.annotations.map(n => n.annotationId) ?? [])
    const remaining = state.annotations.filter(n => !included.has(n.annotationId))
    const archive = batch ? { id: batch.id, at: Date.now(), annotations: batch.annotations, results: result.annotationResults ?? [], summary: result.summary } : null
    store.set({ annotationBatch: null, proposal: null, pendingRequestId: null, sending: false, aiPhase: '', previewMode: 'after' })
    adoptDeck(deck)
    store.set({ annotations: reconcile(deck, remaining), annotationArchives: archive ? [...state.annotationArchives, archive].slice(-30) : state.annotationArchives,
      nextAnnotationNumber: remaining.length ? state.nextAnnotationNumber : 1,
      activeAnnotationId: null, editingAnnotationId: null, error: result.warnings?.some(w => w.code === 'historyUnavailable') ? '修改已保存，但撤销记录不可用，请另存备份。' : null })
    await refreshHistory(); persist()
  }
  async function poll(requestId, token) {
    const deadline = Date.now() + 120000
    while (epoch === token && store.get().pendingRequestId === requestId && Date.now() < deadline) {
      try {
        const result = await callApi(`proposal?requestId=${encodeURIComponent(requestId)}`)
        if (epoch !== token || store.get().pendingRequestId !== requestId) return
        if (result.status === 'applied') { await saved(result); return }
        if (['ready', 'blocked', 'stale'].includes(result.status)) {
          store.set({ proposal: result, sending: false, aiPhase: '', previewMode: 'after', previewReady: result.status !== 'ready' ? null : false, rightTab: 'annotations', rightOpen: true }); persist(); return
        }
        if (result.status === 'discarded') { store.set({ annotationBatch: null, pendingRequestId: null, proposal: null, sending: false, aiPhase: '' }); persist(); return }
      } catch (error) {
        if (!['network', 'badResponse', 'notFound'].includes(error.code)) { store.set({ sending: false, aiPhase: '', error: describeError(error) }); return }
      }
      await new Promise(resolve => timeout(resolve, 700))
    }
    if (epoch === token) { store.set({ sending: false, aiPhase: '', error: '尚未收到方案，草稿已保留。可继续等待或停止本批请求。' }); persist() }
  }
  const actions = {
    createAnnotation({ slideId, target }) {
      if (!editable()) return
      const current = store.get()
      if (current.reanchorAnnotationId) {
        const id = current.reanchorAnnotationId
        const note = current.annotations.find(n => n.annotationId === id)
        const next = { ...note, slideId, target, status: 'draft' }
        update(id, { slideId, target, status: 'draft', anchorSignature: signature(current.deck, next) })
        store.set({ reanchorAnnotationId: null }); actions.editAnnotation(id); return id
      }
      const existing = target.kind === 'element' ? current.annotations.find(n => n.slideId === slideId && n.target.kind === 'element' && n.target.elementId === target.elementId) : null
      if (existing) { actions.focusAnnotation(existing.annotationId); return existing.annotationId }
      const id = `ann_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`
      const note = { annotationId: id, number: current.nextAnnotationNumber, slideId, target, instruction: '', status: 'draft', included: true }
      note.anchorSignature = signature(current.deck, note)
      store.set({ annotations: current.annotations.concat(note), nextAnnotationNumber: current.nextAnnotationNumber + 1, activeAnnotationId: id, editingAnnotationId: id, rightTab: 'annotations', rightOpen: true })
      store.set({ annotationFocusRequest: { seq: ++focusSequence, id, edit: true }, annotationEditorSelection: null })
      return id
    },
    updateAnnotation: update, finishAnnotation: finish,
    removeAnnotation(id) {
      if (!editable()) return
      const state = store.get(), removed = state.annotations.find(n => n.annotationId === id)
      store.set({ annotations: state.annotations.filter(n => n.annotationId !== id), deletedAnnotation: removed, editingAnnotationId: null, activeAnnotationId: null }); persist()
    },
    undoAnnotationDelete() {
      if (!editable()) return
      const state = store.get()
      if (state.deletedAnnotation) store.set({ annotations: state.annotations.concat(state.deletedAnnotation).sort((a, b) => a.number - b.number), deletedAnnotation: null })
    },
    focusAnnotation(id, options = {}) {
      const edit = options.edit !== false && editable()
      if (store.get().editingAnnotationId && (store.get().editingAnnotationId !== id || !edit)) finish(store.get().editingAnnotationId)
      const state = store.get(), note = state.annotations.find(n => n.annotationId === id)
      if (!note) return
      const index = state.deck.slides.findIndex(s => s.id === note.slideId)
      store.set({ ...(index >= 0 ? { slideIndex: index } : {}), activeAnnotationId: id, editingAnnotationId: edit ? id : null,
        annotationFocusRequest: { seq: ++focusSequence, id, edit }, rightTab: 'annotations', rightOpen: true })
    },
    editAnnotation(id) { actions.focusAnnotation(id, { edit: true }) },
    reviewAnnotation(id) {
      const state = store.get(), note = state.annotations.find(n => n.annotationId === id)
      if (note && signature(state.deck, note) !== null) update(id, { status: 'draft', anchorSignature: signature(state.deck, note) })
    },
    reanchorAnnotation(id) { if (editable()) store.set({ reanchorAnnotationId: id, selectionTool: 'annotate', editingAnnotationId: null }) },
    async sendAnnotations() {
      if (!editable() || !promptTo) return
      finish(store.get().editingAnnotationId)
      const snapshot = store.get(), deck = snapshot.deck
      const notes = snapshot.annotations.filter(n => n.instruction.trim() && n.included !== false)
      if (!deck || !notes.length) return
      const invalid = notes.filter(n => n.status !== 'draft' || signature(deck, n) === null)
      if (invalid.length) { store.set({ error: `请先复核或重新定位批注 ${invalid.map(n => n.number).join('、')}`, activeAnnotationId: invalid[0].annotationId }); return }
      const pages = [...new Set(notes.map(n => n.slideId))]
      if (pages.length > 4) { store.set({ error: `本批涉及 ${pages.length} 页，一次最多 4 页。请在批注列表勾选本批范围，全部草稿已保留。`, rightTab: 'annotations', rightOpen: true }); return }
      const token = ++epoch
      const id = `batch_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`
      const batch = { id, file: deck.file, rev: deck.rev, fingerprint: deck.deckFingerprint, annotations: clone(notes), createdAt: Date.now() }
      store.set({ annotationBatch: batch, sending: true, editingAnnotationId: null, error: null, aiPhase: '准备带编号截图…' }); persist()
      let requestId, posted = false, delivered = false
      try {
        let sessionId = sessionIdRef.current
        if (!sessionId) {
          const result = await connectNewSession()
          if (!result.ok) throw new Error(result.message ?? '没有可用会话')
          sessionId = result.sessionId; store.set({ sessionId }); savePrefs({ sessionId }); await ensureInWorkspace(sessionId)
        }
        const status = await callApi('status')
        if (status.changed || status.file !== deck.file || status.rev !== deck.rev || (deck.deckFingerprint && deck.deckFingerprint !== status.deckFingerprint)) throw new Error('文稿在准备期间已变化，请重载并复核批注')
        deps.setRenderToken?.(status.renderToken)
        const captures = []
        for (const slideId of pages) {
          if (epoch !== token) return
          store.set({ aiPhase: `准备第 ${deck.slides.findIndex(s => s.id === slideId) + 1} 页截图…` })
          captures.push(await capturePage(deck, slideId, notes.filter(n => n.slideId === slideId), status.deckFingerprint, captures.length + 1))
        }
        if (captures.reduce((sum, c) => sum + c.bytes, 0) > 20 * 1024 * 1024) throw new Error('本批截图超过 20 MiB，请减少本批页面，全部草稿已保留')
        if (epoch !== token) return
        requestId = `req_${id}`
        const payload = { requestId, selectionMode: 'annotations', requiresApproval: true, deckFile: deck.file, deckRev: deck.rev, deckFingerprint: status.deckFingerprint,
          annotations: notes.map(n => ({ annotationId: n.annotationId, number: n.number, slideId: n.slideId, instruction: n.instruction.trim(), target: n.target, screenshotId: `page_${n.slideId}` })), screenshots: captures.map(c => c.metadata) }
        const accepted = await callApi('context', payload); posted = true
        if (epoch !== token) { await callApi('discard', { requestId }); return }
        store.set({ pendingRequestId: requestId, aiPhase: '等待 AI 生成整批方案…', annotationBatch: { ...batch, fingerprint: status.deckFingerprint, requestId } }); persist()
        const message = ['【PPT 协同编辑】请一次处理以下独立批注。截图编号仅为定位标记，不属于幻灯片内容。',
          `文稿：${deck.file}；尺寸：${deck.slideWidth} × ${deck.slideHeight} px。坐标为原始幻灯片像素，与缩放和DPR无关。`,
          ...payload.annotations.map(n => `批注 ${n.number}（annotationId=${n.annotationId}，第 ${deck.slides.findIndex(s => s.id === n.slideId) + 1} 页）：${n.instruction}\n目标：${JSON.stringify(n.target)}；截图：${n.screenshotId}`),
          `先调用 ppt_canvas_context(requestId=${requestId}) 获取每条授权范围；逐条生成 ops，每个 op 必须携带对应 annotationId。`,
          '每条批注必须在 patch.annotationResults 中返回 {annotationId,status:"changed"|"unchanged"|"unsupported",reason?}。矛盾或能力不足请明确指出，不能静默覆盖。',
          '调用 ppt_canvas_apply 提交整批待确认方案；用户在原画布确认后才保存，不可用其他工具直接改写文件。',
          '截图映射：' + JSON.stringify(payload.screenshots),
          '已授权对象：' + JSON.stringify(accepted.context?.annotations ?? []),
        ].join('\n\n')
        const result = await promptTo(message, sessionId, captures.map(c => c.image))
        if (epoch !== token) return
        if (result?.ok !== true) throw new Error(result?.error?.message ?? '会话没有接受本批要求')
        delivered = true; await poll(requestId, token)
      } catch (error) {
        if (epoch !== token) return
        if (posted && !delivered) {
          try { await callApi('discard', { requestId }) } catch { store.set({ sending: false, aiPhase: '', error: `${describeError(error)}。取消尚未确认，请重试停止请求。` }); return }
        }
        store.set({ annotationBatch: null, pendingRequestId: null, sending: false, aiPhase: '', error: describeError(error) }); persist()
      }
    },
    async resumeAnnotations() {
      const s = store.get(); if (!s.pendingRequestId || s.sending) return
      store.set({ sending: true, error: null, aiPhase: '查询本批方案…' }); await poll(s.pendingRequestId, ++epoch)
    },
    async discardAnnotations() {
      const s = store.get(); ++epoch
      const requestId = s.proposal?.requestId ?? s.pendingRequestId
      if (!requestId) { store.set({ annotationBatch: null, sending: false, aiPhase: '' }); persist(); return }
      store.set({ sending: true, aiPhase: '停止本批请求…' })
      try {
        const result = await callApi('discard', { requestId })
        if (result.status === 'applied') { await saved(result); return }
        store.set({ annotationBatch: null, pendingRequestId: null, proposal: null, sending: false, aiPhase: '', error: null }); persist()
      } catch (error) {
        if (['notFound', 'staleRev'].includes(error.code)) { store.set({ annotationBatch: null, pendingRequestId: null, proposal: null, sending: false, aiPhase: '', error: '旧方案已失效，要求已回到草稿。' }); persist() }
        else store.set({ sending: false, aiPhase: '', error: describeError(error) })
      }
    },
    async confirmAnnotations() {
      const s = store.get(); if (s.sending || s.proposal?.status !== 'ready' || s.previewReady === false) return
      store.set({ sending: true, aiPhase: '保存整批修改…', error: null })
      try { await saved(await callApi('confirm', { requestId: s.proposal.requestId })) }
      catch (error) {
        if (['network', 'badResponse'].includes(error.code)) {
          try { const receipt = await callApi(`proposal?requestId=${encodeURIComponent(s.proposal.requestId)}`); if (receipt.status === 'applied') { await saved(receipt); return } } catch { /* Retain exact request for retry. */ }
        }
        store.set({ sending: false, aiPhase: '', error: describeError(error), ...(['staleFile', 'staleRev', 'staleDeck'].includes(error.code) ? { proposal: { ...s.proposal, status: 'stale' } } : {}) }); persist()
      }
    },
  }
  return { actions, restore, reconcile, persist, signature, annotationBounds, dispose: () => { ++epoch } }
}
export { createAnnotationWorkflow }
