/** File intake shared by the expanded workbench and its collapsed launcher. */
function createPptImport({ React, win = globalThis.window, doc = win?.document ?? globalThis.document } = {}) {
  const MAX_FILE_BYTES = 80 * 1024 * 1024
  const error = (code, message) => Object.assign(new Error(message), { code })
  const windowsPath = value => /^[a-z]:[\\/]/i.test(value) || /^\\\\[^\\/]+[\\/][^\\/]+/.test(value)
  function absolutePath(value) {
    if (typeof value !== 'string' || !value || /[\0\r\n]/.test(value) || /^[a-z]:[\\/]fakepath[\\/]/i.test(value)) return null
    return windowsPath(value) || value.startsWith('/') ? value : null
  }
  const nameOf = path => (windowsPath(path) ? path.split(/[\\/]/) : path.split('/')).at(-1) || '演示文稿.pptx'
  function resolveFilePath(file) {
    if (!file) return null
    try {
      const bridge = win?.__DSH_HOST_PATHS__
      if (typeof bridge?.pathFor === 'function') {
        const path = absolutePath(bridge.pathFor(file))
        if (path) return path
      }
    } catch { /* Web-created File objects can have no backing native path. */ }
    try { return absolutePath(file.path) } catch { return null }
  }
  function parsePath(value) {
    if (typeof value !== 'string') return null
    const text = value.trim()
    if (!text || text.startsWith('#')) return null
    if (/^file:\/\//i.test(text)) {
      try {
        const url = new URL(text)
        if (url.protocol !== 'file:' || url.search || url.hash) return null
        let path = decodeURIComponent(url.pathname)
        if (url.hostname && url.hostname.toLowerCase() !== 'localhost') {
          if (!path.startsWith('/') || !path.slice(1).includes('/')) return null
          path = `\\\\${url.hostname}${path.replace(/\//g, '\\')}`
        } else if (/^\/[a-z]:[\\/]/i.test(path)) path = path.slice(1)
        return absolutePath(path)
      } catch { return null }
    }
    if (/^[a-z][a-z\d+.-]*:/i.test(text) && !/^[a-z]:[\\/]/i.test(text)) return null
    return absolutePath(text)
  }
  function transferPaths(transfer) {
    const paths = [], seen = new Set()
    for (const from of ['text/uri-list', 'text/plain', 'application/x-moz-file']) {
      let raw = ''
      try { raw = transfer?.getData?.(from) ?? '' } catch { /* protected drag mode */ }
      for (const line of String(raw).split(/\r?\n/)) {
        const path = parsePath(line)
        const key = path && (windowsPath(path) ? path.replace(/\\/g, '/').toLowerCase() : path)
        if (!path || seen.has(key)) continue
        seen.add(key); paths.push({ path, name: nameOf(path), from })
      }
    }
    return paths
  }
  function extractDroppedPath(event) {
    const transfer = event?.dataTransfer
    if (!transfer) return null
    let file
    try { file = transfer.files?.[0] ?? transfer.files?.item?.(0) } catch { /* protected mode */ }
    if (file) {
      const path = resolveFilePath(file)
      // File.name is presentation metadata, never a route to a local file.
      if (path) return { path, name: file.name || nameOf(path), from: 'file' }
      return null
    }
    return transferPaths(transfer)[0] ?? null
  }
  function snapshotDrop(event) {
    const transfer = event?.dataTransfer, files = [], paths = []
    if (!transfer) return { files, paths }
    try {
      for (let i = 0; i < (transfer.files?.length ?? 0); i++) {
        const file = transfer.files[i] ?? transfer.files.item?.(i)
        if (file) files.push(file)
      }
    } catch { /* Fall back to getAsFile while the drop event still owns access. */ }
    try {
      for (let i = 0; i < (transfer.items?.length ?? 0); i++) {
        const item = transfer.items[i] ?? transfer.items.item?.(i)
        if (item?.kind !== 'file') continue
        let entry
        try { entry = item.webkitGetAsEntry?.() ?? item.getAsEntry?.() } catch { /* optional metadata */ }
        if (entry?.isDirectory) paths.push({ path: null, name: entry.name ?? '文件夹', from: 'directory' })
      }
      if (!files.length) {
        for (let i = 0; i < (transfer.items?.length ?? 0); i++) {
          const item = transfer.items[i] ?? transfer.items.item?.(i)
          if (item?.kind !== 'file') continue
          let file
          try { file = item.getAsFile?.() } catch { /* unreadable native drag */ }
          if (file) files.push(file)
          else if (!paths.some(path => path.from === 'directory')) paths.push({ path: null, name: '', from: 'unreadable' })
        }
      }
    } catch { /* FileList and string paths remain usable. */ }
    // Never mix a path string with real File objects: the text can describe a
    // different object, and desktop drags commonly expose the same file twice.
    if (!files.length && !paths.length) paths.push(...transferPaths(transfer))
    return { files, paths }
  }
  function validateName(name) {
    if (/\.ppt$/i.test(name)) throw error('oldPpt', '这是旧版 .ppt 文件，请先在 PowerPoint 或 LibreOffice 中另存为 .pptx，再拖入。')
    if (!/\.pptx$/i.test(name)) throw error('unsupportedFile', '只支持 .pptx 演示文稿，请拖入一个 .pptx 文件。')
  }
  function validateFile(file) {
    if (!file || typeof file.name !== 'string') throw error('unreadableFile', '无法读取拖入的文件，请重新拖入，或使用“打开”。')
    validateName(file.name)
    if (!Number.isFinite(file.size) || file.size <= 0) throw error('emptyFile', '该文件为空或无法读取，请检查文件后重试。')
    if (file.size > MAX_FILE_BYTES) throw error('fileTooLarge', '演示文稿超过 80 MiB，无法导入。请减小文件后重试。')
  }
  function validateDrop(snapshot) {
    const files = snapshot?.files ?? [], paths = snapshot?.paths ?? []
    if (paths.some(path => path.from === 'directory')) throw error('directoryNotSupported', '请拖入一个 .pptx 文件，不能拖入文件夹。')
    if (paths.some(path => path.from === 'unreadable')) throw error('unreadableFile', '无法读取拖入的文件，请重新拖入，或使用“打开”。')
    if (files.length > 1 || (!files.length && paths.length > 1)) throw error('multipleFiles', '一次只能打开一份演示文稿，请只拖入一个 .pptx 文件。')
    if (files.length === 1) {
      const file = files[0]
      validateFile(file)
      const path = resolveFilePath(file)
      if (path) { validateName(nameOf(path)); return { kind: 'path', path, name: file.name } }
      return { kind: 'bytes', file, name: file.name }
    }
    if (paths.length === 1) {
      const path = absolutePath(paths[0].path)
      if (!path) throw error('invalidPath', '拖入的内容没有可用文件路径，请重新拖入文件，或使用“打开”。')
      validateName(nameOf(path))
      return { kind: 'path', path, name: paths[0].name || nameOf(path) }
    }
    throw error('noFile', '没有找到可打开的文件，请拖入一个 .pptx 演示文稿。')
  }
  function checkedContent(content, expectedSize) {
    if (typeof content !== 'string' || !content || content.length % 4 || !/^[A-Za-z\d+/]*={0,2}$/.test(content)) throw error('readFailed', '读取文件失败：文件内容不完整，请重试。')
    const padding = content.endsWith('==') ? 2 : content.endsWith('=') ? 1 : 0
    const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'
    if ((padding === 2 && (alphabet.indexOf(content.at(-3)) & 15)) || (padding === 1 && (alphabet.indexOf(content.at(-2)) & 3))) throw error('readFailed', '读取文件失败：文件编码无效，请重试。')
    if (content.length / 4 * 3 - padding !== expectedSize) throw error('readFailed', '读取文件失败：内容长度与文件大小不一致，请重试。')
    return content
  }
  async function readFile(file) {
    validateFile(file)
    const Reader = win?.FileReader ?? globalThis.FileReader
    if (typeof Reader === 'function') {
      return new Promise((resolve, reject) => {
        let reader, settled = false
        const finish = (value, failure) => {
          if (settled) return
          settled = true
          if (reader) reader.onload = reader.onerror = reader.onabort = null
          if (failure) reject(failure); else resolve(value)
        }
        try {
          reader = new Reader()
          reader.onerror = () => finish(null, error('readFailed', '读取文件失败，请确认文件仍可访问后重试。'))
          reader.onabort = () => finish(null, error('readAborted', '文件读取已取消，原文稿未改变。'))
          reader.onload = () => {
            try {
              const result = String(reader.result ?? '')
              const comma = result.indexOf(',')
              if (comma < 0 || !/^data:[^,]*;base64,/i.test(result)) throw error('readFailed', '读取文件失败：无法识别文件内容。')
              finish({ name: file.name, content: checkedContent(result.slice(comma + 1), file.size) })
            } catch (failure) { finish(null, failure) }
          }
          reader.readAsDataURL(file)
        } catch { finish(null, error('readFailed', '读取文件失败，请重试。')) }
      })
    }
    if (typeof file.arrayBuffer !== 'function') throw error('readFailed', '当前环境无法读取文件，请使用“打开”重试。')
    try {
      const bytes = new Uint8Array(await file.arrayBuffer())
      if (bytes.byteLength !== file.size) throw error('readFailed', '读取文件失败：内容长度与文件大小不一致，请重试。')
      const encode = win?.btoa?.bind(win) ?? globalThis.btoa
      if (typeof encode !== 'function') throw error('readFailed', '当前环境无法编码文件内容。')
      const chunks = []
      // Every non-final chunk is a multiple of three. Encoding each bounded
      // chunk separately is canonical and never spreads a whole large file.
      for (let offset = 0; offset < bytes.length; offset += 24576) {
        let binary = ''
        const end = Math.min(bytes.length, offset + 24576)
        for (let at = offset; at < end; at++) binary += String.fromCharCode(bytes[at])
        chunks.push(encode(binary))
      }
      return { name: file.name, content: checkedContent(chunks.join(''), file.size) }
    } catch (failure) { throw failure?.code ? failure : error('readFailed', '读取文件失败，请确认文件仍可访问后重试。') }
  }
  function pickFile() {
    return new Promise((resolve, reject) => {
      let input, timer = null, settled = false
      const setTimer = win?.setTimeout?.bind(win) ?? setTimeout
      const clearTimer = win?.clearTimeout?.bind(win) ?? clearTimeout
      const cleanup = () => {
        if (timer !== null) clearTimer(timer)
        win?.removeEventListener?.('focus', focus)
        input?.removeEventListener?.('change', change); input?.removeEventListener?.('cancel', cancel)
        input?.remove?.()
      }
      const finish = (value, failure) => { if (settled) return; settled = true; cleanup(); if (failure) reject(failure); else resolve(value) }
      const selected = () => input?.files?.[0] ?? input?.files?.item?.(0) ?? null
      const change = () => { const file = selected(); finish(file ? { file, name: file.name } : null) }
      const cancel = () => finish(null)
      const focus = () => {
        if (timer !== null) clearTimer(timer)
        // No file decoding is inside this fallback timer: a change event
        // returns its real File immediately, even when later reading is slow.
        timer = setTimer(() => { const file = selected(); finish(file ? { file, name: file.name } : null) }, 800)
      }
      try {
        input = doc.createElement('input'); input.type = 'file'
        input.accept = '.pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation'
        input.multiple = false; input.style.display = 'none'
        input.addEventListener('change', change); input.addEventListener('cancel', cancel)
        win?.addEventListener?.('focus', focus)
        doc.body.appendChild(input); input.click()
      } catch { finish(null, error('pickerUnavailable', '无法打开文件选择器，请直接把 .pptx 拖入画布。')) }
    })
  }
  function busyReason(state) {
    if (state.annotationBatch || state.pendingRequestId || state.sending || state.proposal) return '请先完成或停止当前 AI 修改请求，再导入另一份文稿。'
    if (state.saving) return '正在保存当前文稿，请保存完成后再导入。'
    if (state.loading || state.pendingImport || state.importing || state.importBusy) return '正在打开演示文稿，请完成后再导入。'
    return null
  }
  function accepts(event) {
    const transfer = event?.dataTransfer
    if (!transfer) return false
    try {
      if ((transfer.files?.length ?? 0) > 0 || Array.from(transfer.types ?? []).includes('Files')) return true
      for (let i = 0; i < (transfer.items?.length ?? 0); i++) if (transfer.items[i]?.kind === 'file') return true
    } catch { /* A known absolute path is still accepted below. */ }
    return transferPaths(transfer).length > 0
  }
  function useDropSurface({ store }) {
    const reset = () => { if (store.get().dragDepth || store.get().dropHint) store.set({ dragDepth: 0, dropHint: null }) }
    React?.useEffect?.(() => {
      win?.addEventListener?.('dragend', reset); win?.addEventListener?.('blur', reset)
      return () => { win?.removeEventListener?.('dragend', reset); win?.removeEventListener?.('blur', reset); reset() }
    }, [store])
    return {
      onDragEnter(event) {
        if (!accepts(event)) return
        event.preventDefault(); event.stopPropagation()
        store.set({ dragDepth: (store.get().dragDepth ?? 0) + 1, dropHint: busyReason(store.get()) })
      },
      onDragOver(event) {
        if (!accepts(event)) return
        event.preventDefault(); event.stopPropagation()
        try { event.dataTransfer.dropEffect = busyReason(store.get()) ? 'none' : 'copy' } catch { /* read-only carrier */ }
      },
      onDragLeave(event) {
        if (!store.get().dragDepth) return
        event.preventDefault(); event.stopPropagation()
        const depth = Math.max(0, store.get().dragDepth - 1)
        store.set({ dragDepth: depth, ...(depth === 0 ? { dropHint: null } : {}) })
      },
      onDrop(event) {
        if (!accepts(event)) return
        event.preventDefault(); event.stopPropagation()
        const snapshot = snapshotDrop(event)
        try {
          validateDrop(snapshot)
          const busy = busyReason(store.get())
          if (busy) throw error('importBusy', busy)
          store.set({ open: true, pendingImport: snapshot, dragDepth: 0, dropHint: null, pptPrompt: null, askPath: false, error: null })
        } catch (failure) { store.set({ open: true, error: failure.message, dragDepth: 0, dropHint: null }) }
      },
    }
  }
  return { resolveFilePath, extractDroppedPath, snapshotDrop, validateDrop, readFile, pickFile, useDropSurface, busyReason, MAX_FILE_BYTES }
}

export { createPptImport }
