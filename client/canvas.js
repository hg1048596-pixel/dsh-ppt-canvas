/** Native-feeling, host-independent canvas. The host owns persistence and mutations. */
function createNativeCanvas(deps) {
  const { React, win, doc, renderUrl, renderShape, SlideView, textEditStyle } = deps
  const h = deps.h ?? React.createElement
  const clamp = deps.clamp ?? ((n, a, b) => Math.min(b, Math.max(a, n)))
  const px = deps.px ?? (n => Math.round(n * 100) / 100)
  const views = new Map()
  const raf = fn => win.requestAnimationFrame ? win.requestAnimationFrame(fn) : win.setTimeout(fn, 16)
  const caf = id => win.cancelAnimationFrame ? win.cancelAnimationFrame(id) : win.clearTimeout(id)
  const editable = node => Boolean(node?.closest?.('input,textarea,select,[contenteditable="true"],[role="textbox"]'))
  const composing = event => event.isComposing || event.nativeEvent?.isComposing || event.keyCode === 229
  const radians = degrees => degrees * Math.PI / 180
  const rotate = (x, y, angle) => ({ x: x * Math.cos(angle) - y * Math.sin(angle), y: x * Math.sin(angle) + y * Math.cos(angle) })
  const handles = ['nw', 'n', 'ne', 'e', 'se', 's', 'sw', 'w']
  const handlePoints = { nw: [0, 0], n: [.5, 0], ne: [1, 0], e: [1, .5], se: [1, 1], s: [.5, 1], sw: [0, 1], w: [0, .5] }
  const find = (deck, id) => {
    if (deps.findShape) return deps.findShape(deck, id)
    const search = list => { for (const item of list ?? []) { if (item.id === id) return item; const child = search(item.children); if (child) return child } return null }
    for (const slide of deck?.slides ?? []) { const result = search(slide.shapes); if (result) return result }
    return null
  }
  const aabb = g => {
    const a = radians(g.rotation || 0)
    const w = Math.abs(g.w * Math.cos(a)) + Math.abs(g.h * Math.sin(a))
    const height = Math.abs(g.w * Math.sin(a)) + Math.abs(g.h * Math.cos(a))
    return { x: g.x + g.w / 2 - w / 2, y: g.y + g.h / 2 - height / 2, w, h: height }
  }
  const overlaps = (a, b) => a.x <= b.x + b.w && a.x + a.w >= b.x && a.y <= b.y + b.h && a.y + a.h >= b.y
  const distanceToSegment = (p, a, b) => {
    const dx = b.x - a.x, dy = b.y - a.y, length = dx * dx + dy * dy
    const t = length ? clamp(((p.x - a.x) * dx + (p.y - a.y) * dy) / length, 0, 1) : 0
    return Math.hypot(p.x - a.x - t * dx, p.y - a.y - t * dy)
  }
  const contains = (shape, point, zoom = 1) => {
    const g = shape.geometry
    if (!g) return false
    const local = rotate(point.x - g.x - g.w / 2, point.y - g.y - g.h / 2, -radians(g.rotation || 0))
    const p = { x: local.x + g.w / 2, y: local.y + g.h / 2 }
    const tolerance = 6 / zoom, lineWidth = Math.max(0, shape.style?.line?.width || 0)
    if (shape.kind === 'line') {
      if (shape.style?.line?.type === 'none') return false
      const a = { x: g.flipH ? g.w : 0, y: g.flipV ? g.h : 0 }
      return distanceToSegment(p, a, { x: g.w - a.x, y: g.h - a.y }) <= tolerance + lineWidth / 2
    }
    const preset = shape.style?.prst
    // Text, images and compound objects remain selectable by their useful
    // interior. Empty, explicitly unfilled geometry is hit by its contour.
    const hollow = (shape.style?.fill?.type === 'none' || shape.style?.fill?.alpha === 0) && !shape.text?.plain?.trim() && !['image', 'table', 'chart', 'group'].includes(shape.kind)
    const strokeTolerance = tolerance + lineWidth / 2
    if (preset === 'ellipse' || preset === 'oval') {
      const rx = g.w / 2, ry = g.h / 2
      if (rx <= 0 || ry <= 0) return false
      const radius = Math.hypot(local.x / rx, local.y / ry)
      // Radial distance expressed in slide pixels, including narrow ellipses.
      const distance = Math.abs(radius - 1) * Math.min(rx, ry)
      return hollow ? distance <= strokeTolerance : radius <= 1 || distance <= tolerance
    }
    if (preset === 'triangle' || preset === 'rtTriangle' || preset === 'diamond') {
      const vertices = preset === 'diamond' ? [{ x: g.w / 2, y: 0 }, { x: g.w, y: g.h / 2 }, { x: g.w / 2, y: g.h }, { x: 0, y: g.h / 2 }]
        : preset === 'rtTriangle' ? [{ x: 0, y: 0 }, { x: g.w, y: g.h }, { x: 0, y: g.h }]
          : [{ x: g.w / 2, y: 0 }, { x: g.w, y: g.h }, { x: 0, y: g.h }]
      if (g.flipH) p.x = g.w - p.x
      if (g.flipV) p.y = g.h - p.y
      let inside = false
      for (let i = 0, j = vertices.length - 1; i < vertices.length; j = i++) {
        const a = vertices[i], b = vertices[j]
        if (distanceToSegment(p, a, b) <= (hollow ? strokeTolerance : tolerance)) return true
        if ((a.y > p.y) !== (b.y > p.y) && p.x < (b.x - a.x) * (p.y - a.y) / (b.y - a.y) + a.x) inside = !inside
      }
      return !hollow && inside
    }
    const radius = clamp(shape.style?.cornerRadius || 0, 0, Math.min(g.w, g.h) / 2)
    if (radius > 0) {
      const x = Math.abs(local.x) - g.w / 2 + radius, y = Math.abs(local.y) - g.h / 2 + radius
      const distance = Math.hypot(Math.max(x, 0), Math.max(y, 0)) + Math.min(Math.max(x, y), 0) - radius
      return hollow ? Math.abs(distance) <= strokeTolerance : distance <= 0
    }
    const inside = p.x >= 0 && p.x <= g.w && p.y >= 0 && p.y <= g.h
    if (hollow) return Math.min(
      distanceToSegment(p, { x: 0, y: 0 }, { x: g.w, y: 0 }), distanceToSegment(p, { x: g.w, y: 0 }, { x: g.w, y: g.h }),
      distanceToSegment(p, { x: g.w, y: g.h }, { x: 0, y: g.h }), distanceToSegment(p, { x: 0, y: g.h }, { x: 0, y: 0 }),
    ) <= strokeTolerance
    return inside || (g.w * zoom < 12 || g.h * zoom < 12) && p.x >= -tolerance && p.x <= g.w + tolerance && p.y >= -tolerance && p.y <= g.h + tolerance
  }
  const hitAt = (slide, point, zoom = 1) => [...(slide?.shapes ?? [])].sort((a, b) => b.z - a.z).find(shape => contains(shape, point, zoom)) ?? null
  const resizeCursor = (handle, angle = 0) => {
    const [x, y] = handlePoints[handle]
    const degrees = (Math.atan2(y - .5, x - .5) * 180 / Math.PI + angle + 360) % 180
    return ['ew-resize', 'nwse-resize', 'ns-resize', 'nesw-resize'][Math.round(degrees / 45) % 4]
  }
  const rectangle = (start, end, w, height) => {
    const x1 = clamp(start.x, 0, w), y1 = clamp(start.y, 0, height)
    const x2 = clamp(end.x, 0, w), y2 = clamp(end.y, 0, height)
    return { x: Math.min(x1, x2), y: Math.min(y1, y2), w: Math.abs(x2 - x1), h: Math.abs(y2 - y1) }
  }
  const union = geometries => {
    if (!geometries.length) return null
    const boxes = geometries.map(aabb)
    const x = Math.min(...boxes.map(g => g.x)), y = Math.min(...boxes.map(g => g.y))
    return { x, y, w: Math.max(...boxes.map(g => g.x + g.w)) - x, h: Math.max(...boxes.map(g => g.y + g.h)) - y, rotation: 0 }
  }
  function snappedMove(bounds, dx, dy, others, width, height, zoom, event = {}) {
    let lock = null
    if (event.shiftKey) { lock = Math.abs(dx) >= Math.abs(dy) ? 'x' : 'y'; if (lock === 'x') dy = 0; else dx = 0 }
    const guides = []
    if (!event.altKey) {
      const candidates = [{ x: 0, y: 0, w: width, h: height }, ...others.map(aabb)]
      for (const axis of ['x', 'y']) {
        if (lock && lock !== axis) continue
        const dimension = axis === 'x' ? 'w' : 'h', delta = axis === 'x' ? dx : dy
        const moving = [bounds[axis] + delta, bounds[axis] + bounds[dimension] / 2 + delta, bounds[axis] + bounds[dimension] + delta]
        let best = 6 / zoom + 1e-8, correction = 0, guide = null
        for (const candidate of candidates) for (const target of [candidate[axis], candidate[axis] + candidate[dimension] / 2, candidate[axis] + candidate[dimension]]) {
          for (const value of moving) if (Math.abs(target - value) < best) { best = Math.abs(target - value); correction = target - value; guide = target }
        }
        if (guide !== null) { if (axis === 'x') dx += correction; else dy += correction; guides.push({ axis, value: guide }) }
      }
    }
    return { dx: px(dx), dy: px(dy), guides }
  }
  function resizedGeometry(g, handle, dx, dy, { aspect = false, center = false } = {}) {
    const delta = rotate(dx, dy, -radians(g.rotation || 0))
    const west = handle.includes('w'), east = handle.includes('e'), north = handle.includes('n'), south = handle.includes('s')
    const factor = center ? 2 : 1
    let w = Math.max(1, g.w + (east ? delta.x : west ? -delta.x : 0) * factor)
    let height = Math.max(1, g.h + (south ? delta.y : north ? -delta.y : 0) * factor)
    if (aspect && g.w > 0 && g.h > 0) {
      const ratio = g.w / g.h
      if ((east || west) && (north || south)) {
        if (Math.abs(w - g.w) / g.w >= Math.abs(height - g.h) / g.h) height = w / ratio
        else w = height * ratio
      } else if (east || west) height = w / ratio
      else w = height * ratio
    }
    const cx = center ? 0 : (west ? -(w - g.w) / 2 : east ? (w - g.w) / 2 : 0)
    const cy = center ? 0 : (north ? -(height - g.h) / 2 : south ? (height - g.h) / 2 : 0)
    const offset = rotate(cx, cy, radians(g.rotation || 0))
    return { ...g, x: px(g.x + g.w / 2 + offset.x - w / 2), y: px(g.y + g.h / 2 + offset.y - height / 2), w: px(w), h: px(height) }
  }

  function NativeCanvas(props) {
    const { store, deck, actions } = props
    const state = React.useSyncExternalStore ? React.useSyncExternalStore(store.subscribe, store.get, store.get) : props.state
    const slide = props.slide ?? deck?.slides?.[state.slideIndex] ?? deck?.slides?.[0]
    const source = state.deck ?? deck
    const sourceSlide = source?.slides?.find(item => item.id === slide?.id) ?? source?.slides?.[state.slideIndex]
    const rootRef = React.useRef(null), wrapRef = React.useRef(null), hostRef = React.useRef(null)
    const inputRef = React.useRef(null), noteInputRef = React.useRef(null)
    const gestureRef = React.useRef(null), commitRef = React.useRef(null), anchorRef = React.useRef(null), restoredViewRef = React.useRef(null)
    const wheelRef = React.useRef({ frame: null, delta: 0, x: 0, y: 0 })
    const textSelectionRef = React.useRef(null), annotationCardRef = React.useRef(null)
    const annotationLocateRef = React.useRef(null)
    const layoutRef = React.useRef(null), viewportLayoutRef = React.useRef(null), centerRef = React.useRef(false), textRef = React.useRef(null), mountedRef = React.useRef(true)
    const latestRef = React.useRef(null), spaceRef = React.useRef(false), compositionRef = React.useRef(false)
    const [temporary, setTemporary] = React.useState(null)
    const [noteRect, setNoteRect] = React.useState(null)
    const [marquee, setMarquee] = React.useState(null)
    const [guides, setGuides] = React.useState([])
    const [textEdit, setTextEdit] = React.useState(null)
    const [error, setError] = React.useState('')
    const [hint, setHint] = React.useState('')
    const [painted, setPainted] = React.useState(null), [failed, setFailed] = React.useState(null)
    const [renderAttempt, setRenderAttempt] = React.useState(0)
    const [renderToken, setRenderToken] = React.useState('')
    const [hoverNote, setHoverNote] = React.useState(null), [space, setSpace] = React.useState(false)
    const [gestureCursor, setGestureCursor] = React.useState(null)
    const [annotationPlacement, setAnnotationPlacement] = React.useState(null)
    const [dimensions, setDimensions] = React.useState({ w: 800, h: 600 })
    const [viewportTick, setViewportTick] = React.useState(0)
    const zoom = clamp(Number(state.zoom) || 1, .2, 4)
    const pageKey = `${source?.file ?? ''}\u0000${slide?.id ?? ''}`
    const width = deck?.slideWidth ?? 960, height = deck?.slideHeight ?? 540
    const readyProposal = state.proposal?.status === 'ready' || state.batchProposal?.status === 'ready'
    const previewing = Boolean(props.readOnly || state.previewing || state.batchPreview || (deck !== source && readyProposal))
    const locked = Boolean(previewing || state.annotationsLocked || state.batchBusy || state.sending || state.pendingRequestId || readyProposal)
    const annotate = state.selectionTool === 'annotate'
    const legacyRegion = state.selectionTool === 'region'
    const hand = state.selectionTool === 'hand'
    const notes = (state.annotations ?? []).filter(note => note.slideId === slide?.id && !['deleted', 'archived'].includes(note.status))
    const editingNote = notes.find(note => note.annotationId === state.editingAnnotationId)
    const activeNote = notes.find(note => note.annotationId === state.activeAnnotationId)
    const selected = (state.selectedIds ?? []).map(id => (slide?.shapes ?? []).find(shape => shape.id === id)).filter(Boolean)
    const hoveredShape = !annotate && !legacyRegion && !hand && !locked ? (slide?.shapes ?? []).find(shape => shape.id === state.hoverId && !(state.selectedIds ?? []).includes(shape.id)) : null
    const geometryMap = {
      ...(state.geometryPreview?.id && !previewing ? { [state.geometryPreview.id]: state.geometryPreview.geometry } : {}),
      ...(temporary?.pageKey === pageKey ? temporary.geometry : {}),
    }
    const editingTextId = textEdit?.file === source?.file && textEdit?.slideId === slide?.id ? textEdit.id : null
    const visualSlide = Object.keys(geometryMap).length || editingTextId
      ? { ...slide, shapes: slide.shapes.map(shape => ({ ...shape,
        ...(geometryMap[shape.id] ? { geometry: { ...shape.geometry, ...geometryMap[shape.id] } } : {}),
        ...(shape.id === editingTextId ? { text: { ...shape.text, plain: '', paragraphs: [] } } : {}),
      })) }
      : slide
    const visualSelected = selected.map(shape => geometryMap[shape.id] ? { ...shape, geometry: { ...shape.geometry, ...geometryMap[shape.id] } } : shape)
    const selectionBox = visualSelected.length === 1 ? visualSelected[0].geometry : union(visualSelected.map(shape => shape.geometry))
    const renderKey = `${deck?.file}|${slide?.id}|${deck?.rev}|${deck?.deckFingerprint ?? ''}|${props.renderRequest?.requestId ?? ''}|${renderAttempt}`
    const pageNumber = (deck?.slides?.indexOf(slide) ?? 0) + 1
    // Presentation-only overrides (the source store may prefer DOM rendering)
    // must still force an exact, request-bound candidate preview.
    const pngBase = (props.state?.renderMode ?? state.renderMode) !== 'dom' && typeof renderUrl === 'function'
      ? renderUrl({ page: pageNumber, width: Math.round(Math.max(960, width * 2)), rev: props.renderRequest?.rev ?? deck.rev, file: deck.file, fingerprint: props.renderRequest?.fingerprint ?? deck.deckFingerprint, requestId: props.renderRequest?.requestId, deck, candidate: previewing }) : null
    const tokenizedPng = pngBase && renderToken && !/[?&]t=/.test(pngBase) ? `${pngBase}${pngBase.includes('?') ? '&' : '?'}t=${encodeURIComponent(renderToken)}` : pngBase
    const png = tokenizedPng && renderAttempt ? `${tokenizedPng}${tokenizedPng.includes('?') ? '&' : '?'}canvasAttempt=${renderAttempt}` : tokenizedPng
    const showPng = Boolean(png && painted === renderKey && failed !== renderKey && !Object.keys(geometryMap).length && !editingTextId)
    // A scrollable margin on BOTH sides is essential. Centering a small slide
    // at scrollLeft=0 would require a negative (clamped) scroll to keep an
    // off-center pointer anchored when zooming in.
    const left = Math.max(256, dimensions.w), top = Math.max(256, dimensions.h)
    const stageW = width * zoom + left * 2, stageH = height * zoom + top * 2
    latestRef.current = { state, actions, deck, source, slide, sourceSlide, zoom, pageKey, locked, width, height, left, top, renderKey }
    textRef.current = textEdit

    const focusCanvas = () => hostRef.current?.focus?.({ preventScroll: true })
    const describe = failure => deps.describeError?.(failure) ?? failure?.message ?? String(failure)
    const point = event => {
      const box = hostRef.current?.getBoundingClientRect()
      return box ? { x: (event.clientX - box.left) / latestRef.current.zoom, y: (event.clientY - box.top) / latestRef.current.zoom } : { x: 0, y: 0 }
    }
    const report = failure => { if (mountedRef.current) setError(describe(failure)) }
    const saveView = () => {
      const current = latestRef.current, wrap = wrapRef.current, host = hostRef.current
      if (!wrap || !host || restoredViewRef.current) return
      const box = host.getBoundingClientRect(), bounds = wrap.getBoundingClientRect()
      views.set(current.pageKey, { zoom: current.zoom,
        cx: (bounds.left + wrap.clientWidth / 2 - box.left) / current.zoom,
        cy: (bounds.top + wrap.clientHeight / 2 - box.top) / current.zoom,
        mode: layoutRef.current?.mode ?? 'manual' })
    }
    const zoomAt = (next, clientX, clientY, wheelAnchor) => {
      const current = latestRef.current, wrap = wrapRef.current, host = hostRef.current
      if (!wrap || !host || gestureRef.current) return
      const bounds = wrap.getBoundingClientRect(), box = host.getBoundingClientRect()
      clientX ??= bounds.left + wrap.clientWidth / 2
      clientY ??= bounds.top + wrap.clientHeight / 2
      if (!wheelAnchor) wheelRef.current.anchor = null
      anchorRef.current = { x: wheelAnchor?.x ?? (clientX - box.left) / current.zoom, y: wheelAnchor?.y ?? (clientY - box.top) / current.zoom, clientX, clientY }
      centerRef.current = false
      layoutRef.current = { ...layoutRef.current, mode: 'manual' }
      // Keep the real scale continuous. Rounding each hardware wheel delta
      // creates a dead zone for a trackpad's small, frequent events.
      const value = clamp(next, .2, 4)
      if (value === current.zoom) { anchorRef.current = null; return }
      store.set({ zoom: value })
      deps.savePrefs?.({ zoom: value })
    }
    const fit = () => {
      const wrap = wrapRef.current
      if (!wrap) return
      anchorRef.current = null
      wheelRef.current.anchor = null
      restoredViewRef.current = null
      centerRef.current = true
      layoutRef.current = { ...layoutRef.current, mode: 'fit' }
      store.set({ zoom: px(clamp(Math.min((wrap.clientWidth - 96) / width, (wrap.clientHeight - 96) / height, 1), .2, 4)) })
      const key = latestRef.current.pageKey
      raf(() => {
        if (latestRef.current.pageKey !== key || layoutRef.current?.mode !== 'fit') return
        const canvas = hostRef.current, viewport = wrapRef.current
        if (!canvas || !viewport) return
        const box = canvas.getBoundingClientRect(), bounds = viewport.getBoundingClientRect()
        viewport.scrollLeft += box.left + box.width / 2 - bounds.left - viewport.clientWidth / 2
        viewport.scrollTop += box.top + box.height / 2 - bounds.top - viewport.clientHeight / 2
        centerRef.current = false
        saveView()
      })
    }

    React.useLayoutEffect(() => {
      const wrap = wrapRef.current
      if (!wrap) return
      const cached = views.get(pageKey)
      layoutRef.current = { key: pageKey, mode: cached?.mode ?? 'fit' }
      if (cached) {
        centerRef.current = false
        restoredViewRef.current = { ...cached, key: pageKey }
        store.set({ zoom: cached.zoom })
      } else fit()
      setTemporary(null); setNoteRect(null); setError(''); setHint('')
      return () => { gestureRef.current?.cancel?.() }
    }, [pageKey])
    React.useLayoutEffect(() => {
      const wrap = wrapRef.current
      if (!wrap) return
      const measure = () => {
        const next = { w: wrap.clientWidth, h: wrap.clientHeight }
        if (!next.w || !next.h) return
        setDimensions(old => old.w === next.w && old.h === next.h ? old : next)
        if (layoutRef.current?.mode === 'fit') fit()
      }
      measure()
      const observer = win.ResizeObserver ? new win.ResizeObserver(measure) : null
      observer?.observe(wrap)
      win.addEventListener('resize', measure)
      return () => { observer?.disconnect(); win.removeEventListener('resize', measure) }
    }, [width, height, pageKey])
    React.useLayoutEffect(() => {
      const anchor = anchorRef.current, host = hostRef.current, wrap = wrapRef.current, restored = restoredViewRef.current
      const previous = viewportLayoutRef.current
      if (restored?.key === pageKey && wrap) {
        if (zoom !== restored.zoom) return
        wrap.scrollLeft = left + restored.cx * zoom - wrap.clientWidth / 2
        wrap.scrollTop = top + restored.cy * zoom - wrap.clientHeight / 2
        restoredViewRef.current = null
      } else if (anchor && host && wrap) {
        const bounds = host.getBoundingClientRect()
        wrap.scrollLeft += bounds.left + anchor.x * zoom - anchor.clientX
        wrap.scrollTop += bounds.top + anchor.y * zoom - anchor.clientY
        anchorRef.current = null
      } else if (centerRef.current && host && wrap) {
        wrap.scrollLeft = left + width * zoom / 2 - wrap.clientWidth / 2
        wrap.scrollTop = top + height * zoom / 2 - wrap.clientHeight / 2
      } else if (wrap && previous?.key === pageKey && (previous.w !== dimensions.w || previous.h !== dimensions.h || previous.zoom !== zoom)) {
        const x = (wrap.scrollLeft + previous.w / 2 - previous.left) / previous.zoom
        const y = (wrap.scrollTop + previous.h / 2 - previous.top) / previous.zoom
        wrap.scrollLeft = left + x * zoom - wrap.clientWidth / 2
        wrap.scrollTop = top + y * zoom - wrap.clientHeight / 2
      }
      viewportLayoutRef.current = { key: pageKey, w: dimensions.w, h: dimensions.h, left, top, zoom }
      saveView()
    }, [zoom, stageW, stageH, pageKey])
    React.useEffect(() => {
      const command = state.canvasCommand
      if (command?.type === 'fit') fit()
      else if (command?.type === 'zoom') zoomAt(command.zoom)
      else if (command?.type === 'retry-render') { setPainted(null); setFailed(null); setRenderAttempt(n => n + 1) }
    }, [state.canvasCommand])
    React.useLayoutEffect(() => {
      if (props.renderRequest && store.get().proposal?.requestId === props.renderRequest.requestId) store.set({ previewReady: false, previewError: null })
    }, [renderKey])
    React.useEffect(() => {
      if (!pngBase || !(deps.callApi ?? deps.api)) return
      let active = true
      Promise.resolve((deps.callApi ?? deps.api)('status')).then(status => {
        if (active && status.file === source.file && typeof status.renderToken === 'string') setRenderToken(status.renderToken)
      }).catch(() => { /* The image/error state remains visible and retryable. */ })
      return () => { active = false }
    }, [source.file, Boolean(pngBase)])
    const renderStatus = Object.keys(geometryMap).length || editingTextId ? 'direct' : !png ? 'dom' : failed === renderKey ? 'fallback' : painted === renderKey ? 'precise' : 'loading'
    React.useEffect(() => { store.set({ canvasRenderStatus: renderStatus }) }, [renderStatus, renderKey])
    React.useEffect(() => {
      if (temporary && !commitRef.current && (deck.rev !== temporary.baseRev || deck.deckFingerprint !== temporary.fingerprint)) setTemporary(null)
    }, [deck.rev, deck.deckFingerprint, temporary])
    React.useEffect(() => {
      const node = wrapRef.current
      if (!node) return
      const pending = wheelRef.current
      const applyDelta = () => {
        const amount = pending.delta
        pending.delta = 0
        const next = clamp((store.get().zoom ?? latestRef.current.zoom) * Math.exp(-amount * .0015), .2, 4)
        pending.expectedZoom = next
        zoomAt(next, pending.x, pending.y, pending.anchor)
      }
      const drain = () => {
        pending.frame = null
        if (!pending.delta) return
        applyDelta()
        pending.frame = raf(drain)
      }
      const wheel = event => {
        if (!event.ctrlKey && !event.metaKey) { wheelRef.current.anchor = null; return }
        if (editable(event.target)) return
        event.preventDefault()
        if (gestureRef.current) return
        const delta = event.deltaY * (event.deltaMode === 1 ? 16 : event.deltaMode === 2 ? node.clientHeight : 1)
        const now = win.performance?.now?.() ?? Date.now()
        if (!pending.anchor || now - pending.at > 240 || Math.hypot(pending.x - event.clientX, pending.y - event.clientY) > 1 || Math.abs((store.get().zoom ?? latestRef.current.zoom) - pending.expectedZoom) > 1e-10) {
          const box = hostRef.current.getBoundingClientRect(), current = latestRef.current
          pending.anchor = { x: (event.clientX - box.left) / current.zoom, y: (event.clientY - box.top) / current.zoom }
          pending.expectedZoom = store.get().zoom ?? current.zoom
        }
        pending.at = now
        pending.delta += delta; pending.x = event.clientX; pending.y = event.clientY
        if (pending.frame === null) {
          applyDelta()
          pending.frame = raf(drain)
        }
      }
      node.addEventListener('wheel', wheel, { passive: false })
      return () => { node.removeEventListener('wheel', wheel); if (wheelRef.current.frame !== null) caf(wheelRef.current.frame); wheelRef.current = { frame: null, delta: 0, x: 0, y: 0 } }
    }, [pageKey])
    React.useEffect(() => {
      mountedRef.current = true
      const releaseSpace = event => { if (event.type === 'blur' || event.code === 'Space' || event.key === ' ') { spaceRef.current = false; setSpace(false) } }
      win.addEventListener('keyup', releaseSpace)
      win.addEventListener('blur', releaseSpace)
      return () => { mountedRef.current = false; gestureRef.current?.cancel?.(); win.removeEventListener('keyup', releaseSpace); win.removeEventListener('blur', releaseSpace) }
    }, [])
    const rememberAnnotationSelection = input => {
      if (!input || !store.get().editingAnnotationId) return
      const saved = { annotationId: store.get().editingAnnotationId, start: input.selectionStart, end: input.selectionEnd, direction: input.selectionDirection ?? 'none' }
      const old = store.get().annotationEditorSelection
      if (!old || Object.keys(saved).some(key => saved[key] !== old[key])) store.set({ annotationEditorSelection: saved })
    }
    React.useLayoutEffect(() => {
      if (!editingNote || locked || !rootRef.current || !hostRef.current || !wrapRef.current) {
        setAnnotationPlacement(previous => previous === null ? previous : null)
        return
      }
      const root = rootRef.current, workspace = root.closest('.dsh-ppt-workspace') ?? root
      const rootBounds = root.getBoundingClientRect(), wrapBounds = wrapRef.current.getBoundingClientRect(), hostBounds = hostRef.current.getBoundingClientRect()
      const available = { left: wrapBounds.left + 8, top: wrapBounds.top + 8, right: wrapBounds.right - 8, bottom: wrapBounds.bottom - 8 }
      const side = workspace.querySelector('.dsh-ppt-workspace-side')?.getBoundingClientRect()
      if (side && side.left < available.right && side.right > available.left && side.bottom > available.top && side.top < available.bottom) available.right = side.left - 12
      const anchor = noteGeometry(editingNote)
      const cardWidth = 280, cardHeight = annotationCardRef.current?.getBoundingClientRect().height || 210, gap = 12
      let next = null
      if (workspace.getBoundingClientRect().width >= 900 && anchor) {
        const rect = aabb(anchor), x = hostBounds.left + rect.x * zoom, y = hostBounds.top + rect.y * zoom
        const w = rect.w * zoom, height = rect.h * zoom
        const clampY = candidate => clamp(candidate, available.top, Math.max(available.top, available.bottom - cardHeight))
        const clampX = candidate => clamp(candidate, available.left, Math.max(available.left, available.right - cardWidth))
        const candidates = [{ x: x + w + gap, y: clampY(y) }, { x: x - cardWidth - gap, y: clampY(y) },
          { x: clampX(x), y: y + height + gap }, { x: clampX(x), y: y - cardHeight - gap }]
        const chosen = candidates.find(candidate => candidate.x >= available.left && candidate.x + cardWidth <= available.right && candidate.y >= available.top && candidate.y + cardHeight <= available.bottom &&
          (candidate.x >= x + w + gap || candidate.x + cardWidth <= x - gap || candidate.y >= y + height + gap || candidate.y + cardHeight <= y - gap))
        if (chosen) next = { id: editingNote.annotationId, x: chosen.x - rootBounds.left, y: chosen.y - rootBounds.top, height: cardHeight }
      }
      const placement = next ? 'canvas' : 'sidebar'
      if (store.get().annotationEditorPlacement !== placement) {
        const focused = doc.activeElement
        if (focused?.matches?.('.dsh-ppt-annotation-input,.dsh-ppt-annotation-requirement')) rememberAnnotationSelection(focused)
        store.set({ annotationEditorPlacement: placement, ...(placement === 'sidebar' ? { rightOpen: true, rightTab: 'annotations' } : {}) })
      }
      setAnnotationPlacement(previous => previous?.id === next?.id && previous?.x === next?.x && previous?.y === next?.y && previous?.height === next?.height ? previous : next)
    }, [state.editingAnnotationId, state.annotationFocusRequest?.seq, locked, dimensions.w, dimensions.h, zoom, viewportTick, state.rightOpen, editingNote?.target, noteRect])
    React.useLayoutEffect(() => {
      if (!editingNote || locked || state.annotationEditorPlacement !== 'canvas' || annotationPlacement?.id !== editingNote.annotationId) return
      const input = noteInputRef.current
      if (!input) return
      const saved = store.get().annotationEditorSelection
      input.focus({ preventScroll: true })
      if (saved?.annotationId === editingNote.annotationId) input.setSelectionRange(saved.start, saved.end, saved.direction)
      else input.setSelectionRange(input.value.length, input.value.length)
    }, [state.editingAnnotationId, state.annotationEditorPlacement, state.annotationFocusRequest?.seq, annotationPlacement?.id, locked])
    React.useEffect(() => {
      if (!annotationCardRef.current || !win.ResizeObserver) return
      const observer = new win.ResizeObserver(() => setViewportTick(value => value + 1))
      observer.observe(annotationCardRef.current)
      return () => observer.disconnect()
    }, [state.editingAnnotationId, state.annotationEditorPlacement])
    React.useLayoutEffect(() => {
      if (!textEdit) return
      const input = inputRef.current
      input?.focus?.({ preventScroll: true })
      const intent = textSelectionRef.current
      if (input && intent?.id === textEdit.id) {
        textSelectionRef.current = null
        if (intent.point) {
          // A temporary DOM mirror lets Chromium use its own line wrapping and
          // font metrics to map the original double-click to a text offset.
          const mirror = doc.createElement('div'), computed = win.getComputedStyle(input)
          mirror.style.cssText = input.style.cssText
          for (const property of ['font', 'fontFamily', 'fontSize', 'fontWeight', 'fontStyle', 'lineHeight', 'letterSpacing', 'textAlign', 'padding', 'boxSizing', 'whiteSpace', 'wordBreak']) mirror.style[property] = computed[property]
          Object.assign(mirror.style, { position: 'absolute', zIndex: '9999', opacity: '0', pointerEvents: 'auto', overflow: 'hidden', resize: 'none' })
          mirror.textContent = textEdit.value || '\u200b'; input.parentNode.appendChild(mirror)
          let offset = 0
          try {
            const position = doc.caretPositionFromPoint?.(intent.point.x, intent.point.y)
            const range = !position && doc.caretRangeFromPoint?.(intent.point.x, intent.point.y)
            const node = position?.offsetNode ?? range?.startContainer
            if (node === mirror.firstChild) offset = position?.offset ?? range.startOffset
          } finally { mirror.remove() }
          offset = clamp(offset, 0, textEdit.value.length)
          const Segmenter = win.Intl?.Segmenter ?? globalThis.Intl?.Segmenter
          let start = offset, end = offset
          if (Segmenter) {
            const segments = [...new Segmenter(undefined, { granularity: 'word' }).segment(textEdit.value)]
            const segment = segments.find(part => offset >= part.index && offset < part.index + part.segment.length)
              ?? segments.find(part => offset === part.index + part.segment.length && part.isWordLike)
            if (segment) { start = segment.index; end = start + segment.segment.length }
          } else {
            while (start > 0 && /[\p{L}\p{N}_]/u.test(textEdit.value[start - 1])) start--
            while (end < textEdit.value.length && /[\p{L}\p{N}_]/u.test(textEdit.value[end])) end++
          }
          input.setSelectionRange(start, end)
        } else input.setSelectionRange(textEdit.value.length, textEdit.value.length)
      }
    }, [textEdit?.id, textEdit?.error])
    React.useEffect(() => {
      if (!activeNote || !hostRef.current || !wrapRef.current) return
      const focus = state.annotationFocusRequest, previous = annotationLocateRef.current
      if (previous?.id === activeNote.annotationId && previous?.seq === focus?.seq) return
      annotationLocateRef.current = { id: activeNote.annotationId, seq: focus?.seq }
      const rect = noteGeometry(activeNote), wrap = wrapRef.current
      if (!rect) return
      const box = hostRef.current.getBoundingClientRect(), bounds = wrap.getBoundingClientRect()
      const x = box.left + rect.x * zoom, y = box.top + rect.y * zoom
      let dx = 0, dy = 0
      if (rect.w * zoom > wrap.clientWidth - 96) dx = x + rect.w * zoom / 2 - bounds.left - wrap.clientWidth / 2
      else if (x < bounds.left + 48) dx = x - bounds.left - 48
      else if (x + rect.w * zoom > bounds.right - 48) dx = x + rect.w * zoom - bounds.right + 48
      if (rect.h * zoom > wrap.clientHeight - 96) dy = y + rect.h * zoom / 2 - bounds.top - wrap.clientHeight / 2
      else if (y < bounds.top + 48) dy = y - bounds.top - 48
      else if (y + rect.h * zoom > bounds.bottom - 48) dy = y + rect.h * zoom - bounds.bottom + 48
      if (dx || dy) { wrap.scrollLeft += dx; wrap.scrollTop += dy }
    }, [state.activeAnnotationId, state.annotationFocusRequest?.seq, pageKey])

    function beginGesture(event, handlers) {
      const wheel = wheelRef.current
      if (wheel.frame !== null) caf(wheel.frame)
      wheel.frame = null; wheel.delta = 0; wheel.anchor = null
      gestureRef.current?.cancel?.()
      event.preventDefault(); event.stopPropagation()
      const pointerId = event.pointerId
      let frame = null, last = null, done = false
      const flush = () => { if (frame !== null) caf(frame); frame = null; if (last) { const value = last; last = null; handlers.move?.(value) } }
      const cleanup = () => {
        done = true
        if (frame !== null) caf(frame)
        win.removeEventListener('pointermove', move); win.removeEventListener('pointerup', up)
        win.removeEventListener('pointercancel', cancel); win.removeEventListener('blur', cancel); win.removeEventListener('keydown', key, true)
        try { hostRef.current?.releasePointerCapture?.(pointerId) } catch { /* already released */ }
        gestureRef.current = null
        setGestureCursor(null)
      }
      const drain = () => {
        frame = null
        if (!last || done) return
        flush()
        frame = raf(drain)
      }
      const move = next => {
        if (next.pointerId !== pointerId || done) return
        last = next
        // Respond to isolated events immediately. Coalesce bursts to the latest
        // pointer position until the next paint, including the final pointerup.
        if (frame === null) {
          flush()
          frame = raf(drain)
        }
      }
      const up = next => { if (next.pointerId !== pointerId || done) return; last = next; flush(); cleanup(); handlers.end?.(next) }
      const cancel = () => { if (done) return; cleanup(); handlers.cancel?.(); setGuides([]); setMarquee(null) }
      const key = next => { if (next.key === 'Escape') { next.preventDefault(); next.stopPropagation(); cancel() } }
      gestureRef.current = { cancel }
      setGestureCursor(handlers.cursor ?? 'move')
      try { hostRef.current?.setPointerCapture?.(pointerId) } catch { /* synthetic events and canceled pointers */ }
      win.addEventListener('pointermove', move); win.addEventListener('pointerup', up)
      win.addEventListener('pointercancel', cancel); win.addEventListener('blur', cancel); win.addEventListener('keydown', key, true)
      return cancel
    }
    async function mutate(ops, label, geometry) {
      if (!ops.length || latestRef.current.locked) { setTemporary(null); return false }
      const before = store.get().deck, token = {}
      commitRef.current = token
      if (geometry) setTemporary({ pageKey, geometry, baseRev: before.rev, fingerprint: before.deckFingerprint })
      try {
        const result = await actions.manual(ops, label, { errorScope: 'local' })
        if (result === false || result?.ok === false) throw new Error(result?.error?.message ?? '保存失败，请重试')
        if (result === undefined && store.get().deck === before) throw new Error('修改尚未保存，请重试')
        if (mountedRef.current) setError('')
        return true
      } catch (failure) { report(failure); if (mountedRef.current) setTemporary(null); return false }
      finally {
        if (commitRef.current === token) commitRef.current = null
        const current = store.get().deck
        if (mountedRef.current && geometry && (current?.rev !== before.rev || current?.deckFingerprint !== before.deckFingerprint)) {
          // DOM renders the latest bytes until the matching PNG, never the old position.
          setTemporary(previous => previous ? { ...previous, baseRev: before.rev, fingerprint: before.deckFingerprint } : null)
        }
      }
    }
    function startPan(event) {
      const wrap = wrapRef.current, x = event.clientX, y = event.clientY, scrollX = wrap.scrollLeft, scrollY = wrap.scrollTop
      beginGesture(event, {
        cursor: 'grabbing',
        move: next => { wrap.scrollLeft = scrollX - (next.clientX - x); wrap.scrollTop = scrollY - (next.clientY - y); setViewportTick(n => n + 1) },
        end: saveView,
        cancel: () => { wrap.scrollLeft = scrollX; wrap.scrollTop = scrollY; saveView() },
      })
    }
    function startMove(event, shapes, click) {
      const start = point(event), bounds = union(shapes.map(shape => shape.geometry))
      const originals = new Map(shapes.map(shape => [shape.id, { ...shape.geometry }]))
      const others = slide.shapes.filter(shape => !originals.has(shape.id)).map(shape => shape.geometry)
      let moved = false, final = { dx: 0, dy: 0 }, geometry = null
      beginGesture(event, {
        cursor: 'move',
        move: next => {
          const p = point(next), dx = p.x - start.x, dy = p.y - start.y
          if (!moved && Math.hypot(dx, dy) * zoom < 3) return
          moved = true
          final = snappedMove(bounds, dx, dy, others, width, height, zoom, next)
          geometry = Object.fromEntries([...originals].map(([id, g]) => [id, { ...g, x: px(g.x + final.dx), y: px(g.y + final.dy) }]))
          setTemporary({ pageKey, geometry, baseRev: deck.rev, fingerprint: deck.deckFingerprint }); setGuides(final.guides)
        },
        end: () => {
          setGuides([])
          if (moved && (final.dx || final.dy)) void mutate(shapes.map(shape => ({ op: 'move', id: shape.id, dx: final.dx, dy: final.dy })), '移动元素', geometry)
          else { setTemporary(null); click?.() }
        },
        cancel: () => setTemporary(null),
      })
    }
    function startResize(event, shape, handle) {
      if (locked || commitRef.current) return
      const start = point(event), original = { ...shape.geometry }
      let geometry = original, moved = false
      beginGesture(event, {
        cursor: resizeCursor(handle, original.rotation),
        move: next => {
          const p = point(next)
          if (!moved && Math.hypot(p.x - start.x, p.y - start.y) * zoom < 3) return
          moved = true
          geometry = resizedGeometry(original, handle, p.x - start.x, p.y - start.y, { aspect: shape.kind === 'image' ? !next.shiftKey : next.shiftKey, center: next.altKey })
          setTemporary({ pageKey, geometry: { [shape.id]: geometry }, baseRev: deck.rev, fingerprint: deck.deckFingerprint })
        },
        end: () => { if (moved) void mutate([{ op: 'setGeometry', id: shape.id, x: geometry.x, y: geometry.y, w: geometry.w, h: geometry.h }], '调整大小', { [shape.id]: geometry }); else setTemporary(null) },
        cancel: () => setTemporary(null),
      })
    }
    function startRotate(event, shape) {
      if (locked || commitRef.current) return
      const g = shape.geometry, cx = g.x + g.w / 2, cy = g.y + g.h / 2, p = point(event)
      const start = Math.atan2(p.y - cy, p.x - cx)
      let rotation = g.rotation || 0, moved = false
      beginGesture(event, {
        cursor: 'grabbing',
        move: next => {
          const current = point(next)
          rotation = ((g.rotation || 0) + (Math.atan2(current.y - cy, current.x - cx) - start) * 180 / Math.PI + 720) % 360
          if (next.shiftKey) rotation = Math.round(rotation / 15) * 15
          rotation = px(rotation); moved = true
          setTemporary({ pageKey, geometry: { [shape.id]: { ...g, rotation } }, baseRev: deck.rev, fingerprint: deck.deckFingerprint })
          setHint(`${rotation}°`)
        },
        end: () => { setHint(''); if (moved) void mutate([{ op: 'setGeometry', id: shape.id, rotation }], '旋转元素', { [shape.id]: { ...g, rotation } }); else setTemporary(null) },
        cancel: () => { setTemporary(null); setHint('') },
      })
    }
    function createNote(target) {
      if (locked) return
      if (state.editingAnnotationId) actions.finishAnnotation?.(state.editingAnnotationId)
      const current = store.get()
      const existing = !current.reanchorAnnotationId && target.kind === 'element' ? (current.annotations ?? []).find(note => note.slideId === sourceSlide?.id && note.target?.kind === 'element' && note.target.elementId === target.elementId && !['applied', 'orphaned'].includes(note.status)) : null
      if (existing) { actions.focusAnnotation?.(existing.annotationId); store.set({ activeAnnotationId: existing.annotationId, editingAnnotationId: existing.annotationId }); return }
      const result = actions.createAnnotation?.({ slideId: sourceSlide?.id ?? slide.id, target })
      Promise.resolve(result).then(note => {
        if (!mountedRef.current) return
        const id = typeof note === 'string' ? note : note?.annotationId
        if (id) store.set({ activeAnnotationId: id, editingAnnotationId: id })
      }).catch(report)
    }
    function onPointerDown(event) {
      if (editable(event.target) || event.target?.closest?.('[data-native-control]')) return
      if (event.button === 1 || (event.button === 0 && (spaceRef.current || hand))) { focusCanvas(); startPan(event); return }
      if (event.button !== 0) return
      focusCanvas()
      if (locked || commitRef.current || textRef.current?.saving) return
      const start = point(event), shape = hitAt(slide, start, zoom)
      if (annotate || legacyRegion) {
        if (annotate && store.get().editingAnnotationId) actions.finishAnnotation?.(store.get().editingAnnotationId)
        let final = null, moved = false
        beginGesture(event, {
          move: next => { const p = point(next); moved = moved || Math.hypot(p.x - start.x, p.y - start.y) * zoom >= 3; if (moved) { final = rectangle(start, p, width, height); setMarquee(final) } },
          end: () => {
            setMarquee(null)
            if (moved && final?.w * zoom >= 3 && final?.h * zoom >= 3) {
              if (legacyRegion) store.set({ region: final, regionCapture: null, selectedIds: slide.shapes.filter(item => overlaps(aabb(item.geometry), final)).map(item => item.id) })
              else createNote({ kind: 'region', rect: final })
            } else if (shape && annotate) createNote({ kind: 'element', elementId: shape.id })
            else if (legacyRegion) store.set({ region: null, selectedIds: [] })
            else setHint('在对象上单击，或拖出需要修改的区域')
          },
          cancel: () => setMarquee(null),
        })
        return
      }
      const additive = event.shiftKey || event.ctrlKey || event.metaKey
      if (shape) {
        const current = store.get().selectedIds ?? []
        // Defer removing a selected item until pointer-up: Shift-drag of an
        // existing selection means axis-lock, while Shift-click toggles it.
        const toggleOff = additive && current.includes(shape.id)
        const next = additive ? current.includes(shape.id) ? current : [...current, shape.id] : current.includes(shape.id) ? current : [shape.id]
        store.set({ selectedIds: next, activeAnnotationId: null })
        startMove(event, slide.shapes.filter(item => next.includes(item.id)), toggleOff ? () => store.set({ selectedIds: current.filter(id => id !== shape.id) }) : null)
      } else {
        const previous = store.get().selectedIds ?? [], base = additive ? previous : []
        if (!additive) store.set({ selectedIds: [] })
        let final = null
        beginGesture(event, {
          move: next => { const p = point(next); if (Math.hypot(p.x - start.x, p.y - start.y) * zoom < 3) return; final = rectangle(start, p, width, height); setMarquee(final) },
          end: () => { setMarquee(null); if (final) store.set({ selectedIds: [...new Set([...base, ...slide.shapes.filter(item => overlaps(aabb(item.geometry), final)).map(item => item.id)])] }) },
          cancel: () => { setMarquee(null); store.set({ selectedIds: previous }) },
        })
      }
    }
    function editShape(shape, clickedPoint) {
      if (locked || !shape?.text || textRef.current?.saving) return
      store.set({ selectedIds: [shape.id], editingId: shape.id })
      textSelectionRef.current = { id: shape.id, point: clickedPoint ?? null }
      setTextEdit({ id: shape.id, file: source.file, slideId: sourceSlide.id, value: shape.text.plain ?? '', original: shape.text.plain ?? '', saving: false, error: '' })
    }
    async function commitText({ returnFocus = false } = {}) {
      const current = textRef.current
      if (!current || current.saving || compositionRef.current) return
      if (current.value === current.original) {
        const owned = doc.activeElement === inputRef.current
        textRef.current = null; setTextEdit(null); store.set({ editingId: null })
        if (returnFocus && owned) focusCanvas()
        return
      }
      if (store.get().deck?.file !== current.file || !find(store.get().deck, current.id)) {
        setTextEdit({ ...current, error: '文稿或对象已变化。输入仍保留，请复制内容后重新打开对象。' }); return
      }
      const originalInput = inputRef.current
      let mayReturnFocus = returnFocus && doc.activeElement === originalInput
      const yieldFocus = event => { if (event.target !== originalInput) mayReturnFocus = false }
      if (returnFocus) { doc.addEventListener('pointerdown', yieldFocus, true); doc.addEventListener('focusin', yieldFocus, true) }
      textRef.current = { ...current, saving: true, error: '' }
      setTextEdit(textRef.current)
      const success = await mutate([{ op: 'setText', id: current.id, paragraphs: current.value.split('\n').map(text => ({ runs: [{ text }] })) }], '编辑文字')
      if (returnFocus) { doc.removeEventListener('pointerdown', yieldFocus, true); doc.removeEventListener('focusin', yieldFocus, true) }
      if (!mountedRef.current) return
      if (success) {
        const stillOwnsFocus = doc.activeElement === originalInput || doc.activeElement === doc.body
        textRef.current = null; setTextEdit(null); store.set({ editingId: null })
        if (mayReturnFocus && stillOwnsFocus) focusCanvas()
      }
      else setTextEdit({ ...current, saving: false, error: '保存失败，输入已保留。请重试。' })
    }
    function onDoubleClick(event) {
      if (annotate || legacyRegion || hand || locked || editable(event.target) || event.target?.closest?.('[data-native-control]')) return
      const shape = hitAt(slide, point(event), zoom)
      if (shape?.text) { event.preventDefault(); event.stopPropagation(); editShape(shape, { x: event.clientX, y: event.clientY }) }
    }
    function onKeyDown(event) {
      if (composing(event) || editable(event.target)) return
      if (event.code === 'Space' || event.key === ' ') { event.preventDefault(); event.stopPropagation(); spaceRef.current = true; setSpace(true); return }
      if (gestureRef.current) return
      const key = event.key.toLowerCase(), command = event.ctrlKey || event.metaKey
      const consume = () => { event.preventDefault(); event.stopPropagation() }
      if (command && key === '0') { consume(); fit(); return }
      if (command && key === '1') { consume(); zoomAt(1); return }
      if (locked) return
      if (!command && !event.altKey && key === 'v') { consume(); store.set({ selectionTool: 'select' }); return }
      if (!command && !event.altKey && key === 'a') { consume(); store.set({ selectionTool: 'annotate' }); return }
      if (!command && !event.altKey && key === 'h') { consume(); store.set({ selectionTool: 'hand' }); return }
      if (key === 'escape') {
        consume()
        const current = store.get()
        if (current.narrowPages) store.set({ narrowPages: false })
        else if (current.reanchorAnnotationId) store.set({ reanchorAnnotationId: null })
        else if (current.editingAnnotationId) actions.finishAnnotation?.(current.editingAnnotationId)
        else if (hand) store.set({ selectionTool: 'select' })
        else if (annotate) store.set({ selectionTool: 'select' })
        else if (current.selectedIds.length || current.activeAnnotationId) store.set({ selectedIds: [], activeAnnotationId: null })
        else actions.minimize?.()
        setError('')
        return
      }
      if (hand) return
      if (command && key === 'a') { consume(); store.set({ selectedIds: slide.shapes.map(shape => shape.id) }); return }
      if ((key === 'enter' || key === 'f2') && selected.length === 1 && !annotate) { consume(); editShape(selected[0]); return }
      if (!selected.length || annotate || legacyRegion) return
      if (['arrowleft', 'arrowright', 'arrowup', 'arrowdown'].includes(key)) {
        consume(); const amount = event.shiftKey ? 10 : 1
        const dx = key === 'arrowleft' ? -amount : key === 'arrowright' ? amount : 0
        const dy = key === 'arrowup' ? -amount : key === 'arrowdown' ? amount : 0
        void mutate(selected.map(shape => ({ op: 'move', id: shape.id, dx, dy })), '微调位置'); return
      }
      if (key === 'delete' || key === 'backspace') { consume(); void mutate(selected.map(shape => ({ op: 'remove', id: shape.id })), '删除元素'); return }
      if (command && key === 'd') { consume(); void mutate(selected.map(shape => ({ op: 'duplicate', id: shape.id, dx: 16, dy: 16 })), '复制元素') }
    }
    function noteGeometry(note) {
      if (noteRect?.id === note.annotationId) return noteRect.rect
      if (note.target?.kind === 'region') return note.target.rect
      return find(deck, note.target?.elementId)?.geometry ?? null
    }
    function moveNote(event, note, handle) {
      if (locked || note.target?.kind !== 'region') return
      event.stopPropagation()
      const original = { ...note.target.rect }, start = point(event)
      let final = original, moved = false
      beginGesture(event, {
        move: next => {
          const p = point(next), dx = p.x - start.x, dy = p.y - start.y
          if (!moved && Math.hypot(dx, dy) * zoom < 3) return
          moved = true
          if (handle) {
            const resized = resizedGeometry(original, handle, dx, dy, { aspect: next.shiftKey, center: next.altKey })
            const x = clamp(resized.x, 0, width - 1), y = clamp(resized.y, 0, height - 1)
            final = { x, y, w: Math.min(resized.w, width - x), h: Math.min(resized.h, height - y) }
          } else final = { ...original, x: clamp(original.x + dx, 0, width - original.w), y: clamp(original.y + dy, 0, height - original.h) }
          setNoteRect({ id: note.annotationId, rect: final })
        },
        end: () => { if (moved) Promise.resolve(actions.updateAnnotation?.(note.annotationId, { target: { kind: 'region', rect: final } })).catch(report); setNoteRect(null) },
        cancel: () => setNoteRect(null),
      })
    }
    function handleNodes(box, onDown, prefix, rotation = true) {
      return handles.map(handle => {
        const [x, y] = handlePoints[handle]
        return h('span', {
          key: `${prefix}-${handle}`, 'data-native-control': true, 'data-handle': handle,
          className: 'dsh-ppt-native-handle', role: 'presentation',
          style: { position: 'absolute', left: `${x * 100}%`, top: `${y * 100}%`, width: 16, height: 16, marginLeft: -8, marginTop: -8, cursor: gestureCursor ?? resizeCursor(handle, rotation ? box.rotation : 0), pointerEvents: 'auto' },
          onPointerDown: event => { if (event.button === 0) onDown(event, handle) },
        }, h('span', { style: { display: 'block', width: 8, height: 8, margin: 4, border: '1px solid var(--dsw-alias-brand-primary,#5066ed)', background: 'var(--dsw-alias-bg-layer-1,#fff)', borderRadius: 2, boxSizing: 'border-box' } }))
      })
    }
    function noteLayers() {
      const placements = []
      return notes.flatMap(note => {
        const g = noteGeometry(note)
        if (!g) return []
        const active = note.annotationId === state.activeAnnotationId || note.annotationId === state.editingAnnotationId
        const show = active || hoverNote === note.annotationId
        let x = clamp(g.x * zoom - 10, -12, width * zoom - 8), y = clamp(g.y * zoom - 26, -26, height * zoom - 18)
        const original = { x, y }
        for (let attempt = 0; attempt < notes.length + 2 && placements.some(item => Math.abs(item.x - x) < 26 && Math.abs(item.y - y) < 26); attempt++) {
          x += 28
          if (x > width * zoom - 12) { x = original.x; y += 28 }
        }
        placements.push({ x, y })
        const children = []
        if (show) children.push(h('div', {
          key: `outline-${note.annotationId}`, className: 'dsh-ppt-annotation-outline',
          style: { position: 'absolute', left: g.x * zoom, top: g.y * zoom, width: Math.max(1, g.w * zoom), height: Math.max(1, g.h * zoom), border: '1px solid var(--dsw-alias-brand-primary,#5066ed)', boxSizing: 'border-box', background: 'rgba(80,102,237,.035)', transform: `rotate(${g.rotation || 0}deg)`, pointerEvents: active && annotate && note.target.kind === 'region' && !locked ? 'auto' : 'none', cursor: 'move', zIndex: 30 },
          onPointerDown: event => moveNote(event, note),
        }, active && annotate && note.target.kind === 'region' && !locked ? handleNodes(g, (event, handle) => moveNote(event, note, handle), note.annotationId, false) : null))
        if (x !== original.x || y !== original.y) children.push(h('svg', { key: `leader-${note.annotationId}`, style: { position: 'absolute', left: 0, top: 0, width: '100%', height: '100%', overflow: 'visible', pointerEvents: 'none', zIndex: 29 } }, h('line', { x1: original.x + 10, y1: original.y + 20, x2: x + 10, y2: y + 10, stroke: 'var(--dsw-alias-brand-primary,#5066ed)', strokeWidth: 1 })))
        children.push(h('button', {
          key: `pin-${note.annotationId}`, 'data-native-control': true, 'data-annotation-id': note.annotationId,
          className: `dsh-ppt-annotation-pin${active ? ' is-active' : ''}`, 'aria-label': `批注 ${note.number}：${note.instruction || '添加修改要求'}`,
          style: { position: 'absolute', left: x - 4, top: y - 4, minWidth: 28, height: 28, padding: 4, border: 0, background: 'transparent', cursor: 'pointer', zIndex: 40 },
          onPointerDown: event => event.stopPropagation(),
          onMouseEnter: () => setHoverNote(note.annotationId), onMouseLeave: () => setHoverNote(null),
          onClick: event => { event.stopPropagation(); actions.focusAnnotation?.(note.annotationId, { edit: false }) },
          onDoubleClick: event => { event.stopPropagation(); if (!locked) (actions.editAnnotation ?? actions.focusAnnotation)?.(note.annotationId) },
          onKeyDown: event => { if (!locked && event.key === 'F2') { event.preventDefault(); event.stopPropagation(); (actions.editAnnotation ?? actions.focusAnnotation)?.(note.annotationId) } },
        }, h('span', { className: 'dsh-ppt-annotation-pin-dot', style: { display: 'flex', alignItems: 'center', justifyContent: 'center', width: 20, height: 20, boxSizing: 'border-box', fontSize: 11, fontWeight: 600 } }, note.number)))
        return children
      })
    }
    const editingShape = textEdit && textEdit.file === source.file && textEdit.slideId === slide?.id ? find(source, textEdit.id) : null
    if (!slide) return h('div', { className: 'dsh-ppt-native-empty' }, '此文稿没有可显示的页面')
    return h('div', { ref: rootRef, className: 'dsh-ppt-native-root', style: { position: 'relative', flex: 1, display: 'flex', minHeight: 0, minWidth: 0, overflow: 'hidden' } },
      h('div', {
        ref: wrapRef, className: 'dsh-ppt-canvaswrap dsh-ppt-native-viewport',
        style: { position: 'relative', flex: 1, overflow: 'auto', padding: 0, minWidth: 0, minHeight: 0, overscrollBehavior: 'contain', cursor: gestureCursor ?? (space || hand ? 'grab' : undefined) },
        onKeyDown,
        onPointerDown: event => { if (event.target === event.currentTarget && (event.button === 1 || (event.button === 0 && (spaceRef.current || hand)))) startPan(event) },
        onScroll: () => { saveView(); setViewportTick(n => n + 1) },
      }, h('div', { className: 'dsh-ppt-native-stage', style: { position: 'relative', width: stageW, height: stageH, cursor: gestureCursor ?? (space || hand ? 'grab' : undefined) }, onPointerDown: event => { if (event.target === event.currentTarget && (event.button === 1 || (event.button === 0 && (spaceRef.current || hand)))) startPan(event) } },
        h('div', {
          ref: hostRef, className: 'dsh-ppt-canvas dsh-ppt-native-canvas', tabIndex: 0,
          'aria-label': `第 ${pageNumber} 页画布${annotate ? '，批注模式' : ''}`,
          style: { position: 'absolute', left, top, width: width * zoom, height: height * zoom, overflow: 'visible', outline: 'none', touchAction: 'none', cursor: gestureCursor ?? (space || hand ? 'grab' : locked ? 'default' : annotate || legacyRegion ? 'crosshair' : state.hoverId ? 'move' : 'default') },
          onPointerDown, onDoubleClick,
          onPointerMove: event => { if (!gestureRef.current && !locked && !annotate && !legacyRegion && !hand && !spaceRef.current) { const shape = hitAt(slide, point(event), zoom); if (store.get().hoverId !== shape?.id) store.set({ hoverId: shape?.id ?? null }) } },
          onPointerLeave: () => { if (store.get().hoverId) store.set({ hoverId: null }) },
        },
        h('div', { className: 'dsh-ppt-native-artwork', style: { position: 'absolute', left: 0, top: 0, width, height, transform: `scale(${zoom})`, transformOrigin: '0 0', pointerEvents: 'none', overflow: 'hidden', background: slide.background ?? '#fff' } },
          png ? h('img', { key: renderKey, src: png, alt: slide.name, draggable: false, className: 'dsh-ppt-rendered', style: { width, height, display: showPng ? 'block' : 'none' }, onLoad: () => {
            if (latestRef.current.renderKey !== renderKey) return
            setPainted(renderKey); setFailed(null)
            if (store.get().domBridgeRev === deck.rev) store.set({ domBridgeRev: null })
            if (props.renderRequest && store.get().proposal?.requestId === props.renderRequest.requestId) store.set({ previewReady: true, previewError: null })
          }, onError: () => {
            if (latestRef.current.renderKey !== renderKey) return
            setFailed(renderKey)
            if (props.renderRequest && store.get().proposal?.requestId === props.renderRequest.requestId) store.set({ previewReady: false, previewError: '精确预览失败，请重试' })
          } }) : null,
          !showPng ? (props.renderRequest
            ? h('div', { role: 'status', style: { display: 'flex', alignItems: 'center', justifyContent: 'center', width, height, color: '#667085', fontSize: 18 } }, failed === renderKey ? '精确预览失败，请重试' : '正在生成精确预览…')
            : (SlideView ? h(SlideView, { slide: visualSlide, width, height, selection: [], hoverId: null, highlights: {}, interactive: false, onPointerDown: null, onDoubleClick: null, marquee: null, overlayOnly: false }) : h('div', null, visualSlide.shapes.map(shape => renderShape?.(shape, { selected: false, hovered: false, highlighted: false, interactive: false }))))) : null,
        ),
        hoveredShape && !textEdit ? h('div', { className: 'dsh-ppt-native-hover', style: { position: 'absolute', left: hoveredShape.geometry.x * zoom, top: hoveredShape.geometry.y * zoom, width: Math.max(1, hoveredShape.geometry.w * zoom), height: Math.max(1, hoveredShape.geometry.h * zoom), transform: `rotate(${hoveredShape.geometry.rotation || 0}deg)`, border: '1px solid var(--dsw-alias-brand-primary,#5066ed)', opacity: .55, boxSizing: 'border-box', pointerEvents: 'none', zIndex: 19 } }) : null,
        !annotate && !legacyRegion && selectionBox && !textEdit ? h('div', { className: 'dsh-ppt-native-selection', 'data-selection-count': selected.length, style: { position: 'absolute', left: selectionBox.x * zoom, top: selectionBox.y * zoom, width: Math.max(1, selectionBox.w * zoom), height: Math.max(1, selectionBox.h * zoom), transform: `rotate(${selectionBox.rotation || 0}deg)`, border: '1px solid var(--dsw-alias-brand-primary,#5066ed)', boxSizing: 'border-box', pointerEvents: 'none', zIndex: 20 } },
          !locked && !hand && selected.length === 1 ? handleNodes(selectionBox, (event, handle) => startResize(event, selected[0], handle), 'shape') : null,
          !locked && !hand && selected.length === 1 ? h('span', { 'data-native-control': true, 'data-rotate-handle': true, className: 'dsh-ppt-native-rotate', style: { position: 'absolute', left: '50%', top: -34, marginLeft: -8, width: 16, height: 16, borderRadius: '50%', background: 'var(--dsw-alias-bg-layer-1,#fff)', border: '1px solid var(--dsw-alias-brand-primary,#5066ed)', cursor: gestureCursor ?? 'grab', pointerEvents: 'auto' }, onPointerDown: event => { if (event.button === 0) startRotate(event, selected[0]) } }) : null,
        ) : null,
        marquee ? h('div', { className: 'dsh-ppt-native-marquee', style: { position: 'absolute', left: marquee.x * zoom, top: marquee.y * zoom, width: marquee.w * zoom, height: marquee.h * zoom, border: '1px solid var(--dsw-alias-brand-primary,#5066ed)', background: 'rgba(80,102,237,.06)', pointerEvents: 'none', zIndex: 25 } }) : null,
        guides.map((guide, index) => h('div', { key: index, className: 'dsh-ppt-native-guide', style: { position: 'absolute', left: guide.axis === 'x' ? guide.value * zoom : 0, top: guide.axis === 'y' ? guide.value * zoom : 0, width: guide.axis === 'x' ? 1 : width * zoom, height: guide.axis === 'y' ? 1 : height * zoom, background: 'var(--dsw-alias-brand-primary,#5066ed)', opacity: .65, pointerEvents: 'none', zIndex: 24 } })),
        ...noteLayers(),
        editingShape && textEdit ? h('div', { style: { display: 'contents' } },
          h('textarea', {
            ref: inputRef, className: 'dsh-ppt-textedit dsh-ppt-native-textedit', 'aria-label': '编辑幻灯片文字', value: textEdit.value, disabled: textEdit.saving,
            style: { ...(textEditStyle ? textEditStyle(editingShape, zoom) : { position: 'absolute', left: editingShape.geometry.x * zoom, top: editingShape.geometry.y * zoom, width: editingShape.geometry.w * zoom, height: editingShape.geometry.h * zoom, zIndex: 50 }), background: 'transparent' },
            onPointerDown: event => event.stopPropagation(), onDoubleClick: event => event.stopPropagation(),
            onCompositionStart: () => { compositionRef.current = true }, onCompositionEnd: () => { compositionRef.current = false },
            onChange: event => setTextEdit(current => ({ ...current, value: event.target.value, error: '' })),
            onKeyDown: event => {
              event.stopPropagation()
              if (composing(event) || compositionRef.current) return
              if (event.key === 'Escape') { event.preventDefault(); textRef.current = null; setTextEdit(null); store.set({ editingId: null }); focusCanvas() }
              else if (event.key === 'Enter' && (event.ctrlKey || event.metaKey)) { event.preventDefault(); void commitText({ returnFocus: true }) }
            },
            onBlur: () => { if (!textRef.current?.error && !textRef.current?.saving) void commitText() },
          }),
          textEdit.error ? h('div', {
            className: 'dsh-ppt-native-text-error', role: 'alert', 'data-native-control': true,
            style: { position: 'absolute', left: editingShape.geometry.x * zoom, top: (editingShape.geometry.y + editingShape.geometry.h) * zoom + 8, zIndex: 60, padding: 8, background: 'var(--ppt-raised,var(--dsw-alias-bg-layer-1,#fff))', color: 'var(--ppt-text,var(--dsw-alias-label-primary,#223))' },
          }, textEdit.error, h('button', { onMouseDown: event => event.preventDefault(), onClick: () => { void commitText({ returnFocus: true }) } }, '重试保存')) : null,
        ) : null,
        ),
      )),
      editingNote && state.annotationEditorPlacement === 'canvas' && annotationPlacement?.id === editingNote.annotationId && !locked ? h('div', { ref: annotationCardRef, className: 'dsh-ppt-annotation-editor dsh-ppt-annotation-popover', 'data-native-control': true, style: { position: 'absolute', left: annotationPlacement.x, top: annotationPlacement.y, width: 280, zIndex: 80 }, onPointerDown: event => event.stopPropagation() },
        h('div', { style: { display: 'flex', justifyContent: 'space-between', marginBottom: 8 } }, h('strong', null, `批注 ${editingNote.number}`), h('button', { 'aria-label': '关闭批注输入', onClick: () => { actions.finishAnnotation?.(editingNote.annotationId); focusCanvas() } }, '×')),
        h('textarea', { ref: noteInputRef, className: 'dsh-ppt-annotation-input', 'aria-label': `批注 ${editingNote.number} 的修改要求`, placeholder: '描述这一处需要怎样修改…', value: editingNote.instruction ?? '', rows: 4, style: { width: '100%', boxSizing: 'border-box', minHeight: 88 },
          onSelect: event => rememberAnnotationSelection(event.currentTarget), onBlur: event => rememberAnnotationSelection(event.currentTarget),
          onChange: event => actions.updateAnnotation?.(editingNote.annotationId, { instruction: event.target.value }),
          onKeyDown: event => { event.stopPropagation(); if (composing(event)) return; if ((event.key === 'Enter' && (event.ctrlKey || event.metaKey)) || event.key === 'Escape') { event.preventDefault(); actions.finishAnnotation?.(editingNote.annotationId); focusCanvas() } },
        }),
        h('div', { style: { display: 'flex', alignItems: 'center', justifyContent: 'space-between', marginTop: 8 } }, h('small', null, 'Ctrl / ⌘ + Enter 完成这一条'), h('button', { onClick: () => { actions.finishAnnotation?.(editingNote.annotationId); focusCanvas() } }, '完成')),
      ) : null,
      (error || hint || failed === renderKey) ? h('div', { className: 'dsh-ppt-native-status', role: error ? 'alert' : 'status', style: { position: 'absolute', left: 16, bottom: 12, zIndex: 70, maxWidth: '80%', padding: '6px 10px', borderRadius: 7, background: 'var(--ppt-raised,var(--dsw-alias-bg-layer-1,#fff))', color: 'var(--ppt-text,var(--dsw-alias-label-primary,#223))', boxShadow: '0 2px 12px rgba(0,0,0,.08)', fontSize: 12 } },
        error || hint || (props.renderRequest ? '精确预览失败，确认保存尚未启用' : '精确预览暂不可用，当前显示内置预览'),
        failed === renderKey ? h('button', { type: 'button', className: 'dsh-ppt-mini', style: { marginLeft: 8 }, onClick: () => store.set({ canvasCommand: { type: 'retry-render', seq: Date.now() + Math.random() } }) }, '重新加载预览') : null,
      ) : null,
    )
  }
  NativeCanvas.__math = { aabb, contains, overlaps, rectangle, union, snappedMove, resizedGeometry }
  return NativeCanvas
}

export { createNativeCanvas }
