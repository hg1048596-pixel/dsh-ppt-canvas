import { sameDocumentPath, rectangle, intersects, shapeBounds } from './region-context.js'

function invalid(message, code = 'badRequest') {
  throw Object.assign(new Error(message), { code })
}

const identifier = value => typeof value === 'string' && value.trim() !== ''

function clippedBounds(shape, deck) {
  const raw = shapeBounds(shape)
  if (!raw) invalid('annotation element has no usable geometry')
  const x = Math.max(0, raw.x)
  const y = Math.max(0, raw.y)
  const right = Math.min(deck.slideWidth, raw.x + raw.w)
  const bottom = Math.min(deck.slideHeight, raw.y + raw.h)
  if (right <= x || bottom <= y) invalid('annotation element is outside the slide')
  return { x, y, w: right - x, h: bottom - y }
}

export function canonicalAnnotationsContext(payload, open) {
  const deck = open.deck
  if (!sameDocumentPath(payload.deckFile, open.filePath)) invalid('annotation deckFile must match the current presentation')
  if (payload.deckRev !== open.rev || typeof payload.deckFingerprint !== 'string' || payload.deckFingerprint !== open.fingerprint) {
    invalid('批注对应的文稿内容已经改变，请复核后重新发送。', 'staleRev')
  }
  if (!Array.isArray(payload.annotations) || payload.annotations.length === 0) invalid('annotations must be a non-empty array')
  if (!Array.isArray(payload.screenshots) || payload.screenshots.length === 0 || payload.screenshots.length > 4) invalid('one batch requires 1 to 4 page screenshots')
  const slides = new Map(deck.slides.map((slide, index) => [slide.id, { slide, index }]))
  const screenshotById = new Map()
  const screenshotSlides = new Set()
  const indices = new Set()
  const markerById = new Map()
  const screenshots = payload.screenshots.map(shot => {
    if (!shot || !identifier(shot.screenshotId) || screenshotById.has(shot.screenshotId) || !slides.has(shot.slideId)
      || screenshotSlides.has(shot.slideId) || !Number.isInteger(shot.imageIndex) || shot.imageIndex < 1 || shot.imageIndex > payload.screenshots.length
      || indices.has(shot.imageIndex) || shot.mime !== 'image/png' || shot.renderedBy !== 'libreoffice'
      || !Number.isInteger(shot.width) || !Number.isInteger(shot.height) || shot.width <= 0 || shot.height <= 0 || shot.width > 16384 || shot.height > 16384
      || !Array.isArray(shot.markers) || shot.markers.length === 0) invalid('invalid or duplicate screenshot metadata')
    if (['data', 'base64', 'content', 'dataUrl'].some(key => shot[key] !== undefined)) invalid('image bytes must not be stored in annotation context')
    const markers = shot.markers.map(marker => {
      if (!marker || !identifier(marker.annotationId) || markerById.has(marker.annotationId)) invalid('invalid or duplicate screenshot marker')
      const rect = rectangle(marker.rect, shot.width, shot.height, 'marker.rect')
      const canonical = { annotationId: marker.annotationId, number: marker.number, rect }
      markerById.set(marker.annotationId, { shot, marker: canonical })
      return canonical
    })
    const canonical = { screenshotId: shot.screenshotId, slideId: shot.slideId, imageIndex: shot.imageIndex, width: shot.width, height: shot.height, mime: 'image/png', renderedBy: 'libreoffice', markers }
    screenshotById.set(shot.screenshotId, canonical)
    screenshotSlides.add(shot.slideId)
    indices.add(shot.imageIndex)
    return canonical
  })
  const annotationIds = new Set()
  const numbers = new Set()
  const selected = new Map()
  const usedScreenshots = new Set()
  const annotations = payload.annotations.map(annotation => {
    if (!annotation || !identifier(annotation.annotationId) || annotationIds.has(annotation.annotationId)
      || !Number.isInteger(annotation.number) || annotation.number <= 0 || numbers.has(annotation.number)
      || typeof annotation.instruction !== 'string' || annotation.instruction.trim() === '') invalid('each annotation requires a unique id, positive number and instruction')
    annotationIds.add(annotation.annotationId)
    numbers.add(annotation.number)
    const page = slides.get(annotation.slideId)
    const shot = screenshotById.get(annotation.screenshotId)
    if (!page || !shot || shot.slideId !== annotation.slideId) invalid('annotation slideId and screenshotId must refer to the same current page')
    const target = annotation.target
    let bounds
    let elements
    let canonicalTarget
    if (target?.kind === 'element') {
      const element = page.slide.shapes.find(shape => shape.id === target.elementId)
      if (!element) invalid('annotation element does not belong to its slide')
      bounds = clippedBounds(element, deck)
      canonicalTarget = { kind: 'element', elementId: element.id }
      if (target.point !== undefined) {
        const point = target.point
        if (!point || !Number.isFinite(point.x) || !Number.isFinite(point.y)
          || point.x < bounds.x - 1 || point.x > bounds.x + bounds.w + 1 || point.y < bounds.y - 1 || point.y > bounds.y + bounds.h + 1) invalid('annotation point must be inside its element')
        canonicalTarget.point = { x: point.x, y: point.y }
      }
      elements = [element]
    } else if (target?.kind === 'region') {
      bounds = rectangle(target.rect, deck.slideWidth, deck.slideHeight, 'annotation.target.rect')
      canonicalTarget = { kind: 'region', rect: bounds }
      elements = page.slide.shapes.filter(shape => intersects(shape, bounds))
    } else invalid('annotation target must be an element or region')
    const marked = markerById.get(annotation.annotationId)
    if (!marked || marked.shot.screenshotId !== shot.screenshotId || marked.marker.number !== annotation.number) invalid('annotation requires exactly one matching numbered screenshot marker')
    for (const field of ['x', 'y', 'w', 'h']) {
      const scale = field === 'x' || field === 'w' ? shot.width / deck.slideWidth : shot.height / deck.slideHeight
      if (Math.abs(marked.marker.rect[field] - bounds[field] * scale) > 2) invalid('annotation screenshot marker does not match its slide coordinates')
    }
    for (const element of elements) selected.set(element.id, element)
    usedScreenshots.add(shot.screenshotId)
    return { annotationId: annotation.annotationId, number: annotation.number, slideId: page.slide.id, slideIndex: page.index,
      instruction: annotation.instruction.trim(), target: canonicalTarget, bounds, screenshotId: shot.screenshotId, selectedIds: elements.map(shape => shape.id) }
  })
  if (markerById.size !== annotations.length || usedScreenshots.size !== screenshots.length) invalid('screenshots and annotations must correspond exactly')
  return {
    ...(payload.requestId !== undefined ? { requestId: payload.requestId } : {}),
    deckFile: open.filePath, deckRev: open.rev, deckFingerprint: open.fingerprint,
    selectionMode: 'annotations', requiresApproval: true, annotations, screenshots: screenshots.sort((a, b) => a.imageIndex - b.imageIndex),
    selectedIds: [...selected.keys()], elements: [...selected.values()],
    locale: typeof payload.locale === 'string' ? payload.locale : 'zh-CN',
  }
}
