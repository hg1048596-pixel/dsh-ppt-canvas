// Validate screenshot coordinates and derive the editable region from the authoritative deck.
import { sameDocumentPath } from './platform-paths.js'
export { sameDocumentPath } from './platform-paths.js'

function invalid(message) {
  throw Object.assign(new Error(message), { code: 'badRequest' })
}

export function rectangle(value, width, height, label) {
  if (!value || !['x', 'y', 'w', 'h'].every(key => typeof value[key] === 'number' && Number.isFinite(value[key]))) {
    invalid(`${label} must contain finite x, y, w and h`)
  }
  const { x, y, w, h } = value
  if (x < 0 || y < 0 || w <= 0 || h <= 0 || x + w > width + 0.01 || y + h > height + 0.01) {
    invalid(`${label} must be a non-empty rectangle within the slide`)
  }
  return { x, y, w, h }
}

export function shapeBounds(shape) {
  const box = shape.geometry
  if (!box || !['x', 'y', 'w', 'h'].every(key => Number.isFinite(box[key]))) return null
  // A rotated shape is selected by its visible axis-aligned bounding rectangle.
  const angle = (Number(box.rotation) || 0) * Math.PI / 180
  const width = Math.abs(box.w * Math.cos(angle)) + Math.abs(box.h * Math.sin(angle))
  const height = Math.abs(box.w * Math.sin(angle)) + Math.abs(box.h * Math.cos(angle))
  const x = box.x + box.w / 2 - width / 2
  const y = box.y + box.h / 2 - height / 2
  return { x, y, w: Math.max(width, 1), h: Math.max(height, 1) }
}

export function intersects(shape, region) {
  const bounds = shapeBounds(shape)
  return bounds !== null && bounds.x <= region.x + region.w && bounds.x + bounds.w >= region.x
    && bounds.y <= region.y + region.h && bounds.y + bounds.h >= region.y
}

export function canonicalRegionContext(payload, open) {
  const deck = open.deck
  if (!sameDocumentPath(payload.deckFile, open.filePath)) {
    invalid('region deckFile must match the current presentation')
  }
  if (!Number.isInteger(payload.deckRev) || payload.deckRev !== open.rev) {
    throw Object.assign(new Error('区域截图对应的文档版本已改变，请重新框选。'), { code: 'staleRev' })
  }
  if (typeof payload.deckFingerprint !== 'string' || payload.deckFingerprint !== open.fingerprint) {
    throw Object.assign(new Error('区域截图对应的文档内容已经改变，请重新框选。'), { code: 'staleRev' })
  }
  if (!Number.isInteger(payload.slideIndex) || payload.slideIndex < 0 || payload.slideIndex >= deck.slides.length) {
    invalid('region slideIndex is out of range')
  }
  const region = rectangle(payload.region, deck.slideWidth, deck.slideHeight, 'region')
  const screenshot = payload.screenshot
  if (!screenshot || screenshot.mime !== 'image/png' || screenshot.renderedBy !== 'libreoffice'
    || !Number.isInteger(screenshot.width) || !Number.isInteger(screenshot.height)
    || screenshot.width <= 0 || screenshot.height <= 0 || screenshot.width > 16384 || screenshot.height > 16384) {
    invalid('region requires a full-slide LibreOffice PNG screenshot with valid pixel dimensions')
  }
  const imageRegion = rectangle(screenshot.region, screenshot.width, screenshot.height, 'screenshot.region')
  for (const key of ['x', 'y', 'w', 'h']) {
    const scale = key === 'x' || key === 'w' ? screenshot.width / deck.slideWidth : screenshot.height / deck.slideHeight
    if (Math.abs(imageRegion[key] - region[key] * scale) > 2) invalid('screenshot region does not match the slide coordinates')
  }
  const elements = deck.slides[payload.slideIndex].shapes.filter(shape => intersects(shape, region))
  // Do not retain untrusted frontend element data or full image content in the context store.
  const { elements: ignoredElements, selectedIds: ignoredIds, screenshot: ignoredScreenshot, region: ignoredRegion, ...rest } = payload
  return {
    ...rest,
    deckFile: open.filePath,
    deckRev: open.rev,
    selectionMode: 'region',
    requiresApproval: true,
    slideIndex: payload.slideIndex,
    slideId: deck.slides[payload.slideIndex].id,
    region: {
      ...region, slideWidth: deck.slideWidth, slideHeight: deck.slideHeight, unit: 'px',
      normalized: { x: region.x / deck.slideWidth, y: region.y / deck.slideHeight, w: region.w / deck.slideWidth, h: region.h / deck.slideHeight },
    },
    screenshot: { mime: 'image/png', width: screenshot.width, height: screenshot.height, region: imageRegion, renderedBy: 'libreoffice' },
    selectedIds: elements.map(shape => shape.id),
    elements,
  }
}
