import assert from 'node:assert/strict'
import { inflateSync } from 'node:zlib'

// Inspect real browser-canvas PNG attachments without introducing a production
// dependency. Canvas emits non-interlaced 8-bit RGB/RGBA PNGs; reject any other
// format rather than treating an unreadable image as a successful screenshot.
export function inspectScreenshot(data, screenshot) {
  assert.equal(typeof data, 'string')
  assert(!data.startsWith('data:'), 'the DSH prompt requires raw base64, not a data URL')
  const bytes = Buffer.from(data, 'base64')
  assert.equal(bytes.toString('base64'), data, 'the image must be canonical base64')
  assert.deepEqual(bytes.subarray(0, 8), Buffer.from([137, 80, 78, 71, 13, 10, 26, 10]))
  const idat = []
  let header
  let ended = false
  for (let offset = 8; offset < bytes.length;) {
    assert(offset + 12 <= bytes.length, 'PNG chunk header must be complete')
    const length = bytes.readUInt32BE(offset)
    assert(offset + 12 + length <= bytes.length, 'PNG chunk data must be complete')
    const type = bytes.toString('ascii', offset + 4, offset + 8)
    const body = bytes.subarray(offset + 8, offset + 8 + length)
    if (type === 'IHDR') header = body
    if (type === 'IDAT') idat.push(body)
    if (type === 'IEND') { ended = true; break }
    offset += 12 + length
  }
  assert(header && ended && idat.length > 0, 'PNG must include IHDR, image data and IEND')
  const width = header.readUInt32BE(0)
  const height = header.readUInt32BE(4)
  assert.equal(width, screenshot.width)
  assert.equal(height, screenshot.height)
  assert(width >= 960 && height >= 300, 'the image must contain the complete slide at usable resolution')
  assert.equal(header[8], 8, 'the screenshot must use 8-bit channels')
  assert([2, 6].includes(header[9]), 'the screenshot must use RGB or RGBA')
  assert.equal(header[12], 0, 'the screenshot must not be interlaced')
  const channels = header[9] === 6 ? 4 : 3
  const stride = width * channels
  const raw = inflateSync(Buffer.concat(idat), { maxOutputLength: (stride + 1) * height })
  assert.equal(raw.length, (stride + 1) * height)
  const pixels = Buffer.alloc(stride * height)
  const paeth = (left, above, upperLeft) => {
    const p = left + above - upperLeft
    const a = Math.abs(p - left), b = Math.abs(p - above), c = Math.abs(p - upperLeft)
    return a <= b && a <= c ? left : (b <= c ? above : upperLeft)
  }
  for (let y = 0; y < height; y++) {
    const filter = raw[y * (stride + 1)]
    assert(filter <= 4, 'PNG scanline filter must be recognized')
    for (let x = 0; x < stride; x++) {
      const at = y * stride + x
      const left = x >= channels ? pixels[at - channels] : 0
      const above = y > 0 ? pixels[at - stride] : 0
      const upperLeft = y > 0 && x >= channels ? pixels[at - stride - channels] : 0
      const predictor = filter === 0 ? 0 : filter === 1 ? left : filter === 2 ? above
        : filter === 3 ? Math.floor((left + above) / 2) : paeth(left, above, upperLeft)
      pixels[at] = (raw[y * (stride + 1) + 1 + x] + predictor) & 255
    }
  }
  const r = screenshot.region
  let redPixels = 0
  for (let y = Math.max(0, Math.floor(r.y) - 4); y < Math.min(height, Math.ceil(r.y) + 8); y++) {
    for (let x = Math.max(0, Math.floor(r.x)); x < Math.min(width, Math.ceil(r.x + r.w)); x++) {
      const at = (y * width + x) * channels
      if (pixels[at] > 180 && pixels[at + 1] < 110 && pixels[at + 2] < 110) redPixels++
    }
  }
  assert(redPixels > 40, `the screenshot must contain a visible red selection frame, found ${redPixels} pixels`)
  return { width, height, byteLength: bytes.length, redPixels }
}
