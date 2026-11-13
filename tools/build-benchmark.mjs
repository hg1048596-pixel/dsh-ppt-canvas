// Reproducible, real OOXML fixture for the 100-page / 5,000-object benchmark.
// Only the CLI writes a file; importing buildBenchmarkBytes has no side effects.
import assert from 'node:assert/strict'
import { readFileSync, writeFileSync } from 'node:fs'
import { dirname, join, resolve } from 'node:path'
import { fileURLToPath } from 'node:url'
import { readZipEntries, writeZip } from '../host/zip.js'
import { loadPackage, readDeck, pxToEmu } from '../host/pptx-read.js'
import { parseXml, serializeXml, createElement, appendChild, childOf, childrenOf, getAttr, removeChild, removeChildren } from '../host/xml.js'

const HERE = dirname(fileURLToPath(import.meta.url))
const SOURCE = join(HERE, '..', 'tests', 'fixtures', 'demo.pptx')
const OUTPUT = join(HERE, '..', 'tests', 'fixtures', 'benchmark-100x50.pptx')
const REL_NS = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships'
const SLIDE_TYPE = 'application/vnd.openxmlformats-officedocument.presentationml.slide+xml'

function textShape(index) {
  const x = pxToEmu(60 + (index % 10) * 80)
  const y = pxToEmu(60 + Math.floor(index / 10) * 80)
  return `<p:sp><p:nvSpPr><p:cNvPr id="${index + 2}" name="Item${index}"/><p:cNvSpPr txBox="1"/><p:nvPr/></p:nvSpPr>`
    + `<p:spPr><a:xfrm><a:off x="${x}" y="${y}"/><a:ext cx="${pxToEmu(64)}" cy="${pxToEmu(48)}"/></a:xfrm>`
    + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom><a:noFill/><a:ln><a:noFill/></a:ln></p:spPr>'
    + '<p:txBody><a:bodyPr lIns="0" tIns="0" rIns="0" bIns="0" anchor="t" wrap="none"><a:noAutofit/></a:bodyPr><a:lstStyle/>'
    + '<a:p><a:pPr algn="l"><a:lnSpc><a:spcPct val="100000"/></a:lnSpc></a:pPr><a:r><a:rPr lang="en-US" sz="900">'
    + '<a:solidFill><a:srgbClr val="1F2937"/></a:solidFill><a:latin typeface="Arial"/><a:ea typeface="Arial"/></a:rPr>'
    + `<a:t>Item${index}</a:t></a:r><a:endParaRPr sz="900"/></a:p></p:txBody></p:sp>`
}

function slideBytes(page) {
  return Buffer.from('<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    + `<p:sld xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="${REL_NS}" xmlns:p="http://schemas.openxmlformats.org/presentationml/2006/main" showMasterSp="0">`
    + `<p:cSld name="Benchmark ${String(page).padStart(3, '0')}"><p:bg><p:bgPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:effectLst/></p:bgPr></p:bg>`
    + '<p:spTree><p:nvGrpSpPr><p:cNvPr id="1" name=""/><p:cNvGrpSpPr/><p:nvPr/></p:nvGrpSpPr><p:grpSpPr><a:xfrm>'
    + '<a:off x="0" y="0"/><a:ext cx="0" cy="0"/><a:chOff x="0" y="0"/><a:chExt cx="0" cy="0"/></a:xfrm></p:grpSpPr>'
    + Array.from({ length: 50 }, (_, index) => textShape(index)).join('')
    + '</p:spTree></p:cSld><p:clrMapOvr><a:masterClrMapping/></p:clrMapOvr></p:sld>', 'utf8')
}

export function buildBenchmarkBytes() {
  const original = readZipEntries(readFileSync(SOURCE))
  const source = new Map(original.map(entry => [entry.name, entry]))
  const presentation = parseXml(Buffer.from(source.get('ppt/presentation.xml').data).toString('utf8'))
  const presentationRels = parseXml(Buffer.from(source.get('ppt/_rels/presentation.xml.rels').data).toString('utf8'))
  const types = parseXml(Buffer.from(source.get('[Content_Types].xml').data).toString('utf8'))
  const firstSlideRels = parseXml(Buffer.from(source.get('ppt/slides/_rels/slide1.xml.rels').data).toString('utf8'))
  const layout = childrenOf(firstSlideRels, 'Relationship').find(rel => getAttr(rel, 'Type')?.endsWith('/slideLayout'))
  assert(layout, 'the demo fixture must contain a layout relationship')
  const layoutTarget = getAttr(layout, 'Target')
  for (const rel of childrenOf(presentationRels, 'Relationship')) {
    if (getAttr(rel, 'Type')?.endsWith('/slide')) removeChild(presentationRels, rel)
  }
  const list = childOf(presentation, 'p:sldIdLst')
  assert(list, 'the demo fixture must contain p:sldIdLst')
  removeChildren(list, 'p:sldId')
  for (const type of childrenOf(types, 'Override')) {
    if (/^\/ppt\/slides\/slide\d+\.xml$/.test(getAttr(type, 'PartName') ?? '')) removeChild(types, type)
  }
  const firstRelationship = 1 + Math.max(0, ...childrenOf(presentationRels, 'Relationship').map(rel => Number(/^rId(\d+)$/.exec(getAttr(rel, 'Id') ?? '')?.[1] ?? 0)))
  const replacements = new Map()
  for (let page = 1; page <= 100; page++) {
    const relId = `rId${firstRelationship + page - 1}`
    appendChild(list, createElement('p:sldId', { id: String(255 + page), 'r:id': relId }))
    appendChild(presentationRels, createElement('Relationship', { Id: relId, Type: `${REL_NS}/slide`, Target: `slides/slide${page}.xml` }))
    appendChild(types, createElement('Override', { PartName: `/ppt/slides/slide${page}.xml`, ContentType: SLIDE_TYPE }))
    replacements.set(`ppt/slides/slide${page}.xml`, slideBytes(page))
    const rels = createElement('Relationships', { xmlns: 'http://schemas.openxmlformats.org/package/2006/relationships' })
    appendChild(rels, createElement('Relationship', { Id: 'rId1', Type: `${REL_NS}/slideLayout`, Target: layoutTarget }))
    replacements.set(`ppt/slides/_rels/slide${page}.xml.rels`, Buffer.from(serializeXml(rels), 'utf8'))
  }
  replacements.set('ppt/presentation.xml', Buffer.from(serializeXml(presentation), 'utf8'))
  replacements.set('ppt/_rels/presentation.xml.rels', Buffer.from(serializeXml(presentationRels), 'utf8'))
  replacements.set('[Content_Types].xml', Buffer.from(serializeXml(types), 'utf8'))
  const entries = original.filter(entry => !/^ppt\/slides\/(?:_rels\/)?slide\d+\.xml(?:\.rels)?$/.test(entry.name)).map(entry => {
    if (replacements.has(entry.name)) {
      const data = replacements.get(entry.name)
      replacements.delete(entry.name)
      return { name: entry.name, data }
    }
    return { name: entry.name, raw: entry.raw, method: entry.method, usize: entry.usize, crc32: entry.crc32 }
  })
  for (const [name, data] of replacements) entries.push({ name, data })
  return Buffer.from(writeZip(entries))
}

if (process.argv[1] && resolve(process.argv[1]) === fileURLToPath(import.meta.url)) {
  const originalDemo = readFileSync(SOURCE)
  const bytes = buildBenchmarkBytes()
  const pkg = loadPackage(bytes)
  const deck = readDeck(bytes, OUTPUT)
  assert.equal(pkg.slideParts.length, 100)
  assert.equal(deck.slides.length, 100)
  assert.equal(deck.slides.reduce((sum, slide) => sum + slide.shapes.length, 0), 5000)
  for (const slide of deck.slides) {
    assert.equal(slide.shapes.length, 50)
    assert.equal(slide.background, '#FFFFFF')
    for (const [index, shape] of slide.shapes.entries()) {
      assert.equal(shape.kind, 'text')
      assert.equal(shape.id, `${slide.id}:${index + 2}`)
      assert.deepEqual([shape.geometry.x, shape.geometry.y, shape.geometry.w, shape.geometry.h], [60 + (index % 10) * 80, 60 + Math.floor(index / 10) * 80, 64, 48])
      assert.equal(shape.text.fontSize, 12)
      assert.equal(shape.text.plain, `Item${index}`)
    }
  }
  assert(bytes.length < 2 * 1024 * 1024, 'the benchmark fixture should stay small enough to share')
  assert.deepEqual(readFileSync(SOURCE), originalDemo, 'the source demo must remain untouched')
  writeFileSync(OUTPUT, bytes)
  console.log(`benchmark-100x50.pptx: ${deck.slides.length} pages, 5000 text shapes, ${deck.slideWidth} x ${deck.slideHeight} px, ${bytes.length} bytes`)
}
