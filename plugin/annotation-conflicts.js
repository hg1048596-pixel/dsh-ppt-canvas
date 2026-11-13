// Cross-annotation conflicts only. Operations within one annotation retain writer order.
// This is not a patch validator: malformed/unknown operations are left to the writer.
const HEX_COLOR = /^#[0-9a-f]{6}$/i
const TEXT_ALIGN = new Set(['left', 'center', 'right', 'justify'])
const ALIGN_MODES = new Set(['left', 'hcenter', 'right', 'top', 'vcenter', 'bottom', 'distributeH', 'distributeV'])
const LAYER_OPS = new Set(['setZ', 'bringToFront', 'sendToBack'])
const STRUCTURE_OPS = new Set(['remove', 'duplicate'])
// A rejected batch does not need a quadratic-size error payload to remain safely blocked.
const MAX_REPORTED_CONFLICTS = 64

const isRecord = value => value !== null && typeof value === 'object' && !Array.isArray(value)
const isId = value => typeof value === 'string' && value.indexOf(':') > 0
const finite = value => typeof value === 'number' && Number.isFinite(value)
const color = value => value === null || (typeof value === 'string' && HEX_COLOR.test(value))
const equal = (one, two) => Array.isArray(one) && Array.isArray(two)
  ? one.length === two.length && one.every((value, index) => value === two[index])
  : one === two

function textContent(paragraphs) {
  if (!Array.isArray(paragraphs) || paragraphs.length === 0) return null
  const result = []
  for (const paragraph of paragraphs) {
    if (!isRecord(paragraph) || (paragraph.runs !== undefined && !Array.isArray(paragraph.runs))) return null
    const runs = paragraph.runs ?? []
    if (runs.some(run => !isRecord(run) || typeof run.text !== 'string')) return null
    result.push(runs.map(run => run.text).join(''))
  }
  return result
}

/**
 * @param {object[]} ops Authorized writer operations carrying annotationId.
 * @returns {{annotationIds:string[],code:string,message:string}[]}
 */
export function detectAnnotationConflicts(ops) {
  if (!Array.isArray(ops)) return []
  const owners = new Map()
  const targets = new Map()
  const slides = new Map()
  for (const op of ops) {
    if (!isRecord(op) || typeof op.annotationId !== 'string' || op.annotationId === '' || typeof op.op !== 'string') continue
    const supported = ['setText', 'setTextStyle', 'setFill', 'setLine', 'setGeometry', 'move', 'resize', 'align']
      .includes(op.op) || LAYER_OPS.has(op.op) || STRUCTURE_OPS.has(op.op)
    if (!supported) continue
    const ids = op.op === 'align' ? (Array.isArray(op.ids) ? op.ids.filter(isId) : []) : (isId(op.id) ? [op.id] : [])
    if (ids.length === 0) continue
    if (op.op === 'align' && (!ALIGN_MODES.has(op.mode) || ids.length < 2)) continue
    if (op.op === 'move' && !finite(op.dx) && !finite(op.dy)) continue
    if (op.op === 'resize' && !finite(op.dw) && !finite(op.dh)) continue
    if (op.op === 'setZ' && (!finite(op.z) || op.z < 0)) continue
    if (!owners.has(op.annotationId)) owners.set(op.annotationId, owners.size)
    for (const id of new Set(ids)) {
      let byOwner = targets.get(id)
      if (!byOwner) { byOwner = new Map(); targets.set(id, byOwner) }
      let target = byOwner.get(op.annotationId)
      if (!target) {
        target = { annotationId: op.annotationId, writes: new Map(), geometry: false, relative: false, structure: false }
        byOwner.set(op.annotationId, target)
      }
      const slideId = id.slice(0, id.indexOf(':'))
      let slideOwners = slides.get(slideId)
      if (!slideOwners) { slideOwners = new Map(); slides.set(slideId, slideOwners) }
      let slide = slideOwners.get(op.annotationId)
      if (!slide) { slide = { annotationId: op.annotationId, layer: false, structure: false }; slideOwners.set(op.annotationId, slide) }
      const write = (field, value) => target.writes.set(field, typeof value === 'string' && HEX_COLOR.test(value) ? value.toUpperCase() : value)
      switch (op.op) {
        case 'setText': {
          const content = textContent(op.paragraphs)
          if (content === null) break
          write('text.content', content)
          op.paragraphs.forEach((paragraph, index) => {
            if (TEXT_ALIGN.has(paragraph.align)) write(`text.align.${index}`, paragraph.align)
          })
          break
        }
        case 'setTextStyle':
          for (const field of ['color', 'fontSize', 'fontFamily', 'bold', 'italic', 'underline']) {
            const value = op[field]
            const valid = field === 'color' ? color(value)
              : field === 'fontSize' ? finite(value) && value >= 1
                : field === 'fontFamily' ? typeof value === 'string' : typeof value === 'boolean'
            if (valid) write(`text.${field}`, value)
          }
          if (TEXT_ALIGN.has(op.align)) {
            for (const field of target.writes.keys()) if (field.startsWith('text.align.')) target.writes.delete(field)
            write('text.align.*', op.align)
          }
          break
        case 'setFill':
          if (color(op.color)) write('fill.color', op.color)
          break
        case 'setLine':
          if (color(op.color)) write('line.color', op.color)
          if (finite(op.width) && op.width >= 0) write('line.width', op.width)
          if (['solid', 'dash', 'dot', 'lgDash', 'sysDash', 'sysDot'].includes(op.dash)) write('line.dash', op.dash)
          break
        case 'setGeometry':
          for (const field of ['x', 'y', 'w', 'h', 'rotation']) {
            if (finite(op[field]) && (!['w', 'h'].includes(field) || op[field] >= 1)) {
              write(`geometry.${field}`, op[field])
              target.geometry = true
            }
          }
          break
        case 'move':
        case 'resize':
        case 'align':
          target.relative = target.geometry = true
          break
        case 'remove':
        case 'duplicate':
          target.structure = slide.structure = true
          break
        default:
          if (LAYER_OPS.has(op.op)) slide.layer = true
      }
    }
  }

  const issues = []
  const seen = new Set()
  const add = (one, two, category, target, field, message) => {
    if (issues.length >= MAX_REPORTED_CONFLICTS) return
    const annotationIds = [one.annotationId, two.annotationId].sort((a, b) => owners.get(a) - owners.get(b))
    const key = JSON.stringify([annotationIds, category, target, field])
    if (seen.has(key)) return
    seen.add(key)
    issues.push({ annotationIds, code: 'annotationConflict', message })
  }
  for (const [id, byOwner] of targets) {
    const entries = [...byOwner.values()]
    for (let i = 0; i < entries.length; i++) for (let j = i + 1; j < entries.length; j++) {
      const one = entries[i]
      const two = entries[j]
      if (one.structure || two.structure) {
        add(one, two, 'structure', id, '', `对象 ${id} 的删除或复制与另一条批注的修改互相影响，请合并或调整相关要求。`)
        continue
      }
      if ((one.relative && two.geometry) || (two.relative && one.geometry)) {
        add(one, two, 'geometry', id, '', `对象 ${id} 的移动、缩放或对齐与另一条批注的几何修改存在执行依赖，请合并相关要求。`)
      }
      for (const [field, value] of one.writes) {
        if (two.writes.has(field) && !equal(value, two.writes.get(field))) {
          add(one, two, 'value', id, field, `对象 ${id} 的 ${field} 在多条批注中被设置为不同值，请明确统一要求。`)
        }
        if (field.startsWith('text.align.') && field !== 'text.align.*'
          && !two.writes.has(field) && two.writes.has('text.align.*') && !equal(value, two.writes.get('text.align.*'))) {
          add(one, two, 'value', id, field, `对象 ${id} 的段落对齐与另一条批注的整体对齐要求不一致。`)
        }
      }
      if (one.writes.has('text.align.*')) {
        for (const [field, value] of two.writes) {
          if (field.startsWith('text.align.') && field !== 'text.align.*'
            && !one.writes.has(field) && !equal(one.writes.get('text.align.*'), value)) {
            add(one, two, 'value', id, field, `对象 ${id} 的段落对齐与另一条批注的整体对齐要求不一致。`)
          }
        }
      }
    }
  }
  for (const [slideId, byOwner] of slides) {
    const entries = [...byOwner.values()]
    for (let i = 0; i < entries.length; i++) for (let j = i + 1; j < entries.length; j++) {
      const one = entries[i]
      const two = entries[j]
      if ((one.layer && (two.layer || two.structure)) || (two.layer && one.structure)) {
        add(one, two, 'layer', slideId, '', `页面 ${slideId} 的层级调整与另一条批注的层级、删除或复制操作互相影响，请合并相关要求。`)
      }
    }
  }
  return issues
}
