import { validatePatch } from './pptx-write.js'
import { detectAnnotationConflicts } from './annotation-conflicts.js'

function invalid(message, details) {
  throw Object.assign(new Error(message), { code: 'validationFailed', details })
}

/** Validate ownership before the old writer sees any operation or generates candidate bytes. */
export function prepareAnnotationsPatch(context, deck, patch) {
  const annotations = new Map(context.annotations.map(annotation => [annotation.annotationId, annotation]))
  if (!Array.isArray(patch.ops) || !Array.isArray(patch.annotationResults)) invalid('批注方案必须包含 ops 和逐条 annotationResults。')
  const reports = new Map()
  for (const report of patch.annotationResults) {
    if (!report || !annotations.has(report.annotationId) || reports.has(report.annotationId)
      || !['changed', 'unchanged', 'unsupported'].includes(report.status)
      || (report.reason !== undefined && typeof report.reason !== 'string')) invalid('每条批注必须恰好有一个有效处理结果。')
    reports.set(report.annotationId, { annotationId: report.annotationId, status: report.status,
      ...(report.reason !== undefined ? { reason: report.reason } : {}) })
  }
  if (reports.size !== annotations.size) invalid('方案遗漏了批注处理结果。')
  const counts = new Map()
  const owners = []
  const affected = new Set()
  const stripped = patch.ops.map(op => {
    if (!op || typeof op !== 'object' || Array.isArray(op) || !annotations.has(op.annotationId)) invalid('每条修改操作必须指定有效 annotationId。')
    const annotation = annotations.get(op.annotationId)
    const allowed = new Set(annotation.selectedIds)
    const ids = op.op === 'align' ? op.ids : [op.id]
    if (!Array.isArray(ids) || ids.length === 0 || ids.some(id => !allowed.has(id))) {
      invalid(`批注 ${annotation.number} 的操作超出了该条批注的授权对象。`, { annotationIds: [op.annotationId] })
    }
    counts.set(op.annotationId, (counts.get(op.annotationId) ?? 0) + 1)
    owners.push(op.annotationId)
    affected.add(annotation.slideId)
    const { annotationId, ...oldOperation } = op
    return oldOperation
  })
  for (const report of reports.values()) {
    if ((report.status === 'changed') !== ((counts.get(report.annotationId) ?? 0) > 0)) invalid('changed 结果必须有对应操作，其他结果不能携带修改操作。')
  }
  const writerPatch = { summary: patch.summary, ops: stripped }
  if (stripped.length > 0) {
    const { violations } = validatePatch(deck, writerPatch)
    if (violations.length) invalid('批注操作校验失败，整批未修改。', { violations })
  } else if (typeof patch.summary !== 'string' || patch.summary.trim() === '') invalid('summary is required')
  const annotationResults = context.annotations.map(annotation => reports.get(annotation.annotationId))
  const issues = annotationResults.filter(report => report.status === 'unsupported').map(report => ({
    annotationIds: [report.annotationId], code: 'unsupportedAnnotation', message: report.reason || '该条批注暂时无法完成，请调整要求。',
  }))
  issues.push(...detectAnnotationConflicts(patch.ops))
  if (!stripped.length && !issues.length) issues.push({ annotationIds: [...annotations.keys()], code: 'noChanges', message: '本批次未生成需要保存的更改。' })
  return { writerPatch, owners, annotationResults, issues, affectedSlideIds: [...affected] }
}
