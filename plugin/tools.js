// dsh-ppt-canvas — 模型工具（AI 侧入口）
//
// 工具只做三件事：把「用户选中的元素 + 自然语言需求」交给模型，
// 把模型产出的修改方案校验后落到 .pptx，以及读写撤销/重做历史。
//
// 注意：这里不 import @deepseek-ai/dsh-tools；以 link 方式安装的插件
// 解析不到宿主包，因此直接按 ToolDefinition 的结构注册普通对象。

import { DeckError } from './deck-store.js'

const SYSTEM_HINT = [
  'PPT 画布协同编辑：用户已在画布上选中若干元素（文本框 / 色块 / 图片 / 线条等），',
  '并给出自然语言修改要求。你必须：',
  '1) 先调用 ppt_canvas_context 取回选中元素的完整属性（位置、尺寸、样式、层级、文本）；',
  '2) 据此生成最小必要的 ops，调用 ppt_canvas_apply 应用；',
  '3) 只改用户要求的内容，不要顺手重排整页，也不要改动未选中的元素；',
  '4) 应用后在回复里用一句话说明改了哪几个元素、改了什么。',
  '5) selectionMode=region 或 requiresApproval=true 时，区域框线只用于定位；先读 context 的 region/截图坐标及真实 elements。',
  '6) 区域修改必须带同一个 requestId 调用 ppt_canvas_apply；pendingApproval=true 仅表示建议已生成，文件尚未修改。',
  '7) 返回 pendingApproval 后停止写入、等待用户在画布确认。不要声称已经保存，不得省略 requestId 绕过确认。',
  '8) selectionMode=annotations 是跨页批注批次：逐条阅读 annotationId、slideId、instruction、target 和 selectedIds；截图按 imageIndex 对应。',
  '9) 批次每条 op 必须指定 annotationId，目标只能来自该条批注的 selectedIds；不能用全批次对象并集扩大某一条的范围。',
  '10) 批次必须附 annotationResults，为每个 annotationId 恰好提供 changed/unchanged/unsupported 及必要原因；changed 必须有对应操作。',
  '11) 相互冲突或无法完成的要求会阻止整批生成可保存方案；status=blocked 时说明具体批注和原因，不得改用旧请求、历史工具或其他路径直接写盘。',
].join('\n')

const PATCH_SCHEMA_NOTE = [
  'patch = { summary: string, ops: Op[] }；Op 支持：',
  'setText{id,paragraphs:[{runs:[{text}]}]}、',
  'setTextStyle{id,color?,fontSize?,bold?,italic?,underline?,align?,fontFamily?}、',
  'setFill{id,color}、setLine{id,color,width?,dash?}、',
  'setGeometry{id,x?,y?,w?,h?,rotation?}、move{id,dx,dy}、resize{id,dw,dh}、',
  'align{ids:[...],mode:left|hcenter|right|top|vcenter|bottom|distributeH|distributeV}、',
  'setZ{id,z}、bringToFront{id}、sendToBack{id}、remove{id}、duplicate{id,dx?,dy?}。',
  '颜色用 #RRGGBB；尺寸单位是 px（96 DPI）；字号 fontSize 也是 px。',
  'id 必须来自 ppt_canvas_context 返回的 elements[].id。',
  '批注批次还需 patch.annotationResults:[{annotationId,status:"changed"|"unchanged"|"unsupported",reason?}]；每条 ops 加 annotationId。',
].join('\n')

// —— 参数简写 → 模型 API 认的 JSON Schema ——
//
// 宿主的 tools.register() 对 parameters 是**原样透传**（它不同于 defineTool：
// 后者才会调用 parameterSchemaSpecToJsonSchema 把简写编译成
// { type:'object', properties, required }）。所以直接写 { path: {...} } 这种属性简写，
// 模型 API 收到的根节点就没有 type，整轮请求被拒：
//   Invalid schema for function 'ppt_canvas_apply':
//   schema must be a JSON Schema of 'type: "object"', got 'type: null'.
// 简写里的 `required: true` 标记同理必须上提成父级的 required 数组 ——
// 属性自己的 schema 里不能出现布尔 required。
function compileSchema(node) {
  if (Array.isArray(node)) return node.map(compileSchema)
  if (node === null || typeof node !== 'object') return node
  const compiled = {}
  for (const [key, value] of Object.entries(node)) {
    if (key === 'required' && value === true) continue // 交给父级 compileProperties 收集
    if (key === 'properties' && value !== null && typeof value === 'object') {
      const holder = compileProperties(value)
      compiled.properties = holder.properties
      if (holder.required !== undefined) compiled.required = [...(compiled.required ?? []), ...holder.required]
      continue
    }
    if (key === 'items') { compiled.items = compileSchema(value); continue }
    compiled[key] = value
  }
  return compiled
}

function compileProperties(propertyMap) {
  const properties = {}
  const required = []
  for (const [name, spec] of Object.entries(propertyMap)) {
    if (spec !== null && typeof spec === 'object' && spec.required === true) required.push(name)
    properties[name] = compileSchema(spec ?? {})
  }
  return required.length === 0 ? { properties } : { properties, required }
}

function parameterSchema(propertyMap) {
  if (propertyMap === undefined || propertyMap === null) return { type: 'object', properties: {} }
  return { type: 'object', ...compileProperties(propertyMap) }
}

/**
 * @param {object} tools  DSH 的 tools 服务（ctx.get('tools')）
 * @param {import('./deck-store.js').DeckStore} store
 */
export function registerTools(tools, store, bus, logger) {
  const disposers = []

  // 所有工具统一在注册出口编译参数简写：下面四个 definition 仍按简写书写，
  // 但真正进宿主注册表（进而发给模型 API）的 parameters 一定是对象根 schema。
  const register = tools.register.bind(tools)
  tools = {
    register: definition => register({ ...definition, parameters: parameterSchema(definition.parameters) }),
  }

  disposers.push(tools.register({
    name: 'ppt_canvas_open',
    description: [
      '在 PPT 协同编辑画布中打开一个 .pptx 文件（绝对路径）。',
      '打开后画布会显示每一页的元素；用户选中元素并下达指令时，用 ppt_canvas_context 取回选区。',
      '不传 path 时创建/打开一份内置演示文稿，便于试用整条链路。',
    ].join('\n'),
    parameters: {
      path: { type: 'string', description: '要打开的 .pptx 绝对路径；留空则打开内置演示文稿。' },
    },
    output: {
      // 宿主 assertSupportedJsonSchema 的类型白名单不含 'json'（实测 2026-10-14：4 工具全因
      // {type:'json'} 注册失败）。根节点必须用白名单内的类型；'object' + 开放属性是最小可行写法。
      schema: { type: 'object', additionalProperties: true },
      render: (_args, value) => [{ type: 'text', text: JSON.stringify(value, null, 2) }],
    },
    async execute(args) {
      const deck = args.path === undefined || args.path === ''
        ? await store.openDemo()
        : await store.open(args.path)
      bus.emit({ type: 'deck-opened', file: deck.file, rev: deck.rev, by: 'ai' })
      return {
        file: deck.file,
        rev: deck.rev,
        slideCount: deck.slides.length,
        slideSize: { w: deck.slideWidth, h: deck.slideHeight },
        shapes: deck.slides.map(slide => ({ index: slide.index, name: slide.name, shapeCount: slide.shapes.length })),
      }
    },
  }))

  disposers.push(tools.register({
    name: 'ppt_canvas_context',
    description: [
      '取回一次「选区 + 用户指令」的完整上下文：用户选中的每个元素及其属性',
      '（位置、尺寸、样式、层级 z、文本内容），以及用户的自然语言指令原文。',
      'requestId 来自用户在画布上发送指令时生成的请求（也会出现在用户消息里）。',
      '必须先调用本工具拿到 elements，再生成 ops。',
    ].join('\n'),
    parameters: {
      requestId: { type: 'string', required: true, description: '画布请求 id，形如 req_xxx。' },
    },
    output: {
      // 宿主 assertSupportedJsonSchema 的类型白名单不含 'json'（实测 2026-10-14：4 工具全因
      // {type:'json'} 注册失败）。根节点必须用白名单内的类型；'object' + 开放属性是最小可行写法。
      schema: { type: 'object', additionalProperties: true },
      render: (_args, value) => [{ type: 'text', text: JSON.stringify(value, null, 2) }],
    },
    execute(args) {
      const context = store.consumeContext(args.requestId)
      return { context, guidance: `${PATCH_SCHEMA_NOTE}\n${context.selectionMode === 'annotations' ? '本次为批注批次：每条 op 的 annotationId 必须匹配对应批注，只能修改该条 selectedIds；整批一次提交、一份候选、等待用户确认。' : (context.requiresApproval ? '本次为区域建议：只能修改 selectedIds，提交后等待用户在画布确认；原文件尚未修改。' : '')}` }
    },
  }))

  disposers.push(tools.register({
    name: 'ppt_canvas_apply',
    description: [
      '把修改方案（patch）应用到当前打开的 PPT 上。校验先于写入：任何一条 op 失败则整份方案不落盘。',
      'dryRun: true 只做校验与试算，返回将要执行的 ops 与告警，不改文件 —— 方案复杂或不确定时先用它。',
      '应用成功后 Host 会写盘、记录一次撤销点，并返回新的 rev；画布会自动刷新到新版本。',
      '区域请求/需要确认的请求只生成候选并返回 pendingApproval:true；原文件与撤销历史不变，必须等待用户在画布确认。',
      SYSTEM_HINT,
      '',
      PATCH_SCHEMA_NOTE,
    ].join('\n'),
    parameters: {
      // patch 必须**完整声明结构**且 object 一律 additionalProperties:false：
      // ① 布尔 additionalProperties:true 会被模型 API 的严格校验判为
      //    "got 'type: null'"（2026-10-15 实测，request_id dc48fd7f…）；
      // ② 运行时 validateArgs 按这个 schema 严格校验模型参数，声明即约束。
      // 字段清单与 PATCH_SCHEMA_NOTE 一一对应；items 内不允许 required。
      patch: {
        type: 'object',
        additionalProperties: false,
        required: true,
        description: '修改方案对象：{ summary, ops: [...] }。',
        properties: {
          summary: { type: 'string', description: '一句话说明改了什么。' },
          annotationResults: {
            type: 'array', description: '仅批注批次需要：每条批注恰好一项处理结果；changed 必须有操作，unchanged/unsupported 不得有操作。',
            items: { type: 'object', additionalProperties: false, properties: {
              annotationId: { type: 'string' }, status: { type: 'string', enum: ['changed', 'unchanged', 'unsupported'] }, reason: { type: 'string' },
            } },
          },
          ops: {
            type: 'array',
            required: true,
            description: '修改操作列表，按顺序执行；任何一条失败则整份方案不落盘。',
            items: {
              type: 'object',
              additionalProperties: false,
              properties: {
                op: { type: 'string', description: 'setText/setTextStyle/setFill/setLine/setGeometry/move/resize/align/setZ/bringToFront/sendToBack/remove/duplicate 之一。' },
                annotationId: { type: 'string', description: '批注批次必填：该操作所属批注；目标必须来自这条批注的 selectedIds。旧单选/区域请求省略。' },
                id: { type: 'string', description: '目标元素 id，来自 ppt_canvas_context 返回的 elements[].id。' },
                ids: { type: 'array', items: { type: 'string' }, description: 'align 批量操作的目标 id 列表。' },
                mode: { type: 'string', description: 'align 的模式：left/hcenter/right/top/vcenter/bottom/distributeH/distributeV。' },
                paragraphs: {
                  type: 'array',
                  description: 'setText 的段落，每段 { runs: [{ text }] }。',
                  items: {
                    type: 'object',
                    additionalProperties: false,
                    properties: {
                      align: { type: 'string' },
                      runs: {
                        type: 'array',
                        items: {
                          type: 'object',
                          additionalProperties: false,
                          properties: { text: { type: 'string' } },
                        },
                      },
                    },
                  },
                },
                color: { type: 'string', description: '#RRGGBB。' },
                fontSize: { type: 'number', description: 'px。' },
                bold: { type: 'boolean' },
                italic: { type: 'boolean' },
                underline: { type: 'boolean' },
                align: { type: 'string', description: 'left/center/right。' },
                fontFamily: { type: 'string' },
                width: { type: 'number', description: 'setLine 的线宽 px。' },
                dash: { type: 'string', description: 'solid/dash。' },
                x: { type: 'number' },
                y: { type: 'number' },
                w: { type: 'number' },
                h: { type: 'number' },
                rotation: { type: 'number', description: '度。' },
                dx: { type: 'number' },
                dy: { type: 'number' },
                dw: { type: 'number' },
                dh: { type: 'number' },
                z: { type: 'number' },
              },
            },
          },
        },
      },
      dryRun: { type: 'boolean', description: '仅校验与试算，不写盘。' },
      requestId: { type: 'string', description: '本次修改对应的画布请求 id（用于版本冲突检测）。' },
    },
    output: {
      // 宿主 assertSupportedJsonSchema 的类型白名单不含 'json'（实测 2026-10-14：4 工具全因
      // {type:'json'} 注册失败）。根节点必须用白名单内的类型；'object' + 开放属性是最小可行写法。
      schema: { type: 'object', additionalProperties: true },
      render: (_args, value) => [{ type: 'text', text: JSON.stringify(value, null, 2) }],
    },
    async execute(args) {
      const result = await store.apply(args.patch, {
        dryRun: args.dryRun === true,
        source: 'ai',
        requestId: typeof args.requestId === 'string' ? args.requestId : undefined,
      })
      if (result.pendingApproval === true) {
        bus.emit({ type: 'proposal-ready', requestId: result.requestId, summary: result.summary, by: 'ai' })
      } else if (result.status === 'blocked') {
        bus.emit({ type: 'proposal-blocked', requestId: result.requestId, issues: result.issues, by: 'ai' })
      } else if (result.applied === true) {
        bus.emit({ type: 'applied', rev: result.rev, summary: result.summary, changedIds: result.changedIds, by: 'ai' })
      }
      // deck 太大，不塞进模型上下文；画布通过 HTTP 拉新版本。
      const { deck, ...rest } = result
      return { ...rest, slideCount: deck?.slides?.length ?? null }
    },
  }))

  disposers.push(tools.register({
    name: 'ppt_canvas_history',
    description: [
      '查看/操作当前 PPT 的编辑历史。action=status 返回 rev 与能否撤销重做；',
      'action=undo / action=redo 回退或重做 steps 步（默认 1），文件会被真正改写回对应版本。',
      '用户说「撤销」「恢复」「刚才那步不要了」时用它。',
    ].join('\n'),
    parameters: {
      action: { type: 'string', required: true, enum: ['status', 'undo', 'redo'], description: '要执行的历史操作。' },
      steps: { type: 'number', description: '撤销/重做的步数，默认 1。' },
    },
    output: {
      // 宿主 assertSupportedJsonSchema 的类型白名单不含 'json'（实测 2026-10-14：4 工具全因
      // {type:'json'} 注册失败）。根节点必须用白名单内的类型；'object' + 开放属性是最小可行写法。
      schema: { type: 'object', additionalProperties: true },
      render: (_args, value) => [{ type: 'text', text: JSON.stringify(value, null, 2) }],
    },
    async execute(args) {
      if (args.action === 'status') {
        const open = store.requireCurrent()
        const status = store.historyStatus()
        return { file: open.filePath, rev: status.rev, canUndo: status.canUndo, canRedo: status.canRedo, entries: status.entries }
      }
      if (store.hasPendingRegion()) throw new DeckError('badRequest', '当前区域建议需要先在画布确认或取消，AI 不能直接修改历史。')
      const steps = typeof args.steps === 'number' ? args.steps : 1
      const deck = args.action === 'undo' ? await store.undo(steps, { source: 'ai' }) : await store.redo(steps, { source: 'ai' })
      bus.emit({ type: 'applied', rev: deck.rev, summary: args.action, changedIds: [], by: 'ai' })
      return { file: deck.file, rev: deck.rev, action: args.action, slideCount: deck.slides.length }
    },
  }))

  return () => { for (const dispose of disposers) dispose() }
}

export { SYSTEM_HINT, PATCH_SCHEMA_NOTE, DeckError }
