/* Workspace chrome only. Slide content and document mutations belong to the
 * injected canvas, inspector and annotation workflow. Kept dependency-free so
 * the build can inline this factory into the host's client module. */
function createWorkspaceUi({ React, h = React.createElement, win, findShape, Inspector, savePrefs }) {
  const iconPaths = {
    cursor: ['m5 3 14 10-7 1-3 7Z'],
    annotate: ['M21 11.5V19a2 2 0 0 1-2 2H5a2 2 0 0 1-2-2V5a2 2 0 0 1 2-2h7.5', 'm15 3 6 6', 'm9 15 2-6 7-7 4 4-7 7Z'],
    hand: ['M8 13V6a2 2 0 0 1 4 0v6', 'M12 11V4a2 2 0 0 1 4 0v8', 'M16 11V7a2 2 0 0 1 4 0v8c0 4-3 6-7 6h-1c-2 0-3-1-4-2l-5-6a2 2 0 0 1 3-3l2 3'],
    undo: ['m9 5-5 4 5 4', 'M4 9h9a6 6 0 0 1 0 12h-2'],
    redo: ['m15 5 5 4-5 4', 'M20 9h-9a6 6 0 0 0 0 12h2'],
    pages: ['M7 3h12v14H7z', 'M4 7H3v14h12v-1'],
    panel: ['M3 4h18v16H3z', 'M15 4v16'],
    more: ['M5 12h.01', 'M12 12h.01', 'M19 12h.01'],
    minus: ['M5 12h14'],
    plus: ['M5 12h14', 'M12 5v14'],
    file: ['M6 3h8l4 4v14H6z', 'M14 3v5h5', 'M9 12h6', 'M9 16h6'],
    check: ['m5 12 4 4L19 6'],
    close: ['m6 6 12 12', 'M18 6 6 18'],
    chevron: ['m9 5 7 7-7 7'],
    target: ['M8 3H3v5', 'M16 3h5v5', 'M21 16v5h-5', 'M8 21H3v-5', 'M9 9h6v6H9z'],
    trash: ['M3 6h18', 'M9 6V3h6v3', 'M5 6l1 15h12l1-15', 'M10 10v7', 'M14 10v7'],
    fit: ['M8 3H3v5', 'M16 3h5v5', 'M21 16v5h-5', 'M8 21H3v-5'],
    info: ['M12 11v6', 'M12 7h.01'],
    edit: ['m4 16-1 5 5-1L21 7l-4-4Z', 'm14 6 4 4'],
    previous: ['m14 5-7 7 7 7'],
  }
  const mac = /Mac|iPhone|iPad/.test(win?.navigator?.platform ?? '')
  const command = mac ? '⌘' : 'Ctrl+'
  function Icon({ name }) {
    return h('svg', { className: 'dsh-ppt-ui-icon', width: 18, height: 18, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor', strokeWidth: 1.7, strokeLinecap: 'round', strokeLinejoin: 'round', 'aria-hidden': true },
      ...(iconPaths[name] ?? iconPaths.info).map((d, index) => h('path', { key: index, d })))
  }
  function invoke(actions, name, store, ...args) {
    if (typeof actions?.[name] !== 'function') return
    try {
      const result = actions[name](...args)
      if (result?.catch) result.catch(error => store?.set({ error: error?.message ?? String(error) }))
      return result
    } catch (error) { store?.set({ error: error?.message ?? String(error) }) }
  }
  function Button({ children, icon, label, className = '', ...props }) {
    return h('button', { type: 'button', ...props, className: `dsh-ppt-ui-button ${className}`, ...(label ? { 'aria-label': label, title: props.title ?? label } : {}) },
      icon ? h(Icon, { name: icon }) : null, children)
  }
  const textInput = target => /^(INPUT|TEXTAREA|SELECT)$/.test(target?.tagName ?? '') || target?.isContentEditable
  function savedState(state, deck) {
    if (state.loading) return { text: state.importPhase?.label || (typeof state.importPhase === 'string' ? state.importPhase : '') || state.loadingLabel || '正在打开…', tone: 'busy' }
    if (!deck) return { text: '未打开演示文稿', tone: 'muted' }
    if (state.saving || /保存/.test(state.aiPhase ?? '')) return { text: '正在保存…', tone: 'busy' }
    if (state.externalChangeWarned) return { text: '检测到外部修改', tone: 'warn' }
    if (state.annotationBatch || state.proposal) return { text: '原文件未修改', tone: 'muted' }
    if (state.error) return { text: '有待处理事项', tone: 'warn' }
    if (state.editingId || state.geometryPreview) return { text: '正在编辑', tone: 'muted' }
    return { text: deck.importInfo?.kind === 'copy' ? '已保存到导入副本' : '已保存到文稿', tone: 'saved' }
  }

  function Header({ state, store, deck, actions, titleBar, sessionIds = [], logOp }) {
    const [menu, setMenu] = React.useState(null)
    const [menuHeight, setMenuHeight] = React.useState(480)
    const menuRef = React.useRef(null)
    const triggerRef = React.useRef(null)
    const menuFocusRef = React.useRef(null)
    const locked = Boolean(state.annotationBatch || state.sending || state.loading || state.saving)
    const file = deck?.file?.split(/[/\\]/).pop() ?? 'PPT 工作台'
    const status = savedState(state, deck)
    React.useEffect(() => {
      if (!menu) return undefined
      const onDown = event => { if (!menuRef.current?.contains(event.target) && !triggerRef.current?.contains(event.target)) setMenu(null) }
      const onKey = event => {
        if (event.key === 'Escape') {
          event.preventDefault(); event.stopPropagation()
          if (menu !== 'root') { menuFocusRef.current = menu; setMenu('root') }
          else { setMenu(null); triggerRef.current?.focus() }
        }
      }
      win.addEventListener('pointerdown', onDown)
      win.addEventListener('keydown', onKey)
      const desired = menuFocusRef.current && menuRef.current?.querySelector(`[data-submenu="${menuFocusRef.current}"]`)
      ;(desired || menuRef.current?.querySelector('[role="menuitem"]:not(:disabled)'))?.focus()
      menuFocusRef.current = null
      return () => { win.removeEventListener('pointerdown', onDown); win.removeEventListener('keydown', onKey) }
    }, [menu])
    React.useLayoutEffect(() => {
      if (!menu) return undefined
      const node = menuRef.current
      const workspace = node?.closest('.dsh-ppt-panel')
      const measure = () => {
        const bounds = workspace?.getBoundingClientRect()
        const top = node ? node.offsetTop + (node.offsetParent?.getBoundingClientRect().top ?? bounds?.top ?? 0) : 0
        if (bounds) setMenuHeight(Math.max(48, Math.floor(bounds.bottom - top - 8)))
      }
      measure()
      const observer = win.ResizeObserver ? new win.ResizeObserver(measure) : null
      if (workspace) observer?.observe(workspace)
      win.addEventListener('resize', measure)
      return () => { observer?.disconnect(); win.removeEventListener('resize', measure) }
    }, [menu])
    const item = (label, fn, disabled = false, extra = {}) => h('button', {
      type: 'button', role: 'menuitem', className: 'dsh-ppt-workspace-menu-item', disabled, ...extra,
      onClick: () => { setMenu(null); triggerRef.current?.focus(); fn() },
    }, label)
    const submenu = (label, name, detail) => h('button', {
      type: 'button', role: 'menuitem', className: 'dsh-ppt-workspace-menu-item has-submenu', 'data-submenu': name, 'aria-haspopup': 'menu',
      onClick: () => setMenu(name),
    }, h('span', null, label), detail ? h('small', null, detail) : null, h(Icon, { name: 'chevron' }))
    const back = label => h('button', { type: 'button', role: 'menuitem', className: 'dsh-ppt-workspace-menu-item is-back', onClick: () => { menuFocusRef.current = menu; setMenu('root') } }, h(Icon, { name: 'previous' }), label)
    return h('header', {
      className: `dsh-ppt-workspace-header${titleBar?.draggable && state.workspaceMode !== 'workbench' ? ' is-draggable' : ''}`,
      ...(titleBar?.onPointerDown && state.workspaceMode !== 'workbench' ? { onPointerDown: titleBar.onPointerDown } : {}),
    },
      h('div', { className: 'dsh-ppt-document-title' },
        h('span', { className: 'dsh-ppt-document-icon' }, h(Icon, { name: 'file' })),
        h('strong', { title: deck?.file ?? file }, file),
        deck?.importInfo?.kind === 'copy' ? h('span', { className: 'dsh-ppt-import-badge', title: '当前编辑的是导入副本，修改保存在本机，不覆盖拖入的原文件。' }, '导入副本') : null,
        h('span', { className: `dsh-ppt-save-state is-${status.tone}`, title: deck?.file, role: 'status', 'aria-live': 'polite' },
          status.tone === 'saved' ? h(Icon, { name: 'check' }) : null, status.text),
      ),
      h('div', { className: 'dsh-ppt-header-actions' },
        h(Button, { icon: 'undo', className: 'dsh-ppt-history-tool', label: `撤销（${command}Z）`, disabled: !state.history?.canUndo || locked, onClick: () => invoke(actions, 'undo', store) }),
        h(Button, { icon: 'redo', className: 'dsh-ppt-history-tool', label: `重做（${command}Shift+Z）`, disabled: !state.history?.canRedo || locked, onClick: () => invoke(actions, 'redo', store) }),
        h('span', { className: 'dsh-ppt-ui-divider' }),
        h('button', { type: 'button', ref: triggerRef, className: `dsh-ppt-ui-button${menu ? ' is-active' : ''}`, 'aria-label': '更多操作', title: '更多操作', 'aria-haspopup': 'menu', 'aria-expanded': Boolean(menu), onClick: () => setMenu(menu ? null : 'root') }, h(Icon, { name: 'more' })),
        h(Button, { icon: 'close', label: '返回 DSH', title: '收起工作台，返回 DSH（Esc）', onClick: actions.minimize }, '返回 DSH'),
      ),
      menu ? h('div', { className: 'dsh-ppt-workspace-menu', ref: menuRef, role: 'menu', 'aria-label': ({ root: '工作台更多操作', view: '视图', ai: 'AI 连接', advanced: '高级与帮助' })[menu], style: { maxHeight: menuHeight },
        onKeyDown: event => {
          event.stopPropagation()
          if (event.key === 'Escape') {
            event.preventDefault()
            if (menu !== 'root') { menuFocusRef.current = menu; setMenu('root') }
            else { setMenu(null); triggerRef.current?.focus() }
            return
          }
          if (event.key === 'ArrowLeft' && menu !== 'root') { event.preventDefault(); menuFocusRef.current = menu; setMenu('root'); return }
          if (event.key === 'ArrowRight' && win.document.activeElement?.dataset.submenu) { event.preventDefault(); win.document.activeElement.click(); return }
          if (event.key === 'Tab') { setMenu(null); return }
          if (!['ArrowDown', 'ArrowUp', 'Home', 'End'].includes(event.key)) return
          const items = [...event.currentTarget.querySelectorAll('[role="menuitem"]:not(:disabled)')].filter(node => node.getClientRects().length)
          if (!items.length) return
          event.preventDefault()
          const at = items.indexOf(win.document.activeElement)
          const next = event.key === 'Home' ? 0 : event.key === 'End' ? items.length - 1 : (at + (event.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length
          items[next]?.focus()
        },
      },
        menu === 'root' ? h(React.Fragment, null,
          item('打开本地演示文稿…', () => invoke(actions, 'pickAndOpen', store), locked),
          item('导出已保存的 PPTX', () => invoke(actions, 'exportPresentation', store), locked || !deck || Boolean(state.editingId || state.geometryPreview || state.manualRetry || state.proposal)),
          item('导出批注记录（JSON）', () => invoke(actions, 'exportAnnotations', store), !deck || !(state.annotations.some(n => n.instruction.trim()) || state.annotationArchives.length)),
          item('打开内置演示文稿', () => invoke(actions, 'openDemo', store), locked),
          item('重新读取文稿', () => invoke(actions, 'reload', store), locked || !deck),
          h('div', { className: 'dsh-ppt-menu-separator', role: 'separator' }),
          submenu('视图', 'view'), submenu('AI 连接', 'ai', state.connectedSession ? '已连接' : '未连接'), submenu('高级与帮助', 'advanced'),
        ) : null,
        menu === 'view' ? h(React.Fragment, null, back('视图'),
        item('撤销', () => invoke(actions, 'undo', store), locked || !state.history?.canUndo, { className: 'dsh-ppt-workspace-menu-item dsh-ppt-compact-history' }),
        item('重做', () => invoke(actions, 'redo', store), locked || !state.history?.canRedo, { className: 'dsh-ppt-workspace-menu-item dsh-ppt-compact-history' }),
        item(state.workspaceMode === 'floating' ? '切换到完整工作台' : '切换到浮动面板', () => {
          const workspaceMode = state.workspaceMode === 'floating' ? 'workbench' : 'floating'
          store.set({ workspaceMode }); savePrefs?.({ workspaceMode })
        }),
        item(state.renderMode === 'dom' ? '使用精确预览' : '使用内置预览', () => {
          const renderMode = state.renderMode === 'dom' ? 'fitted' : 'dom'
          store.set({ renderMode }); savePrefs?.({ renderMode })
        }, locked)) : null,
        menu === 'advanced' ? h(React.Fragment, null, back('高级与帮助'),
          item('按本地路径打开原件…', () => store.set({ askPath: true }), locked),
        item(state.selectionTool === 'region' ? '退出区域框选' : '区域框选（兼容模式）', () => store.set({ selectionTool: state.selectionTool === 'region' ? 'select' : 'region', region: null, regionCapture: null, selectedIds: [], editingId: null }),
          locked || !deck || Boolean(state.pendingRequestId), { 'data-testid': 'region-tool', 'aria-pressed': state.selectionTool === 'region' }),
          item('诊断与操作记录', () => store.set({ diagnosticsOpen: true })),
        ) : null,
        menu === 'ai' ? h(React.Fragment, null, back('AI 连接'),
        h('div', { className: 'dsh-ppt-menu-section-label' }, state.connectedSession ? '当前已连接' : '选择会话'),
        ...sessionIds.slice(-6).reverse().map((id, index) => item(`${id === state.sessionId ? '✓ 当前会话' : `会话 ${sessionIds.length - index}`}`, () => {
          store.set({ sessionId: id }); savePrefs?.({ sessionId: id }); logOp?.('已切换 AI 会话', 'ok')
        }, locked, { key: id, title: id })),
        item('连接最近的会话', () => invoke(actions, 'newSession', store), locked),
        ) : null,
      ) : null,
    )
  }

  function Toolbar({ state, store, deck, actions }) {
    const choose = tool => {
      if (!deck || (tool === 'annotate' && (state.annotationBatch || state.sending))) return
      if (state.editingAnnotationId) invoke(actions, 'finishAnnotation', store, state.editingAnnotationId)
      store.set({ selectionTool: tool, editingId: null, ...(tool === 'annotate' ? { rightTab: 'annotations', rightOpen: true } : {}) })
    }
    React.useEffect(() => {
      const onKey = event => {
        if (!state.open || event.defaultPrevented || event.isComposing || event.keyCode === 229 || textInput(event.target) || event.metaKey || event.ctrlKey || event.altKey) return
        if (!event.target?.closest?.('.dsh-ppt-workspace')) return
        const tool = { v: 'select', a: 'annotate', h: 'hand' }[event.key.toLowerCase()]
        if (tool) { event.preventDefault(); choose(tool) }
      }
      win.addEventListener('keydown', onKey)
      return () => win.removeEventListener('keydown', onKey)
    }, [state.open, state.annotationBatch, state.sending, state.editingAnnotationId, deck, store, actions])
    const tools = [['select', 'cursor', '选择', 'V'], ['annotate', 'annotate', '添加批注', 'A'], ['hand', 'hand', '抓手', 'H']]
    return h('div', { className: 'dsh-ppt-workspace-toolbar', role: 'toolbar', 'aria-label': '画布工具' },
      h('div', { className: 'dsh-ppt-canvas-tools', role: 'group', 'aria-label': '画布工具模式' }, tools.map(([tool, icon, label, key]) =>
        h(Button, { key: tool, icon, label: `${label}（${key}）`, className: state.selectionTool === tool ? 'is-active' : '', disabled: !deck || (tool === 'annotate' && Boolean(state.annotationBatch || state.sending)), 'aria-pressed': state.selectionTool === tool, 'data-testid': `tool-${tool}`, onClick: () => choose(tool) },
          h('span', { className: 'dsh-ppt-tool-label' }, label), h('kbd', null, key)))),
      h('span', { className: 'dsh-ppt-toolbar-hint' }, state.reanchorAnnotationId ? '在画布上点击对象或拖出区域，重新定位这条批注' : state.selectionTool === 'annotate' ? '点击对象，或拖框标记一处要求' : state.selectionTool === 'hand' ? '拖动画布浏览 · 空格临时切换抓手' : '双击编辑文字 · 拖动调整对象'),
      h('div', { className: 'dsh-ppt-toolbar-panels' },
        h(Button, { icon: 'pages', className: 'dsh-ppt-pages-wide', label: state.showThumbs ? '收起页面列表' : '展开页面列表', 'aria-pressed': Boolean(state.showThumbs), onClick: () => store.set({ showThumbs: !state.showThumbs }) }),
        h(Button, { icon: 'pages', className: 'dsh-ppt-pages-compact', label: state.narrowPages ? '收起页面列表' : '展开页面列表', 'aria-pressed': Boolean(state.narrowPages), onClick: () => store.set({ narrowPages: !state.narrowPages }) }),
        h(Button, { icon: 'panel', label: state.rightOpen === false ? '展开侧栏' : '收起侧栏', 'aria-pressed': state.rightOpen !== false, onClick: () => store.set({ rightOpen: state.rightOpen === false }) }),
      ),
    )
  }

  function noteLabel(deck, note) {
    if (note.target?.kind === 'region') return '自定义区域'
    const shape = findShape?.(deck, note.target?.elementId)
    if (!shape) return note.status === 'unanchored' ? '对象已失效' : '对象批注'
    const plain = String(shape.text?.plain ?? '').replace(/\s+/g, ' ').trim()
    if (plain) return `文字 · ${plain.slice(0, 36)}`
    return /image|picture/i.test(shape.type ?? shape.kind ?? '') || shape.image ? '图片' : '形状'
  }
  function noteStatus(note, result, frozen) {
    if (result) return ({ changed: ['已处理', 'success'], unchanged: ['无需修改', 'muted'], unsupported: ['暂不支持', 'warn'] })[result.status] ?? ['需要检查', 'warn']
    if (note.status === 'unanchored') return ['需要重新定位', 'warn']
    if (note.status === 'review') return ['需要复核', 'warn']
    return frozen ? ['本批处理中', 'muted'] : note.instruction?.trim() ? ['待发送', 'muted'] : ['草稿', 'muted']
  }
  function AnnotationCard({ note, state, store, deck, actions, frozen, result, issues }) {
    const id = note.annotationId
    const active = state.activeAnnotationId === id
    const editing = !frozen && state.editingAnnotationId === id && state.annotationEditorPlacement === 'sidebar'
    const editorRef = React.useRef(null)
    const [menu, setMenu] = React.useState(false)
    const menuRef = React.useRef(null)
    const triggerRef = React.useRef(null)
    const rememberSelection = node => {
      if (!node) return
      const next = { annotationId: id, start: node.selectionStart, end: node.selectionEnd, direction: node.selectionDirection || 'none' }
      const prior = store.get().annotationEditorSelection
      if (!prior || Object.keys(next).some(key => next[key] !== prior[key])) store.set({ annotationEditorSelection: next })
    }
    React.useLayoutEffect(() => {
      if (!editing || !editorRef.current) return undefined
      const node = editorRef.current, selection = store.get().annotationEditorSelection
      node.focus({ preventScroll: true })
      if (selection?.annotationId === id) node.setSelectionRange(selection.start, selection.end, selection.direction)
      else node.setSelectionRange(node.value.length, node.value.length)
      return () => { if (store.get().editingAnnotationId === id) rememberSelection(node) }
    }, [editing, id])
    React.useEffect(() => {
      if (!menu) return undefined
      const outside = event => { if (!menuRef.current?.contains(event.target) && !triggerRef.current?.contains(event.target)) setMenu(false) }
      win.addEventListener('pointerdown', outside)
      menuRef.current?.querySelector('button:not(:disabled)')?.focus()
      return () => win.removeEventListener('pointerdown', outside)
    }, [menu])
    const status = noteStatus(note, result, frozen)
    const focusAfterClose = () => win.requestAnimationFrame(() => {
      const target = win.document.querySelector(`.dsh-ppt-annotation-card[data-annotation-id="${id}"] .dsh-ppt-annotation-summary`) || win.document.querySelector('.dsh-ppt-native-canvas')
      target?.focus({ preventScroll: true })
    })
    const complete = () => { invoke(actions, 'finishAnnotation', store, id); focusAfterClose() }
    const messages = [...new Set([result?.reason, ...issues.map(issue => issue.message)].filter(Boolean))]
    return h('article', { className: `dsh-ppt-annotation-card${active ? ' is-active' : ''}${frozen ? ' is-frozen' : ''}${editing ? ' is-editing' : ''}`, 'data-annotation-id': id, 'data-testid': `annotation-card-${note.number}` },
      h('div', { className: 'dsh-ppt-annotation-card-top' },
        h('input', { type: 'checkbox', checked: note.included !== false, disabled: frozen, 'aria-label': `将批注 ${note.number} 加入本批`, onChange: event => invoke(actions, 'updateAnnotation', store, id, { included: event.target.checked }) }),
        h('button', { type: 'button', className: 'dsh-ppt-annotation-locate', title: `定位到画布上的批注 · ${findShape?.(deck, note.target?.elementId)?.name || noteLabel(deck, note)}`, onClick: () => invoke(actions, 'focusAnnotation', store, id, { edit: false }) },
          h('span', { className: 'dsh-ppt-annotation-number' }, String(note.number)), h('span', null, noteLabel(deck, note))),
        h('span', { className: `dsh-ppt-note-state is-${status[1]}` }, status[0]),
      ),
      editing ? h('textarea', {
        ref: editorRef,
        className: 'dsh-ppt-annotation-requirement', 'aria-label': `批注 ${note.number} 的要求`,
        value: note.instruction ?? '', rows: 3, disabled: frozen, placeholder: '描述这一处需要怎样修改…',
        onSelect: event => rememberSelection(event.currentTarget), onBlur: event => rememberSelection(event.currentTarget),
        onChange: event => invoke(actions, 'updateAnnotation', store, id, { instruction: event.target.value }),
        onKeyDown: event => {
          event.stopPropagation()
          if (event.isComposing || event.nativeEvent?.isComposing || event.keyCode === 229) return
          if ((event.key === 'Enter' && (event.ctrlKey || event.metaKey)) || event.key === 'Escape') {
            event.preventDefault(); rememberSelection(event.currentTarget); complete()
          }
        },
      }) : h('button', { type: 'button', className: 'dsh-ppt-annotation-summary', onClick: () => invoke(actions, 'focusAnnotation', store, id, { edit: false }), 'aria-label': `定位批注 ${note.number}：${note.instruction || '尚未填写要求'}` }, note.instruction || '尚未填写要求'),
      messages.length ? h('div', { className: 'dsh-ppt-annotation-result', role: status[1] === 'warn' ? 'status' : undefined }, messages.map((message, index) => h('p', { key: index }, message))) : null,
      !frozen ? h('div', { className: 'dsh-ppt-annotation-card-actions' },
        note.status === 'review' ? h(Button, { className: 'is-small', onClick: () => invoke(actions, 'reviewAnnotation', store, id) }, '确认定位有效') : null,
        note.status === 'unanchored' ? h(Button, { icon: 'target', className: 'is-small', onClick: () => invoke(actions, 'reanchorAnnotation', store, id) }, '重新定位') : null,
        editing ? h('span', { className: 'dsh-ppt-editor-hint' }, `${command}Enter 完成`) : h(Button, { icon: 'edit', className: 'is-small', 'aria-label': `编辑批注 ${note.number}`, onClick: () => invoke(actions, 'editAnnotation', store, id) }, '编辑'),
        h('span', { className: 'dsh-ppt-flex-spacer' }),
        editing ? h(Button, { className: 'is-small', onClick: complete }, '完成') : null,
        h('div', { className: 'dsh-ppt-note-menu-wrap' },
          h('button', { ref: triggerRef, type: 'button', className: 'dsh-ppt-ui-button is-small is-quiet', 'aria-label': `批注 ${note.number} 更多操作`, 'aria-haspopup': 'menu', 'aria-expanded': menu, onClick: () => setMenu(!menu) }, h(Icon, { name: 'more' })),
          menu ? h('div', { ref: menuRef, className: 'dsh-ppt-note-menu', role: 'menu', 'aria-label': `批注 ${note.number} 操作`, onKeyDown: event => {
            event.stopPropagation()
            if (event.key === 'Escape') { event.preventDefault(); setMenu(false); triggerRef.current?.focus() }
            if (event.key === 'Tab') setMenu(false)
            if (event.key === 'ArrowDown' || event.key === 'ArrowUp') {
              event.preventDefault(); const items = [...event.currentTarget.querySelectorAll('button')], index = items.indexOf(win.document.activeElement)
              items[(index + (event.key === 'ArrowDown' ? 1 : -1) + items.length) % items.length]?.focus()
            }
          } },
            h('button', { type: 'button', role: 'menuitem', onClick: () => { setMenu(false); invoke(actions, 'reanchorAnnotation', store, id); win.document.querySelector('.dsh-ppt-native-canvas')?.focus({ preventScroll: true }) } }, h(Icon, { name: 'target' }), '重新定位'),
            h('button', { type: 'button', role: 'menuitem', className: 'is-danger', onClick: () => { setMenu(false); invoke(actions, 'removeAnnotation', store, id); focusAfterClose() } }, h(Icon, { name: 'trash' }), '删除批注'),
          ) : null,
        ),
      ) : null,
    )
  }

  function SidePanel({ state, store, deck, actions }) {
    if (state.rightOpen === false) return null
    const frozen = Boolean(state.annotationBatch || state.sending)
    const notes = state.annotations ?? []
    const batchIds = new Set(state.annotationBatch?.annotations?.map(note => note.annotationId) ?? [])
    const displayNotes = state.annotationBatch ? notes.map(note => state.annotationBatch.annotations.find(item => item.annotationId === note.annotationId) ?? note) : notes
    const included = notes.filter(note => note.included !== false && note.instruction?.trim())
    const needsReview = included.filter(note => note.status && note.status !== 'draft')
    const selectedPages = new Set(included.map(note => note.slideId)).size
    const tab = state.rightTab === 'annotations' ? 'annotations' : 'properties'
    const proposal = state.proposal
    const results = proposal?.annotationResults ?? []
    const issues = proposal?.issues ?? []
    const reviewNotes = [...(state.annotationBatch?.annotations ?? [])].sort((a, b) => a.number - b.number)
    const reviewIndex = reviewNotes.findIndex(note => note.annotationId === state.activeAnnotationId)
    const moveReview = step => {
      const next = Math.max(0, Math.min(reviewNotes.length - 1, (reviewIndex < 0 ? (step > 0 ? -1 : reviewNotes.length) : reviewIndex) + step))
      if (reviewNotes[next]) invoke(actions, 'focusAnnotation', store, reviewNotes[next].annotationId, { edit: false })
    }
    const changedCount = results.filter(result => result.status === 'changed').length
    const unchangedCount = results.filter(result => result.status === 'unchanged').length
    const checkCount = results.filter(result => !['changed', 'unchanged'].includes(result.status)).length
    const grouped = new Map()
    for (const slide of deck?.slides ?? []) grouped.set(slide.id, { slide, notes: [] })
    for (const note of [...displayNotes].sort((a, b) => a.number - b.number)) {
      if (!grouped.has(note.slideId)) grouped.set(note.slideId, { slide: null, notes: [] })
      grouped.get(note.slideId).notes.push(note)
    }
    const hasNotes = notes.length > 0
    const chooseTab = value => { store.set({ rightTab: value, rightOpen: true }); savePrefs?.({ rightTab: value }) }
    const tabKey = event => {
      if (!['ArrowLeft', 'ArrowRight', 'Home', 'End'].includes(event.key)) return
      if (event.target.getAttribute('role') !== 'tab') return
      event.preventDefault(); event.stopPropagation()
      const value = event.key === 'Home' ? 'properties' : event.key === 'End' ? 'annotations' : tab === 'properties' ? 'annotations' : 'properties'
      chooseTab(value)
      win.document.getElementById(`dsh-ppt-${value}-tab`)?.focus()
    }
    const batchMessage = proposal?.status === 'ready' ? '方案已生成，在画布上检查修改前后。'
      : proposal?.status === 'blocked' ? '本批存在冲突或无法完成的要求，请检查各条说明。'
        : proposal?.status === 'stale' ? '文稿已变化。放弃旧方案后，复核草稿并重新发送。'
          : state.aiPhase || '本批要求已冻结，仍可切换页面浏览。'
    return h('aside', { className: 'dsh-ppt-workspace-side', 'aria-label': '文稿侧栏', 'data-testid': 'workspace-side-panel' },
      h('div', { className: 'dsh-ppt-side-tabs', role: 'tablist', 'aria-label': '侧栏内容', onKeyDown: tabKey },
        h('button', { type: 'button', role: 'tab', tabIndex: tab === 'properties' ? 0 : -1, 'aria-selected': tab === 'properties', 'aria-controls': 'dsh-ppt-properties-panel', id: 'dsh-ppt-properties-tab', onClick: () => chooseTab('properties') }, '属性'),
        h('button', { type: 'button', role: 'tab', tabIndex: tab === 'annotations' ? 0 : -1, 'aria-selected': tab === 'annotations', 'aria-controls': 'dsh-ppt-annotations-panel', id: 'dsh-ppt-annotations-tab', onClick: () => chooseTab('annotations') }, '批注', hasNotes ? h('span', { className: 'dsh-ppt-tab-count' }, String(notes.length)) : null),
        h(Button, { icon: 'close', label: '收起侧栏', className: 'is-small', onClick: () => store.set({ rightOpen: false }) }),
      ),
      tab === 'properties'
        ? h('fieldset', { id: 'dsh-ppt-properties-panel', className: 'dsh-ppt-side-properties', role: 'tabpanel', 'aria-labelledby': 'dsh-ppt-properties-tab', disabled: frozen },
            deck ? h(Inspector, { store, deck, state, onManualEdit: (ops, label, options) => invoke(actions, 'manual', store, ops, label, options) }) : h('div', { className: 'dsh-ppt-side-empty' }, h(Icon, { name: 'file' }), h('strong', null, '从一份演示文稿开始'), h('p', null, '打开文稿后，选择对象即可调整位置与样式。')))
        : h('div', { id: 'dsh-ppt-annotations-panel', className: 'dsh-ppt-annotations-panel', role: 'tabpanel', 'aria-labelledby': 'dsh-ppt-annotations-tab' },
            h('div', { className: 'dsh-ppt-side-scroll' },
              state.draftStorageError ? h('div', { className: 'dsh-ppt-side-notice is-warning', role: 'alert' }, state.draftStorageError) : null,
              state.annotationBatch ? h('div', { className: `dsh-ppt-side-notice${proposal?.status === 'blocked' || proposal?.status === 'stale' ? ' is-warning' : ''}`, role: 'status', 'aria-live': 'polite' },
                 h('strong', null, state.sending ? '正在生成方案' : proposal?.status === 'ready' ? '本批生成结果' : proposal?.status === 'blocked' ? '本批需要处理' : proposal?.status === 'stale' ? '方案需要更新' : '本批要求已保留'),
                 proposal?.status === 'ready'
                   ? h('p', { className: 'dsh-ppt-result-counts' }, `${changedCount} 条已处理 · ${unchangedCount} 条无需修改${checkCount ? ` · ${checkCount} 条需检查` : ''}`)
                   : h('p', null, batchMessage),
                 reviewNotes.length && proposal ? h('div', { className: 'dsh-ppt-review-navigation', 'aria-label': '逐处检查修改' },
                   h(Button, { icon: 'previous', label: '上一处修改', className: 'is-small', disabled: reviewIndex === 0, onClick: () => moveReview(-1) }),
                   h('span', { 'aria-live': 'polite' }, reviewIndex < 0 ? `共 ${reviewNotes.length} 处` : `${reviewIndex + 1} / ${reviewNotes.length}`),
                   h(Button, { icon: 'chevron', label: '下一处修改', className: 'is-small', disabled: reviewIndex === reviewNotes.length - 1, onClick: () => moveReview(1) }),
                 ) : null) : null,
              !hasNotes ? h('div', { className: 'dsh-ppt-side-empty' }, h('span', { className: 'dsh-ppt-empty-icon' }, h(Icon, { name: 'annotate' })), h('strong', null, '把要改的地方标出来'), h('p', null, '按 A 进入批注模式，点击对象或拖出区域，逐处写下要求。最后统一交给 AI。'),
                h(Button, { className: 'is-primary', disabled: !deck || frozen, onClick: () => store.set({ selectionTool: 'annotate' }) }, '添加第一条批注')) : null,
              ...[...grouped.entries()].filter(([, group]) => group.notes.length).map(([slideId, group]) => h('section', { key: slideId, className: 'dsh-ppt-annotation-page' },
                h('h3', null, group.slide ? `第 ${(deck.slides.indexOf(group.slide) + 1)} 页` : '页面已失效', h('span', null, `${group.notes.length} 条`)),
                group.notes.map(note => h(AnnotationCard, { key: note.annotationId, note, state, store, deck, actions, frozen,
                  result: results.find(result => result.annotationId === note.annotationId), issues: issues.filter(issue => issue.annotationId === note.annotationId || issue.annotationIds?.includes(note.annotationId)) })),
              )),
              issues.filter(issue => !issue.annotationId && !issue.annotationIds?.length).length ? h('div', { className: 'dsh-ppt-side-notice is-warning' }, [...new Set(issues.filter(issue => !issue.annotationId && !issue.annotationIds?.length).map(issue => issue.message).filter(Boolean))].map((message, index) => h('p', { key: index }, message))) : null,
              state.deletedAnnotation && !frozen ? h('div', { className: 'dsh-ppt-deleted-note' }, '批注已删除', h(Button, { className: 'is-small', onClick: () => invoke(actions, 'undoAnnotationDelete', store) }, '撤销')) : null,
              (state.annotationArchives ?? []).length ? h('details', { className: 'dsh-ppt-annotation-archives' },
                h('summary', null, '已完成的批次', h('span', null, String(state.annotationArchives.length))),
                [...state.annotationArchives].reverse().map(archive => h('details', { key: archive.id, className: 'dsh-ppt-archive-entry' },
                  h('summary', null, archive.summary || `${archive.annotations?.length ?? 0} 条批注`, h('time', null, Number.isFinite(archive.at) ? new Date(archive.at).toLocaleDateString('zh-CN', { month: 'numeric', day: 'numeric' }) : '')),
                  (archive.annotations ?? []).map(note => h('div', { key: note.annotationId }, h('span', { className: 'dsh-ppt-archive-number' }, String(note.number)), h('p', null, note.instruction), h('small', null, ({ changed: '已处理', unchanged: '无需修改', unsupported: '暂不支持' })[archive.results?.find(result => result.annotationId === note.annotationId)?.status] ?? '已完成'))),
                ))) : null,
            ),
            h('div', { className: 'dsh-ppt-annotation-footer' },
              state.annotationBatch ? h(React.Fragment, null,
                proposal?.status === 'ready' ? h('p', null, `确认后整批保存 ${batchIds.size} 条要求，可一步撤销。`) : null,
                 proposal?.status === 'ready' && state.previewReady === false ? h('div', { className: `dsh-ppt-preview-feedback${state.previewError ? ' is-warning' : ''}`, role: 'status' }, state.previewError || '正在准备精确预览…', state.previewError ? h(Button, { className: 'is-small', onClick: () => store.set({ canvasCommand: { type: 'retry-render', seq: Date.now() + Math.random() } }) }, '重试预览') : h('span', { className: 'dsh-ppt-ui-spinner' })) : null,
                h('div', { className: 'dsh-ppt-batch-actions' },
                  h(Button, { disabled: state.saving || (state.sending && /保存/.test(state.aiPhase ?? '')), onClick: () => invoke(actions, 'discardProposal', store) }, proposal ? '放弃本批方案' : '停止本批请求'),
                  proposal?.status === 'ready' ? h(Button, { className: 'is-primary', disabled: state.sending || state.previewReady === false, title: state.previewReady === false ? state.previewError || '精确预览正在准备，请稍候' : '确认后将整批修改保存到原文稿', onClick: () => invoke(actions, 'confirmProposal', store) }, state.sending ? '正在保存…' : '确认整批修改')
                    : !state.sending && !proposal ? h(Button, { onClick: () => invoke(actions, 'resumeAnnotations', store) }, '继续等待') : null,
                )) : h(React.Fragment, null,
                  needsReview.length ? h('p', { className: 'is-warning' }, `本批有 ${needsReview.length} 条要求需要复核定位。`) : selectedPages > 4 ? h('p', { className: 'is-warning' }, '一次最多处理 4 页，请调整本批勾选范围。') : h('p', null, included.length ? `已选 ${included.length} 条 · ${selectedPages} 页` : '完成批注后，勾选需要一起处理的要求。'),
                  h(Button, { className: 'is-primary dsh-ppt-send-batch', disabled: !deck || included.length === 0 || needsReview.length > 0 || selectedPages > 4 || state.sending, 'data-testid': 'send-annotations', onClick: () => invoke(actions, 'sendAnnotations', store) }, `发送 ${included.length} 条修改要求`),
                  h('small', null, '草稿保存在此设备 · 方案确认后才修改原文件'),
                ),
            ),
          ),
    )
  }

  function StatusBar({ state, store, deck }) {
    const [draft, setDraft] = React.useState(String(Math.round((state.zoom || 1) * 100)))
    const [focused, setFocused] = React.useState(false)
    const [zoomError, setZoomError] = React.useState('')
    const canceled = React.useRef(false)
    React.useEffect(() => { if (!focused && !zoomError) setDraft(String(Math.round((state.zoom || 1) * 100))) }, [state.zoom, focused, zoomError])
    const send = (type, zoom) => store.set({ canvasCommand: { type, ...(zoom !== undefined ? { zoom } : {}), seq: Date.now() + Math.random() } })
    const commit = () => {
      if (canceled.current) { canceled.current = false; return }
      const value = Number(draft.replace('%', '').trim())
      if (draft.trim() && Number.isFinite(value) && value >= 20 && value <= 400) { setZoomError(''); send('zoom', value / 100) }
      else setZoomError('请输入 20–400 的缩放比例')
    }
    const renderLabel = ({ dom: '内置预览（近似）', direct: '操控预览', loading: '精确预览准备中', precise: '精确预览', fallback: '内置预览（精确图失败）' })[state.canvasRenderStatus]
      ?? (state.renderMode === 'dom' ? '内置预览' : '精确预览准备中')
    return h('footer', { className: 'dsh-ppt-workspace-status' },
      h('div', { className: 'dsh-ppt-status-info' },
        h('span', null, deck ? `第 ${Math.min((state.slideIndex ?? 0) + 1, deck.slides.length)} / ${deck.slides.length} 页` : '未打开文稿'),
        deck ? h('span', { className: 'dsh-ppt-render-state', role: 'status', 'aria-live': 'polite', title: state.canvasRenderStatus === 'precise' ? '按原文稿精确渲染' : '位置即时更新，复杂阴影、图表与混排效果以精确预览为准。' }, renderLabel) : null,
        state.reanchorAnnotationId ? h('span', { className: 'dsh-ppt-status-hint' }, '重新定位批注') : null,
      ),
      h('div', { className: 'dsh-ppt-zoom-controls' },
        h(Button, { icon: 'minus', label: '缩小', disabled: !deck, onClick: () => send('zoom', Math.max(.2, (state.zoom || 1) / 1.1)) }),
        h('label', { className: 'dsh-ppt-zoom-input' }, h('input', { 'aria-label': '画布缩放百分比', 'aria-invalid': !!zoomError, inputMode: 'decimal', value: draft, disabled: !deck, onFocus: event => { setFocused(true); event.target.select() }, onChange: event => { setDraft(event.target.value); setZoomError('') }, onBlur: () => { commit(); setFocused(false) }, onKeyDown: event => {
          if (event.isComposing || event.nativeEvent?.isComposing || event.keyCode === 229) return
          if (event.key === 'Enter') { event.preventDefault(); event.currentTarget.blur() }
          if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); canceled.current = true; setZoomError(''); setDraft(String(Math.round((state.zoom || 1) * 100))); event.currentTarget.blur() }
        } }), h('span', null, '%'), zoomError ? h('span', { className: 'dsh-ppt-zoom-error', role: 'status' }, zoomError) : null),
        h(Button, { icon: 'plus', label: '放大', disabled: !deck, onClick: () => send('zoom', Math.min(4, (state.zoom || 1) * 1.1)) }),
        h('span', { className: 'dsh-ppt-ui-divider' }),
        h(Button, { className: 'is-small', disabled: !deck, onClick: () => send('zoom', 1) }, '100%'),
        h(Button, { icon: 'fit', label: '适合窗口', disabled: !deck, className: 'is-small', onClick: () => send('fit') }),
      ),
    )
  }

  function Diagnostics({ state, store }) {
    const [copied, setCopied] = React.useState(false)
    const [copyError, setCopyError] = React.useState(false)
    const dialogRef = React.useRef(null)
    React.useLayoutEffect(() => {
      if (!state.diagnosticsOpen) return undefined
      const previous = win.document.activeElement
      setCopied(false); setCopyError(false)
      const dialog = dialogRef.current
      dialog?.querySelector('button:not(:disabled)')?.focus()
      const containFocus = event => { if (!dialog?.contains(event.target)) dialog?.querySelector('button:not(:disabled)')?.focus() }
      win.document.addEventListener('focusin', containFocus)
      return () => { win.document.removeEventListener('focusin', containFocus); if (previous?.isConnected) previous.focus({ preventScroll: true }) }
    }, [state.diagnosticsOpen])
    if (!state.diagnosticsOpen) return null
    const details = { document: state.deck?.file, revision: state.deck?.rev, sessionId: state.sessionId, renderMode: state.renderMode,
      pendingRequestId: state.pendingRequestId, batchId: state.annotationBatch?.id, error: state.error,
      selectedIds: state.selectedIds, region: state.region, log: state.log ?? [] }
    const close = () => store.set({ diagnosticsOpen: false })
    return h('div', { className: 'dsh-ppt-workspace-diagnostics-back', onPointerDown: event => { if (event.target === event.currentTarget) close() } },
      h('section', { ref: dialogRef, className: 'dsh-ppt-workspace-diagnostics', role: 'dialog', 'aria-modal': true, 'aria-label': '诊断与操作记录', onKeyDown: event => {
        event.stopPropagation()
        if (event.key === 'Escape') { event.preventDefault(); close() }
        if (event.key === 'Tab') {
          const items = [...event.currentTarget.querySelectorAll('button:not(:disabled),[tabindex="0"]')]
          const index = items.indexOf(win.document.activeElement)
          if ((event.shiftKey && index <= 0) || (!event.shiftKey && index === items.length - 1)) { event.preventDefault(); items[event.shiftKey ? items.length - 1 : 0]?.focus() }
        }
      } },
        h('div', { className: 'dsh-ppt-diagnostics-head' }, h('h2', null, '诊断与操作记录'), h(Button, { icon: 'close', label: '关闭诊断', onClick: close })),
        h('p', null, '用于排查连接、预览或保存问题。复制内容可能包含文稿路径和会话标识。'),
        h('pre', { tabIndex: 0 }, JSON.stringify(details, null, 2)),
        copyError ? h('p', { role: 'status', className: 'dsh-ppt-copy-error' }, '暂时无法复制，请选择上方文字后手动复制。') : null,
        h('div', { className: 'dsh-ppt-diagnostics-actions' },
          h(Button, { onClick: close }, '关闭'),
          h(Button, { className: 'is-primary', disabled: !win.navigator?.clipboard?.writeText, onClick: async () => {
            try { await win.navigator.clipboard.writeText(JSON.stringify(details, null, 2)); setCopied(true); setCopyError(false) } catch { setCopied(false); setCopyError(true) }
          } }, copied ? '已复制' : '复制诊断信息'),
        ),
      ),
    )
  }

  return { Header, Toolbar, SidePanel, StatusBar, Diagnostics }
}
export { createWorkspaceUi }
