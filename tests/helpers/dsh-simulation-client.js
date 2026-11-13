/* Browser-owned simulation of DSH services, not of the plugin application.
 * The unmodified distributed plugin/client.js supplies createPptApp, promptTo,
 * session healing, slot renderers and all React interaction logic. This helper
 * supplies only the surrounding __ModuleLoader__, slots/timer/session services.
 */
(() => {
  const telemetry = { retain: [], release: [], prompt: [], subscriptions: 0, slotIds: [], loadIds: [] }
  const slots = []
  const disposers = new Set()
  const sources = new Map()
  let definition
  let root
  let config
  let installed
  const validSession = 'simulation-session-valid'

  function sourceFor(id) {
    if (!sources.has(id)) {
      const listeners = new Set()
      let entries = []
      sources.set(id, {
        getSnapshot: () => ({ entries }),
        subscribe(fn) {
          listeners.add(fn)
          telemetry.subscriptions++
          return () => { if (listeners.delete(fn)) telemetry.subscriptions-- }
        },
        append(event) {
          entries = entries.concat([{ event }])
          for (const fn of listeners) fn()
        },
      })
    }
    return sources.get(id)
  }

  const sessions = {
    list: { getSnapshot: () => ({ ids: [validSession], byId: { [validSession]: { id: validSession } }, phase: 'ready' }) },
    retain(id, options) {
      const referenceId = telemetry.retain.push({ id, options })
      const source = sourceFor(id)
      let released = false
      return {
        ready: Promise.resolve({
          eventSource: source,
          session: {
            projections: {
              faceOf(name) {
                if (name !== 'imageLimits') throw new Error(`unexpected projection ${name}`)
                return { getSnapshot: () => config.imageLimits }
              },
            },
            async prompt(content, mode, signal, requestId) {
              telemetry.prompt.push({ sessionId: id, content, mode, requestId })
              const response = await fetch('/simulation/admit', {
                method: 'POST', headers: { 'content-type': 'application/json' },
                body: JSON.stringify({ sessionId: id, content, mode, requestId }), signal,
              })
              const result = await response.json()
              if (result.ok) {
                source.append({ type: 'user/message', data: { content } })
                source.append({ type: 'assistant/message', data: { message: { content: [{ type: 'text', text: '仿真模型已接收带框截图，正在通过 PPT 工具生成建议。' }] } } })
              }
              return result
            },
          },
        }),
        release() {
          if (!released) { released = true; telemetry.release.push({ id, referenceId }) }
        },
      }
    },
  }

  const ctx = {
    get(name) {
      if (name === 'sessions') return sessions
      if (name === 'slots') return {
        inject(_name, setup) { return setup() },
        register(meta, renderer) {
          const item = { meta, renderer }
          slots.push(item)
          telemetry.slotIds.push(meta.id)
          return () => { const index = slots.indexOf(item); if (index !== -1) slots.splice(index, 1) }
        },
      }
      return undefined
    },
    timeout(fn, ms) {
      let dispose
      const handle = setTimeout(() => { disposers.delete(dispose); fn() }, ms)
      dispose = () => { clearTimeout(handle); disposers.delete(dispose) }
      disposers.add(dispose)
      return dispose
    },
    interval(fn, ms) {
      const handle = setInterval(fn, ms)
      const dispose = () => { clearInterval(handle); disposers.delete(dispose) }
      disposers.add(dispose)
      return dispose
    },
  }

  window.__ModuleLoader__ = {
    load(specification) {
      if (definition) throw new Error('plugin entry registered more than once')
      if (specification.id !== 'dsh-ppt-canvas') throw new Error('unexpected plugin module')
      telemetry.loadIds.push(specification.id)
      definition = specification.factory(name => {
        if (name === 'react') return window.React
        throw new Error(`unavailable DSH module ${name}`)
      })
    },
  }

  window.__dshSimulation = {
    telemetry,
    async mount() {
      config = await fetch('/simulation/config').then(response => response.json())
      localStorage.clear()
      localStorage.setItem('dsh_ppt_canvas_geom', JSON.stringify({ x: 20, y: 20, width: 3100, height: 1850 }))
      localStorage.setItem('dsh_ppt_canvas_v1', JSON.stringify({
        sessionId: config.initialSession, renderMode: 'dom', channel: 'host', aiCollapsed: false,
      }))
      if (!definition || !Array.isArray(definition.inject)) throw new Error('the classic module did not load')
      for (const name of definition.inject) {
        if (!['slots', 'timer', 'sessions'].includes(name)) throw new Error(`unexpected required service ${name}`)
      }
      // This is the existing production diagnostic return value. No source
      // rewrite, function substitution, app injection or private mock promptTo.
      installed = definition.apply(ctx)
      if (!installed?.app || !installed?.store) throw new Error('the actual plugin did not return its installed application')
      window.__simulationApp = installed.app
      window.__simulationStore = installed.store
      root = ReactDOM.createRoot(document.getElementById('root'))
      root.render(React.createElement(React.Fragment, null,
        ...slots.map(({ meta, renderer }) => React.createElement(React.Fragment, { key: meta.id }, renderer({ wide: true }))),
      ))
      window.__simulationReady = true
    },
    async dispose() {
      root?.unmount()
      for (const dispose of [...disposers]) dispose()
      await Promise.resolve()
      return { ...telemetry, activeReferences: telemetry.retain.length - telemetry.release.length }
    },
  }
})()
