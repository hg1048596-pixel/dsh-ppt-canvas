/* dsh-ppt-canvas — Client half（DSH 对话面板入口）
 *
 * 把共享界面层（client/app.js）包成 DSH 客户端插件：
 *  - 侧边栏底部注册「▦ PPT 画布」按钮；
 *  - shell.overlay 注册浮层面板（标题栏可拖动 / 右下角可缩放 / 位置记忆）；
 *  - 注入宿主能力：ctx.sessions 绑定当前会话、session.prompt 发指令、
 *    uiWorkspace.pickDirectory 走原生文件选择、ctx.timeout / ctx.interval 做定时。
 *
 * 本文件与 client/app.js、client/ppt-style.js 一起由 tools/sync-client-css.mjs 内联成
 * plugin/client.js —— 那是 DSH 唯一服务的客户端文件。
 *
 * ⚠️ 修改警告：__ModuleLoader__.load 的 factory 只注入 require，不注入 module/exports。
 *    factory 的【返回值】就是模块导出 —— 直接 return { inject, apply }，
 *    任何地方都不要引用 module / exports / module.exports，
 *    否则启动时整屏 "Failed to load plugins"。
 */

window.__ModuleLoader__?.load({ id: 'dsh-ppt-canvas', factory: (require) => {
  const React = require('react')

  // timer：ctx.timeout / ctx.interval（随插件卸载清理）
  // sessions：列出现有会话，取最新那个作为指令的目标
  // sessionController：投递指令（Remote('prompt')）
  // sessions：列出现有会话（取被打开的那个）并 retain 出 binding，用 session.prompt 发指令
  const inject = ['slots', 'timer', 'sessions']

  /* __DSH_PPT_STYLES_START__ */
  const __STYLES__ = "\n.dsh-ppt-footbtn{border:0;background:transparent;color:inherit;cursor:pointer;font-size:12px;padding:6px 10px;border-radius:6px;display:flex;align-items:center;gap:6px;}\n.dsh-ppt-footbtn:hover{background:rgba(128,128,128,.15);}\n\n/* ---------------- 可拖动浮窗（对话面板） ---------------- */\n.dsh-ppt-float{position:fixed;z-index:1200;pointer-events:auto;display:flex;flex-direction:column;\n  background:var(--dsw-alias-bg-layer-1,#fff);color:var(--dsw-alias-label-primary,#111);\n  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.35));border-radius:14px;\n  box-shadow:0 24px 70px rgba(0,0,0,.42);overflow:hidden;}\n.dsh-ppt-float{box-sizing:border-box;max-width:100vw;max-height:100vh;}\n.dsh-ppt-float[hidden]{display:none;}\n.dsh-ppt-float.is-dragging{box-shadow:0 30px 80px rgba(0,0,0,.5);}\n.dsh-ppt-float>.dsh-ppt-panel{position:static!important;inset:auto!important;width:100%!important;height:100%!important;\n  border:0;border-radius:0;box-shadow:none;max-width:none;max-height:none;z-index:auto;}\n.dsh-ppt-header.is-draggable{cursor:grab;user-select:none;}\n.dsh-ppt-float.is-dragging .dsh-ppt-header.is-draggable{cursor:grabbing;}\n.dsh-ppt-resize{position:absolute;right:2px;bottom:2px;width:16px;height:16px;cursor:nwse-resize;z-index:5;\n  background:linear-gradient(135deg,transparent 45%,var(--dsw-alias-border-l2,rgba(128,128,128,.55)) 45%,var(--dsw-alias-border-l2,rgba(128,128,128,.55)) 55%,transparent 55%,transparent 70%,var(--dsw-alias-border-l2,rgba(128,128,128,.55)) 70%,var(--dsw-alias-border-l2,rgba(128,128,128,.55)) 80%,transparent 80%);}\n\n/* ---------------- 独立窗口模式 ---------------- */\n/* 已移除：独立窗口功能（Electron 窗口）已归档到 archive/standalone-window/。 */\n\n/* ---------------- 拖拽打开 ---------------- */\n.dsh-ppt-drop{position:absolute;inset:0;z-index:60;display:flex;align-items:center;justify-content:center;\n  background:rgba(26,115,232,.18);backdrop-filter:blur(1px);border:2px dashed var(--dsw-alias-brand-primary,#1a73e8);\n  border-radius:inherit;pointer-events:none;}\n.dsh-ppt-dropcard{display:flex;flex-direction:column;gap:4px;align-items:center;text-align:center;\n  padding:18px 26px;border-radius:12px;background:var(--dsw-alias-bg-overlay,#fff);color:var(--dsw-alias-label-primary,#111);\n  box-shadow:0 16px 40px rgba(0,0,0,.35);max-width:78%;}\n.dsh-ppt-dropcard b{font-size:14px;}\n.dsh-ppt-dropcard span{font-size:12px;color:var(--dsw-alias-label-secondary,#666);}\n\n.dsh-ppt-panel{\n  position:fixed;right:20px;bottom:20px;width:min(1180px,calc(100vw - 60px));height:min(760px,calc(100vh - 60px));\n  display:flex;flex-direction:column;pointer-events:auto;overflow:hidden;z-index:1200;\n  background:var(--dsw-alias-bg-layer-1,#fff);color:var(--dsw-alias-label-primary,#111);\n  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.35));border-radius:14px;\n  box-shadow:0 24px 70px rgba(0,0,0,.42);font-size:13px;line-height:1.5;\n}\n.dsh-ppt-launcher{\n  position:fixed;right:20px;bottom:20px;pointer-events:auto;z-index:1200;border:0;cursor:pointer;\n  padding:10px 16px;border-radius:999px;font-size:13px;font-weight:600;color:var(--dsw-alias-label-on-accent,#fff);\n  background:var(--dsw-alias-brand-primary,#1a73e8);box-shadow:0 8px 26px rgba(0,0,0,.35);\n}\n/* 最小化容器：只作为提示卡与入口按钮的定位锚点，本身不占位 */\n.dsh-ppt-launcherwrap{position:fixed;right:20px;bottom:20px;pointer-events:none;z-index:1200}\n.dsh-ppt-launcherwrap .dsh-ppt-launcher{position:static;right:auto;bottom:auto;pointer-events:auto}\n.dsh-ppt-drop.is-compact{position:absolute;inset:auto 0 44px auto;width:296px;min-height:112px;border-radius:12px;pointer-events:auto;background:var(--dsw-alias-bg-layer-1,#fff);box-shadow:0 8px 24px rgba(0,0,0,.12);}\n.dsh-ppt-drop.is-compact .dsh-ppt-dropcard{box-shadow:none;max-width:none;padding:20px 16px;background:transparent;}\n.dsh-ppt-launcherwrap.is-drop-ready .dsh-ppt-launcher{outline:3px solid rgba(37,99,235,.22);outline-offset:4px;}\n.dsh-ppt-import-badge{font-size:11px;white-space:nowrap;padding:2px 6px;border:1px solid var(--ppt-line,#e3e6eb);border-radius:4px;color:var(--ppt-muted,#687180);}\n\n/* 「看起来你在做 PPT」提示卡 */\n.dsh-ppt-pptprompt{\n  pointer-events:auto;margin-bottom:10px;width:260px;padding:12px 14px;border-radius:12px;\n  background:var(--dsw-alias-bg-elevated,#fff);color:var(--dsw-alias-label-primary,#1f2328);\n  border:1px solid var(--dsw-alias-border-l1,rgba(0,0,0,.1));\n  box-shadow:0 12px 32px rgba(0,0,0,.28);font-size:13px;line-height:1.5;\n}\n.dsh-ppt-pptprompt-title{font-weight:600;margin-bottom:4px}\n.dsh-ppt-pptprompt-quote{\n  color:var(--dsw-alias-label-secondary,#5b6470);font-size:12px;margin-bottom:10px;\n  display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;\n}\n.dsh-ppt-pptprompt-actions{display:flex;gap:8px;justify-content:flex-end}\n.dsh-ppt-pptprompt-actions button{\n  border:1px solid var(--dsw-alias-border-l1,rgba(0,0,0,.12));background:transparent;cursor:pointer;\n  padding:5px 12px;border-radius:8px;font-size:12px;color:inherit;\n}\n.dsh-ppt-pptprompt-actions button.is-primary{\n  background:var(--dsw-alias-brand-primary,#1a73e8);border-color:transparent;\n  color:var(--dsw-alias-label-on-accent,#fff);font-weight:600;\n}\n\n/* ---------------- 顶栏 ---------------- */\n.dsh-ppt-header{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:9px 12px;flex:none;\n  border-bottom:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));background:var(--dsw-alias-bg-layer-2,rgba(128,128,128,.06));}\n.dsh-ppt-title{display:flex;align-items:center;gap:10px;min-width:0;}\n.dsh-ppt-logo{display:inline-flex;align-items:center;justify-content:center;width:30px;height:22px;border-radius:5px;\n  background:var(--dsw-alias-brand-primary,#1a73e8);color:#fff;font-size:11px;font-weight:700;letter-spacing:.5px;flex:none;}\n.dsh-ppt-titles{display:flex;flex-direction:column;min-width:0;}\n.dsh-ppt-titles b{font-size:13px;font-weight:600;}\n.dsh-ppt-sub{font-size:11px;color:var(--dsw-alias-label-secondary,#888);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:44vw;}\n.dsh-ppt-tools{display:flex;align-items:center;gap:6px;flex:none;}\n.dsh-ppt-header .dsh-ppt-tools{flex:0 1 auto;min-width:0;overflow-x:auto;}\n.dsh-ppt-header>.dsh-ppt-btn-close{flex:none;}\n.dsh-ppt-sep{width:1px;height:16px;background:var(--dsw-alias-border-l2,rgba(128,128,128,.35));margin:0 2px;}\n.dsh-ppt-btn{border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));background:transparent;color:inherit;\n  cursor:pointer;font-size:12px;padding:4px 10px;border-radius:7px;white-space:nowrap;}\n.dsh-ppt-btn:hover:not(:disabled){background:rgba(128,128,128,.14);}\n.dsh-ppt-btn:disabled{opacity:.45;cursor:not-allowed;}\n.dsh-ppt-btn.is-primary{background:var(--dsw-alias-brand-primary,#1a73e8);border-color:transparent;color:var(--dsw-alias-label-on-accent,#fff);font-weight:600;}\n.dsh-ppt-btn-close{font-weight:700;padding:4px 9px;}\n.dsh-ppt-revbadge,.dsh-ppt-sessionbadge{font-size:11px;padding:2px 8px;border-radius:999px;\n  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.35));color:var(--dsw-alias-label-secondary,#888);}\n.dsh-ppt-sessionbadge.is-ok{color:var(--dsw-alias-state-success-primary,#1f9d55);border-color:currentColor;}\n\n/* ---------------- 主体 ---------------- */\n/* 顶部错误条：失败原因常驻可见（不是 6 秒就消失的 toast） */\n.dsh-ppt-errorbar{display:flex;align-items:flex-start;gap:8px;padding:7px 10px;flex:none;\n  background:rgba(217,48,37,.1);border-bottom:1px solid rgba(217,48,37,.3);\n  color:var(--dsw-alias-state-error-primary,#d93025);font-size:12px;line-height:1.5;}\n.dsh-ppt-errorbar-text{flex:1;min-width:0;word-break:break-word;white-space:pre-wrap;}\n.dsh-ppt-errorbar-x{border:0;background:transparent;color:inherit;cursor:pointer;\n  font-size:15px;line-height:1;padding:0 4px;border-radius:4px;}\n.dsh-ppt-errorbar-x:hover{background:rgba(217,48,37,.18);}.dsh-ppt-body{display:flex;flex:1;min-height:0;}\n.dsh-ppt-thumbs{width:168px;flex:none;overflow-y:auto;padding:8px;display:flex;flex-direction:column;gap:8px;\n  border-right:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));}\n.dsh-ppt-thumb{position:relative;border:1px solid transparent;background:transparent;padding:0;border-radius:8px;cursor:pointer;text-align:left;}\n.dsh-ppt-thumb.is-active{border-color:var(--dsw-alias-brand-primary,#1a73e8);box-shadow:0 0 0 2px rgba(26,115,232,.22);}\n.dsh-ppt-thumbhead{display:flex;align-items:center;justify-content:space-between;padding:2px 4px 4px;}\n.dsh-ppt-thumbno{font-size:11px;color:var(--dsw-alias-label-secondary,#888);}\n.dsh-ppt-thumbpage{font-size:10px;border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));border-radius:5px;\n  background:transparent;color:inherit;cursor:pointer;padding:1px 5px;}\n.dsh-ppt-thumbpage:hover{background:rgba(128,128,128,.16);}\n.dsh-ppt-thumbframe{position:relative;overflow:hidden;border-radius:4px;background:#fff;\n  box-shadow:0 1px 4px rgba(0,0,0,.28);}\n.dsh-ppt-thumbslide{position:absolute;left:0;top:0;pointer-events:none;}\n\n.dsh-ppt-center{position:relative;flex:1;min-width:0;display:flex;flex-direction:column;background:var(--dsw-alias-bg-base,#f3f4f6);}\n.dsh-ppt-canvaswrap{flex:1;min-height:0;overflow:auto;padding:18px;}\n.dsh-ppt-canvasstage{position:relative;margin:0 auto;}\n.dsh-ppt-canvas{position:relative;border-radius:4px;box-shadow:0 6px 26px rgba(0,0,0,.34);background:#fff;touch-action:none;}\n.dsh-ppt-slidewrap{position:relative;margin:0 auto;}\n.dsh-ppt-slide{position:relative;overflow:hidden;}\n.dsh-ppt-canvasmeta{position:absolute;right:6px;bottom:-18px;font-size:11px;color:var(--dsw-alias-label-secondary,#888);}\n\n/* ---------------- 精确渲染底图 + 只画高亮的覆盖层 ---------------- */\n.dsh-ppt-rendered{position:absolute;left:0;top:0;display:block;user-select:none;pointer-events:none;\n  image-rendering:auto;z-index:0;}\n.dsh-ppt-slide.is-overlay{background:transparent;}\n.dsh-ppt-el.is-overlay{background:transparent;cursor:move;}\n.dsh-ppt-el.is-overlay.is-selected{outline:2px solid var(--dsw-alias-brand-primary,#1a73e8);outline-offset:-1px;\n  background:rgba(26,115,232,.12);}\n.dsh-ppt-el.is-overlay.is-hovered{outline:1.5px dashed rgba(26,115,232,.75);outline-offset:-1px;}\n.dsh-ppt-el.is-overlay.is-ai-changed{outline:2px solid #F29900;outline-offset:-1px;background:rgba(242,153,0,.14);}\n\n/* 就地文字编辑器：叠在形状几何位置上，半透明白底盖住底图里的旧文字 */\n.dsh-ppt-textedit{position:absolute;z-index:400;resize:none;border:0;outline:2px solid var(--dsw-alias-brand-primary,#1a73e8);\n  background:rgba(255,255,255,.92);box-shadow:0 4px 18px rgba(0,0,0,.25);cursor:text;overflow:hidden;}\n\n/* ---------------- 元素 ---------------- */\n.dsh-ppt-el{position:absolute;box-sizing:border-box;}\n.dsh-ppt-el.kind-text{padding:2px 1px;}\n.dsh-ppt-el.is-hovered{outline:1px dashed rgba(26,115,232,.75);outline-offset:0;}\n.dsh-ppt-el.is-selected{outline:2px solid var(--dsw-alias-brand-primary,#1a73e8);outline-offset:0;background-color:rgba(26,115,232,.08);}\n.dsh-ppt-el.is-selected::after{content:\"\";position:absolute;inset:-2px;border-radius:2px;pointer-events:none;\n  background:\n    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) left top/7px 2px no-repeat,\n    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) left top/2px 7px no-repeat,\n    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) right top/7px 2px no-repeat,\n    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) right top/2px 7px no-repeat,\n    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) left bottom/7px 2px no-repeat,\n    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) left bottom/2px 7px no-repeat,\n    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) right bottom/7px 2px no-repeat,\n    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) right bottom/2px 7px no-repeat;\n}\n.dsh-ppt-el.is-ai-changed{animation:dshPptPulse 1.1s ease-in-out 3;background-color:rgba(255,229,143,.55);\n  outline:2px solid #F2C200;outline-offset:0;}\n@keyframes dshPptPulse{0%,100%{background-color:rgba(255,229,143,.22)}50%{background-color:rgba(255,229,143,.75)}}\n.dsh-ppt-marquee{position:absolute;border:1px solid var(--dsw-alias-brand-primary,#1a73e8);\n  background:rgba(26,115,232,.14);pointer-events:none;z-index:9999;}\n.dsh-ppt-imfill{position:absolute;inset:0;pointer-events:none;}\n.dsh-ppt-chartbadge,.dsh-ppt-groupbadge{position:absolute;left:50%;top:50%;transform:translate(-50%,-50%);\n  font-size:11px;padding:2px 8px;border-radius:6px;background:rgba(128,128,128,.22);color:var(--dsw-alias-label-secondary,#666);white-space:nowrap;}\n.dsh-ppt-cell{border:1px solid rgba(0,0,0,.22);padding:3px 5px;overflow:hidden;color:#222;background:#fff;}\n.dsh-ppt-cell.is-head{background:#eef2f7;font-weight:600;}\n\n/* ---------------- 属性检查器 ---------------- */\n.dsh-ppt-inspector{width:262px;flex:none;overflow-y:auto;padding:10px 12px;\n  border-left:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));display:flex;flex-direction:column;gap:9px;}\n.dsh-ppt-inspector-head{display:flex;align-items:center;justify-content:space-between;font-weight:600;font-size:12px;\n  color:var(--dsw-alias-label-secondary,#888);text-transform:uppercase;letter-spacing:.04em;}\n.dsh-ppt-inspector-count{font-weight:500;text-transform:none;letter-spacing:0;}\n.dsh-ppt-inspector-name{font-size:12px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}\n.dsh-ppt-inspector-foot{margin-top:auto;padding-top:8px;}\n.dsh-ppt-empty{font-size:12px;color:var(--dsw-alias-label-secondary,#888);}\n\n/* ---------------- 最右：AI 思考与回复（可折叠） ---------------- */\n.dsh-ppt-aipane{width:288px;flex:none;display:flex;flex-direction:column;min-height:0;\n  border-left:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));background:var(--dsw-alias-bg-layer-2,#fafbfc);}\n/* 折叠态：一条 26px 的竖条，贴在右边缘，把宽度还给画布 */\n.dsh-ppt-aipane.is-collapsed{width:26px;align-items:center;justify-content:center;gap:6px;padding:8px 0;\n  border-left:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));border-top:0;border-right:0;border-bottom:0;\n  background:var(--dsw-alias-bg-layer-2,#fafbfc);color:var(--dsw-alias-label-secondary,#888);cursor:pointer;}\n.dsh-ppt-aipane.is-collapsed:hover{background:var(--dsw-alias-bg-layer-1,#fff);color:var(--dsw-alias-brand-primary,#1a73e8);}\n.dsh-ppt-aipane-collapsed-label{writing-mode:vertical-rl;text-orientation:mixed;font-size:11px;letter-spacing:.08em;\n  white-space:nowrap;user-select:none;}\n.dsh-ppt-aipane-dot{width:6px;height:6px;border-radius:50%;background:var(--dsw-alias-brand-primary,#1a73e8);}\n.dsh-ppt-aipane-dot.is-busy{animation:dsh-ppt-pulse 1.1s ease-in-out infinite;}\n@keyframes dsh-ppt-pulse{0%,100%{opacity:.35;}50%{opacity:1;}}\n.dsh-ppt-aipane-head{display:flex;align-items:center;justify-content:space-between;gap:8px;\n  padding:9px 10px 9px 12px;font-weight:600;font-size:12px;color:var(--dsw-alias-label-secondary,#888);\n  text-transform:uppercase;letter-spacing:.04em;border-bottom:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.2));}\n.dsh-ppt-aipane-head-right{display:flex;align-items:center;gap:6px;text-transform:none;letter-spacing:0;}\n.dsh-ppt-aipane-toggle{border:0;background:transparent;color:inherit;cursor:pointer;font-size:14px;line-height:1;\n  padding:2px 5px;border-radius:5px;}\n.dsh-ppt-aipane-toggle:hover{background:rgba(26,115,232,.14);color:var(--dsw-alias-brand-primary,#1a73e8);}\n.dsh-ppt-aipane-live{font-weight:500;text-transform:none;letter-spacing:0;color:var(--dsw-alias-brand-primary,#1a73e8);}\n.dsh-ppt-aipane-idle{font-weight:500;text-transform:none;letter-spacing:0;opacity:.7;}\n.dsh-ppt-aipane-error{margin:8px 12px 0;padding:6px 8px;border-radius:6px;font-size:11px;\n  background:rgba(217,48,37,.1);color:var(--dsw-alias-state-error-primary,#d93025);}\n.dsh-ppt-aipane-sec{display:flex;flex-direction:column;min-height:0;flex:1;padding:8px 12px 4px;}\n.dsh-ppt-aipane-sec.is-reply{flex:1.4;border-top:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.2));}\n.dsh-ppt-aipane-title{font-size:11px;font-weight:600;color:var(--dsw-alias-label-secondary,#888);margin-bottom:4px;}\n.dsh-ppt-aipane-body{flex:1;min-height:40px;overflow-y:auto;white-space:pre-wrap;word-break:break-word;\n  font-size:12px;line-height:1.6;color:var(--dsw-alias-label-primary,#222);}\n.dsh-ppt-aipane-empty{opacity:.5;font-style:italic;}\n\n/* ---------------- 对话转播（替代原来的\"思考/回复\"两块）---------------- */\n.dsh-ppt-chat{\n  flex:1;min-height:0;overflow-y:auto;padding:10px 12px;display:flex;flex-direction:column;gap:10px;\n  font-size:12px;line-height:1.6;\n}\n.dsh-ppt-chat-empty{opacity:.55;font-style:italic;color:var(--dsw-alias-label-secondary,#888);}\n.dsh-ppt-chat-msg{display:flex;flex-direction:column;gap:2px;max-width:100%;}\n.dsh-ppt-chat-role{\n  font-size:10px;font-weight:600;letter-spacing:.04em;text-transform:uppercase;\n  color:var(--dsw-alias-label-secondary,#888);display:flex;gap:6px;align-items:center;\n}\n.dsh-ppt-chat-live{\n  font-size:10px;padding:0 6px;border-radius:999px;text-transform:none;letter-spacing:0;\n  background:rgba(26,115,232,.12);color:var(--dsw-alias-brand-primary,#1a73e8);\n}\n.dsh-ppt-chat-text{\n  white-space:pre-wrap;word-break:break-word;padding:8px 10px;border-radius:10px;\n  background:var(--dsw-alias-bg-secondary,rgba(128,128,128,.08));\n  color:var(--dsw-alias-label-primary,#222);\n}\n/* 用户消息靠右、用主色底，和普通对话一致 */\n.dsh-ppt-chat-msg.is-user{align-items:flex-end;}\n.dsh-ppt-chat-msg.is-user .dsh-ppt-chat-text{\n  background:var(--dsw-alias-brand-primary,#1a73e8);color:var(--dsw-alias-label-on-accent,#fff);\n  max-width:86%;\n}\n.dsh-ppt-chat-msg.is-ai .dsh-ppt-chat-text{max-width:96%;}\n/* 推理过程：弱化，折叠一行高度，点开才读 */\n.dsh-ppt-chat-thinking{\n  font-size:11px;line-height:1.5;color:var(--dsw-alias-label-secondary,#8b949e);\n  border-left:2px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));\n  padding-left:8px;max-height:96px;overflow-y:auto;white-space:pre-wrap;word-break:break-word;\n}\n.dsh-ppt-chat-typing{font-size:11px;color:var(--dsw-alias-label-secondary,#888);font-style:italic;}\n.dsh-ppt-aipane-hint{padding:6px 12px 10px;font-size:11px;opacity:.65;}\n.dsh-ppt-field{display:flex;flex-direction:column;gap:4px;}\n.dsh-ppt-field>label{font-size:11px;color:var(--dsw-alias-label-secondary,#888);}\n.dsh-ppt-grid2{display:grid;grid-template-columns:1fr 1fr;gap:6px;}\n.dsh-ppt-inline{display:flex;align-items:center;gap:6px;}\n.dsh-ppt-btnrow{display:flex;flex-wrap:wrap;gap:5px;}\n.dsh-ppt-input{width:100%;box-sizing:border-box;font:inherit;font-size:12px;padding:4px 7px;border-radius:6px;\n  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));background:var(--dsw-alias-bg-base,transparent);color:inherit;}\n.dsh-ppt-textarea{resize:vertical;min-height:52px;}\n.dsh-ppt-numfield{display:flex;align-items:center;gap:4px;}\n.dsh-ppt-numlabel{font-size:11px;color:var(--dsw-alias-label-secondary,#888);width:16px;flex:none;}\n.dsh-ppt-num{padding:4px 5px;}\n.dsh-ppt-color{width:32px;height:26px;padding:0;border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));\n  border-radius:6px;background:transparent;cursor:pointer;flex:none;}\n.dsh-ppt-mini{font-size:11px;padding:3px 8px;border-radius:6px;cursor:pointer;color:inherit;\n  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));background:transparent;}\n.dsh-ppt-mini:hover{background:rgba(128,128,128,.16);}\n.dsh-ppt-mini.is-on{background:var(--dsw-alias-brand-primary,#1a73e8);border-color:transparent;color:#fff;font-weight:600;}\n.dsh-ppt-mini.is-danger{color:var(--dsw-alias-state-error-primary,#d93025);border-color:currentColor;}\n\n/* ---------------- 指令栏 ---------------- */\n.dsh-ppt-instruction{flex:none;border-top:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));padding:8px 12px 10px;\n  display:flex;flex-direction:column;gap:6px;background:var(--dsw-alias-bg-layer-2,rgba(128,128,128,.05));}\n.dsh-ppt-instr-head{display:flex;align-items:center;gap:10px;font-size:11px;}\n.dsh-ppt-instr-title{font-weight:600;}\n.dsh-ppt-instr-sel{color:var(--dsw-alias-label-secondary,#888);}\n.dsh-ppt-instr-draft{color:var(--dsw-alias-state-warn-primary,#b7791f);}\n.dsh-ppt-instr-sending{color:var(--dsw-alias-brand-primary,#1a73e8);font-weight:600;}\n.dsh-ppt-instr-body{display:flex;gap:8px;align-items:flex-end;}\n.dsh-ppt-instr-input{flex:1;box-sizing:border-box;font:inherit;font-size:13px;padding:7px 9px;border-radius:8px;resize:vertical;\n  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));background:var(--dsw-alias-bg-base,#fff);color:inherit;}\n.dsh-ppt-instr-actions{display:flex;gap:6px;flex:none;}\n.dsh-ppt-drafts{display:flex;flex-wrap:wrap;gap:6px;}\n.dsh-ppt-chip{font-size:11px;padding:2px 9px;border-radius:999px;cursor:pointer;background:rgba(26,115,232,.14);\n  border:1px solid rgba(26,115,232,.45);}\n.dsh-ppt-chip:hover{background:rgba(26,115,232,.24);}\n.dsh-ppt-warn{font-size:11px;color:var(--dsw-alias-state-warn-primary,#b7791f);}\n.dsh-ppt-sessionmenu{position:absolute;top:38px;right:12px;z-index:40;min-width:220px;max-height:280px;overflow:auto;\n  display:flex;flex-direction:column;gap:2px;padding:6px;border-radius:10px;\n  background:var(--dsw-alias-bg-layer-1,#fff);color:var(--dsw-alias-label-primary,#111);\n  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.35));box-shadow:0 12px 34px rgba(0,0,0,.3);}\n.dsh-ppt-sessionmenu-title{font-size:11px;opacity:.7;padding:2px 6px 4px;}\n.dsh-ppt-sessionmenu-item{text-align:left;border:0;background:transparent;color:inherit;cursor:pointer;\n  font-size:11px;padding:5px 7px;border-radius:6px;font-family:ui-monospace,Consolas,monospace;\n  white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}\n.dsh-ppt-sessionmenu-item:hover{background:rgba(26,115,232,.14);}\n.dsh-ppt-sessionmenu-item.is-current{font-weight:600;color:var(--dsw-alias-brand-primary,#1a73e8);}\n.dsh-ppt-sessionmenu-item.is-new{margin-top:3px;border-top:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.28));border-radius:0 0 6px 6px;}\n.dsh-ppt-sessionmenu-empty{font-size:10px;opacity:.6;padding:4px 7px;}\n.dsh-ppt-sessionbadge{cursor:pointer;}\n.dsh-ppt-diag{margin-top:4px;font-size:10px;opacity:.7;word-break:break-all;font-family:ui-monospace,Consolas,monospace;}\n.dsh-ppt-histlist{display:flex;flex-direction:column;gap:2px;}\n.dsh-ppt-histrow{display:flex;gap:8px;font-size:11px;color:var(--dsw-alias-label-secondary,#888);}\n.dsh-ppt-histrev{flex:none;font-variant-numeric:tabular-nums;}\n.dsh-ppt-histsum{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}\n\n/* ---------------- 日志 / Toast / 弹窗 ---------------- */\n.dsh-ppt-log{flex:none;max-height:96px;overflow-y:auto;padding:6px 12px;border-top:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.2));\n  font-size:11px;color:var(--dsw-alias-label-secondary,#888);display:flex;flex-direction:column;gap:2px;}\n.dsh-ppt-logrow.is-ok{color:var(--dsw-alias-state-success-primary,#1f9d55);}\n.dsh-ppt-logrow.is-warn{color:var(--dsw-alias-state-warn-primary,#b7791f);}\n.dsh-ppt-logrow.is-ai{color:var(--dsw-alias-brand-primary,#1a73e8);}\n.dsh-ppt-toasts{position:absolute;right:14px;top:54px;display:flex;flex-direction:column;gap:8px;z-index:30;max-width:340px;}\n.dsh-ppt-toast{display:flex;align-items:flex-start;gap:8px;padding:9px 11px;border-radius:10px;font-size:12px;\n  background:var(--dsw-alias-bg-overlay,#fff);border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));\n  box-shadow:0 12px 30px rgba(0,0,0,.3);}\n.dsh-ppt-toast.is-ok{border-color:var(--dsw-alias-state-success-primary,#1f9d55);}\n.dsh-ppt-toast.is-error{border-color:var(--dsw-alias-state-error-primary,#d93025);}\n.dsh-ppt-toast.is-warn{border-color:var(--dsw-alias-state-warn-primary,#b7791f);}\n.dsh-ppt-toast-body{display:flex;flex-direction:column;gap:2px;flex:1;}\n.dsh-ppt-toast-body span{color:var(--dsw-alias-label-secondary,#888);}\n.dsh-ppt-toast-x{border:0;background:transparent;color:inherit;cursor:pointer;font-size:14px;line-height:1;padding:0 2px;}\n.dsh-ppt-modal-back{position:absolute;inset:0;background:rgba(0,0,0,.45);display:flex;align-items:center;justify-content:center;z-index:40;}\n.dsh-ppt-modal{width:min(560px,86%);display:flex;flex-direction:column;gap:10px;padding:16px;border-radius:12px;\n  background:var(--dsw-alias-bg-overlay,#fff);border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));\n  box-shadow:0 20px 50px rgba(0,0,0,.4);}\n.dsh-ppt-modal-hint{font-size:12px;color:var(--dsw-alias-label-secondary,#888);}\n/* ---------------- 打开演示文稿：面板内文件浏览器 ---------------- */\n.dsh-ppt-modal.is-picker{width:min(620px,92vw);max-height:82vh;display:flex;flex-direction:column;}\n.dsh-ppt-picker-bar{display:flex;gap:6px;margin:8px 0 6px;}\n.dsh-ppt-picker-list{flex:1;min-height:120px;max-height:46vh;overflow-y:auto;margin-top:8px;\n  border:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));border-radius:8px;padding:4px;}\n.dsh-ppt-picker-row{display:block;width:100%;text-align:left;border:0;background:transparent;color:inherit;\n  cursor:pointer;font-size:12.5px;padding:6px 8px;border-radius:6px;\n  white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}\n.dsh-ppt-picker-row:hover{background:rgba(26,115,232,.14);}\n.dsh-ppt-picker-row.is-dir{color:var(--dsw-alias-label-secondary,#666);}\n.dsh-ppt-picker-row.is-pptx{font-weight:600;color:var(--dsw-alias-brand-primary,#1a73e8);}\n.dsh-ppt-picker-more{padding:4px 8px;font-size:11px;opacity:.6;}.dsh-ppt-modal-actions{display:flex;justify-content:flex-end;gap:8px;}\n.dsh-ppt-loading{position:absolute;left:0;right:0;top:0;bottom:0;display:flex;align-items:center;justify-content:center;gap:10px;\n  background:rgba(0,0,0,.28);color:#fff;font-size:13px;z-index:20;}\n.dsh-ppt-spinner{width:15px;height:15px;border-radius:50%;border:2px solid rgba(255,255,255,.35);border-top-color:#fff;\n  animation:dshPptSpin .8s linear infinite;}\n@keyframes dshPptSpin{to{transform:rotate(360deg)}}\n.dsh-ppt-welcome{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:8px;padding:24px;text-align:center;}\n.dsh-ppt-welcome b{font-size:15px;}\n.dsh-ppt-welcome p{margin:0;font-size:12px;color:var(--dsw-alias-label-secondary,#888);}\n.dsh-ppt-welcome .dsh-ppt-btnrow{margin-top:10px;}\n.dsh-ppt-region-target{position:absolute;inset:0;z-index:12;cursor:crosshair;touch-action:none;user-select:none;}\n.dsh-ppt-region-box{position:absolute;box-sizing:border-box;border:2px solid #ef4444;background:rgba(239,68,68,.08);pointer-events:none;}\n.dsh-ppt-region-hint{display:flex;align-items:center;flex-wrap:wrap;gap:8px;font-size:12px;color:var(--dsw-alias-label-secondary,#666);padding-top:6px;}\n.dsh-ppt-region-review{width:min(1000px,94%);max-height:90%;overflow:auto;}\n.dsh-ppt-region-comparison{display:grid;grid-template-columns:1fr 1fr;gap:12px;}\n.dsh-ppt-region-comparison figure{margin:0;min-width:0;}\n.dsh-ppt-region-comparison figcaption{font-size:12px;margin-bottom:6px;color:var(--dsw-alias-label-secondary,#666);}\n.dsh-ppt-region-comparison img{display:block;width:100%;max-height:45vh;object-fit:contain;background:#fff;border:1px solid var(--dsw-alias-border-l1,#ddd);border-radius:6px;}\n@media(max-width:700px){.dsh-ppt-region-comparison{grid-template-columns:1fr}.dsh-ppt-region-comparison img{max-height:24vh}}\n\n/* Workspace chrome. These tokens and controls do not reset slide artwork. */\n.dsh-ppt-workspace{\n  --ppt-bg:var(--dsw-alias-bg-layer-1,#fff);\n  --ppt-raised:var(--dsw-alias-bg-overlay,#fff);\n  --ppt-soft:var(--dsw-alias-bg-layer-2,#f7f8fa);\n  --ppt-stage:var(--dsw-alias-bg-base,#f0f2f5);\n  --ppt-text:var(--dsw-alias-label-primary,#242832);\n  --ppt-muted:var(--dsw-alias-label-secondary,#687180);\n  --ppt-line:var(--dsw-alias-border-l1,#e3e6eb);\n  --ppt-line-strong:var(--dsw-alias-border-l2,#cdd3dd);\n  --ppt-accent:var(--dsw-alias-brand-primary,#5066ed);\n  --ppt-on-accent:var(--dsw-alias-label-on-accent,#fff);\n  --ppt-success:var(--dsw-alias-state-success-primary,#28835c);\n  --ppt-warning:var(--dsw-alias-state-warn-primary,#a66a18);\n  --ppt-danger:var(--dsw-alias-state-error-primary,#c43c40);\n  --ppt-ui-font:-apple-system,BlinkMacSystemFont,\"Segoe UI Variable\",\"Segoe UI\",\"PingFang SC\",\"Microsoft YaHei\",sans-serif;\n  box-sizing:border-box;container-type:inline-size;isolation:isolate;background:var(--ppt-bg);color:var(--ppt-text);font-family:var(--ppt-ui-font);line-height:1.45;\n}\n@media(prefers-color-scheme:dark){.dsh-ppt-workspace{\n  --ppt-bg:var(--dsw-alias-bg-layer-1,#22252b);--ppt-raised:var(--dsw-alias-bg-overlay,#292d34);\n  --ppt-soft:var(--dsw-alias-bg-layer-2,#272b32);--ppt-stage:var(--dsw-alias-bg-base,#181b20);\n  --ppt-text:var(--dsw-alias-label-primary,#eceef3);--ppt-muted:var(--dsw-alias-label-secondary,#a4adbb);\n  --ppt-line:var(--dsw-alias-border-l1,#373d47);--ppt-line-strong:var(--dsw-alias-border-l2,#505867);\n  --ppt-accent:var(--dsw-alias-brand-primary,#8c9aff);--ppt-on-accent:var(--dsw-alias-label-on-accent,#181d31);--ppt-success:var(--dsw-alias-state-success-primary,#66c89b);\n  --ppt-warning:var(--dsw-alias-state-warn-primary,#e4b46c);--ppt-danger:var(--dsw-alias-state-error-primary,#ee878b);\n}}\n.dsh-ppt-float.is-workbench{border:0;border-radius:0;box-shadow:none;}\n.dsh-ppt-workspace-header,.dsh-ppt-workspace-toolbar,.dsh-ppt-workspace-side,.dsh-ppt-workspace-status,\n.dsh-ppt-workspace-diagnostics,.dsh-ppt-workspace .dsh-ppt-annotation-editor{\n  box-sizing:border-box;font-family:var(--ppt-ui-font);font-size:13px;color:var(--ppt-text);\n}\n.dsh-ppt-inline-review{box-sizing:border-box;}\n.dsh-ppt-workspace-header *,.dsh-ppt-workspace-toolbar *,.dsh-ppt-workspace-side *,\n.dsh-ppt-workspace-status *,.dsh-ppt-workspace-diagnostics *{box-sizing:border-box;}\n.dsh-ppt-workspace-header{position:relative;display:flex;align-items:center;justify-content:space-between;gap:16px;\n  height:48px;min-height:48px;flex:none;padding:0 16px;border-bottom:1px solid var(--ppt-line);background:var(--ppt-bg);z-index:40;}\n.dsh-ppt-workspace-header.is-draggable{cursor:grab;user-select:none;}\n.dsh-ppt-document-title{display:flex;align-items:center;gap:10px;flex:1;min-width:0;overflow:hidden;}\n.dsh-ppt-document-title>strong{font-size:13px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0;}\n.dsh-ppt-document-icon{display:flex;align-items:center;color:var(--ppt-accent);flex:none;}\n.dsh-ppt-header-actions{display:flex;align-items:center;gap:4px;flex:none;}\n.dsh-ppt-ui-icon{width:18px;height:18px;flex:none;display:block;}\n.dsh-ppt-save-state{display:flex;align-items:center;gap:4px;font-size:12px;white-space:nowrap;color:var(--ppt-muted);flex:0 1 auto;min-width:0;overflow:hidden;text-overflow:ellipsis;}\n.dsh-ppt-save-state.is-busy{max-width:280px;}\n.dsh-ppt-save-state .dsh-ppt-ui-icon{width:14px;height:14px;color:var(--ppt-success);}\n.dsh-ppt-save-state.is-warn{color:var(--ppt-warning);}\n.dsh-ppt-save-state.is-busy{color:var(--ppt-accent);}\n.dsh-ppt-ui-button{appearance:none;display:inline-flex;align-items:center;justify-content:center;gap:6px;min-width:32px;height:32px;\n  padding:0 10px;border:1px solid transparent;border-radius:6px;background:transparent;color:inherit;font:inherit;font-size:13px;\n  white-space:nowrap;cursor:pointer;flex:none;transition:background-color 120ms ease,color 120ms ease,border-color 120ms ease;}\n.dsh-ppt-ui-button:hover:not(:disabled){background:color-mix(in srgb,var(--ppt-text) 6%,transparent);}\n.dsh-ppt-ui-button:active:not(:disabled){background:color-mix(in srgb,var(--ppt-text) 10%,transparent);}\n.dsh-ppt-ui-button:disabled{opacity:.4;cursor:default;}\n.dsh-ppt-ui-button.is-active{background:color-mix(in srgb,var(--ppt-accent) 12%,transparent);color:var(--ppt-accent);}\n.dsh-ppt-ui-button.is-primary{background:var(--ppt-accent);border-color:transparent;color:var(--ppt-on-accent);font-weight:600;}\n.dsh-ppt-ui-button.is-primary:hover:not(:disabled){background:color-mix(in srgb,var(--ppt-accent) 88%,#18213d);}\n.dsh-ppt-ui-button.is-small{height:28px;min-width:28px;padding:0 8px;font-size:12px;}\n.dsh-ppt-ui-button.is-quiet{color:var(--ppt-muted);}\n.dsh-ppt-ui-button.is-quiet:hover:not(:disabled){color:var(--ppt-danger);}\n.dsh-ppt-ui-divider{height:16px;width:1px;background:var(--ppt-line);margin:0 6px;flex:none;}\n.dsh-ppt-flex-spacer{flex:1;min-width:0;}\n.dsh-ppt-workspace-header button:focus-visible,.dsh-ppt-workspace-toolbar button:focus-visible,\n.dsh-ppt-workspace-side button:focus-visible,.dsh-ppt-workspace-side input:focus-visible,\n.dsh-ppt-workspace-side textarea:focus-visible,.dsh-ppt-workspace-status button:focus-visible,\n.dsh-ppt-workspace-status input:focus-visible,.dsh-ppt-workspace-diagnostics button:focus-visible{\n  outline:2px solid var(--ppt-accent);outline-offset:2px;}\n.dsh-ppt-workspace-menu{position:absolute;right:44px;top:42px;width:248px;max-height:min(640px,calc(100vh - 96px));overflow:auto;\n  padding:6px;border:1px solid var(--ppt-line);border-radius:10px;background:var(--ppt-raised);box-shadow:0 12px 36px rgba(0,0,0,.16);\n  animation:dshPptWorkspaceMenu 160ms ease-out;cursor:default;}\n@keyframes dshPptWorkspaceMenu{from{opacity:0;transform:translateY(-3px)}to{opacity:1;transform:translateY(0)}}\n.dsh-ppt-menu-section-label{padding:10px 10px 4px;color:var(--ppt-muted);font-size:11px;font-weight:600;}\n.dsh-ppt-menu-section-label:first-child{padding-top:4px;}\n.dsh-ppt-workspace-menu-item{display:block;width:100%;min-height:32px;padding:6px 10px;text-align:left;border:0;border-radius:5px;\n  color:var(--ppt-text);background:transparent;font:inherit;font-size:12px;cursor:pointer;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}\n.dsh-ppt-workspace-menu-item:hover:not(:disabled){background:color-mix(in srgb,var(--ppt-accent) 10%,transparent);color:var(--ppt-accent);}\n.dsh-ppt-workspace-menu-item:disabled{opacity:.4;cursor:default;}\n.dsh-ppt-workspace-menu{max-width:calc(100% - 16px);overscroll-behavior:contain;scrollbar-gutter:stable;}\n.dsh-ppt-workspace-menu-item.has-submenu,.dsh-ppt-workspace-menu-item.is-back{display:flex;align-items:center;gap:8px;}\n.dsh-ppt-workspace-menu-item.has-submenu>span{flex:1;}\n.dsh-ppt-workspace-menu-item.has-submenu small{font-size:11px;color:var(--ppt-muted);}\n.dsh-ppt-workspace-menu-item .dsh-ppt-ui-icon{width:14px;height:14px;}\n.dsh-ppt-workspace-menu-item.is-back{font-weight:600;margin-bottom:4px;border-bottom:1px solid var(--ppt-line);border-radius:0;padding-bottom:9px;}\n.dsh-ppt-menu-separator{height:1px;margin:5px 4px;background:var(--ppt-line);}\n.dsh-ppt-workspace-toolbar{height:40px;min-height:40px;flex:none;display:flex;align-items:center;gap:12px;padding:4px 12px;\n  background:var(--ppt-bg);border-bottom:1px solid var(--ppt-line);}\n.dsh-ppt-canvas-tools{display:flex;align-items:center;gap:3px;flex:none;}\n.dsh-ppt-canvas-tools .dsh-ppt-ui-button{height:30px;padding:0 8px;font-size:12px;}\n.dsh-ppt-canvas-tools kbd{font-family:inherit;font-size:10px;opacity:.55;margin-left:2px;}\n.dsh-ppt-toolbar-hint{color:var(--ppt-muted);font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0;}\n.dsh-ppt-toolbar-panels{margin-left:auto;display:flex;gap:2px;flex:none;}\n.dsh-ppt-pages-compact,.dsh-ppt-compact-history,.dsh-ppt-workspace-body.hide-wide-pages>.dsh-ppt-thumbs{display:none;}\n.dsh-ppt-workspace-body{position:relative;overflow:hidden;min-width:0;}\n.dsh-ppt-workspace .dsh-ppt-thumbs{box-sizing:border-box;width:176px;padding:14px 12px;gap:12px;background:var(--ppt-bg);border-color:var(--ppt-line);}\n.dsh-ppt-workspace .dsh-ppt-thumb{padding:4px;border-radius:7px;}\n.dsh-ppt-workspace .dsh-ppt-thumb.is-active{border-color:var(--ppt-accent);box-shadow:0 0 0 1px var(--ppt-accent);background:color-mix(in srgb,var(--ppt-accent) 6%,transparent);}\n.dsh-ppt-workspace .dsh-ppt-thumbframe{box-shadow:0 1px 4px rgba(0,0,0,.1);}\n.dsh-ppt-workspace .dsh-ppt-thumbhead{height:22px;padding:0 1px 6px;color:var(--ppt-muted);}\n.dsh-ppt-workspace .dsh-ppt-thumbpage{border:0;font-size:11px;background:transparent;color:var(--ppt-muted);opacity:0;transition:opacity 120ms ease;}\n.dsh-ppt-workspace .dsh-ppt-thumb:hover .dsh-ppt-thumbpage,.dsh-ppt-workspace .dsh-ppt-thumb:focus-within .dsh-ppt-thumbpage{opacity:1;}\n.dsh-ppt-workspace .dsh-ppt-thumb:focus-visible{outline:2px solid var(--ppt-accent);outline-offset:2px;}\n.dsh-ppt-workspace .dsh-ppt-thumb-annotations{display:inline-flex;align-items:center;justify-content:center;min-width:18px;height:18px;padding:0 4px;\n  border-radius:9px;font-size:10px;background:color-mix(in srgb,var(--ppt-accent) 12%,transparent);color:var(--ppt-accent);margin-left:auto;margin-right:5px;}\n.dsh-ppt-workspace .dsh-ppt-center{background:var(--ppt-stage);}\n.dsh-ppt-workspace .dsh-ppt-el.kind-text{padding:0;}\n.dsh-ppt-workspace .dsh-ppt-native-viewport{padding:0;overscroll-behavior:contain;scrollbar-gutter:stable;}\n.dsh-ppt-workspace .dsh-ppt-native-canvas{border-radius:0;box-shadow:0 4px 18px rgba(0,0,0,.12);}\n.dsh-ppt-workspace .dsh-ppt-native-selection,.dsh-ppt-workspace .dsh-ppt-native-handle,\n.dsh-ppt-workspace .dsh-ppt-native-rotate{border-color:var(--ppt-accent)!important;}\n.dsh-ppt-workspace .dsh-ppt-native-status{font-family:var(--ppt-ui-font);color:var(--ppt-muted);border:1px solid var(--ppt-line);}\n.dsh-ppt-workspace .dsh-ppt-annotation-pin{display:flex;align-items:center;justify-content:center;width:28px;height:28px;padding:4px;border:0;background:transparent;color:var(--ppt-accent);font:600 11px/1 var(--ppt-ui-font);border-radius:50%;}\n.dsh-ppt-workspace .dsh-ppt-annotation-pin-dot{display:flex;align-items:center;justify-content:center;width:20px;height:20px;box-sizing:border-box;border:1px solid var(--ppt-line-strong);border-radius:50%;background:var(--ppt-raised);color:var(--ppt-muted);transition:background-color 120ms ease,border-color 120ms ease,color 120ms ease;}\n.dsh-ppt-workspace .dsh-ppt-annotation-pin:hover .dsh-ppt-annotation-pin-dot{color:var(--ppt-accent);border-color:var(--ppt-accent);}\n.dsh-ppt-workspace .dsh-ppt-annotation-pin.is-active .dsh-ppt-annotation-pin-dot,.dsh-ppt-workspace .dsh-ppt-annotation-pin[aria-pressed=true] .dsh-ppt-annotation-pin-dot{background:var(--ppt-accent);border-color:var(--ppt-accent);color:var(--ppt-on-accent);}\n.dsh-ppt-workspace .dsh-ppt-annotation-pin:focus-visible{outline:2px solid var(--ppt-accent);outline-offset:1px;}\n.dsh-ppt-workspace .dsh-ppt-annotation-editor{padding:12px;border:1px solid var(--ppt-line);border-radius:12px;background:var(--ppt-raised);color:var(--ppt-text);box-shadow:0 6px 20px rgba(0,0,0,.1);}\n.dsh-ppt-workspace .dsh-ppt-annotation-input{appearance:none;font:14px/1.55 var(--ppt-ui-font);padding:9px 10px;border:1px solid var(--ppt-line-strong);border-radius:6px;resize:none;\n  background:var(--ppt-bg);color:var(--ppt-text);caret-color:var(--ppt-accent);}\n.dsh-ppt-workspace .dsh-ppt-annotation-input:focus{outline:0;border-color:var(--ppt-accent);box-shadow:0 0 0 2px color-mix(in srgb,var(--ppt-accent) 12%,transparent);}\n.dsh-ppt-workspace .dsh-ppt-annotation-editor strong{font-size:13px;font-weight:600;color:var(--ppt-text);}\n.dsh-ppt-workspace .dsh-ppt-annotation-editor button{height:28px;padding:0 9px;border:1px solid var(--ppt-line);border-radius:6px;background:var(--ppt-bg);color:var(--ppt-text);font:12px var(--ppt-ui-font);cursor:pointer;}\n.dsh-ppt-workspace .dsh-ppt-annotation-editor small{font-size:11px;color:var(--ppt-muted);}\n.dsh-ppt-workspace-side{width:300px;min-width:300px;max-width:300px;flex:none;display:flex;flex-direction:column;min-height:0;\n  background:var(--ppt-bg);border-left:1px solid var(--ppt-line);z-index:32;}\n.dsh-ppt-side-tabs{height:44px;min-height:44px;display:flex;align-items:center;gap:4px;padding:6px 10px;border-bottom:1px solid var(--ppt-line);}\n.dsh-ppt-side-tabs>button[role=tab]{border:0;border-radius:6px;display:flex;align-items:center;justify-content:center;gap:6px;flex:1;height:30px;\n  background:transparent;color:var(--ppt-muted);font:500 13px var(--ppt-ui-font);cursor:pointer;}\n.dsh-ppt-side-tabs>button[aria-selected=true]{background:var(--ppt-soft);color:var(--ppt-text);font-weight:600;}\n.dsh-ppt-tab-count{font-size:10px;padding:0 5px;min-width:16px;border-radius:8px;background:color-mix(in srgb,var(--ppt-text) 7%,transparent);}\n.dsh-ppt-side-properties{margin:0;padding:0;border:0;min-width:0;overflow:auto;flex:1;}\n.dsh-ppt-side-properties:disabled{opacity:.65;}\n.dsh-ppt-workspace-side .dsh-ppt-inspector{box-sizing:border-box;width:100%;border:0;padding:16px;gap:16px;overflow:visible;min-height:100%;}\n.dsh-ppt-workspace-side .dsh-ppt-inspector-head{font-size:12px;letter-spacing:0;text-transform:none;color:var(--ppt-muted);}\n.dsh-ppt-workspace-side .dsh-ppt-inspector-name{font-size:13px;color:var(--ppt-text);}\n.dsh-ppt-workspace-side .dsh-ppt-field{gap:7px;}\n.dsh-ppt-workspace-side .dsh-ppt-field>label{font-size:12px;color:var(--ppt-muted);}\n.dsh-ppt-workspace-side .dsh-ppt-input{height:32px;padding:6px 8px;font-size:13px;color:var(--ppt-text);background:var(--ppt-bg);border-color:var(--ppt-line-strong);border-radius:6px;}\n.dsh-ppt-workspace-side .dsh-ppt-textarea{height:auto;min-height:80px;line-height:1.5;}\n.dsh-ppt-workspace-side .dsh-ppt-num{font-variant-numeric:tabular-nums;}\n.dsh-ppt-workspace-side .dsh-ppt-numlabel{font-size:12px;width:16px;}\n.dsh-ppt-workspace-side .dsh-ppt-numfield{flex-wrap:wrap;}\n.dsh-ppt-workspace-side .dsh-ppt-numfield>.dsh-ppt-input{flex:1;min-width:0;width:0;}\n.dsh-ppt-workspace-side .dsh-ppt-field-error{flex-basis:100%;font-size:11px;line-height:1.4;color:var(--ppt-danger);}\n.dsh-ppt-workspace-side .dsh-ppt-numfield:has(.dsh-ppt-numlabel)>.dsh-ppt-field-error{padding-left:20px;}\n.dsh-ppt-workspace-side .dsh-ppt-inline>.dsh-ppt-numfield{flex:0 1 96px;min-width:72px;}\n.dsh-ppt-workspace-side .dsh-ppt-grid2{gap:8px 12px;}\n.dsh-ppt-workspace-side .dsh-ppt-mini{height:28px;padding:0 8px;font-size:12px;background:var(--ppt-bg);border-color:var(--ppt-line);}\n.dsh-ppt-workspace-side .dsh-ppt-mini.is-on{background:color-mix(in srgb,var(--ppt-accent) 12%,transparent);border-color:transparent;color:var(--ppt-accent);}\n.dsh-ppt-workspace-side .dsh-ppt-color{height:32px;width:34px;border-color:var(--ppt-line-strong);}\n.dsh-ppt-workspace-side .dsh-ppt-empty{font-size:13px;line-height:1.6;color:var(--ppt-muted);}\n.dsh-ppt-annotations-panel{display:flex;flex-direction:column;flex:1;min-height:0;}\n.dsh-ppt-side-scroll{flex:1;overflow-y:auto;min-height:0;padding:14px 12px;scrollbar-gutter:stable;}\n.dsh-ppt-side-empty{display:flex;flex-direction:column;align-items:flex-start;gap:12px;padding:24px 16px;color:var(--ppt-muted);line-height:1.6;}\n.dsh-ppt-side-empty strong{font-size:14px;color:var(--ppt-text);font-weight:600;}\n.dsh-ppt-side-empty p{font-size:13px;margin:0;}\n.dsh-ppt-empty-icon{width:40px;height:40px;display:flex;align-items:center;justify-content:center;border-radius:10px;background:color-mix(in srgb,var(--ppt-accent) 8%,transparent);color:var(--ppt-accent);}\n.dsh-ppt-side-notice{border-radius:7px;border:1px solid var(--ppt-line);background:var(--ppt-soft);padding:10px 12px;margin:0 0 14px;font-size:12px;line-height:1.6;}\n.dsh-ppt-side-notice strong{font-size:12px;font-weight:600;}\n.dsh-ppt-side-notice p{margin:4px 0 0;color:var(--ppt-muted);}\n.dsh-ppt-side-notice.is-warning{border-color:color-mix(in srgb,var(--ppt-warning) 35%,transparent);color:var(--ppt-warning);background:color-mix(in srgb,var(--ppt-warning) 5%,var(--ppt-bg));}\n.dsh-ppt-annotation-page{margin:0 0 20px;}\n.dsh-ppt-annotation-page>h3{display:flex;align-items:center;justify-content:space-between;font-size:12px;font-weight:600;color:var(--ppt-muted);margin:0 2px 10px;}\n.dsh-ppt-annotation-page>h3 span{font-size:11px;font-weight:400;}\n.dsh-ppt-annotation-card{border:1px solid var(--ppt-line);border-radius:8px;margin-bottom:10px;padding:10px;background:var(--ppt-bg);transition:border-color 120ms ease;}\n.dsh-ppt-annotation-card.is-active{border-color:color-mix(in srgb,var(--ppt-accent) 65%,var(--ppt-line));box-shadow:0 0 0 1px color-mix(in srgb,var(--ppt-accent) 10%,transparent);}\n.dsh-ppt-annotation-card-top{display:flex;align-items:center;gap:6px;margin-bottom:8px;min-height:24px;}\n.dsh-ppt-annotation-card-top input[type=checkbox]{margin:0;width:14px;height:14px;accent-color:var(--ppt-accent);flex:none;}\n.dsh-ppt-annotation-locate{display:flex;align-items:center;gap:6px;min-width:0;flex:1;padding:0;border:0;background:transparent;color:var(--ppt-muted);font:12px var(--ppt-ui-font);cursor:pointer;text-align:left;}\n.dsh-ppt-annotation-locate>span:last-child{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}\n.dsh-ppt-annotation-number{display:inline-flex;align-items:center;justify-content:center;width:22px;height:22px;flex:none;border-radius:6px;background:color-mix(in srgb,var(--ppt-accent) 12%,transparent);color:var(--ppt-accent);font-size:12px;font-weight:600;font-variant-numeric:tabular-nums;}\n.dsh-ppt-note-state{font-size:12px;white-space:nowrap;color:var(--ppt-muted);}\n.dsh-ppt-note-state.is-success{color:var(--ppt-success);}\n.dsh-ppt-note-state.is-warn{color:var(--ppt-warning);}\n.dsh-ppt-annotation-requirement{display:block;width:100%;min-height:76px;max-height:220px;resize:vertical;padding:7px 8px;border:1px solid transparent;border-radius:5px;\n  color:var(--ppt-text);background:var(--ppt-soft);font:14px/1.55 var(--ppt-ui-font);}\n.dsh-ppt-annotation-requirement:focus{background:var(--ppt-bg);border-color:var(--ppt-accent);outline:0!important;}\n.dsh-ppt-annotation-requirement:disabled{opacity:1;color:var(--ppt-text);-webkit-text-fill-color:var(--ppt-text);}\n.dsh-ppt-annotation-requirement::placeholder{color:var(--ppt-muted);opacity:.8;}\n.dsh-ppt-annotation-card-actions{display:flex;align-items:center;gap:4px;margin-top:8px;}\n.dsh-ppt-annotation-card-actions .dsh-ppt-ui-icon{height:15px;width:15px;}\n.dsh-ppt-annotation-summary{display:-webkit-box;-webkit-line-clamp:3;-webkit-box-orient:vertical;overflow:hidden;white-space:pre-wrap;width:100%;padding:0;border:0;background:transparent;color:var(--ppt-text);font:13px/1.65 var(--ppt-ui-font);text-align:left;cursor:pointer;overflow-wrap:anywhere;}\n.dsh-ppt-annotation-summary:focus-visible{outline:2px solid var(--ppt-accent);outline-offset:3px;border-radius:3px;}\n.dsh-ppt-annotation-card-actions{margin-top:6px;min-height:28px;}\n.dsh-ppt-annotation-card-actions>.dsh-ppt-ui-button{color:var(--ppt-muted);}\n.dsh-ppt-annotation-card-actions>.dsh-ppt-ui-button:hover{color:var(--ppt-accent);}\n.dsh-ppt-editor-hint{font-size:11px;color:var(--ppt-muted);}\n.dsh-ppt-note-menu-wrap{position:relative;flex:none;}\n.dsh-ppt-note-menu{position:absolute;right:0;bottom:32px;z-index:12;width:148px;padding:4px;border:1px solid var(--ppt-line);border-radius:8px;background:var(--ppt-raised);box-shadow:0 8px 24px rgba(0,0,0,.14);}\n.dsh-ppt-note-menu>button{display:flex;align-items:center;gap:8px;width:100%;min-height:32px;padding:6px 8px;border:0;border-radius:5px;background:transparent;color:var(--ppt-text);font:12px var(--ppt-ui-font);cursor:pointer;}\n.dsh-ppt-note-menu>button:hover{background:var(--ppt-soft);}\n.dsh-ppt-note-menu>button.is-danger{color:var(--ppt-danger);}\n.dsh-ppt-review-navigation{display:flex;align-items:center;justify-content:space-between;margin-top:10px;padding-top:8px;border-top:1px solid var(--ppt-line);font-size:12px;font-variant-numeric:tabular-nums;color:var(--ppt-muted);}\n.dsh-ppt-preview-feedback{display:flex;align-items:center;justify-content:space-between;gap:8px;font-size:12px;line-height:1.5;color:var(--ppt-muted);margin-bottom:10px;}\n.dsh-ppt-preview-feedback.is-warning,.dsh-ppt-copy-error{color:var(--ppt-warning);}\n.dsh-ppt-annotation-result{font-size:12px;color:var(--ppt-muted);margin-top:8px;padding-top:8px;border-top:1px solid var(--ppt-line);line-height:1.6;}\n.dsh-ppt-annotation-result p{margin:0 0 3px;}\n.dsh-ppt-annotation-footer{flex:none;padding:12px;border-top:1px solid var(--ppt-line);background:var(--ppt-bg);}\n.dsh-ppt-annotation-footer>p{font-size:12px;line-height:1.5;color:var(--ppt-muted);margin:0 0 10px;}\n.dsh-ppt-annotation-footer>p.is-warning{color:var(--ppt-warning);}\n.dsh-ppt-send-batch{width:100%;height:36px;}\n.dsh-ppt-annotation-footer>small{display:block;font-size:12px;line-height:1.6;text-align:center;color:var(--ppt-muted);margin-top:8px;}\n.dsh-ppt-batch-progress{display:flex;align-items:center;gap:8px;font-size:12px;color:var(--ppt-accent);margin-bottom:12px;}\n.dsh-ppt-ui-spinner{width:12px;height:12px;border:1.5px solid color-mix(in srgb,var(--ppt-accent) 20%,transparent);border-top-color:var(--ppt-accent);border-radius:50%;animation:dshPptSpin 900ms linear infinite;flex:none;}\n.dsh-ppt-batch-actions{display:flex;align-items:center;gap:8px;}\n.dsh-ppt-batch-actions .dsh-ppt-ui-button{border-color:var(--ppt-line);font-size:12px;padding:0 8px;flex:1;min-width:0;}\n.dsh-ppt-batch-actions .dsh-ppt-ui-button.is-primary{border-color:transparent;}\n.dsh-ppt-deleted-note{display:flex;align-items:center;justify-content:space-between;font-size:12px;color:var(--ppt-muted);margin-bottom:12px;}\n.dsh-ppt-annotation-archives{border-top:1px solid var(--ppt-line);padding-top:12px;color:var(--ppt-muted);font-size:12px;}\n.dsh-ppt-annotation-archives>summary{cursor:pointer;list-style:none;display:flex;align-items:center;justify-content:space-between;padding:4px 2px;}\n.dsh-ppt-annotation-archives>summary:before{content:'›';margin-right:6px;}\n.dsh-ppt-annotation-archives>summary span{margin-left:auto;font-size:11px;}\n.dsh-ppt-archive-entry{margin:10px 0 0;padding:8px;border-radius:6px;background:var(--ppt-soft);}\n.dsh-ppt-archive-entry>summary{cursor:pointer;line-height:1.5;}\n.dsh-ppt-archive-entry time{margin-left:6px;font-size:10px;white-space:nowrap;}\n.dsh-ppt-archive-entry>div{display:flex;align-items:flex-start;flex-wrap:wrap;gap:6px;margin-top:10px;}\n.dsh-ppt-archive-entry p{flex:1;min-width:0;margin:0;white-space:pre-wrap;overflow-wrap:anywhere;}\n.dsh-ppt-archive-entry small{width:100%;font-size:10px;padding-left:23px;}\n.dsh-ppt-archive-number{font-size:10px;min-width:17px;height:17px;border-radius:4px;background:var(--ppt-line);text-align:center;line-height:17px;}\n.dsh-ppt-workspace-status{height:28px;min-height:28px;display:flex;align-items:center;justify-content:space-between;padding:0 12px;\n  border-top:1px solid var(--ppt-line);background:var(--ppt-bg);font-size:11px;color:var(--ppt-muted);flex:none;}\n.dsh-ppt-status-info{display:flex;align-items:center;gap:14px;min-width:0;}\n.dsh-ppt-status-info>span{white-space:nowrap;}\n.dsh-ppt-zoom-controls{display:flex;align-items:center;gap:1px;flex:none;}\n.dsh-ppt-zoom-controls .dsh-ppt-ui-button{height:24px;min-width:24px;font-size:11px;padding:0 5px;}\n.dsh-ppt-zoom-controls .dsh-ppt-ui-icon{height:14px;width:14px;}\n.dsh-ppt-zoom-input{position:relative;display:flex;align-items:center;justify-content:center;gap:2px;width:61px;color:var(--ppt-text);}\n.dsh-ppt-workspace .dsh-ppt-zoom-error{position:absolute;right:0;bottom:30px;width:192px;padding:8px 10px;box-sizing:border-box;border:1px solid var(--ppt-danger,#c43838);border-radius:6px;background:var(--ppt-raised);color:var(--ppt-danger,#c43838);font:12px/1.5 var(--ppt-ui-font);z-index:50;}\n.dsh-ppt-workspace .dsh-ppt-zoom-input input[aria-invalid=true]{border-color:var(--ppt-danger,#c43838);}\n.dsh-ppt-zoom-input input{width:38px;height:22px;padding:1px 2px;border:1px solid transparent;border-radius:4px;background:transparent;color:inherit;text-align:right;font:12px var(--ppt-ui-font);font-variant-numeric:tabular-nums;}\n.dsh-ppt-zoom-input input:focus{border-color:var(--ppt-accent);background:var(--ppt-soft);outline:0;}\n.dsh-ppt-inline-review{height:40px;min-height:40px;padding:4px 16px;display:flex;align-items:center;gap:16px;background:color-mix(in srgb,var(--ppt-accent) 5%,var(--ppt-bg));\n  border-bottom:1px solid color-mix(in srgb,var(--ppt-accent) 20%,var(--ppt-line));font:12px var(--ppt-ui-font);color:var(--ppt-muted);}\n.dsh-ppt-inline-review>b{color:var(--ppt-text);font-weight:600;}\n.dsh-ppt-segment{display:flex;align-items:center;border:1px solid var(--ppt-line);border-radius:6px;padding:2px;background:var(--ppt-bg);}\n.dsh-ppt-segment button{height:24px;border:0;border-radius:4px;padding:0 10px;background:transparent;color:var(--ppt-muted);font:12px var(--ppt-ui-font);cursor:pointer;}\n.dsh-ppt-segment button.is-on{background:color-mix(in srgb,var(--ppt-accent) 10%,transparent);color:var(--ppt-accent);}\n.dsh-ppt-workspace-diagnostics-back{position:absolute;inset:0;z-index:100;background:rgba(10,15,25,.28);display:flex;align-items:center;justify-content:center;padding:24px;}\n.dsh-ppt-workspace-diagnostics{display:flex;flex-direction:column;width:min(680px,100%);max-height:calc(100% - 24px);padding:20px;border:1px solid var(--ppt-line);border-radius:12px;background:var(--ppt-raised);box-shadow:0 16px 48px rgba(0,0,0,.18);}\n.dsh-ppt-diagnostics-head{display:flex;align-items:center;justify-content:space-between;gap:12px;}\n.dsh-ppt-diagnostics-head h2{font-size:16px;font-weight:600;margin:0;}\n.dsh-ppt-workspace-diagnostics>p{color:var(--ppt-muted);font-size:12px;line-height:1.6;}\n.dsh-ppt-workspace-diagnostics pre{overflow:auto;min-height:80px;padding:12px;border:1px solid var(--ppt-line);border-radius:6px;background:var(--ppt-soft);font:11px/1.6 ui-monospace,Consolas,monospace;white-space:pre-wrap;overflow-wrap:anywhere;}\n.dsh-ppt-diagnostics-actions{display:flex;justify-content:flex-end;gap:8px;margin-top:8px;}\n.dsh-ppt-workspace .dsh-ppt-welcome{font-family:var(--ppt-ui-font);gap:12px;}\n.dsh-ppt-workspace .dsh-ppt-welcome b{font-size:20px;font-weight:600;color:var(--ppt-text);}\n.dsh-ppt-workspace .dsh-ppt-welcome p{font-size:13px;color:var(--ppt-muted);max-width:420px;line-height:1.6;}\n.dsh-ppt-workspace .dsh-ppt-loading{background:color-mix(in srgb,var(--ppt-stage) 68%,transparent);color:var(--ppt-text);padding:24px;}\n.dsh-ppt-progress-card{display:flex;align-items:center;gap:14px;max-width:min(440px,100%);padding:20px 24px;border:1px solid var(--ppt-line);border-radius:12px;background:var(--ppt-raised);box-shadow:0 8px 30px rgba(0,0,0,.1);box-sizing:border-box;}\n.dsh-ppt-progress-card>div{min-width:0;}\n.dsh-ppt-progress-card b{display:block;max-width:320px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--ppt-text);font:600 13px/1.5 var(--ppt-ui-font);}\n.dsh-ppt-progress-card p{margin:4px 0 0;color:var(--ppt-muted);font:12px/1.5 var(--ppt-ui-font);min-height:18px;}\n.dsh-ppt-progress-card .dsh-ppt-spinner{width:18px;height:18px;flex:none;border-color:color-mix(in srgb,var(--ppt-accent) 20%,transparent);border-top-color:var(--ppt-accent);}\n.dsh-ppt-workspace .dsh-ppt-el.is-ai-changed{animation:dshPptWorkspaceChanged 600ms ease-out 1;}\n@keyframes dshPptWorkspaceChanged{from{background-color:rgba(80,102,237,.16)}to{background-color:transparent}}\n@container(max-width:1120px){\n  .dsh-ppt-workspace-body>.dsh-ppt-thumbs{display:none;}\n  .dsh-ppt-pages-wide{display:none;}.dsh-ppt-pages-compact{display:inline-flex;}\n  .dsh-ppt-workspace-body.has-page-drawer>.dsh-ppt-thumbs{display:flex;position:absolute;inset:0 auto 0 0;z-index:33;max-width:80%;}\n  .dsh-ppt-toolbar-hint{display:none;}\n}\n@container(max-width:900px){\n  .dsh-ppt-workspace-side{position:absolute;right:0;top:0;bottom:0;max-width:calc(100% - 96px);min-width:0;width:300px;\n    box-shadow:-8px 0 28px rgba(0,0,0,.1);animation:dshPptWorkspaceDrawer 180ms ease-out;}\n  .dsh-ppt-document-title{gap:8px;}.dsh-ppt-save-state{font-size:11px;}\n  .dsh-ppt-inline-review>span{display:none;}\n}\n@container(max-width:600px){\n  .dsh-ppt-header-actions .dsh-ppt-history-tool,.dsh-ppt-header-actions .dsh-ppt-ui-divider{display:none;}\n  .dsh-ppt-compact-history{display:block;}\n  .dsh-ppt-workspace-menu{right:8px;}\n  .dsh-ppt-workspace-header{padding:0 10px;gap:8px;}.dsh-ppt-save-state{display:none;}\n  .dsh-ppt-workspace-toolbar{padding:4px 8px;gap:4px;}.dsh-ppt-canvas-tools kbd{display:none;}\n  .dsh-ppt-canvas-tools .dsh-ppt-tool-label{display:none;}.dsh-ppt-render-state,.dsh-ppt-status-hint{display:none;}\n}\n@keyframes dshPptWorkspaceDrawer{from{opacity:0;transform:translateX(12px)}to{opacity:1;transform:translateX(0)}}\n@media(prefers-reduced-motion:reduce){\n  .dsh-ppt-workspace-menu,.dsh-ppt-workspace-side,.dsh-ppt-ui-spinner,.dsh-ppt-workspace .dsh-ppt-el.is-ai-changed{animation:none!important;}\n  .dsh-ppt-ui-button,.dsh-ppt-annotation-card,.dsh-ppt-annotation-pin-dot,.dsh-ppt-workspace .dsh-ppt-thumbpage{transition:none!important;}\n  .dsh-ppt-workspace .dsh-ppt-spinner{animation:none!important;}\n}\n"
    /* __DSH_PPT_STYLES_END__ */

  /* __DSH_PPT_APP_START__ */
  /**
   * @param {object} options 见文件头
   * @returns {{React: object, Component: Function, createStore: Function, initialState: Function,
   *            install: Function, savePrefs: Function, extractDroppedPath: Function}}
   */
  function createPptApp(options) {
    const React = options.React
    const doc = options.document ?? globalThis.document
    const win = options.window ?? globalThis.window
    const h = React.createElement
    const fileImport = createPptImport({ React, win, doc })
    const API = options.apiBase ?? '/dsh-ppt/api'
    // 只支持面板模式（独立窗口模式已随功能移除）
    const STORAGE_KEY = options.storageKey ?? 'dsh_ppt_canvas_v1'
    const STYLE_TAG_ID = options.styleTagId ?? 'dsh-ppt-canvas-style'
    // 会话：`promptTo(text, sessionId)` 由 client.js 提供（内部走 sessions.retain +
    // binding.session.prompt），`sessionId` 由 client.js 在渲染时用 slot 的 hook 解析后传入。
    const promptTo = typeof options.promptTo === 'function' ? options.promptTo : null
    const sessionDiagnostics = typeof options.sessionDiagnostics === 'function' ? options.sessionDiagnostics : null
    // 连接会话：没有可用的建会话入口（实测），所以是「从真实列表里选一个」。
    const selectSession = typeof options.selectSession === 'function' ? options.selectSession : null
    const listSessionIds = typeof options.listSessionIds === 'function' ? options.listSessionIds : null
    // 把连接的会话归入工作区，让它在左侧列表里和普通对话一样出现。
    const attachToWorkspace = typeof options.attachToWorkspace === 'function' ? options.attachToWorkspace : null
    // 对话转播：订阅已连接会话的事件流，把消息按普通对话形式显示（client.js 里实现）。
    const watchAi = typeof options.watchAi === 'function' ? options.watchAi : null
    const aiSnapshot = typeof options.aiSnapshot === 'function' ? options.aiSnapshot : null
    /** 已连接的会话 id（面板状态，存 localStorage 持久化）。 */
    const sessionIdRef = { current: undefined }
    let activeActions = null

    async function ensureInWorkspace(sessionId) {
      if (attachToWorkspace === null) return
      const workspaceId = typeof sessionIdRef.workspaceId === 'string' ? sessionIdRef.workspaceId : undefined
      try {
        await attachToWorkspace(sessionId, workspaceId)
      } catch { /* 归入失败只影响列表显示 */ }
    }

    /**
     * 新建会话并连接。
     *
     * 优先用宿主返回的 id；宿主只说「已请求新建」而不给 id 时，轮询 slot 的会话列表
     * 找出新出现的那个（返回的 id 才是最可靠的路）。
     *
     * @param {(id: string) => void} onConnected 连上后回调（用来同步 store / 持久化）
     * @returns {Promise<{ ok: boolean, sessionId?: string, message?: string }>}
     */
    async function connectNewSession() {
      if (selectSession === null) return { ok: false, message: '宿主没有提供会话来源。' }
      // selectSession() 是同步的：宿主只会在「真实会话列表」里挑一个返回 id，
      // 不会「先说要新建、稍后才给 id」。所以不需要轮询等新 id（那段是死代码，已删）。
      const created = selectSession()
      if (created === null || created.ok !== true) {
        return { ok: false, message: created?.error?.message ?? '未知原因' }
      }
      const picked = typeof created.sessionId === 'string' ? created.sessionId : ''
      if (picked === '') {
        return { ok: false, message: '宿主没有返回会话 id' }
      }
      sessionIdRef.current = picked
      return { ok: true, sessionId: picked }
    }
    const pickPath = typeof options.pickPath === 'function' ? options.pickPath : null
    // 系统原生的「打开文件」对话框（`<input type="file">`）。普通应用那种打开方式。
    const pickPptx = typeof options.pickPptx === 'function' ? options.pickPptx : null
    // 目录浏览：宿主**没有**选文件的对话框（pickDirectory 只给目录），
    // 所以面板自己列目录、只把 .pptx 作为可打开项。
    const listDirectory = typeof options.listDirectory === 'function' ? options.listDirectory : null

    const timeout = typeof options.timeout === 'function'
      ? options.timeout
      : (fn, ms) => { const handle = setTimeout(fn, ms); return () => clearTimeout(handle) }

    // ------------------------------------------------------------------ 工具

    const clamp = (value, min, max) => Math.min(max, Math.max(min, value))
    const px = (value) => (Number.isFinite(value) ? Math.round(value * 100) / 100 : 0)

    function loadPrefs() {
      try {
        const raw = win.localStorage.getItem(STORAGE_KEY)
        if (raw === null) return {}
        const parsed = JSON.parse(raw)
        return parsed !== null && typeof parsed === 'object' ? parsed : {}
      } catch (error) {
        return {}
      }
    }

    const prefs = loadPrefs()

    function savePrefs(patch) {
      Object.assign(prefs, patch)
      try { win.localStorage.setItem(STORAGE_KEY, JSON.stringify(prefs)) } catch (error) { /* 隐私模式忽略 */ }
    }

    /**
     * Host API 的两条通道。
     *
     * 1. `API`（同源 `/dsh-ppt/api`）：正常情况下的路。
     * 2. `STANDALONE`（插件自己起的 loopback 服务）：宿主路由表没生效时的兜底。
     *    插件在 19488 起服务（被占用则向后顺延），并在挂载日志里打印实际地址。
     * 首次失败后记住可用的那条，避免每次请求都白试一遍。
     */
    const STANDALONE = options.standaloneBase ?? 'http://127.0.0.1:19488/dsh-ppt/api'
    let channelChoice = prefs.channel === 'standalone' ? 'standalone' : 'host'
    const channels = () => (channelChoice === 'standalone' ? [STANDALONE, API] : [API, STANDALONE])

    function apiError(code, message, details) {
      const error = new Error(message)
      error.code = code
      error.details = details
      return error
    }

    /** 单条通道的一次请求；非 JSON 响应、网络错误、`ok:false` 都抛 ApiError。 */
    async function callOnce(base, path, body) {
      const init = body === undefined
        ? { method: 'GET' }
        : { method: 'POST', headers: { 'content-type': 'application/json' }, body: JSON.stringify(body) }
      const url = `${base}/${path}`
      let response
      try {
        response = await win.fetch(url, init)
      } catch (error) {
        throw apiError('network', `无法连接 Host（${url}：${error.message}）`)
      }
      if (path === 'export' && response.ok && response.headers.get('content-type') === 'application/vnd.openxmlformats-officedocument.presentationml.presentation') {
        return response.blob()
      }
      // 先读文本再解析：失败时要把真实响应体写进错误里。
      // 只报「HTTP 405」等于什么都没说 —— 分不清是插件的 JSON 错误、DSH 的鉴权层，
      // 还是 SPA 兜底页。带上 content-type 与前 200 个字符就能一眼定位。
      let text = ''
      try { text = await response.text() } catch (error) { text = `<无法读取响应体：${error.message}>` }
      const contentType = response.headers?.get?.('content-type') ?? '(none)'
      let payload = null
      if (text !== '') {
        try { payload = JSON.parse(text) } catch (error) { payload = null }
      }
      if (payload === null || typeof payload !== 'object') {
        const looksLikeHtml = /^\s*<(!doctype|html)/i.test(text)
        const hint = looksLikeHtml
          ? '（这是 DSH 前端的页面，说明请求没走到插件路由）'
          : (text === '' ? '（响应体为空）' : '')
        throw apiError(
          'badResponse',
          `${init.method} ${url} → HTTP ${response.status} ${hint}`
          + ` · content-type=${contentType} · body=${text.slice(0, 200)}`,
        )
      }
      if (payload.ok !== true) {
        const failure = payload.error ?? {}
        throw apiError(failure.code ?? 'internal', failure.message ?? '未知错误', failure.details)
      }
      return payload.value
    }

    function downloadFile(blob, name) {
      const url = win.URL.createObjectURL(blob)
      const link = doc.createElement('a')
      try {
        link.href = url
        link.download = name
        doc.body.appendChild(link)
        link.click()
      } finally {
        link.remove()
        timeout(() => win.URL.revokeObjectURL(url), 60000)
      }
    }

    /** 走可用通道；换通道成功后就记住它。 */
    async function callApi(path, body) {
      const order = channels()
      let firstFailure = null
      for (const base of order) {
        try {
          const value = await callOnce(base, path, body)
          const picked = base === STANDALONE ? 'standalone' : 'host'
          if (picked !== channelChoice) { channelChoice = picked; savePrefs({ channel: picked }) }
          return value
        } catch (error) {
          if (firstFailure === null) firstFailure = error
          // 只有「没连上 / 不是插件响应」才值得换通道；插件明确返回的业务错误要原样抛出。
          if (error.code !== 'network' && error.code !== 'badResponse') throw error
        }
      }
      throw firstFailure ?? apiError('network', '没有可用的 Host 通道')
    }

    /**
     * 通道候选列表（媒体 URL 要分别拼到它们上面）。
     * 与 callApi 的择一顺序一致：先用当前选中的，再用另一条。
     */
    function channelCandidates() {
      return channelChoice === 'standalone' ? [STANDALONE, API] : [API, STANDALONE]
    }

    /**
     * 精确渲染的图片地址（走当前优先通道）。
     *
     * 与媒体图不同，这里**不**做双通道兜底：渲染是先请求、失败再退回 DOM 重画
     * （见 CanvasPane 的 onError），比换地址更直接、也更快给出可用画面。
     */
    /**
     * render 的会话令牌（由 /api/status 下发）。
     *
     * render 是 GET 且有重副作用（起 LibreOffice），跨站 `<img>` 就能触发；
     * 令牌只能通过受 CORS 保护的响应拿到，所以跨站页面拿不到。
     * 拿不到令牌时先不带 —— 服务端会 403，画布按 onError 退回内置重画。
     */
    let renderTokenValue = ''

    function renderUrl({ page, width, rev, file, requestId, fingerprint }) {
      const base = channelChoice === 'standalone' ? STANDALONE : API
      const query = `page=${page}&w=${width}&rev=${rev}${file ? `&file=${encodeURIComponent(file)}` : ''}${requestId ? `&requestId=${encodeURIComponent(requestId)}` : ''}${fingerprint ? `&fp=${encodeURIComponent(fingerprint)}` : ''}${renderTokenValue === '' ? '' : `&t=${encodeURIComponent(renderTokenValue)}`}`
      return `${base}/render?${query}`
    }

    // All region geometry uses unscaled slide pixels, independently of zoom or DPI.
    function normalizeRegion(start, end, width, height) {
      const x1 = clamp(start.x, 0, width)
      const y1 = clamp(start.y, 0, height)
      const x2 = clamp(end.x, 0, width)
      const y2 = clamp(end.y, 0, height)
      return { x: px(Math.min(x1, x2)), y: px(Math.min(y1, y2)), w: px(Math.abs(x2 - x1)), h: px(Math.abs(y2 - y1)) }
    }

    async function captureRegionScreenshot(deck, slideIndex, region) {
      const status = await callApi('status')
      if (status.file !== deck.file || status.rev !== deck.rev || status.changed || (deck.deckFingerprint && deck.deckFingerprint !== status.deckFingerprint)) {
        throw apiError('staleRev', '截图前文稿已发生变化，请重载后重新框选')
      }
      renderTokenValue = status.renderToken ?? ''
      const scale = Math.min(2, 1600 / Math.max(deck.slideWidth, deck.slideHeight))
      const width = Math.max(320, Math.round(deck.slideWidth * scale))
      const controller = new win.AbortController()
      const cancelTimeout = timeout(() => controller.abort(), 65000)
      let objectUrl = null
      try {
        const response = await win.fetch(renderUrl({ page: slideIndex + 1, width, rev: deck.rev, file: deck.file, fingerprint: status.deckFingerprint }), { signal: controller.signal, cache: 'no-store' })
        if (!response.ok || !(response.headers.get('content-type') ?? '').startsWith('image/png')) {
          let failure = null
          try { failure = await response.json() } catch { /* retain the actionable fallback */ }
          throw apiError(failure?.error?.code ?? 'captureFailed', failure?.error?.message ?? '无法生成 PPT 截图，请检查 LibreOffice 渲染组件后重试')
        }
        objectUrl = win.URL.createObjectURL(await response.blob())
        const image = new win.Image()
        await new Promise((resolve, reject) => {
          image.onload = resolve
          image.onerror = () => reject(apiError('captureFailed', 'PPT 截图加载失败，未发送指令'))
          controller.signal.addEventListener('abort', () => reject(apiError('captureFailed', 'PPT 截图超时，请重试')), { once: true })
          image.src = objectUrl
        })
        const canvas = doc.createElement('canvas')
        canvas.width = image.naturalWidth
        canvas.height = image.naturalHeight
        const ctx = canvas.getContext('2d')
        if (ctx === null) throw apiError('captureFailed', '当前环境无法生成带框截图')
        ctx.drawImage(image, 0, 0)
        const sx = canvas.width / deck.slideWidth
        const sy = canvas.height / deck.slideHeight
        const box = { x: px(region.x * sx), y: px(region.y * sy), w: px(region.w * sx), h: px(region.h * sy) }
        const line = Math.max(2, Math.round(canvas.width / 600))
        ctx.fillStyle = 'rgba(239,68,68,0.08)'
        ctx.fillRect(box.x, box.y, box.w, box.h)
        ctx.strokeStyle = '#EF4444'
        ctx.lineWidth = line
        // Inset by half a stroke so a selection on the slide edge stays visible.
        ctx.strokeRect(box.x + line / 2, box.y + line / 2, Math.max(0, box.w - line), Math.max(0, box.h - line))
        const data = canvas.toDataURL('image/png').split(',')[1]
        if (!data || data.length > 8 * 1024 * 1024) throw apiError('captureFailed', '截图过大，请使用较小的文稿图片后重试')
        return { data, mime: 'image/png', width: canvas.width, height: canvas.height, region: box, renderedBy: 'libreoffice', deckFingerprint: status.deckFingerprint }
      } finally {
        cancelTimeout()
        if (objectUrl !== null) win.URL.revokeObjectURL(objectUrl)
      }
    }

    const ERROR_HINT = {
      noDeck: '还没有打开演示文稿',
      notFound: '找不到文件或对象',
      validationFailed: 'AI 给的修改方案没通过校验',
      staleRev: '文档在指令发出后被改动过，请重新发送',
      staleFile: '文件已被其他程序（如 PowerPoint）保存过，为免覆盖已中止写入；已自动重载，请重试',
      ioFailed: '文件读写失败（可能被 PowerPoint 占用）',
      nothingToUndo: '没有可撤销的步骤',
      nothingToRedo: '没有可重做的步骤',
      network: '连不上 Host 插件接口',
    }

    function describeError(error) {
      const hint = ERROR_HINT[error.code]
      return hint === undefined ? error.message : `${hint}：${error.message}`
    }

    // ---------------------------------------------------------------- 拖拽打开

    /**
     * 从 HTML5 拖放事件里取被拖入文件的绝对路径。
     *
     * 浏览器出于隐私不会把本地路径交给网页；只有 Electron 渲染进程会把路径挂在
     * File.path 上（Electron 容器里拖入本地文件就是这种情况）。所以这里两条路都试：
     *   1) File.path（Electron）
     *   2) dataTransfer 里的 file:// URI（少数环境会带）
     * 都拿不到时返回 null，由调用方给出「请手动填写路径」的提示。
     *
     * @param {DragEvent} event
     * @returns {{path: string, name: string, from: string} | null}
     */
    function extractDroppedPath(event) {
      return fileImport.extractDroppedPath(event)
    }

    function looksLikePptx(path) {
      return typeof path === 'string' && /\.pptx$/i.test(path.trim())
    }

    // ------------------------------------------------------------------ 微 store

    function createStore(initial) {
      let state = initial
      const listeners = new Set()
      return {
        get: () => state,
        set(patch) {
          const next = typeof patch === 'function' ? patch(state) : patch
          let changed = false
          for (const key of Object.keys(next)) {
            if (state[key] !== next[key]) { changed = true; break }
          }
          if (!changed) return
          state = { ...state, ...next }
          for (const fn of [...listeners]) {
            try { fn() } catch (error) { /* 单个订阅者出错不影响其他 */ }
          }
        },
        subscribe(fn) {
          listeners.add(fn)
          return () => { listeners.delete(fn) }
        },
      }
    }

    function useStore(store) {
      const [, tick] = React.useState(0)
      React.useEffect(() => store.subscribe(() => tick((n) => n + 1)), [store])
      return store.get()
    }

    function initialState() {
      return {
        // **启动时一律最小化**（只留一个入口按钮）。
        // 以前读 prefs.open，而打开文稿时会自动把它写成 true —— 于是每次启动画布都
        // 直接展开挡住界面。现在展开只能是用户主动点按钮，且不跨会话记忆。
        open: false,
        sessionId: typeof prefs.sessionId === 'string' ? prefs.sessionId : '',
        sessionMenuOpen: false,
        connectedSession: false,
        // AI 面板默认折叠（画布优先）；用户展开后记住选择。
        aiCollapsed: prefs.aiCollapsed !== false,
        // 画布画法：'fitted' = LibreOffice 精确渲染（默认）；'dom' = 内置 DOM 近似重画。
        renderMode: prefs.renderMode === 'dom' ? 'dom' : 'fitted',
        // AI 思考/回复（由 client.js 的 watchAi 推送写入）
        ai: { thinking: '', reply: '', error: null },
        deck: null,
        loading: false,
        loadingLabel: '',
        error: null,
        slideIndex: typeof prefs.slideIndex === 'number' ? prefs.slideIndex : 0,
        selectedIds: [],
        hoverId: null,
        zoom: typeof prefs.zoom === 'number' ? prefs.zoom : 1,
        marquee: null,
        selectionTool: 'select',
        workspaceMode: 'workbench',
        rightTab: 'properties', rightOpen: true,
        annotations: [], nextAnnotationNumber: 1, annotationArchives: [],
        annotationBatch: null, activeAnnotationId: null, editingAnnotationId: null,
        annotationFocusRequest: null, annotationEditorPlacement: 'canvas', annotationEditorSelection: null,
        reanchorAnnotationId: null, deletedAnnotation: null, previewMode: 'after',
        diagnosticsOpen: false, draftStorageError: null,
        pageViews: {}, canvasCommand: null,
        region: null,
        regionCapture: null,
        proposal: null,
        aiPhase: '',
        // 正在就地编辑文字的形状 id（null = 没有在编辑）；editCaret = 打开编辑时的
        // 点击点（幻灯片坐标），用于把光标放到用户点的行上（原生 PPT 手感）。
        editingId: null,
        editCaret: null,
        // 已就「磁盘文件被外部改过」提示过用户一次（避免每次轮询都弹）
        externalChangeWarned: false,
        // 「看起来你在做 PPT，要打开画布吗」提示：null = 不显示。
        // 由 FloatingPanel 在**最小化状态下**监听会话消息触发，避免打断用户。
        pptPrompt: null,
        instruction: '',
        sending: false,
        pendingRequestId: null,
        drafts: [],
        log: [],
        toasts: [],
        highlights: {},
        showInspector: prefs.showInspector !== false,
        showThumbs: prefs.showThumbs !== false,
        askPath: false,
        pickerPath: '',
        listing: null,
        listingError: null,
        pathDraft: prefs.lastDir ?? '',
        dragDepth: 0,
        dropHint: null,
        pendingImport: null,
        importRetry: null,
        history: { rev: 0, canUndo: false, canRedo: false },
        maximized: false,
        // DOM 桥接：提交后立即用 DOM 渲染显示新内容，新 PNG 加载完（onLoad）自动
        // 切回精确渲染 —— 消灭"提交后 1.3 秒看到旧图"的割裂感。
        domBridgeRev: null,
            }
    }

    // ------------------------------------------------------------------ 画布渲染

    /** 一个 Shape → 绝对定位的 DOM 元素（坐标以幻灯片 px 为单位）。 */
    /**
     * 精确渲染模式下，只画**选中/悬停/被 AI 改动**的框，不画内容。
     *
     * 为什么不能继续用 renderShape：精确渲染的 PNG 里已经包含了形状本身
     * （背景色块、表格、文字、母版元素都在里面），再叠一层 DOM 重画就会双重绘制。
     * 所以这里只保留几何，供命中测试与高亮使用。
     */
    function renderShapeOverlay(shape, shapeOptions) {
      const { selected, hovered, highlighted, onPointerDown, onDoubleClick, interactive, ghost } = shapeOptions
      const geometry = shape.geometry
      // 拖动预览：ghost 命中时给这个形状加位移（底图 PNG 松手后才更新）。
      const ghosted = ghost !== null && ghost !== undefined && ghost.ids.indexOf(shape.id) !== -1
      const offsetX = ghosted ? ghost.dx : 0
      const offsetY = ghosted ? ghost.dy : 0
      const style = {
        position: 'absolute',
        left: `${px(geometry.x + offsetX)}px`,
        top: `${px(geometry.y + offsetY)}px`,
        width: `${px(Math.max(0, geometry.w))}px`,
        height: `${px(Math.max(0, geometry.h))}px`,
        zIndex: String(shape.z + 1),
        // 不要在这里写 background：内联样式优先级高于样式表，会把
        // `.is-overlay.is-selected` / `.is-ai-changed` 的底色全部盖掉
        // （表现：选中只有边框、AI 改动的橙色高亮永远看不到）。
        // 透明底由 `.dsh-ppt-el.is-overlay{background:transparent}` 负责。
      }
      if (Number.isFinite(geometry.rotation) && geometry.rotation !== 0) {
        style.transform = `rotate(${px(geometry.rotation)}deg)`
        style.transformOrigin = 'center center'
      }
      const classes = ['dsh-ppt-el', 'is-overlay']
      if (selected) classes.push('is-selected')
      if (hovered && !selected) classes.push('is-hovered')
      if (highlighted) classes.push('is-ai-changed')
      const props = {
        key: shape.id,
        className: classes.join(' '),
        style,
        'data-shape-id': shape.id,
        title: shape.name,
      }
      if (interactive && onPointerDown !== null && onPointerDown !== undefined) {
        props.onPointerDown = (event) => onPointerDown(event, shape)
      }
      if (interactive && onDoubleClick !== null && onDoubleClick !== undefined) {
        props.onDoubleClick = (event) => onDoubleClick(event, shape)
      }
      return h('div', props)
    }

    function renderShape(shape, shapeOptions) {
      const { selected, hovered, highlighted, onPointerDown, interactive } = shapeOptions
      const geometry = shape.geometry
      const style = {
        position: 'absolute',
        left: `${px(geometry.x)}px`,
        top: `${px(geometry.y)}px`,
        width: `${px(Math.max(0, geometry.w))}px`,
        height: `${px(Math.max(0, geometry.h))}px`,
        zIndex: String(shape.z + 1),
      }
      if (Number.isFinite(geometry.rotation) && geometry.rotation !== 0) {
        style.transform = `rotate(${px(geometry.rotation)}deg)`
        style.transformOrigin = 'center center'
      }
      if (geometry.flipH || geometry.flipV) {
        const scaleX = geometry.flipH ? -1 : 1
        const scaleY = geometry.flipV ? -1 : 1
        const rotate = Number.isFinite(geometry.rotation) && geometry.rotation !== 0 ? `rotate(${px(geometry.rotation)}deg) ` : ''
        style.transform = `${rotate}scale(${scaleX}, ${scaleY})`
      }
      const radius = shape.style ? shape.style.cornerRadius : 0
      if (Number.isFinite(radius) && radius > 0) style.borderRadius = `${px(radius)}px`
      // Use the parsed object appearance in both thumbnails and live previews.
      // Lines and table cells draw their own borders; avoid a second rectangle.
      if (shape.kind !== 'line' && !['triangle', 'rtTriangle', 'diamond'].includes(shape.style?.prst)) {
        const fill = fillStyle(shape.style)
        if (fill !== null) style.background = fill
        const preset = shape.style?.prst
        if (preset === 'ellipse') style.borderRadius = '50%'
      }

      const classes = ['dsh-ppt-el', `kind-${shape.kind}`]
      if (selected) classes.push('is-selected')
      if (hovered && !selected) classes.push('is-hovered')
      if (highlighted) classes.push('is-ai-changed')

      const props = {
        key: shape.id,
        className: classes.join(' '),
        style,
        'data-shape-id': shape.id,
        title: `${shape.name}${shape.placeholder !== null && shape.placeholder !== undefined ? `（占位符 ${shape.placeholder.type ?? ''}）` : ''}`,
      }
      if (interactive && onPointerDown !== null && onPointerDown !== undefined) {
        props.onPointerDown = (event) => onPointerDown(event, shape)
      }

      return h('div', props, renderShapeBody(shape))
    }

    /**
     * 媒体 URL 的**候选列表**：把 Host 给的路径分别拼到两条通道上。
     *
     * 为什么不只拼当前通道：`channelChoice` 初值是 'host'，要等第一次 API 调用成功
     * 才会翻成 standalone —— 而图片往往在切通道之前就开始加载了。靠一个可能还没更新的
     * 标志决定图片地址，就会出现「第一批图片全裂」。所以这里给出两个候选，
     * 由 <img> 自己在 onError 时换下一个（见 renderShapeBody）。
     */
    function mediaUrlCandidates(url) {
      if (typeof url !== 'string' || url === '') return []
      if (/^(https?:|data:|blob:)/i.test(url)) return [url]
      const path = url.startsWith('/') ? url : `/${url}`
      const bases = typeof channelCandidates === 'function' ? channelCandidates() : [API, STANDALONE]
      return [...new Set(bases.map(base => {
        const origin = /^https?:\/\//i.test(base) ? base.replace(/\/dsh-ppt\/api\/?$/, '') : ''
        return `${origin}${path}`
      }))]
    }

    let geometryPaintId = 0
    function renderShapeBody(shape) {
      const children = []
      const preset = shape.style?.prst
      if (shape.kind !== 'line' && shape.kind !== 'table' && !['triangle', 'rtTriangle', 'diamond'].includes(preset) && shape.style?.line && shape.style.line.type !== 'none') {
        const { w, h: height } = shape.geometry, line = shape.style.line
        const radius = preset === 'ellipse' || preset === 'oval' ? Math.min(w, height) / 2 : shape.style.cornerRadius ?? 0
        children.push(h('svg', { key: 'stroke', className: 'dsh-ppt-shape-stroke', width: Math.max(1, w), height: Math.max(1, height),
          style: { position: 'absolute', left: 0, top: 0, overflow: 'visible', pointerEvents: 'none', zIndex: 2 }, 'aria-hidden': true },
          h(preset === 'ellipse' || preset === 'oval' ? 'ellipse' : 'rect', {
            ...(preset === 'ellipse' || preset === 'oval' ? { cx: w / 2, cy: height / 2, rx: w / 2, ry: height / 2 } : { x: 0, y: 0, width: w, height, rx: radius }),
            fill: 'none', stroke: line.color ?? 'none', strokeWidth: line.width ?? 1, strokeOpacity: line.alpha ?? 1,
            strokeDasharray: /dot/i.test(line.dash ?? '') ? '1 3' : /dash/i.test(line.dash ?? '') ? '6 4' : undefined })))
      }
      if (['triangle', 'rtTriangle', 'diamond'].includes(preset)) {
        const { w, h: height } = shape.geometry
        const points = preset === 'diamond' ? `${w / 2},0 ${w},${height / 2} ${w / 2},${height} 0,${height / 2}`
          : preset === 'rtTriangle' ? `0,0 ${w},${height} 0,${height}` : `${w / 2},0 ${w},${height} 0,${height}`
        const fill = shape.style.fill ?? {}, line = shape.style.line
        const id = `ppt-shape-fill-${++geometryPaintId}`
        const angle = (fill.gradient?.angle ?? 90) * Math.PI / 180
        const gradient = fill.type === 'gradient' && fill.gradient?.stops?.length
        children.push(h('svg', { key: 'geometry', width: Math.max(1, w), height: Math.max(1, height),
          style: { position: 'absolute', left: 0, top: 0, overflow: 'visible', pointerEvents: 'none' }, 'aria-hidden': true },
          gradient ? h('defs', null, h('linearGradient', { id, x1: .5 - Math.cos(angle) / 2, y1: .5 - Math.sin(angle) / 2,
            x2: .5 + Math.cos(angle) / 2, y2: .5 + Math.sin(angle) / 2 },
            gradientStops(fill).map((stop, index) => h('stop', { key: index, offset: stop.pos, stopColor: stop.color, stopOpacity: stop.alpha ?? 1 })))) : null,
          h('polygon', { points, fill: gradient ? `url(#${id})` : fill.type === 'solid' ? fill.color : 'none', fillOpacity: gradient ? 1 : fill.alpha ?? 1,
            stroke: line?.color ?? 'none', strokeWidth: line?.width ?? 0, strokeOpacity: line?.alpha ?? 1,
            strokeDasharray: /dot/i.test(line?.dash ?? '') ? '1 3' : /dash/i.test(line?.dash ?? '') ? '6 4' : undefined })))
      }

      if (shape.kind === 'image' && shape.image !== null && shape.image !== undefined) {
        const crop = shape.image.crop ?? { l: 0, t: 0, r: 0, b: 0 }
        const scaleX = Math.max(0.02, 1 - crop.l - crop.r)
        const scaleY = Math.max(0.02, 1 - crop.t - crop.b)
        const inner = {
          position: 'absolute',
          left: '0',
          top: '0',
          width: `${px(100 / scaleX)}%`,
          height: `${px(100 / scaleY)}%`,
          marginLeft: `${px(-100 * crop.l / scaleX)}%`,
          marginTop: `${px(-100 * crop.t / scaleY)}%`,
          objectFit: 'fill',
          userSelect: 'none',
          pointerEvents: 'none',
        }
        const candidates = mediaUrlCandidates(shape.image.url)
        if (candidates.length > 0) {
          // 自愈：先请求首个候选；失败时按 data-rest 队列前进。
          // 注意 src 必须是**单个合法 URL** —— 曾经写成 candidates.join(' ')，那是非法 URL，
          // 导致首个候选永远不被请求（缩略图/内置渲染里的图片全裂）。
          children.push(h('img', {
            key: 'img',
            src: candidates[0],
            'data-rest': candidates.slice(1).join(' '),
            style: inner,
            alt: shape.name,
            draggable: false,
            onError: (event) => {
              const node = event?.currentTarget ?? event?.target
              if (node === null || node === undefined) return
              const queue = String(node.getAttribute('data-rest') ?? '').split(' ').filter(Boolean)
              if (queue.length === 0) return
              node.setAttribute('data-rest', queue.slice(1).join(' '))
              node.src = queue[0]
            },
          }))
        }
        return children
      }

      if (shape.kind === 'line') {
        const { w, h: height } = shape.geometry
        const line = shape.style?.line ?? { color: '#000000', width: 1, dash: 'solid' }
        children.push(h('svg', {
          key: 'line',
          className: 'dsh-ppt-line',
          width: Math.max(1, w), height: Math.max(1, height),
          style: { position: 'absolute', left: 0, top: 0, overflow: 'visible' },
        }, h('line', { x1: 0, y1: 0, x2: w, y2: height, stroke: line.color ?? '#000000',
          strokeWidth: line.width ?? 1, strokeOpacity: line.alpha ?? 1,
          strokeDasharray: /dot/i.test(line.dash ?? '') ? '1 3' : /dash/i.test(line.dash ?? '') ? '6 4' : undefined })))
        return children
      }

      if (shape.kind === 'text') {
        children.push(renderText(shape))
        return children
      }

      if (shape.kind === 'table' && shape.table !== null && shape.table !== undefined) {
        children.push(renderTable(shape))
        return children
      }

      if (shape.kind === 'chart') {
        children.push(h('div', { key: 'chart', className: 'dsh-ppt-chartbadge' }, '图表'))
        return children
      }

      if (shape.kind === 'group') {
        const count = Array.isArray(shape.children) ? shape.children.length : 0
        children.push(h('div', { key: 'group', className: 'dsh-ppt-groupbadge' }, `组合 · ${count}`))
        return children
      }

      return children
    }

    function gradientStops(fill) {
      const source = (fill.gradient?.stops ?? []).filter(stop => /^#[0-9a-fA-F]{6}$/.test(stop.color ?? ''))
        .map(stop => ({ ...stop, pos: clamp(stop.pos ?? 0, 0, 1), alpha: stop.alpha ?? stop.opacity ?? 1 })).sort((a, b) => a.pos - b.pos)
      const result = []
      for (let index = 0; index < source.length; index++) {
        const start = source[index], end = source[index + 1]
        result.push(start)
        // DrawingML interpolates color and opacity independently. Short segments
        // preserve that appearance in the browser's premultiplied interpolation.
        if (!end || start.alpha === end.alpha || end.pos <= start.pos) continue
        const a = parseInt(start.color.slice(1), 16), b = parseInt(end.color.slice(1), 16)
        for (let step = 1; step < 16; step++) {
          const t = step / 16
          const color = [16, 8, 0].map(shift => Math.round(((a >> shift) & 255) * (1 - t) + ((b >> shift) & 255) * t).toString(16).padStart(2, '0')).join('')
          result.push({ pos: start.pos + (end.pos - start.pos) * t, color: `#${color}`, alpha: start.alpha + (end.alpha - start.alpha) * t })
        }
      }
      return result
    }
    function fillStyle(style) {
      const fill = style?.fill
      if (fill === null || fill === undefined) return null
      const color = (value, alpha) => {
        if (!Number.isFinite(alpha) || alpha >= 1) return value
        const n = parseInt(value.slice(1), 16)
        return `rgba(${n >> 16}, ${(n >> 8) & 255}, ${n & 255}, ${clamp(alpha, 0, 1)})`
      }
      if (fill.type === 'solid' && /^#[0-9a-fA-F]{6}$/.test(fill.color ?? '')) return color(fill.color, fill.alpha ?? fill.opacity)
      if (fill.type === 'none') return 'transparent'
      if (fill.type === 'gradient' && fill.gradient !== null && fill.gradient !== undefined) {
        const stops = gradientStops(fill)
          .map(stop => `${color(stop.color, stop.alpha ?? stop.opacity)} ${px(clamp(stop.pos ?? 0, 0, 1) * 100)}%`)
        if (stops.length >= 2) {
          const angle = Number.isFinite(fill.gradient.angle) ? fill.gradient.angle : 90
          // DrawingML starts at the positive X axis; CSS starts pointing up.
          return `linear-gradient(${px(angle + 90)}deg, ${stops.join(', ')})`
        }
        if (stops.length === 1) {
          const stop = fill.gradient.stops.find(item => /^#[0-9a-fA-F]{6}$/.test(item.color ?? ''))
          return color(stop.color, stop.alpha ?? stop.opacity)
        }
      }
      return null
    }

    function borderStyle(style) {
      const line = style?.line
      if (line === null || line === undefined) return null
      if (line.type === 'none' || line.color === 'none' || line.width === 0) return 'none'
      const width = Math.max(0.5, Number.isFinite(line.width) ? line.width : 1)
      let color = /^#[0-9a-fA-F]{6}$/.test(line.color ?? '') ? line.color : 'rgba(128,128,128,.6)'
      if (Number.isFinite(line.alpha) && /^#/.test(color)) {
        const n = parseInt(color.slice(1), 16)
        color = `rgba(${n >> 16}, ${(n >> 8) & 255}, ${n & 255}, ${clamp(line.alpha, 0, 1)})`
      }
      const dash = line.dash === 'dash' || line.dash === 'sysDash' || line.dash === 'lgDash' ? 'dashed'
        : line.dash === 'dot' || line.dash === 'sysDot' ? 'dotted'
          : 'solid'
      return `${px(width)}px ${dash} ${color}`
    }

    function alignToCss(align) {
      const value = align ?? ''
      if (value === 'ctr' || value === 'center') return 'center'
      if (value === 'r' || value === 'right') return 'right'
      if (value === 'just' || value === 'justify' || value === 'dist') return 'justify'
      return 'left'
    }

    /**
     * 整框的「主样式」：跨段落统计出现最多的字号与颜色。
     * 编辑器是单字体 textarea，无法逐段显示不同字号 —— 用主字号让它与底图
     * 的观感一致；也避免首行是空段（无字号）时整框退化成 18px 默认值
     * （2026-10-15 用户实测"打两轮字突然变小"）。
     */
    function dominantRunStyle(shape) {
      const paragraphs = shape.text?.paragraphs ?? []
      const sizes = []
      const colors = []
      for (const p of paragraphs) {
        for (const r of (p.runs ?? [])) {
          if (Number.isFinite(r.fontSize) && r.fontSize > 0) sizes.push(r.fontSize)
          if (typeof r.color === 'string' && /^#[0-9a-fA-F]{6}$/.test(r.color)) colors.push(r.color.toUpperCase())
        }
      }
      const dominant = (list) => {
        if (list.length === 0) return null
        const counts = new Map()
        let best = null
        let bestCount = 0
        for (const value of list) {
          const count = (counts.get(value) ?? 0) + 1
          counts.set(value, count)
          if (count > bestCount) { best = value; bestCount = count }
        }
        return best
      }
      return { fontSize: dominant(sizes), color: dominant(colors) }
    }

    /**
     * 就地文字编辑器的定位与近似样式。
     *
     * **必须手动乘 zoom**：这个元素渲染在 .dsh-ppt-canvas（未缩放）里，而不是
     * .dsh-ppt-slidewrap（zoom 容器）里 —— Chromium 对表单控件（textarea）的
     * CSS zoom 继承有版本差异（实测 2026-10-15：Chrome 下 textarea 不被 zoom
     * 缩放，编辑器按幻灯片原尺寸错位渲染，用户看到的就是「点了没反应」）。
     * 坐标 × zoom 后，编辑器与覆盖层在任何 Chromium 版本都精确重合。
     * 字体度量仍是近似值（LibreOffice 字体 Web 端未必有），提交后以底图为准。
     */
    function textEditStyle(shape, zoom) {
      const geometry = shape.geometry ?? {}
      const text = shape.text ?? {}
      const insets = text.insets ?? { left: 9.6, top: 4.8, right: 9.6, bottom: 4.8 }
      const dominant = dominantRunStyle(shape)
      const z = Number.isFinite(zoom) && zoom > 0 ? zoom : 1
      const fontSizeSlide = text.fontSize ?? dominant.fontSize ?? 18
      const paragraph = text.paragraphs?.find(p => p.runs?.some(run => run.text)) ?? text.paragraphs?.[0]
      const linesCount = String(text.plain ?? '').split('\n').length
      const lineRatio = Number.isFinite(paragraph?.lnSpc) ? (paragraph.lnSpcIsPx ? paragraph.lnSpc / fontSizeSlide : paragraph.lnSpc) : 1.2
      const lineHeight = fontSizeSlide * lineRatio
      // 垂直锚点补偿：middle/bottom 锚点的框，文字实际渲染在中/下部，
      // 编辑器若从顶部排会和底图错位 —— 按行数×行高把首行推到对应位置。
      const innerH = Math.max(0, geometry.h - insets.top - insets.bottom)
      const textBlock = linesCount * lineHeight
      let anchorPad = 0
      if (text.anchor === 'middle') anchorPad = Math.max(0, (innerH - textBlock) / 2)
      else if (text.anchor === 'bottom') anchorPad = Math.max(0, innerH - textBlock)
      // The native canvas hides the old object while editing. A transparent box
      // therefore keeps the slide background, including gradients, intact.
      const background = fillStyle(shape.style) ?? 'transparent'
      const run = paragraph?.runs?.find(item => item.text) ?? {}
      const style = {
        position: 'absolute',
        left: `${px(geometry.x * z)}px`,
        top: `${px(geometry.y * z)}px`,
        width: `${px(Math.max(0, geometry.w) * z)}px`,
        height: `${px(Math.max(0, geometry.h) * z)}px`,
        boxSizing: 'border-box',
        padding: `${px((insets.top + anchorPad) * z)}px ${px(insets.right * z)}px ${px(insets.bottom * z)}px ${px(insets.left * z)}px`,
        color: text.color ?? dominant.color ?? '#111111',
        fontSize: `${px(fontSizeSlide * z)}px`,
        fontWeight: (text.bold ?? run.bold) === true ? 700 : 400,
        fontStyle: (text.italic ?? run.italic) === true ? 'italic' : 'normal',
        fontFamily: text.fontFamily ?? run.fontFamily ?? 'inherit',
        textAlign: alignToCss(paragraph?.align ?? text.align),
        lineHeight: lineRatio,
        whiteSpace: 'pre-wrap',
        wordBreak: 'break-word',
        overflow: 'hidden',
        background,
      }
      if (Number.isFinite(geometry.rotation) && geometry.rotation !== 0) {
        style.transform = `rotate(${px(geometry.rotation)}deg)`
        style.transformOrigin = 'center center'
      }
      return style
    }

    function renderText(shape) {
      const text = shape.text ?? {}
      const paragraphs = Array.isArray(text.paragraphs) ? text.paragraphs : []
      // 正文框内边距：PowerPoint 默认 lIns/rIns=9.6px、tIns/bIns=4.8px，
      // 读取端从 a:bodyPr 解析（可被 lIns 等属性覆盖）。缺了它文字位置会偏。
      const insets = text.insets ?? { left: 9.6, top: 4.8, right: 9.6, bottom: 4.8 }
      const anchor = text.anchor ?? 'top'
      const container = {
        position: 'relative',
        width: '100%',
        height: '100%',
        display: 'flex',
        flexDirection: 'column',
        // 垂直对齐用 justifyContent（把整块文字作为一个整体对齐）：
        // 之前用的是 anchorToFlex + 同样的 justifyContent，语义没错，但配合
        // 固定 lineHeight 1.25 且忽略 lnSpc/内边距，行距与文字位置都是错的。
        padding: `${px(insets.top)}px ${px(insets.right)}px ${px(insets.bottom)}px ${px(insets.left)}px`,
        boxSizing: 'border-box',
        textAlign: alignToCss(text.align),
        color: text.color ?? '#111111',
        fontSize: `${px(text.fontSize ?? 18)}px`,
        fontWeight: text.bold === true ? 700 : 400,
        fontStyle: text.italic === true ? 'italic' : 'normal',
        fontFamily: text.fontFamily ?? 'inherit',
        // 整块文字的默认行距；每段可用自己的 lnSpc 覆盖
        lineHeight: 1.2,
        overflow: 'visible',
        whiteSpace: 'pre-wrap',
        wordBreak: 'break-word',
      }
      if (anchor === 'middle' || anchor === 'ctr') {
        container.justifyContent = 'center'
      } else if (anchor === 'bottom' || anchor === 'b') {
        container.justifyContent = 'flex-end'
      } else {
        container.justifyContent = 'flex-start'
      }

      if (paragraphs.length === 0) {
        return h('div', { key: 'text', className: 'dsh-ppt-text', style: container }, text.plain ?? '')
      }
      return h('div', { key: 'text', className: 'dsh-ppt-text', style: container },
        paragraphs.map((paragraph, index) => {
          const runs = Array.isArray(paragraph.runs) ? paragraph.runs : []
          const pStyle = {
            textAlign: alignToCss(paragraph.align ?? text.align),
            minHeight: '1.2em',
            // 行距：lnSpc 是倍数（如 125% → 1.25）；lnSpcIsPx 时是绝对 px，换算成倍数
            ...(paragraph.lnSpc === null || paragraph.lnSpc === undefined
              ? {}
              : (() => {
                  if (paragraph.lnSpcIsPx === true) {
                    const base = paragraph.runs?.[0]?.fontSize ?? text.fontSize ?? 18
                    return { lineHeight: base > 0 ? paragraph.lnSpc / base : 1.2 }
                  }
                  return { lineHeight: paragraph.lnSpc }
                })()),
            // 段前/段后间距（px）
            ...(paragraph.spaceBefore === null || paragraph.spaceBefore === undefined
              ? {}
              : { marginTop: `${px(paragraph.spaceBefore)}px` }),
            ...(paragraph.spaceAfter === null || paragraph.spaceAfter === undefined
              ? {}
              : { marginBottom: `${px(paragraph.spaceAfter)}px` }),
            // 左缩进
            ...(paragraph.indent === null || paragraph.indent === undefined
              ? {}
              : { marginLeft: `${px(paragraph.indent)}px` }),
          }
          if (runs.length === 0) return h('div', { key: `p${index}`, style: pStyle }, '\u00A0')
          return h('div', { key: `p${index}`, style: pStyle }, runs.map((run, runIndex) => h('span', {
            key: `r${runIndex}`,
            style: {
              color: run.color ?? text.color ?? '#111111',
              fontSize: run.fontSize === null || run.fontSize === undefined ? undefined : `${px(run.fontSize)}px`,
              fontWeight: run.bold === true ? 700 : undefined,
              fontStyle: run.italic === true ? 'italic' : undefined,
              textDecoration: run.underline === true ? 'underline' : undefined,
              fontFamily: run.fontFamily ?? undefined,
            },
          }, run.text ?? '')))
        }),
      )
    }

    function renderTable(shape) {
      const table = shape.table
      const rows = table.rows ?? 0
      const cols = table.cols ?? 0
      if (rows <= 0 || cols <= 0) return h('div', { key: 'table', className: 'dsh-ppt-chartbadge' }, '表格')
      const cells = new Map()
      for (const cell of table.cells ?? []) cells.set(`${cell.r}:${cell.c}`, cell.text ?? '')
      const style = {
        display: 'grid',
        gridTemplateRows: `repeat(${rows}, 1fr)`,
        gridTemplateColumns: `repeat(${cols}, 1fr)`,
        width: '100%',
        height: '100%',
        fontSize: '12px',
        lineHeight: 1.3,
        overflow: 'hidden',
      }
      const children = []
      for (let r = 0; r < rows; r++) {
        for (let c = 0; c < cols; c++) {
          children.push(h('div', {
            key: `${r}:${c}`,
            className: r === 0 ? 'dsh-ppt-cell is-head' : 'dsh-ppt-cell',
          }, cells.get(`${r}:${c}`) ?? ''))
        }
      }
      return h('div', { key: 'table', style }, children)
    }

    /** 整页：背景 + 所有元素 + 选中高亮。 */
    function SlideView(props) {
      const { slide, width, height, selection, hoverId, highlights, onPointerDown, onDoubleClick, interactive, marquee, overlayOnly, ghost } = props
      if (slide === null || slide === undefined) return null
      const background = /^#[0-9a-fA-F]{6}$/.test(slide.background ?? '') ? slide.background : '#FFFFFF'
      return h('div', {
        className: `dsh-ppt-slide${overlayOnly === true ? ' is-overlay' : ''}`,
        style: {
          width: `${px(width)}px`,
          height: `${px(height)}px`,
          // 精确渲染时底图已经画了背景，DOM 层要透明，否则会盖住 PNG。
          background: overlayOnly === true ? 'transparent' : background,
        },
      },
        (slide.shapes ?? []).map(shape => (overlayOnly === true ? renderShapeOverlay : renderShape)(shape, {
          selected: selection.indexOf(shape.id) !== -1,
          hovered: hoverId === shape.id,
          highlighted: highlights[shape.id] === true,
          onPointerDown,
          onDoubleClick,
          interactive,
          ghost,
        })),
        marquee === null || marquee === undefined ? null : h('div', {
          className: 'dsh-ppt-marquee',
          style: {
            left: `${px(marquee.x)}px`,
            top: `${px(marquee.y)}px`,
            width: `${px(marquee.w)}px`,
            height: `${px(marquee.h)}px`,
          },
        }),
      )
    }

    function intersects(rect, geometry) {
      if (geometry === null || geometry === undefined) return false
      return !(geometry.x > rect.x + rect.w
        || geometry.x + geometry.w < rect.x
        || geometry.y > rect.y + rect.h
        || geometry.y + geometry.h < rect.y)
    }

    // ------------------------------------------------------------------ 画布交互

    function LegacyCanvasPane(props) {
      const { store, state, deck, slide, actions } = props
      const hostRef = React.useRef(null)
      const wrapRef = React.useRef(null)
      const dragRef = React.useRef(null)
      const regionCleanupRef = React.useRef(null)
      const slideW = deck.slideWidth
      const slideH = deck.slideHeight
      const zoom = state.zoom
      React.useEffect(() => () => {
        regionCleanupRef.current?.()
        regionCleanupRef.current = null
      }, [slide.id, deck.file, zoom, state.selectionTool])
      const width = slideW * zoom
      const height = slideH * zoom
      // 拖动移动的手势预览：{ ids: [...], dx, dy }（幻灯片 px）。松手才提交 move op。
      const [ghost, setGhost] = React.useState(null)
      // 就地编辑：textarea 挂载后立刻聚焦（点出光标就打字），并把光标放到用户
      // 点击的那一行 —— 否则光标落在第 0 字符，而文本框常以空行开头，打字就会
      // 进了无样式的空段落（实测"打两轮字突然变小"的另一半根因）。
      // 注意 preventScroll + 滚动复位：Chromium 对「zoom 容器内的元素聚焦」会按
      // **未缩放坐标**做 scroll-into-view，直接把 overflow:auto 的画布容器滚出内容区
      // —— 用户看到的就是「一点组件整个画板就消失」（实测 2026-10-15）。
      const editRef = React.useRef(null)
      React.useEffect(() => {
        if (state.editingId !== null && state.editingId !== undefined && editRef.current !== null) {
          const wrap = wrapRef.current
          const top = wrap?.scrollTop ?? 0
          const left = wrap?.scrollLeft ?? 0
          editRef.current.focus({ preventScroll: true })
          if (wrap !== null && wrap !== undefined) {
            wrap.scrollTop = top
            wrap.scrollLeft = left
          }
          // 光标就近放到点击点上：在**有字的行**里选离点击 Y 最近的一行（空行不可见，
          // 按原始几何映射会把光标放进不可见的空段落），列 ≈ x / 平均字宽。
          const caret = state.editCaret
          const shape = editingShape
          if (caret !== null && caret !== undefined && shape !== null && shape.text !== null && shape.text !== undefined) {
            const geometry = shape.geometry ?? {}
            const text = shape.text ?? {}
            const insets = text.insets ?? { left: 9.6, top: 4.8, right: 9.6, bottom: 4.8 }
            const dominant = dominantRunStyle(shape)
            const fontSizeSlide = text.fontSize ?? dominant.fontSize ?? 18
            const lines = String(text.plain ?? '').split('\n')
            const lineHeight = fontSizeSlide * 1.2
            // 与 textEditStyle 相同的锚点补偿，保证光标行计算和编辑器首行对齐
            const innerH = Math.max(0, geometry.h - insets.top - insets.bottom)
            const textBlock = lines.length * lineHeight
            let anchorPad = 0
            if (text.anchor === 'middle') anchorPad = Math.max(0, (innerH - textBlock) / 2)
            else if (text.anchor === 'bottom') anchorPad = Math.max(0, innerH - textBlock)
            const contentTop = geometry.y + insets.top + anchorPad
            const contentLeft = geometry.x + insets.left
            // 行中心离点击 Y 最近的「非空行」；整框全空才落到第 0 行
            let lineIndex = 0
            let bestDistance = Number.POSITIVE_INFINITY
            for (let i = 0; i < lines.length; i++) {
              if (lines[i].trim() === '') continue
              const center = contentTop + lineHeight * (i + 0.5)
              const distance = Math.abs(center - caret.y)
              if (distance < bestDistance) { bestDistance = distance; lineIndex = i }
            }
            const charWidth = Math.max(4, fontSizeSlide * 0.55)
            const column = clamp(Math.round((caret.x - contentLeft) / charWidth), 0, lines[lineIndex]?.length ?? 0)
            let offset = 0
            for (let i = 0; i < lineIndex; i++) offset += lines[i].length + 1
            offset += column
            editRef.current.setSelectionRange(offset, offset)
          }
        }
      }, [state.editingId])
      const editingShape = state.editingId === null || state.editingId === undefined
        ? null
        : (slide.shapes ?? []).find(item => item.id === state.editingId) ?? null

      // 打开新文档时自动适配缩放：画布尺寸可能远大于面板中栏（实测 1835×1024 的文件
      // 在 ~460px 的中栏里直接溢出贴左 —— 溢出内容上 margin:0 auto 不生效）。
      // 只在换文档时跑一次；rev 变化和手动缩放都不触发。
      const fitKey = deck.file
      React.useEffect(() => {
        const wrap = wrapRef.current
        if (wrap === null) return
        const availW = wrap.clientWidth - 36 // .dsh-ppt-canvaswrap 左右 padding 18px
        const availH = wrap.clientHeight - 36
        if (availW <= 0 || availH <= 0 || slideW <= 0 || slideH <= 0) return
        const fit = Math.round(clamp(Math.min(availW / slideW, availH / slideH), 0.05, 1) * 100) / 100
        if (Math.abs(store.get().zoom - fit) > 0.005) {
          store.set({ zoom: fit })
          savePrefs({ zoom: fit })
        }
      }, [fitKey, slideW, slideH, store])

      // 精确渲染：LibreOffice 出的整页 PNG。
      // URL 带上 rev，让文档被改过之后浏览器不会拿旧图（Host 侧也按 mtime 缓存）。
      const renderMode = state.renderMode === 'dom' ? 'dom' : 'fitted'
      const [renderFailed, setRenderFailed] = React.useState(false)
      React.useEffect(() => { setRenderFailed(false) }, [slide.id, deck.rev])
      const slideNumber = deck.slides.indexOf(slide) + 1
      const rendered = renderMode === 'fitted' && typeof renderUrl === 'function'
        ? renderUrl({ page: slideNumber, width: Math.round(Math.max(960, slideW * 2)), rev: deck.rev, file: deck.file, fingerprint: deck.deckFingerprint })
        : null

      // DOM 桥接：刚提交的新 rev 还没有渲染好 PNG（LibreOffice 约 1.3s/页），
      // 期间用 DOM 渲染显示新内容（renderShape 全量画），img 隐藏但仍在后台加载，
      // onLoad 后清桥切回 PNG —— 用户看到的是"提交即生效"而不是旧图滞留。
      const bridging = state.domBridgeRev !== null
        && state.domBridgeRev === deck.rev
        && renderMode === 'fitted'
        && renderFailed !== true
      const clearBridge = React.useCallback(() => {
        if (store.get().domBridgeRev !== null) store.set({ domBridgeRev: null })
      }, [store])

      const localPoint = React.useCallback((event) => {
        const host = hostRef.current
        if (host === null) return { x: 0, y: 0 }
        const rect = host.getBoundingClientRect()
        return { x: (event.clientX - rect.left) / zoom, y: (event.clientY - rect.top) / zoom }
      }, [zoom])

      const hitShape = React.useCallback((event) => {
        let node = event.target
        while (node !== null && node !== undefined) {
          if (node.dataset !== undefined && node.dataset.shapeId !== undefined && node.dataset.shapeId !== '') return node.dataset.shapeId
          node = node.parentElement
        }
        return null
      }, [])

      const onShapePointerDown = React.useCallback((event, shape) => {
        if (event.button !== 0) return
        if (store.get().selectionTool === 'region') return
        event.stopPropagation()
        const additive = event.shiftKey || event.ctrlKey || event.metaKey
        const current = store.get().selectedIds
        let next
        if (additive) {
          next = current.indexOf(shape.id) === -1
            ? current.concat([shape.id])
            : current.filter(id => id !== shape.id)
        } else if (current.indexOf(shape.id) !== -1) {
          next = current
        } else {
          next = [shape.id]
        }
        store.set({ selectedIds: next, error: null })

        // 拖动移动：手势期间只动 ghost 预览框，松手把位移作为 move op 一次提交
        // （走 apply → 撤销历史 → 底图按新 rev 重渲染）。多选时整组一起动。
        const dragIds = next.indexOf(shape.id) !== -1 ? next.slice() : [shape.id]
        const start = localPoint(event)
        const threshold = 3 / zoom // 3 屏幕像素换算成幻灯片坐标
        let dragging = false
        const onMove = (moveEvent) => {
          const point = localPoint(moveEvent)
          const dx = point.x - start.x
          const dy = point.y - start.y
          if (!dragging && Math.abs(dx) < threshold && Math.abs(dy) < threshold) return
          dragging = true
          setGhost({ ids: dragIds, dx: Math.round(dx), dy: Math.round(dy) })
        }
        const onUp = (upEvent) => {
          win.removeEventListener('pointermove', onMove)
          win.removeEventListener('pointerup', onUp)
          const point = localPoint(upEvent)
          const dx = Math.round(point.x - start.x)
          const dy = Math.round(point.y - start.y)
          setGhost(null)
          if (!dragging) {
            // 单击（没有拖动）带文字的形状：直接进入就地编辑 —— 点出光标就打字。
            // editCaret 记下点击点，编辑器把光标放到用户点的那一行（而不是第 0 字符）。
            if (!additive && next.length === 1 && next[0] === shape.id && shape.text !== null && shape.text !== undefined) {
              store.set({ editingId: shape.id, editCaret: { x: point.x, y: point.y } })
            }
            return
          }
          if (dx === 0 && dy === 0) return
          if (actions === null || actions === undefined || typeof actions.manual !== 'function') return
          actions.manual(dragIds.map(id => ({ op: 'move', id, dx, dy })), '拖动移动')
        }
        win.addEventListener('pointermove', onMove)
        win.addEventListener('pointerup', onUp)
      }, [store, localPoint, zoom, actions])

      const onCanvasPointerDown = React.useCallback((event) => {
        if (event.button !== 0) return
        if (store.get().selectionTool === 'region') return
        const host = hostRef.current
        if (host === null) return
        const additive = event.shiftKey || event.ctrlKey || event.metaKey
        const base = additive ? store.get().selectedIds : []
        if (!additive) store.set({ selectedIds: [] })
        const start = localPoint(event)
        dragRef.current = { start, base, moved: false }
        host.setPointerCapture?.(event.pointerId)
        const onMove = (moveEvent) => {
          const drag = dragRef.current
          if (drag === null) return
          const point = localPoint(moveEvent)
          const rect = {
            x: Math.min(drag.start.x, point.x),
            y: Math.min(drag.start.y, point.y),
            w: Math.abs(point.x - drag.start.x),
            h: Math.abs(point.y - drag.start.y),
          }
          if (!drag.moved && rect.w < 3 && rect.h < 3) return
          drag.moved = true
          store.set({ marquee: rect })
        }
        const onUp = (upEvent) => {
          const drag = dragRef.current
          dragRef.current = null
          win.removeEventListener('pointermove', onMove)
          win.removeEventListener('pointerup', onUp)
          store.set({ marquee: null })
          if (drag === null || !drag.moved) return
          const point = localPoint(upEvent)
          const rect = {
            x: Math.min(drag.start.x, point.x),
            y: Math.min(drag.start.y, point.y),
            w: Math.abs(point.x - drag.start.x),
            h: Math.abs(point.y - drag.start.y),
          }
          const hits = (slide.shapes ?? []).filter(shape => intersects(rect, shape.geometry)).map(shape => shape.id)
          const merged = drag.base.concat(hits.filter(id => drag.base.indexOf(id) === -1))
          store.set({ selectedIds: merged })
        }
        win.addEventListener('pointermove', onMove)
        win.addEventListener('pointerup', onUp)
      }, [localPoint, slide, store])

      const onRegionPointerDown = React.useCallback((event) => {
        if (event.button !== 0 || store.get().sending || store.get().pendingRequestId || store.get().proposal?.status === 'ready') return
        event.preventDefault()
        event.stopPropagation()
        regionCleanupRef.current?.()
        const start = localPoint(event)
        const capturedDeck = store.get().deck
        const pointerId = event.pointerId
        const previous = { region: store.get().region, selectedIds: store.get().selectedIds, regionCapture: store.get().regionCapture }
        let latest = normalizeRegion(start, start, slideW, slideH)
        let moved = false
        store.set({ marquee: null, region: null, regionCapture: null, hoverId: null, error: null })
        const cleanup = () => {
          win.removeEventListener('pointermove', onMove)
          win.removeEventListener('pointerup', onUp)
          win.removeEventListener('pointercancel', onCancel)
          win.removeEventListener('blur', onCancel)
          win.removeEventListener('keydown', onKey, true)
          try { hostRef.current?.releasePointerCapture?.(pointerId) } catch { /* already released */ }
          regionCleanupRef.current = null
          store.set({ marquee: null })
        }
        const onMove = (next) => {
          if (next.pointerId !== pointerId) return
          latest = normalizeRegion(start, localPoint(next), slideW, slideH)
          moved = moved || latest.w * zoom >= 3 || latest.h * zoom >= 3
          if (moved) store.set({ marquee: latest })
        }
        const onUp = (next) => {
          if (next.pointerId !== pointerId) return
          onMove(next)
          cleanup()
          if (store.get().deck !== capturedDeck) return
          if (!moved || latest.w * zoom < 3 || latest.h * zoom < 3) {
            store.set({ region: null, selectedIds: [] })
            return
          }
          const ids = (slide.shapes ?? []).filter(shape => intersects(latest, shape.geometry)).map(shape => shape.id)
          store.set({ region: latest, selectedIds: ids })
        }
        const onCancel = () => { cleanup(); store.set(previous) }
        const onKey = (next) => { if (next.key === 'Escape') { next.preventDefault(); next.stopPropagation(); onCancel() } }
        regionCleanupRef.current = cleanup
        try { hostRef.current?.setPointerCapture?.(pointerId) } catch { /* synthetic events */ }
        win.addEventListener('pointermove', onMove)
        win.addEventListener('pointerup', onUp)
        win.addEventListener('pointercancel', onCancel)
        win.addEventListener('blur', onCancel)
        win.addEventListener('keydown', onKey, true)
      }, [store, localPoint, slide, slideW, slideH, zoom])

      const onWheel = React.useCallback((event) => {
        if (!event.ctrlKey && !event.metaKey) return
        event.preventDefault()
        const next = clamp(store.get().zoom * (event.deltaY > 0 ? 0.9 : 1.1), 0.2, 4)
        store.set({ zoom: Math.round(next * 100) / 100 })
        savePrefs({ zoom: Math.round(next * 100) / 100 })
      }, [store])

      const onHover = React.useCallback((event) => {
        const id = hitShape(event)
        if (store.get().hoverId !== id) store.set({ hoverId: id })
      }, [hitShape, store])

      // 双击带文字的形状：进入就地编辑（单击已会进入，这里是兜底）。
      const onShapeDoubleClick = React.useCallback((event, shape) => {
        if (store.get().selectionTool === 'region') return
        if (shape.text === null || shape.text === undefined) return
        event.stopPropagation()
        store.set({ selectedIds: [shape.id], editingId: shape.id })
      }, [store])

      return h('div', { className: 'dsh-ppt-canvaswrap', ref: wrapRef, onWheel },
        h('div', { className: 'dsh-ppt-canvasstage', style: { width: `${px(width)}px` } },
          h('div', {
            className: 'dsh-ppt-canvas',
            ref: hostRef,
            style: { width: `${px(width)}px`, height: `${px(height)}px` },
            onPointerDown: onCanvasPointerDown,
            onPointerMove: onHover,
            onPointerLeave: () => store.set({ hoverId: null }),
          },
            h('div', {
              className: 'dsh-ppt-slidewrap',
              // 用 CSS `zoom` 而不是 transform: scale()：
              // transform 只改视觉、**不改布局尺寸**，于是内层仍是未缩放的 1280×720、
              // 外层只有 640×360，内层布局盒子溢出外层，margin:auto 也就无法居中
              // —— 表现就是幻灯片「完整但贴在左上角」。zoom 会同时缩放布局尺寸。
              style: { zoom: String(zoom) },
            },
            // 精确渲染：LibreOffice 出的整页 PNG 作为底图（含母版元素）。
            // 失败或没装 LibreOffice 时 solved=false，自动退回 DOM 重画。
            // 桥接期间隐藏 img（仍在后台加载，onLoad 清桥），DOM 全量渲染顶上。
            rendered !== null && renderMode === 'fitted' && renderFailed !== true
              ? h('img', {
                  className: 'dsh-ppt-rendered',
                  src: rendered,
                  alt: slide.name,
                  draggable: false,
                  onError: () => { setRenderFailed(true); clearBridge() },
                  onLoad: clearBridge,
                  // 注意用幻灯片原生尺寸（slideW×slideH），不要乘 zoom —— 本元素在
                  // zoom 容器内，CSS zoom 会再乘一次，显式乘过就会双重缩放：
                  // zoom≠1 时 PNG 缩在角落而覆盖层是正常大小，表现即「高亮框不对齐」。
                  style: { width: `${px(slideW)}px`, height: `${px(slideH)}px`, display: bridging ? 'none' : 'block' },
                })
              : null,
            h(SlideView, {
              slide,
              width: slideW,
              height: slideH,
              selection: state.selectedIds,
              hoverId: state.hoverId,
              highlights: state.highlights,
              onPointerDown: onShapePointerDown,
              onDoubleClick: onShapeDoubleClick,
              ghost,
              interactive: true,
              marquee: state.marquee,
              // 底图已在且不在桥接期时，DOM 只画高亮框；桥接期 DOM 全量画新内容。
              overlayOnly: rendered !== null && renderMode === 'fitted' && renderFailed !== true && !bridging,
            })),
            // 就地文字编辑器：渲染在**未缩放的 .dsh-ppt-canvas** 里（slidewrap 之外），
            // 坐标/字号/内边距都由 textEditStyle 手动 ×zoom —— textarea 不继承 zoom
            // 容器的缩放，放进 slidewrap 会按幻灯片原尺寸渲染而覆盖层是缩放后的，
            // 除 zoom=1 外全部错位（实测 2026-10-15，Chrome）。
            // 打字期间底图 PNG 还是旧内容，提交（失焦）后 apply → rev 变化 → 底图重渲染。
            editingShape !== null && editingShape.text !== null && editingShape.text !== undefined
              ? h('textarea', {
                  key: `edit-${editingShape.id}`,
                  ref: editRef,
                  className: 'dsh-ppt-textedit',
                  defaultValue: editingShape.text.plain ?? '',
                  spellCheck: false,
                  onPointerDown: (event) => event.stopPropagation(),
                  onDoubleClick: (event) => event.stopPropagation(),
                  onKeyDown: (event) => {
                    if (event.key === 'Escape') {
                      event.preventDefault()
                      store.set({ editingId: null }) // 取消：不提交
                    }
                  },
                  onBlur: (event) => {
                    store.set({ editingId: null })
                    const value = String(event.target.value)
                    if (value === (editingShape.text.plain ?? '')) return
                    if (actions === null || actions === undefined || typeof actions.manual !== 'function') return
                    actions.manual([{
                      op: 'setText',
                      id: editingShape.id,
                      paragraphs: value.split('\n').map(line => ({ runs: [{ text: line }] })),
                    }], '编辑文字')
                  },
                  style: textEditStyle(editingShape, zoom),
                })
              : null,
            state.selectionTool === 'region'
              ? h('div', {
                  className: 'dsh-ppt-region-target',
                  'data-testid': 'region-target',
                  'aria-label': '按住鼠标左键拖动，框选需要 AI 修改的区域',
                  onPointerDown: onRegionPointerDown,
                  onDoubleClick: event => event.stopPropagation(),
                },
                  (state.marquee ?? state.region) ? h('div', {
                    className: 'dsh-ppt-region-box',
                    style: {
                      left: `${px((state.marquee ?? state.region).x * zoom)}px`,
                      top: `${px((state.marquee ?? state.region).y * zoom)}px`,
                      width: `${px((state.marquee ?? state.region).w * zoom)}px`,
                      height: `${px((state.marquee ?? state.region).h * zoom)}px`,
                    },
                  }) : null,
                )
              : null,
          ),
          h('div', { className: 'dsh-ppt-canvasmeta' },
            `${deck.slides.indexOf(slide) + 1} / ${deck.slides.length} · ${Math.round(zoom * 100)}%`,
            state.selectedIds.length > 0 ? ` · 已选 ${state.selectedIds.length}` : '',
          ),
        ),
      )
    }

    // ------------------------------------------------------------------ 缩略图

    function ThumbRail(props) {
      const { store, deck, state, actions } = props
      const thumbW = 132
      const scale = thumbW / deck.slideWidth
      return h('div', { className: 'dsh-ppt-thumbs' },
        deck.slides.map((slide, index) => h('div', {
          key: slide.id,
          className: `dsh-ppt-thumb${index === state.slideIndex ? ' is-active' : ''}`,
          role: 'button', tabIndex: 0, 'aria-current': index === state.slideIndex ? 'page' : undefined,
          title: `${slide.name}（点击左上角选择整页）`,
          onClick: () => {
            if (!state.annotationBatch && (state.sending || state.pendingRequestId || state.proposal?.status === 'ready')) return
            if (state.editingAnnotationId) actions?.finishAnnotation(state.editingAnnotationId)
            store.set({ slideIndex: index, narrowPages: false, selectedIds: [], region: null, regionCapture: null, marquee: null, editingId: null })
            savePrefs({ slideIndex: index })
          },
          onKeyDown: event => {
            if (event.target !== event.currentTarget) return
            if (event.key === 'Enter' || event.key === ' ') { event.preventDefault(); event.currentTarget.click() }
          },
        },
          h('div', { className: 'dsh-ppt-thumbhead' },
            h('span', { className: 'dsh-ppt-thumbno' }, String(index + 1)),
            state.annotations?.some(note => note.slideId === slide.id) ? h('span', { className: 'dsh-ppt-thumb-annotations' }, String(state.annotations.filter(note => note.slideId === slide.id).length)) : null,
            h('button', {
              className: 'dsh-ppt-thumbpage',
              title: '选中整页元素',
              onClick: (event) => {
                event.stopPropagation()
                if (state.sending || state.pendingRequestId || state.proposal?.status === 'ready') return
                store.set({ slideIndex: index, selectedIds: slide.shapes.map(shape => shape.id), selectionTool: 'select', region: null, regionCapture: null })
                savePrefs({ slideIndex: index })
              },
            }, '整页'),
          ),
          h('div', { className: 'dsh-ppt-thumbframe', style: { height: `${px(deck.slideHeight * scale)}px`, width: `${px(thumbW)}px` } },
            h('div', {
              className: 'dsh-ppt-thumbslide',
              style: { transform: `scale(${scale})`, transformOrigin: 'top left', width: `${px(deck.slideWidth)}px`, height: `${px(deck.slideHeight)}px` },
            }, h(SlideView, {
              slide,
              width: deck.slideWidth,
              height: deck.slideHeight,
              selection: index === state.slideIndex ? state.selectedIds : [],
              hoverId: null,
              highlights: index === state.slideIndex ? state.highlights : {},
              onPointerDown: null,
              interactive: false,
              marquee: null,
            })),
          ),
        )),
      )
    }

    // ------------------------------------------------------------------ 属性检查器

    function normalizeColor(value) {
      return /^#[0-9a-fA-F]{6}$/.test(value ?? '') ? value : '#FFFFFF'
    }

    function findShape(deck, id) {
      if (deck === null) return null
      for (const slide of deck.slides) {
        for (const shape of slide.shapes) {
          if (shape.id === id) return shape
          if (Array.isArray(shape.children)) {
            for (const child of shape.children) if (child.id === id) return child
          }
        }
      }
      return null
    }

    /**
     * 数字输入框。
     *
     * 每次编辑有独立身份，预览与异步结果只能结束自己的会话。
     * 未完成的提交存在时，回改原值也需要排队保存；卸载只清理临时预览。
     *
     * @param {string|null} label
     * @param {number} value 当前真实值
     * @param {(next: number) => void} onCommit
     * @param {string} [identity] 元素身份（用于 key 与「是否变化」判断）
     */
    const geometryDrafts = new WeakMap()
    let numericSession = 0
    function previewGeometry(store, id, property, value, token) {
      const state = store.get()
      let drafts = geometryDrafts.get(store)
      if (!drafts || drafts.file !== state.deck?.file) {
        drafts = { file: state.deck?.file, values: new Map() }; geometryDrafts.set(store, drafts)
      }
      if (value === null) drafts.values.delete(token)
      else drafts.values.set(token, { id, property, value })
      const all = [...drafts.values.values()]
      const activeId = all[all.length - 1]?.id
      const active = all.filter(item => item.id === activeId)
      const shape = activeId ? findShape(state.deck, activeId) : null
      store.set({ geometryPreview: active.length && shape ? { id: activeId, geometry: {
        ...shape.geometry, ...Object.fromEntries(active.map(item => [item.property, item.value])),
      } } : null })
    }
    function NumericField({ label, value, onCommit, onPreview, positive }) {
      const [text, setText] = React.useState(String(Math.round(value * 100) / 100))
      const [error, setError] = React.useState('')
      const canceled = React.useRef(false)
      const inputRef = React.useRef(null)
      const session = React.useRef(null)
      const dirty = React.useRef(false)
      const pending = React.useRef(new Set())
      const ownedTokens = React.useRef(new Set())
      const previewRef = React.useRef(onPreview); previewRef.current = onPreview
      React.useEffect(() => () => { for (const token of ownedTokens.current) previewRef.current?.(null, token) }, [])
      const begin = () => {
        if (session.current === null) { session.current = ++numericSession; ownedTokens.current.add(session.current) }
        return session.current
      }
      const clearPreview = token => { onPreview?.(null, token); ownedTokens.current.delete(token) }
      React.useEffect(() => { if (!dirty.current) setText(String(Math.round(value * 100) / 100)) }, [value])
      const valid = raw => raw.trim() !== '' && Number.isFinite(Number(raw)) && (!positive || Number(raw) > 0)
      const commit = async () => {
        if (canceled.current) { canceled.current = false; return }
        if (!valid(text)) { setError(positive ? '请输入大于零的数值' : '请输入有效数值'); return }
        const token = begin(), submitted = text
        if (pending.current.has(token)) return
        if (Number(text) === value && pending.current.size === 0) { clearPreview(token); dirty.current = false; session.current = null; return }
        pending.current.add(token)
        const result = await onCommit(Number(text))
        pending.current.delete(token)
        if (result?.ok === false) {
          if (session.current === token) setError('未能保存，请重试')
          return
        }
        clearPreview(token)
        if (session.current === token && submitted === inputRef.current?.value) {
          dirty.current = false; session.current = null; setError('')
        }
      }
      return h('label', { className: 'dsh-ppt-numfield' },
        label === null ? null : h('span', { className: 'dsh-ppt-numlabel' }, label),
        h('input', { ref: inputRef, type: 'text', inputMode: 'decimal', className: 'dsh-ppt-input dsh-ppt-num', value: text, 'aria-invalid': !!error,
          onChange: event => { const raw = event.target.value; if (pending.current.has(session.current)) session.current = null; const token = begin(); dirty.current = true; setText(raw); setError(valid(raw) ? '' : raw.trim() ? '数值无效' : '不能为空'); onPreview?.(valid(raw) ? Number(raw) : null, token) },
          onBlur: commit,
          onKeyDown: event => {
            if (event.isComposing || event.nativeEvent?.isComposing) return
            if (event.key === 'Enter') { event.preventDefault(); event.currentTarget.blur() }
            if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); canceled.current = true; setText(String(value)); setError(''); clearPreview(session.current); dirty.current = false; session.current = null; event.currentTarget.blur() }
          },
        }), error ? h('span', { className: 'dsh-ppt-field-error', role: 'status' }, error) : null)
    }
    function numberField(label, value, onCommit, identity, onPreview, positive = false) {
      return h(NumericField, { key: `${identity}:${label}`, label, value, onCommit, onPreview, positive })
    }

    /**
     * 最右侧：对话转播（像普通对话一样把会话内容一条条列出来）。
     *
     * 内容来自 `client.js` 的 `watchAi`（订阅已连接会话的事件流）：`state.ai` 里是
     * `{ messages, thinking, reply, error }`。面板不自己订阅 —— 事件流要 retain 会话，
     * 那件事在注入层做，界面层只读结果。
     */
    /** 一条对话消息（用户 / 助手）。工具调用只保留一行摘要，不抢占正文。 */
    function renderChatMessage(message, index) {
      const isUser = message.role === 'user'
      const text = typeof message.text === 'string' ? message.text : ''
      const thinking = typeof message.thinking === 'string' ? message.thinking : ''
      return h('div', { key: `msg-${index}`, className: `dsh-ppt-chat-msg ${isUser ? 'is-user' : 'is-ai'}` },
        h('div', { className: 'dsh-ppt-chat-role' }, isUser ? '你' : 'AI',
          message.live === true ? h('span', { className: 'dsh-ppt-chat-live' }, '生成中') : null),
        thinking !== ''
          ? h('div', { className: 'dsh-ppt-chat-thinking', title: '推理过程' }, thinking)
          : null,
        h('div', { className: 'dsh-ppt-chat-text' }, text === '' ? '（无正文）' : text),
      )
    }

    function AiPane(props) {
      const { store, state } = props
      const ai = state.ai ?? { messages: [], thinking: '', reply: '', error: null }
      const messages = Array.isArray(ai.messages) ? ai.messages : []
      const chatRef = React.useRef(null)
      // 跟随最新消息：新消息进来就滚到底部（和普通对话一样）
      React.useEffect(() => {
        const node = chatRef.current
        if (node !== null && node !== undefined && typeof node.scrollTop === 'number') {
          node.scrollTop = node.scrollHeight
        }
      }, [messages.length, state.sending])

      // 折叠后只剩一条贴边的竖条，不占画布宽度（默认折叠，避免一上来就挤掉 PPT）。
      const collapsed = state.aiCollapsed !== false
      const toggle = () => {
        const next = !collapsed
        store.set({ aiCollapsed: next })
        savePrefs({ aiCollapsed: next })
      }
      if (collapsed) {
        return h('button', {
          className: 'dsh-ppt-aipane is-collapsed',
          title: '展开 AI 思考与回复',
          onClick: toggle,
        },
          h('span', { className: 'dsh-ppt-aipane-collapsed-label' }, 'AI 思考与回复'),
          state.sending ? h('span', { className: 'dsh-ppt-aipane-dot is-busy' }) : null,
        )
      }

      const empty = messages.length === 0
      return h('div', { className: 'dsh-ppt-aipane' },
        h('div', { className: 'dsh-ppt-aipane-head' },
          h('span', null, 'AI 思考与回复'),
          h('span', { className: 'dsh-ppt-aipane-head-right' },
            state.connectedSession === true
              ? h('span', { className: 'dsh-ppt-aipane-live' }, state.sending ? '思考中…' : '已连接')
              : h('span', { className: 'dsh-ppt-aipane-idle' }, '未连接会话'),
            h('button', {
              className: 'dsh-ppt-aipane-toggle',
              title: '折叠（把空间还给画布）',
              onClick: toggle,
            }, '»'),
          ),
        ),
        ai.error !== null && ai.error !== ''
          ? h('div', { className: 'dsh-ppt-aipane-error' }, ai.error)
          : null,
        // 像普通对话一样**转播会话内容**：一条条消息，而不是拆成"思考/回复"两块。
        h('div', { className: 'dsh-ppt-chat', ref: chatRef },
          messages.length === 0
            ? h('div', { className: 'dsh-ppt-chat-empty' },
              state.connectedSession === true
                ? '已连接会话。发送指令后，这里会按顺序显示你们的对话。'
                : '还没有连接会话。点顶部「会话」连接后，这里会显示对话内容。')
            : messages.map((message, index) => renderChatMessage(message, index)),
          state.sending === true ? h('div', { className: 'dsh-ppt-chat-typing' }, '正在输入…') : null,
        ),
        empty && !state.sending
          ? h('div', { className: 'dsh-ppt-aipane-hint' }, '这里只是把会话内容转播过来；在下方输入框给 AI 下达针对选中元素的指令。')
          : null,
      )
    }

    function Inspector(props) {
      const { store, deck, state, onManualEdit } = props
      const selected = state.selectedIds.map(id => findShape(deck, id)).filter(shape => shape !== null)
      if (selected.length === 0) {
        return h('div', { className: 'dsh-ppt-inspector' },
          h('div', { className: 'dsh-ppt-inspector-head' }, '属性'),
          h('div', { className: 'dsh-ppt-empty' }, '在画布上点选 / 框选元素，这里会显示它的位置、尺寸、样式与层级。'),
        )
      }
      const first = selected[0]
      const update = (ops, label, options) => onManualEdit(ops, label ?? (selected.length === 1 ? first.id : null), options)
      const numericUpdate = ops => update(ops, undefined, { errorScope: 'local' })
      if (selected.length > 1) return h('div', { className: 'dsh-ppt-inspector' },
        h('div', { className: 'dsh-ppt-inspector-head' }, `已选择 ${selected.length} 个对象`),
        h('p', { className: 'dsh-ppt-empty' }, '拖动可整体移动，使用下方工具统一对齐。'),
        h('div', { className: 'dsh-ppt-btnrow' }, ['left', 'hcenter', 'right', 'top', 'vcenter', 'bottom', 'distributeH', 'distributeV'].map(mode =>
          h('button', { key: mode, className: 'dsh-ppt-mini', onClick: () => update([{ op: 'align', ids: selected.map(s => s.id), mode }], '对齐多个对象') },
            { left: '左对齐', hcenter: '水平居中', right: '右对齐', top: '顶对齐', vcenter: '垂直居中', bottom: '底对齐', distributeH: '水平等距', distributeV: '垂直等距' }[mode]))))
      const preview = property => (value, token) => previewGeometry(store, first.id, property, value, token)
      return h('div', { className: 'dsh-ppt-inspector' },
        h('div', { className: 'dsh-ppt-inspector-head' },
          '属性',
          h('span', { className: 'dsh-ppt-inspector-count' }, selected.length > 1 ? `${selected.length} 个元素` : first.kind),
        ),
        h('div', { className: 'dsh-ppt-inspector-name', title: first.name }, first.name),
        h('div', { className: 'dsh-ppt-grid2' },
          numberField('X', first.geometry.x, value => numericUpdate([{ op: 'setGeometry', id: first.id, x: value }]), first.id, preview('x')),
          numberField('Y', first.geometry.y, value => numericUpdate([{ op: 'setGeometry', id: first.id, y: value }]), first.id, preview('y')),
          numberField('宽', first.geometry.w, value => numericUpdate([{ op: 'setGeometry', id: first.id, w: value }]), first.id, preview('w'), true),
          numberField('高', first.geometry.h, value => numericUpdate([{ op: 'setGeometry', id: first.id, h: value }]), first.id, preview('h'), true),
        ),
        first.text !== null && first.text !== undefined
          ? h('div', { className: 'dsh-ppt-field' },
              h('label', null, '文本'),
              h('textarea', {
                className: 'dsh-ppt-input dsh-ppt-textarea',
                // rev 变化（AI/拖动落盘）后重挂载，让内容跟随最新文档。
                key: `text-${first.id}-${deck.rev}`,
                defaultValue: first.text.plain ?? '',
                rows: 3,
                onBlur: (event) => {
                  // 没改就不提交：否则点进点出也会写盘、rev+1、多一条撤销。
                  if (String(event.target.value) === (first.text.plain ?? '')) return
                  update([{
                    op: 'setText',
                    id: first.id,
                    paragraphs: String(event.target.value).split('\n').map(line => ({ runs: [{ text: line }] })),
                  }])
                },
              }),
            )
          : null,
        first.text ? h('div', { className: 'dsh-ppt-field' },
          h('label', null, '字号 / 颜色'),
          h('div', { className: 'dsh-ppt-inline' },
            numberField(null, first.text?.fontSize ?? 18, value => numericUpdate([{ op: 'setTextStyle', id: first.id, fontSize: value }]), `size:${first.id}`),
            h('input', {
              type: 'color',
              className: 'dsh-ppt-color',
              value: normalizeColor(first.text?.color ?? '#111111'),
              onChange: (event) => update([{ op: 'setTextStyle', id: first.id, color: event.target.value.toUpperCase() }], '文字颜色'),
            }),
          ),
        ) : null,
        first.text ? h('div', { className: 'dsh-ppt-field' },
          h('label', null, '对齐'),
          h('div', { className: 'dsh-ppt-btnrow' },
            ['left', 'center', 'right'].map(align => h('button', {
              key: align,
              className: `dsh-ppt-mini${alignToCss(first.text?.align) === align ? ' is-on' : ''}`,
              onClick: () => update([{ op: 'setTextStyle', id: first.id, align }], '对齐'),
            }, { left: '左', center: '中', right: '右' }[align])),
            h('button', {
              className: `dsh-ppt-mini${first.text?.bold === true ? ' is-on' : ''}`,
              onClick: () => update([{ op: 'setTextStyle', id: first.id, bold: first.text?.bold !== true }], '粗体'),
            }, 'B'),
          ),
        ) : null,
        h('div', { className: 'dsh-ppt-field' },
          h('label', null, '填充 / 描边'),
          h('div', { className: 'dsh-ppt-inline' },
            h('input', {
              type: 'color',
              className: 'dsh-ppt-color',
              title: '填充色',
              value: normalizeColor(first.style?.fill?.color ?? '#FFFFFF'),
              onChange: (event) => update([{ op: 'setFill', id: first.id, color: event.target.value.toUpperCase() }], '填充色'),
            }),
            h('input', {
              type: 'color',
              className: 'dsh-ppt-color',
              title: '描边色',
              value: normalizeColor(first.style?.line?.color ?? '#333333'),
              onChange: (event) => update([{ op: 'setLine', id: first.id, color: event.target.value.toUpperCase() }], '描边色'),
            }),
            h('button', { className: 'dsh-ppt-mini', onClick: () => update([{ op: 'setLine', id: first.id, color: null }], '去掉描边') }, '无边框'),
          ),
        ),
        h('div', { className: 'dsh-ppt-field' },
          h('label', null, '排列'),
          h('div', { className: 'dsh-ppt-btnrow' },
            h('button', { className: 'dsh-ppt-mini', onClick: () => update([{ op: 'sendToBack', id: first.id }], '置底') }, '置底'),
            h('button', { className: 'dsh-ppt-mini', onClick: () => update([{ op: 'bringToFront', id: first.id }], '置顶') }, '置顶'),
            h('button', { className: 'dsh-ppt-mini', onClick: () => update([{ op: 'duplicate', id: first.id, dx: 16, dy: 16 }], '复制') }, '复制'),
            h('button', { className: 'dsh-ppt-mini is-danger', onClick: () => update([{ op: 'remove', id: first.id }], '删除') }, '删除'),
          ),
        ),
        selected.length > 1
          ? h('div', { className: 'dsh-ppt-field' },
              h('label', null, '批量对齐'),
              h('div', { className: 'dsh-ppt-btnrow' },
                ['left', 'hcenter', 'right', 'top', 'vcenter', 'bottom'].map(mode => h('button', {
                  key: mode,
                  className: 'dsh-ppt-mini',
                  onClick: () => update([{ op: 'align', ids: selected.map(shape => shape.id), mode }], `对齐 ${mode}`),
                }, { left: '左齐', hcenter: '水平中', right: '右齐', top: '顶齐', vcenter: '垂直中', bottom: '底齐' }[mode])),
                h('button', {
                  className: 'dsh-ppt-mini',
                  onClick: () => update([{ op: 'align', ids: selected.map(shape => shape.id), mode: 'distributeH' }], '水平等距'),
                }, '水平等距'),
              ),
            )
          : null,
        h('div', { className: 'dsh-ppt-inspector-foot' },
          h('button', { className: 'dsh-ppt-mini', onClick: () => store.set({ selectedIds: [] }) }, '取消选择'),
        ),
      )
    }

    function selectionElement(shape) {
      return {
        id: shape.id,
        name: shape.name,
        kind: shape.kind,
        z: shape.z,
        geometry: shape.geometry,
        style: shape.style,
        text: shape.text === null || shape.text === undefined ? null : {
          plain: shape.text.plain,
          fontSize: shape.text.fontSize,
          color: shape.text.color,
          bold: shape.text.bold,
          italic: shape.text.italic,
          align: shape.text.align,
          fontFamily: shape.text.fontFamily,
        },
        image: shape.image === null || shape.image === undefined ? null : { mediaId: shape.image.mediaId },
      }
    }

    // ------------------------------------------------------------------ 顶栏

    function Header(props) {
      const { store, state, deck, actions, titleBar, logOp } = props
      // 会话相关的值**必须**在这里重新推导，不能引用 Panel 里的局部变量：
      // Header 是独立组件，Panel 的局部名在它里面是未声明的自由变量 ——
      // 这正是「点会话按钮整页白屏」的原因（渲染到菜单那段时抛 ReferenceError）。
      const connectedSessionId = typeof state.sessionId === 'string' ? state.sessionId : ''
      const sessionReady = connectedSessionId !== ''
      // 可选会话列表由 Panel 传入（它才拿得到 slot 的 sessionIds）
      const availableSessions = Array.isArray(props.sessionIds) ? props.sessionIds : []
      const file = deck === null ? null : deck.file
      return h('div', {
        className: `dsh-ppt-header${titleBar !== undefined && titleBar.draggable === true ? ' is-draggable' : ''}`,
        ...(titleBar !== undefined && titleBar.draggable === true && titleBar.onPointerDown !== undefined
          ? { onPointerDown: titleBar.onPointerDown, title: '按住这里可以拖动整个面板' }
          : {}),
      },
        h('div', { className: 'dsh-ppt-title' },
          h('span', { className: 'dsh-ppt-logo' }, 'PPT'),
          h('div', { className: 'dsh-ppt-titles' },
            h('b', null, '协同编辑画布'),
            h('span', { className: 'dsh-ppt-sub', title: file ?? '' },
              deck === null
                ? '未打开演示文稿'
                : `${file.split(/[/\\]/).pop()} · rev ${deck.rev} · ${deck.slides.length} 页`),
          ),
        ),
        h('div', { className: 'dsh-ppt-tools' },
          h('button', {
            className: 'dsh-ppt-btn is-primary',
            disabled: state.sending,
            title: '打开本地 .pptx（系统文件对话框；也可以直接把文件拖进来）',
            onClick: () => { void actions.pickAndOpen() },
          }, '打开'),
          h('button', {
            className: 'dsh-ppt-btn',
            disabled: state.sending,
            title: '打开内置演示文稿',
            onClick: () => actions.openDemo(),
          }, '演示文稿'),
          h('button', {
            className: 'dsh-ppt-btn',
            disabled: state.sending || deck === null,
            title: '重新读取文件（外部改过之后用）',
            onClick: () => actions.reload(),
          }, '重载'),
          h('button', {
            className: `dsh-ppt-btn${state.selectionTool === 'region' ? ' is-primary' : ''}`,
            'aria-pressed': state.selectionTool === 'region',
            'data-testid': 'region-tool',
            disabled: state.sending || deck === null || Boolean(state.pendingRequestId) || state.proposal?.status === 'ready',
            title: '区域模式：按住左键拖框，将修改要求、带框截图与区域坐标一起发送给 AI',
            onClick: () => store.set({ selectionTool: state.selectionTool === 'region' ? 'select' : 'region', region: null, regionCapture: null, marquee: null, selectedIds: [], editingId: null }),
          }, state.selectionTool === 'region' ? '退出区域框选' : '区域框选'),
          h('span', { className: 'dsh-ppt-sep' }),
          h('button', {
            className: 'dsh-ppt-btn',
            disabled: !state.history.canUndo || state.sending,
            title: '撤销（Ctrl+Z）',
            onClick: () => actions.undo(),
          }, '↶ 撤销'),
          h('button', {
            className: 'dsh-ppt-btn',
            disabled: !state.history.canRedo || state.sending,
            title: '重做（Ctrl+Shift+Z）',
            onClick: () => actions.redo(),
          }, '↷ 重做'),
          state.history.entries !== undefined && state.history.entries.length > 0
            ? h('span', { className: 'dsh-ppt-revbadge', title: '最近一次修改' }, `rev ${state.history.rev}`)
            : null,
          h('span', { className: 'dsh-ppt-sep' }),
          // 画布画法切换：精确渲染（LibreOffice）↔ 内置重画（快，但只是近似）
          h('button', {
            className: 'dsh-ppt-btn',
            title: state.renderMode === 'dom'
              ? '当前是内置重画（近似）。点这里改用 LibreOffice 精确渲染。'
              : '当前是 LibreOffice 精确渲染。点这里改用内置重画（更快，但排版是近似）。',
            onClick: () => {
              const next = state.renderMode === 'dom' ? 'fitted' : 'dom'
              store.set({ renderMode: next })
              savePrefs({ renderMode: next })
            },
          }, state.renderMode === 'dom' ? '渲染：内置' : '渲染：精确'),
          // 会话状态按钮：显示当前连的是哪个，点它切换（或新建）
          h('button', {
            className: `dsh-ppt-btn dsh-ppt-sessionbadge${sessionReady ? ' is-ok' : ''}`,
            title: sessionReady
              ? `已连接 ${connectedSessionId}；点击切换会话`
              : '还没有连接会话；首次发送会自动新建一个，也可以点这里选',
            onClick: (event) => {
              event.stopPropagation()
              store.set({ sessionMenuOpen: state.sessionMenuOpen !== true })
            },
          }, sessionReady ? `会话 ${String(connectedSessionId).slice(-6)}` : '未连接会话'),
          state.sessionMenuOpen === true
            ? h('div', { className: 'dsh-ppt-sessionmenu' },
                h('div', { className: 'dsh-ppt-sessionmenu-title' }, '连接到会话'),
                ...availableSessions.slice(-8).reverse().map(id => h('button', {
                  key: id,
                  className: `dsh-ppt-sessionmenu-item${id === connectedSessionId ? ' is-current' : ''}`,
                  onClick: () => {
                    store.set({ sessionId: id, sessionMenuOpen: false })
                    savePrefs({ sessionId: id })
                    void ensureInWorkspace(id)
                    logOp(`已连接会话 ${id}`, 'ok')
                  },
                }, id === connectedSessionId ? `✓ ${id}` : id)),
                h('button', {
                  className: 'dsh-ppt-sessionmenu-item is-new',
                  onClick: () => { void actions.newSession() },
                }, '↻ 连接到最近会话'),
                availableSessions.length === 0
                  ? h('div', { className: 'dsh-ppt-sessionmenu-empty' },
                      '宿主没有返回会话列表。请先在左侧打开或新建一个对话，再点这里刷新。')
                  : null,
              )
            : null,
        ),
        h('button', {
          className: 'dsh-ppt-btn dsh-ppt-btn-close',
          title: '收起工作台，返回 DSH',
          onClick: actions.minimize,
        }, '返回 DSH'),
      )
    }

    // ------------------------------------------------------------------ 拖拽层

    /** 拖拽提示条；拖进文件时覆盖整个界面。 */
    function DropOverlay(props) {
      const { state, compact } = props
      if (state.dragDepth <= 0) return null
      return h('div', { className: `dsh-ppt-drop${compact ? ' is-compact' : ''}`, role: 'status', 'aria-live': 'polite' },
        h('div', { className: 'dsh-ppt-dropcard' },
          h('b', null, state.dropHint ? '请先完成当前操作' : '松开即可打开演示文稿'),
          h('span', null, state.dropHint ?? '拖入一个 .pptx 文件'),
        ),
      )
    }

    // ------------------------------------------------------------------ 指令框

    function InstructionBar(props) {
      const { store, state, actions, sessionDiagnostics } = props
      const rows = state.selectedIds.length
      // 只要有通道就允许点：首次点击会自动新建并连接会话。
      const canSend = promptTo !== null
      // 禁用条件的实时清单：按钮灰着的时候，用户能一眼看出是哪一项没满足
      // （之前只显示一句笼统的话，导致「还是灰的」这种反馈无法定位）。
      const text = [state.instruction.trim(), ...state.drafts].filter(Boolean).join('；')
      const isRegion = state.selectionTool === 'region'
      const hasSelection = isRegion ? state.region !== null : rows > 0
      const reviewing = state.proposal?.status === 'ready'
      const regionPending = Boolean(state.pendingRequestId)
      const blockers = [
        promptTo === null ? '未接入 AI 通道' : null,
        !hasSelection ? (isRegion ? '请按住左键框选区域' : '未选中元素') : null,
        text === '' ? '指令为空' : null,
        state.sending ? '正在处理上一条' : null,
        reviewing ? '请先确认或放弃待确认方案' : null,
        regionPending && !state.sending && !reviewing ? '请继续等待或停止上一条区域请求' : null,
      ].filter(item => item !== null)
      return h('div', { className: 'dsh-ppt-instruction' },
        h('div', { className: 'dsh-ppt-instr-head' },
          h('span', { className: 'dsh-ppt-instr-title' }, 'AI 修改指令'),
          h('span', { className: 'dsh-ppt-instr-sel' }, isRegion
            ? (state.region ? `区域 (${state.region.x}, ${state.region.y}) · ${state.region.w} × ${state.region.h} px · ${rows} 个相交元素` : '按住鼠标左键拖出修改区域')
            : (rows === 0 ? '未选中元素' : `已选中 ${rows} 个元素`)),
          state.sending ? h('span', { className: 'dsh-ppt-instr-sending', role: 'status' }, state.aiPhase || 'AI 处理中…') : null,
          state.drafts.length > 0 ? h('span', { className: 'dsh-ppt-instr-draft' }, `${state.drafts.length} 条待发`) : null,
        ),
        h('div', { className: 'dsh-ppt-instr-body' },
          h('textarea', {
            className: 'dsh-ppt-instr-input',
            'aria-label': 'AI 修改要求',
            placeholder: isRegion ? '描述红框内要修改的内容；将附带完整页面截图和精确坐标。Enter 发送，Shift+Enter 换行' : 'Enter 发送给 AI，Shift+Enter 换行。例如：把标题改成红色并右对齐',
            disabled: state.sending || reviewing || regionPending,
            value: state.instruction,
            rows: 2,
            onChange: (event) => store.set({ instruction: event.target.value }),
            onKeyDown: (event) => {
              if (event.key !== 'Enter' || event.isComposing || event.nativeEvent?.isComposing || event.keyCode === 229 || event.shiftKey) return
              event.preventDefault()
              actions.send()
            },
          }),
          h('div', { className: 'dsh-ppt-instr-actions' },
            h('button', {
              className: 'dsh-ppt-btn',
              disabled: state.instruction.trim() === '' || state.sending || reviewing || regionPending,
              title: '把这条要求加入待发列表',
              onClick: () => actions.addDraft(),
            }, '加入待发'),
            h('button', {
              className: 'dsh-ppt-btn is-primary',
              disabled: state.sending || reviewing || regionPending || !hasSelection || text === '' || promptTo === null,
              title: blockers.length === 0
                ? 'Ctrl/⌘ + Enter：发送给 AI'
                : `还不能发送：${blockers.join('、')}`,
              onClick: () => { void actions.send() },
            }, state.sending ? 'AI 处理中…' : '发送给 AI'),
          ),
        ),
        isRegion && state.region ? h('div', { className: 'dsh-ppt-region-hint' },
          '将发送：修改要求 + 含红色选框的整页截图 + 幻灯片坐标。AI 方案经你确认后才保存。',
          h('button', { className: 'dsh-ppt-mini', disabled: state.sending || reviewing || regionPending, onClick: () => store.set({ region: null, regionCapture: null, selectedIds: [] }) }, '清除框选'),
        ) : null,
        state.pendingRequestId && !state.proposal ? h('div', { className: 'dsh-ppt-region-hint' },
          !state.sending ? h('button', { className: 'dsh-ppt-mini', onClick: () => { void actions.resumeRegion() } }, '继续等待方案') : null,
          h('button', { className: 'dsh-ppt-mini', onClick: () => { void actions.discardProposal() } }, '停止本次区域请求'),
        ) : null,
        // 按钮灰着时，把差哪一项直接写出来（缺什么补什么，不用再问）。
        blockers.length > 0 && !state.sending
          ? h('div', { className: 'dsh-ppt-diag' }, `发送前提：${blockers.join(' · ')}`)
          : null,
        state.drafts.length > 0
          ? h('div', { className: 'dsh-ppt-drafts' }, state.drafts.map((draft, index) => h('span', {
              key: `${index}-${draft}`,
              className: 'dsh-ppt-chip',
              onClick: () => { if (!state.sending && !regionPending && !reviewing) store.set({ instruction: draft, drafts: state.drafts.filter((_, i) => i !== index) }) },
              title: '点击编辑这条指令',
            }, draft.length > 28 ? `${draft.slice(0, 28)}…` : draft)))
          : null,
        promptTo === null
          ? h('div', { className: 'dsh-ppt-warn' },
              '「把指令发给 AI」这条链路没接上。',
              h('div', { className: 'dsh-ppt-diag' },
                typeof sessionDiagnostics === 'function' ? sessionDiagnostics() : '无诊断'),
            )
          : null,
        state.history.entries !== undefined && state.history.entries.length > 0
          ? h('div', { className: 'dsh-ppt-histlist' }, state.history.entries.slice(0, 4).map((entry, index) => h('div', {
              key: `${entry.rev}-${index}`,
              className: 'dsh-ppt-histrow',
            },
              h('span', { className: 'dsh-ppt-histrev' }, `rev ${entry.rev}`),
              h('span', { className: 'dsh-ppt-histsum', title: entry.summary }, entry.summary ?? ''),
            )))
          : null,
      )
    }

    function RegionReview({ state, actions }) {
      const proposal = state.proposal
      const [loaded, setLoaded] = React.useState(false)
      const [failed, setFailed] = React.useState(false)
      const [attempt, setAttempt] = React.useState(0)
      const confirmRef = React.useRef(null)
      React.useEffect(() => {
        setLoaded(false)
        setFailed(false)
      }, [proposal?.requestId])
      React.useEffect(() => {
        const previous = doc.activeElement
        confirmRef.current?.focus?.()
        return () => previous?.focus?.({ preventScroll: true })
      }, [])
      if (proposal === null || proposal === undefined) return null
      const stale = proposal.status === 'stale'
      const image = stale ? null : renderUrl({ page: proposal.slideIndex + 1, width: 1200, rev: proposal.baseRev, file: state.deck?.file, requestId: proposal.requestId, fingerprint: state.regionCapture?.deckFingerprint }) + `&previewAttempt=${attempt}`
      return h('div', { className: 'dsh-ppt-modal-back' },
        h('div', {
          className: 'dsh-ppt-modal dsh-ppt-region-review',
          role: 'dialog',
          'aria-modal': true,
          'aria-label': '确认区域修改方案',
          onKeyDown: event => {
            if (event.key === 'Escape' && !state.sending) { event.preventDefault(); void actions.discardProposal() }
            if (event.key === 'Tab') {
              const buttons = Array.from(event.currentTarget.querySelectorAll('button:not(:disabled)'))
              const first = buttons[0]
              const last = buttons[buttons.length - 1]
              if (event.shiftKey && doc.activeElement === first) { event.preventDefault(); last?.focus() }
              else if (!event.shiftKey && doc.activeElement === last) { event.preventDefault(); first?.focus() }
            }
          },
        },
          h('b', null, stale ? '方案已过期，请重新生成' : '查看区域修改方案'),
          h('div', { className: 'dsh-ppt-modal-hint' }, `第 ${proposal.slideIndex + 1} 页 · ${proposal.summary ?? 'AI 已生成修改方案'}`),
          state.error ? h('div', { role: 'alert' }, state.error, h('button', { className: 'dsh-ppt-mini', disabled: state.sending, onClick: () => { void actions.resumeRegion() } }, '重新查询结果')) : null,
          stale ? h('p', { role: 'alert' }, '文稿已切换或发生修改，旧方案不能保存。你的修改要求仍然保留。') : h('div', { className: 'dsh-ppt-region-comparison' },
            h('figure', null,
              h('figcaption', null, '修改前 · 红框为指定区域'),
              state.regionCapture ? h('img', { src: `data:image/png;base64,${state.regionCapture.data}`, alt: '发送给 AI 的带框 PPT 截图' }) : null,
            ),
            h('figure', null,
              h('figcaption', null, '修改后 · 尚未写入原文件'),
              h('img', { src: image, alt: 'AI 修改后的 PPT 预览', onLoad: () => { setLoaded(true); setFailed(false) }, onError: () => { setLoaded(false); setFailed(true) } }),
            ),
          ),
          h('div', { className: 'dsh-ppt-modal-hint' }, `${(proposal.changedIds ?? []).length} 个元素将被修改；确认后可一步撤销。`),
          failed ? h('div', { role: 'alert' }, '方案预览加载失败，原文件未修改。', h('button', { className: 'dsh-ppt-mini', onClick: () => { setAttempt(attempt + 1); setFailed(false) } }, '重新加载预览')) : null,
          h('div', { className: 'dsh-ppt-modal-actions' },
            h('button', { className: 'dsh-ppt-btn', disabled: state.sending, onClick: () => { void actions.discardProposal() } }, '放弃方案'),
            h('button', { ref: confirmRef, className: 'dsh-ppt-btn is-primary', disabled: stale || !loaded || failed || state.sending, onClick: () => { void actions.confirmProposal() } }, state.sending ? '正在保存…' : '确认并保存'),
          ),
        ),
      )
    }

    // ------------------------------------------------------------------ 路径弹窗

    /**
     * 打开演示文稿 —— **面板内的文件浏览器**。
     *
     * 为什么不用系统文件对话框：这台宿主**没有**选文件的对话框。
     * 实测：`uiWorkspace.pickDirectory()` 明确是「目录选择器」（点「打开」弹出的是
     * 选择工作区的窗口就是这个原因），`directoryPicker` 服务按设计只提供目录，
     * 桌面端 Electron 主进程里也只注册了 `dialog.showOpenDialog({properties:['openDirectory']})`。
     * 所以选文件只能在面板里自己做。
     *
     * 浏览靠 `uiWorkspace.listDirectory(path?)`：返回 `{ path, entries[{name,path}], crumbs }`。
     * 「选择文件夹」按钮仍然有用 —— 它跳到目标目录，省得一层层点。
     */
    function PathDialog(props) {
      const { store, state, onConfirm } = props
      if (!state.askPath) return null
      const listing = state.listing
      const entries = Array.isArray(listing?.entries) ? listing.entries : []
      // 目录判定：listDirectory 的条目只有 {name, path, hidden}，没有 kind 字段，
      // 所以按「名字里有 . 视为文件」这一惯例区分（目录名通常不带点）。
      const isDir = (entry) => typeof entry?.name === 'string' && !entry.name.includes('.')
      const dirEntries = entries.filter(isDir)
      const fileEntries = entries.filter(entry => !isDir(entry))
      const pptx = fileEntries.filter(entry => /\.pptx$/i.test(entry.name))
      const other = fileEntries.filter(entry => !/\.pptx$/i.test(entry.name))

      const browse = (path) => {
        store.set({ listing: null, listingError: null })
        Promise.resolve(listDirectory === null ? null : listDirectory(path))
          .then(next => {
            if (next === null) {
              store.set({ listingError: '宿主没有提供目录浏览（uiWorkspace.listDirectory）。请直接输入路径。' })
              return
            }
            store.set({ listing: next, pickerPath: next.path ?? path ?? '' })
          })
          .catch(error => store.set({ listingError: describeError(error) }))
      }

      const openEntry = (entry) => {
        store.set({ pathDraft: entry.path, askPath: false })
        onConfirm(entry.path)
      }

      return h('div', { className: 'dsh-ppt-modal-back', onClick: () => store.set({ askPath: false }) },
        h('div', { className: 'dsh-ppt-modal is-picker', onClick: (event) => event.stopPropagation() },
          h('b', null, '打开演示文稿'),
          h('div', { className: 'dsh-ppt-modal-hint' },
            '点击列表里的 .pptx 打开；双击文件夹进入。也可以直接输入绝对路径，或把文件拖到面板上。'),

          // 路径条 + 操作
          h('div', { className: 'dsh-ppt-picker-bar' },
            h('button', {
              className: 'dsh-ppt-btn',
              title: '回到宿主主目录',
              onClick: () => browse(undefined),
            }, '⌂'),
            h('button', {
              className: 'dsh-ppt-btn',
              title: '上一层',
              onClick: () => {
                const current = state.pickerPath ?? ''
                const cut = Math.max(current.lastIndexOf('\\'), current.lastIndexOf('/'))
                if (cut > 2) browse(current.slice(0, cut))
              },
            }, '↑'),
            h('button', {
              className: 'dsh-ppt-btn',
              title: '用系统的目录选择器跳到某个文件夹（宿主只提供选目录）',
              onClick: () => {
                if (pickPath === null) return
                Promise.resolve(pickPath()).then((picked) => {
                  if (typeof picked === 'string' && picked !== '') browse(picked)
                })
              },
            }, '选文件夹…'),
            h('button', { className: 'dsh-ppt-btn', onClick: () => browse(state.pickerPath ?? undefined) }, '↻'),
          ),
          h('input', {
            className: 'dsh-ppt-input',
            value: state.pickerPath ?? '',
            placeholder: 'D:\\work',
            onChange: (event) => store.set({ pickerPath: event.target.value }),
            onKeyDown: (event) => { if (event.key === 'Enter') browse(store.get().pickerPath) },
          }),

          state.listingError !== null && state.listingError !== undefined
            ? h('div', { className: 'dsh-ppt-warn' }, state.listingError)
            : null,

          listing === null
            ? h('div', { className: 'dsh-ppt-empty' }, '正在读取目录…（若长时间无内容，说明宿主没有提供目录浏览）')
            : h('div', { className: 'dsh-ppt-picker-list' },
                dirEntries.map(entry => h('button', {
                  key: `d-${entry.path}`,
                  className: 'dsh-ppt-picker-row is-dir',
                  onClick: () => browse(entry.path),
                }, '📁 ', entry.name)),
                pptx.map(entry => h('button', {
                  key: `f-${entry.path}`,
                  className: 'dsh-ppt-picker-row is-pptx',
                  onClick: () => openEntry(entry),
                }, '📊 ', entry.name)),
                other.length > 0
                  ? h('div', { className: 'dsh-ppt-picker-more' }, `（另有 ${other.length} 个非 .pptx 文件未列出）`)
                  : null,
                dirEntries.length === 0 && pptx.length === 0
                  ? h('div', { className: 'dsh-ppt-empty' }, '这个目录里没有子文件夹，也没有 .pptx 文件。')
                  : null,
              ),

          h('div', { className: 'dsh-ppt-modal-actions' },
            h('button', { className: 'dsh-ppt-btn', onClick: () => store.set({ askPath: false }) }, '取消'),
            h('button', { className: 'dsh-ppt-btn is-primary', onClick: () => onConfirm() }, '打开输入的路径'),
          ),
        ),
      )
    }

    function Toasts(props) {
      const { store, state } = props
      if (state.toasts.length === 0) return null
      return h('div', { className: 'dsh-ppt-toasts' }, state.toasts.map(toast => h('div', {
        key: toast.id,
        className: `dsh-ppt-toast is-${toast.kind}`,
      },
        h('div', { className: 'dsh-ppt-toast-body' },
          h('b', null, toast.title),
          toast.detail === undefined ? null : h('span', null, toast.detail),
        ),
        toast.action === undefined ? null : h('button', {
          className: 'dsh-ppt-btn is-primary',
          onClick: () => { toast.action.run(); store.set({ toasts: store.get().toasts.filter(item => item.id !== toast.id) }) },
        }, toast.action.label),
        h('button', {
          className: 'dsh-ppt-toast-x',
          onClick: () => store.set({ toasts: store.get().toasts.filter(item => item.id !== toast.id) }),
        }, '×'),
      )))
    }

    // ------------------------------------------------------------------ 拖动浮窗

    /**
     * 浮层面板外壳：把 Panel 包进一个可以用标题栏自由拖动的窗口。
     * （浏览器没有原生窗口拖动，所以用 pointer 事件 + 绝对定位自己实现；
     *   只处理面板内部的拖动，不改窗口位置。）
     */
    /**
     * 渲染层兜底：渲染抛错时 React 会把**整棵树**卸载，用户看到的就是
     * 「整个面板/画板无声消失」。有这个边界，错误会被拦下来摆在台面上。
     * （真实事故：就地编辑上线后点击组件面板整个消失，仅真实浏览器可复现。）
     */
    class PanelErrorBoundary extends React.Component {
      constructor(props) {
        super(props)
        this.state = { error: null }
      }
      static getDerivedStateFromError(error) {
        return { error }
      }
      componentDidCatch(error, info) {
        // 完整堆栈进 console，便于 devtools 排查；UI 上只显示一句话。
        console.error?.('[dsh-ppt-canvas] render error:', error, info?.componentStack ?? '')
      }
      render() {
        if (this.state.error === null) return this.props.children
        const message = String(this.state.error?.message ?? this.state.error)
        return h('div', {
          style: {
            position: 'absolute', inset: 0, padding: '18px', zIndex: 60, overflow: 'auto',
            background: 'var(--dsw-alias-bg-layer-1,#fff)', color: '#d93025', fontSize: 12,
          },
        },
          h('b', null, '画布插件渲染出错（错误边界拦住了，面板没有消失）'),
          h('div', {
            style: {
              marginTop: 8, fontFamily: 'ui-monospace,Consolas,monospace',
              whiteSpace: 'pre-wrap', wordBreak: 'break-all', color: 'inherit',
            },
          }, message),
          h('div', { style: { marginTop: 10, color: 'var(--dsw-alias-label-secondary,#888)' } },
            '把这个报错截给开发者；点「重试」通常能直接恢复。'),
          h('div', { style: { marginTop: 10 } },
            h('button', { className: 'dsh-ppt-btn', onClick: () => this.setState({ error: null }) }, '重试'),
            this.props.onClose ? h('button', { className: 'dsh-ppt-btn', onClick: this.props.onClose }, '返回 DSH') : null,
            h('button', { className: 'dsh-ppt-btn', style: { marginLeft: 8 }, onClick: () => win.location.reload() }, '刷新页面'),
          ),
        )
      }
    }

    /**
     * 「看起来你在做 PPT」提示卡（只在画布最小化时出现）。
     *
     * 触发条件见 FloatingPanel 里的 watchAi 订阅：用户在当前会话里提到
     * PPT / 演示文稿 / 幻灯片等，且画布没打开。两条出路：打开画布，或「不用了」。
     * 关掉后同一条消息不会再提示（由 seenPromptRef + store 里清空 pptPrompt 保证）。
     */
    function PptPromptCard(props) {
      const { store, state, onOpen } = props
      const prompt = state.pptPrompt
      if (prompt === null || prompt === undefined) return null
      return h('div', { className: 'dsh-ppt-pptprompt' },
        h('div', { className: 'dsh-ppt-pptprompt-title' }, '看起来你在做 PPT'),
        h('div', { className: 'dsh-ppt-pptprompt-quote' }, String(prompt.text ?? '').slice(0, 80)),
        h('div', { className: 'dsh-ppt-pptprompt-actions' },
          h('button', {
            className: 'is-primary',
            onClick: () => {
              store.set({ pptPrompt: null })
              onOpen()
            },
          }, '打开画布'),
          h('button', {
            onClick: () => store.set({ pptPrompt: null }),
          }, '不用了'),
        ),
      )
    }

    function FloatingPanel(props) {
      const { store, openPanel, titleBar, geometry, sessionIds, workspaceId, logOp } = props
      const state = useStore(store)
      const importDropProps = fileImport.useDropSurface({ store })
      const geo = geometry ?? { load: () => null, save: () => {}, initial: { width: 1180, height: 760 } }

      // 「用户提到制作/修改 PPT」→ 提示是否打开画布。
      // 必须在 FloatingPanel 里做：页面内的 Panel 只在展开时才渲染，
      // 最小化状态下没人监听会话，就永远等不到这条提示。
      const seenPromptRef = React.useRef('')
      React.useEffect(() => {
        if (state.open === true) {
          // 面板已展开（无论是点提示卡还是侧边栏按钮）：清掉待显示的提示，
          // 否则下次收起时这张卡会又冒出来。
          if (state.pptPrompt !== null && state.pptPrompt !== undefined) store.set({ pptPrompt: null })
          return undefined
        }
        if (typeof watchAi !== 'function') return undefined
        let sessionId = typeof state.sessionId === 'string' ? state.sessionId : ''
        if (sessionId === '') {
          try {
            const ids = typeof listSessionIds === 'function' ? listSessionIds() : []
            if (Array.isArray(ids) && ids.length > 0) sessionId = ids[ids.length - 1]
          } catch { /* 拿不到会话就不提示 */ }
        }
        if (sessionId === '') return undefined
        const off = watchAi(sessionId, next => {
          const messages = Array.isArray(next?.messages) ? next.messages : []
          const lastUser = [...messages].reverse().find(message => message?.role === 'user')
          if (lastUser === undefined) return
          const text = String(lastUser.text ?? '').trim()
          if (text === '' || seenPromptRef.current === text) return
          // 插件自己发的指令（带【PPT 协同编辑】前缀）不算用户意图
          if (LOOKS_LIKE_PPT_REQUEST.test(text) === false) return
          if (SELF_PPT_INSTRUCTION.test(text)) return
          seenPromptRef.current = text
          store.set({ pptPrompt: { text: text.slice(0, 240) } })
        })
        return off
      }, [state.open, state.sessionId, store])

      const clampBox = React.useCallback(next => {
        const maxWidth = Math.max(1, win.innerWidth - 16)
        const maxHeight = Math.max(1, win.innerHeight - 16)
        const width = clamp(next.width, Math.min(300, maxWidth), maxWidth)
        const height = clamp(next.height, Math.min(280, maxHeight), maxHeight)
        return {
          ...next, width, height,
          x: next.x === null ? null : clamp(next.x, 0, win.innerWidth - width),
          y: next.y === null ? null : clamp(next.y, 0, win.innerHeight - height),
        }
      }, [])
      const [box, setBox] = React.useState(() => {
        const saved = geo.load()
        return clampBox({
          x: saved !== null && Number.isFinite(saved.x) ? saved.x : null,
          y: saved !== null && Number.isFinite(saved.y) ? saved.y : null,
          width: Number.isFinite(saved?.width) ? saved.width : geo.initial.width,
          height: Number.isFinite(saved?.height) ? saved.height : geo.initial.height,
          dragging: false,
        })
      })
      const dragRef = React.useRef(null)

      const persist = React.useCallback((next) => {
        geo.save({ x: next.x, y: next.y, width: next.width, height: next.height })
      }, [geo])

      /** 标题栏拖动（不含按钮区域）。 */
      const onTitlePointerDown = React.useCallback((event) => {
        if (event.button !== 0) return
        const target = event.target
        if (target !== null && target !== undefined && typeof target.closest === 'function' && target.closest('button') !== null) return
        const host = event.currentTarget.closest('.dsh-ppt-float')
        if (host === null || host === undefined) return
        const rect = host.getBoundingClientRect()
        dragRef.current = { offsetX: event.clientX - rect.left, offsetY: event.clientY - rect.top }
        setBox(current => ({ ...current, dragging: true }))
      }, [])

      /** 右下角缩放。 */
      const onResizePointerDown = React.useCallback((event) => {
        if (event.button !== 0) return
        event.preventDefault()
        event.stopPropagation()
        const rect = event.currentTarget.closest('.dsh-ppt-float').getBoundingClientRect()
        const start = { x: event.clientX, y: event.clientY, w: rect.width, h: rect.height }
        const onMove = (moveEvent) => {
          setBox(current => clampBox({
            ...current,
            x: rect.left, y: rect.top,
            width: Math.min(win.innerWidth - rect.left, start.w + moveEvent.clientX - start.x),
            height: Math.min(win.innerHeight - rect.top, start.h + moveEvent.clientY - start.y),
          }))
        }
        const onUp = () => {
          win.removeEventListener('pointermove', onMove)
          win.removeEventListener('pointerup', onUp)
          win.removeEventListener('pointercancel', onUp)
          win.removeEventListener('blur', onUp)
          setBox(current => { persist(current); return current })
        }
        win.addEventListener('pointermove', onMove)
        win.addEventListener('pointerup', onUp)
        win.addEventListener('pointercancel', onUp)
        win.addEventListener('blur', onUp)
      }, [clampBox, persist])

      React.useEffect(() => {
        if (!box.dragging) return undefined
        const onMove = (event) => {
          const drag = dragRef.current
          if (drag === null) return
          setBox(current => clampBox({
            ...current,
            x: event.clientX - drag.offsetX,
            y: event.clientY - drag.offsetY,
          }))
        }
        const onUp = () => {
          dragRef.current = null
          setBox(current => {
            const next = { ...current, dragging: false }
            persist(next)
            return next
          })
        }
        win.addEventListener('pointermove', onMove)
        win.addEventListener('pointerup', onUp)
        return () => {
          win.removeEventListener('pointermove', onMove)
          win.removeEventListener('pointerup', onUp)
        }
      }, [box.dragging, clampBox, persist])

      React.useEffect(() => {
        const onResize = () => setBox(current => clampBox(current))
        win.addEventListener('resize', onResize)
        return () => win.removeEventListener('resize', onResize)
      }, [clampBox])

      // Keep active editors and asynchronous saves alive while the shell is hidden.
      const opened = React.useRef(false)
      if (state.open) opened.current = true
      const launcher = !state.open && h('div', { className: `dsh-ppt-launcherwrap${state.dragDepth > 0 ? ' is-drop-ready' : ''}`, ...importDropProps },
          h(PptPromptCard, { store, state, onOpen: () => openPanel() }),
          h('button', {
            className: 'dsh-ppt-launcher',
            autoFocus: opened.current,
            title: '打开 PPT 协同编辑画布',
            onClick: () => openPanel(),
          }, 'PPT 画布'),
          h(DropOverlay, { state, compact: true }),
        )

      const style = state.workspaceMode === 'workbench' ? {
        position: 'absolute', inset: '0', width: '100%', height: '100%', borderRadius: '0',
      } : {
        left: box.x === null ? undefined : `${px(box.x)}px`,
        top: box.y === null ? undefined : `${px(box.y)}px`,
        width: `${px(box.width)}px`,
        height: `${px(box.height)}px`,
        right: box.x === null ? '8px' : undefined,
        bottom: box.y === null ? '8px' : undefined,
      }

      return h('div', { style: { display: 'contents' } }, launcher,
        opened.current && h('div', { hidden: !state.open, className: `dsh-ppt-float${state.workspaceMode === 'workbench' ? ' is-workbench' : ''}${box.dragging ? ' is-dragging' : ''}`, style },
        h(PanelErrorBoundary, { onClose: () => { opened.current = false; store.set({ open: false }) } },
          h(Panel, {
            store,
            keepMounted: true,
            // sessionIds / workspaceId 由 client.js 传入；漏传会让会话菜单恒为空。
            sessionIds,
            workspaceId,
            logOp,
            titleBar: titleBar === undefined
              ? { draggable: state.workspaceMode !== 'workbench', onPointerDown: onTitlePointerDown, onClose: () => store.set({ open: false }) }
              : { ...titleBar, draggable: state.workspaceMode !== 'workbench', onPointerDown: state.workspaceMode === 'workbench' ? undefined : onTitlePointerDown },
          }),
        ),
        state.workspaceMode !== 'workbench' ? h('div', {
          className: 'dsh-ppt-resize is-se',
          title: '拖动改变大小',
          onPointerDown: onResizePointerDown,
        }) : null,
      ))
    }

    // ------------------------------------------------------------------ 主界面

    const CanvasPane = typeof createNativeCanvas === 'function'
      ? createNativeCanvas({ React, h, win, doc, clamp, px, renderUrl, renderShape, SlideView, textEditStyle, findShape, normalizeRegion, callApi, savePrefs, describeError })
      : LegacyCanvasPane
    const workspaceUi = typeof createWorkspaceUi === 'function' ? createWorkspaceUi({ React, h, win, findShape, Inspector, savePrefs }) : null
    const MemoThumbRail = typeof React.memo === 'function' ? React.memo(ThumbRail, (a, b) => a.deck === b.deck
      && a.state.slideIndex === b.state.slideIndex && a.state.selectedIds === b.state.selectedIds
      && a.state.annotations === b.state.annotations && a.state.highlights === b.state.highlights
      && Boolean(a.state.annotationBatch) === Boolean(b.state.annotationBatch)) : ThumbRail

    function Panel(props) {
      const { store, titleBar } = props
      const state = useStore(store)
      const deck = state.deck
      const slide = deck === null ? null : (deck.slides[state.slideIndex] ?? deck.slides[0] ?? null)
      // 已连接的会话：状态里持久化（首次发送时若为空就新建一个）。
      // 同步进 ref：actions.send() 不在渲染作用域里，只能通过 ref 读。
      const connectedSessionId = typeof state.sessionId === 'string' ? state.sessionId : ''
      sessionIdRef.current = connectedSessionId
      const sessionReady = connectedSessionId !== ''
      const availableSessions = Array.isArray(props.sessionIds) ? props.sessionIds : []
      sessionIdRef.latest = availableSessions
      sessionIdRef.workspaceId = typeof props.workspaceId === 'string' ? props.workspaceId : sessionIdRef.workspaceId

      // 已连接会话的布尔位交给 AI 面板显示状态（state 里存 id，这里派生一下）。
      if (state.connectedSession !== sessionReady) store.set({ connectedSession: sessionReady })

      /**
       * 订阅 AI 事件流。会话变化时重订阅；卸载时退订（watchAi 返回的退订函数会
       * 释放 retain 出来的引用）。
       */
      React.useEffect(() => {
        if (watchAi === null || connectedSessionId === '') return undefined
        const off = watchAi(connectedSessionId, (next) => {
          store.set({ ai: { messages: next.messages ?? [], thinking: next.thinking ?? '', reply: next.reply ?? '', error: next.error ?? null } })
        })
        return () => { if (typeof off === 'function') off() }
      }, [connectedSessionId, store])

      /**
       * 让连接的会话出现在左侧工作区列表里（和普通对话一样）。
       * 放在 effect 里而不是各个连接入口里：这样「从 localStorage 恢复的会话」
       * 「菜单里选的会话」「首次发送自动连的会话」三条路都会归入工作区。
       */
      const attachedRef = React.useRef('')
      React.useEffect(() => {
        if (connectedSessionId === '' || attachedRef.current === connectedSessionId) return
        attachedRef.current = connectedSessionId
        void ensureInWorkspace(connectedSessionId)
      }, [connectedSessionId])

      /**
       * 打开对话框时读一次目录。宿主没有选文件的对话框，所以这里是唯一的
       * 「浏览并选 .pptx」入口；`listDirectory()` 省略参数即宿主主目录。
       */
      const startedListingRef = React.useRef(false)
      React.useEffect(() => {
        if (state.askPath !== true) {
          startedListingRef.current = false
          return
        }
        if (startedListingRef.current) return
        startedListingRef.current = true
        if (listDirectory === null) {
          store.set({ listingError: '宿主没有提供目录浏览（uiWorkspace.listDirectory）。请直接输入路径。' })
          return
        }
        Promise.resolve(listDirectory(undefined))
          .then(listing => store.set({ listing, pickerPath: listing?.path ?? '' }))
          .catch(error => store.set({ listingError: describeError(error) }))
      }, [state.askPath, store])

      const toast = React.useCallback((title, toastOptions = {}) => {
        const id = `t${Date.now()}${Math.random().toString(36).slice(2, 5)}`
        const entry = { id, title, detail: toastOptions.detail, kind: toastOptions.kind ?? 'info', action: toastOptions.action }
        store.set(current => ({ toasts: current.toasts.concat([entry]).slice(-4) }))
        timeout(() => {
          store.set(current => ({ toasts: current.toasts.filter(item => item.id !== id) }))
        }, toastOptions.duration ?? 6000)
      }, [store])

      const logOp = React.useCallback((text, kind) => {
        store.set(current => ({
          log: [{ id: `l${Date.now()}${Math.random().toString(36).slice(2, 5)}`, text, kind, at: Date.now() }]
            .concat(current.log).slice(0, 60),
        }))
      }, [store])

      const refreshHistory = React.useCallback(async () => {
        try {
          const status = await callApi('history')
          store.set({ history: status })
        } catch (error) { /* 没有打开文档时忽略 */ }
      }, [store])

      const annotationWorkflowRef = React.useRef(null)
      const manualQueueRef = React.useRef(Promise.resolve())
      const manualPendingRef = React.useRef(0)

      const adoptDeck = React.useCallback((next) => {
        const workflow = annotationWorkflowRef.current
        const before = store.get()
        if (workflow && before.deck?.file !== next.file) workflow.persist()
        store.set(current => {
          const ids = new Set(next.slides.flatMap(item => item.shapes.map(shape => shape.id)))
          return {
            deck: next,
            selectedIds: current.deck?.file === next.file ? current.selectedIds.filter(id => ids.has(id)) : [],
            slideIndex: current.deck?.file === next.file ? clamp(current.slideIndex, 0, Math.max(0, next.slides.length - 1)) : 0,
            ...(current.deck?.file !== next.file ? { editingId: null, hoverId: null, activeAnnotationId: null, editingAnnotationId: null,
              annotationFocusRequest: null, annotationEditorSelection: null, geometryPreview: null, manualRetry: null } : {}),
            error: null,
            ...(workflow ? (current.deck?.file !== next.file || current.annotationLoadedFile !== next.file
              ? { ...workflow.restore(next), annotationLoadedFile: next.file }
              : { annotations: workflow.reconcile(next, current.annotations) }) : {}),
            // 桥接到新 rev：PNG 在后台渲染，加载完 onLoad 自动切回
            domBridgeRev: next.rev,
            ...(current.deck && (current.deck.file !== next.file || current.deck.rev !== next.rev) ? {
              region: null,
              regionCapture: null,
              marquee: null,
              proposal: current.proposal && current.proposal.status !== 'applied' ? { ...current.proposal, status: 'stale' } : null,
            } : {}),
          }
        })
      }, [store])

      const annotationWorkflow = React.useMemo(() => createAnnotationWorkflow({
        store, win, doc, callApi, renderUrl, timeout, promptTo, connectNewSession,
        sessionIdRef, ensureInWorkspace, savePrefs, describeError, adoptDeck, refreshHistory,
        setRenderToken: token => { if (token) renderTokenValue = token },
      }), [store, adoptDeck, refreshHistory])
      annotationWorkflowRef.current = annotationWorkflow
      React.useEffect(() => {
        if (store.get().deck && store.get().annotationLoadedFile !== store.get().deck.file) {
          const next = store.get().deck
          store.set({ ...annotationWorkflow.restore(next), annotationLoadedFile: next.file })
        }
        let cancel = null
        const off = store.subscribe(() => {
          cancel?.(); cancel = timeout(() => annotationWorkflow.persist(), 200)
        })
        const flush = () => annotationWorkflow.persist()
        win.addEventListener('pagehide', flush)
        win.addEventListener('beforeunload', flush)
        return () => { cancel?.(); flush(); off(); win.removeEventListener('pagehide', flush); win.removeEventListener('beforeunload', flush); annotationWorkflow.dispose() }
      }, [annotationWorkflow, store])

      const highlightChanged = React.useCallback((ids) => {
        if (!Array.isArray(ids) || ids.length === 0) return
        const patch = {}
        for (const id of ids) patch[id] = true
        store.set(current => ({ highlights: { ...current.highlights, ...patch } }))
        timeout(() => {
          store.set(current => {
            const next = { ...current.highlights }
            for (const id of ids) delete next[id]
            return highlightsEqual(next, current.highlights) ? {} : { highlights: next }
          })
        }, 3200)
      }, [store])

      const actionsRef = React.useRef({})
      const importRunningRef = React.useRef(false)
      /** 等待令牌：用户点「停止等待」时自增，正在跑的 waitForAi 会自行退出。 */
      const aiWaitTokenRef = React.useRef(0)
      const sendEpochRef = React.useRef(0)
      React.useEffect(() => () => { ++sendEpochRef.current; ++aiWaitTokenRef.current }, [])

      const adoptAiResult = React.useCallback((next) => {
        // 自己算差异：AI 走宿主工具写文件，客户端拿不到 apply 的 changedIds。
        const before = store.get().deck
        const changed = diffShapeIds(before, next)
        adoptDeck(next)
        if (changed.length > 0) highlightChanged(changed)
        return changed
      }, [adoptDeck, highlightChanged, store])

      const finishRegionSaved = React.useCallback(async (result, summary) => {
        const next = result.deck ?? await callApi('deck')
        const historyWarning = (result.warnings ?? []).some(warning => warning?.code === 'historyUnavailable')
        store.set({ proposal: null, pendingRequestId: null })
        adoptAiResult(next)
        store.set({ instruction: '', drafts: [], region: null, regionCapture: null, error: historyWarning ? '区域修改已保存，但撤销记录不可用。请另存备份后继续。' : null })
        await refreshHistory()
        logOp(`已确认区域修改：${result.summary ?? summary ?? ''}`, 'ok')
        toast('区域修改已保存', { kind: historyWarning ? 'warn' : 'ok', detail: historyWarning ? '撤销记录写入失败，本次修改不能撤销。' : '可通过撤销恢复这次修改。' })
      }, [store, adoptAiResult, refreshHistory, logOp, toast])

      /**
       * 等待 AI 把改动落盘。
       *
       * 判据只有一个：**rev 有没有推进**（AI 是否调了 ppt_canvas_apply）。
       * 曾经这里想用「会话 running 信号」，但拿不到，写成 `let running = false` 之后
       * 那个 `break` 永远不可达 —— 于是每次发送都把 UI 锁满 150 秒（按钮全灰）。
       * 现在改成轮询轻量的 /api/status，rev 一推进就立刻结束。
       */
      const waitForAi = React.useCallback(async (requestId, baseRev) => {
        const deadline = Date.now() + 120000
        const waitToken = ++aiWaitTokenRef.current
        let advanced = false
        while (Date.now() < deadline) {
          await new Promise(resolve => { timeout(resolve, 700) })
          if (aiWaitTokenRef.current !== waitToken) return // 被取消（用户点了停止）
          let probe
          try {
            probe = await callApi('status')
            store.set({ aiWait: { baseRev, currentRev: probe.rev, at: Date.now() } })
          } catch { continue }
          if (probe.rev > baseRev) { advanced = true; break }
        }
        try {
          const status = await callApi('history')
          store.set({ history: status })
          if (advanced || status.rev > baseRev) {
            const next = await callApi('deck', {})
            adoptAiResult(next)
            logOp(`AI 已应用修改：rev ${baseRev} → ${status.rev}`, 'ok')
            toast('AI 已应用修改', { kind: 'ok', detail: `文档已更新到 rev ${status.rev}。` })
          } else {
            logOp('AI 未产生文档改动', 'warn')
            toast('AI 没有返回修改方案', {
              kind: 'warn',
              detail: '可能它只回了文字、或没有调用 ppt_canvas_apply。可重试，或用右侧属性面板手动改。',
              action: { label: '重试', run: () => { void actionsRef.current.send() } },
            })
          }
        } catch (error) {
          toast('刷新失败', { kind: 'error', detail: describeError(error) })
        } finally {
          if (aiWaitTokenRef.current === waitToken) store.set({ sending: false, pendingRequestId: null })
        }
      }, [adoptAiResult, logOp, store, toast])

      const waitForRegion = React.useCallback(async (requestId, slideIndex) => {
        const deadline = Date.now() + 120000
        const token = ++aiWaitTokenRef.current
        const active = () => aiWaitTokenRef.current === token && store.get().pendingRequestId === requestId
        while (Date.now() < deadline && active()) {
          try {
            const proposal = await callApi(`proposal?requestId=${encodeURIComponent(requestId)}`)
            if (!active()) return
            if (proposal.status === 'ready' || proposal.status === 'stale') {
              store.set({ proposal: { ...proposal, slideIndex }, sending: false, aiPhase: '', pendingRequestId: requestId })
              return
            }
            if (proposal.status === 'discarded') {
              store.set({ sending: false, aiPhase: '', pendingRequestId: null })
              return
            }
            if (proposal.status === 'applied') {
              await finishRegionSaved(proposal, proposal.summary)
              store.set({ sending: false, aiPhase: '' })
              return
            }
          } catch (error) {
            if (!active()) return
            if (!['network', 'badResponse', 'notFound'].includes(error.code)) {
              store.set({ sending: false, aiPhase: '', error: describeError(error) })
              return
            }
          }
          await new Promise(resolve => { timeout(resolve, 700) })
        }
        if (active()) store.set({ sending: false, aiPhase: '', error: '尚未收到 AI 修改方案。要求和截图已保留，可继续等待，或停止本次请求后重试。' })
      }, [store, finishRegionSaved])

      const actions = React.useMemo(() => ({
        ...annotationWorkflow.actions,
        minimize() {
          const current = store.get()
          if (current.editingAnnotationId) annotationWorkflow.actions.finishAnnotation(current.editingAnnotationId)
          else annotationWorkflow.persist()
          store.set({ open: false, narrowPages: false, diagnosticsOpen: false, askPath: false, sessionMenuOpen: false })
        },
        async exportPresentation() {
          const current = store.get(), deck = current.deck
          if (!deck || current.loading || current.saving || current.editingId || current.geometryPreview || current.annotationBatch || current.proposal || current.sending || current.manualRetry) return
          try {
            const blob = await callApi('export', { file: deck.file, rev: deck.rev, fingerprint: deck.deckFingerprint })
            downloadFile(blob, deck.file.split(/[/\\]/).pop())
          } catch (error) { store.set({ error: describeError(error) }) }
        },
        exportAnnotations() {
          const { deck, annotations, annotationArchives } = store.get()
          if (!deck) return
          const fileName = deck.file.split(/[/\\]/).pop()
          // Keep the export portable: anchorSignature contains internal shape data.
          const notes = list => list.filter(n => n.instruction.trim()).map(n => ({
            number: n.number, annotationId: n.annotationId, slideId: n.slideId,
            page: deck.slides.findIndex(slide => slide.id === n.slideId) + 1 || null,
            target: n.target, instruction: n.instruction, status: n.status,
          }))
          const report = { fileName, fingerprint: deck.deckFingerprint, drafts: notes(annotations),
            rounds: annotationArchives.map(round => ({ at: round.at, summary: round.summary, annotations: notes(round.annotations), results: round.results })) }
          downloadFile(new win.Blob([JSON.stringify(report, null, 2)], { type: 'application/json' }), fileName.replace(/\.pptx$/i, '') + '-批注.json')
        },
        async resumeRegion() {
          if (store.get().annotationBatch) return annotationWorkflow.actions.resumeAnnotations()
          const current = store.get()
          if (!current.pendingRequestId || current.sending) return
          store.set({ sending: true, error: null, aiPhase: '等待 AI 提交区域方案…' })
          await waitForRegion(current.pendingRequestId, current.pendingSlideIndex ?? current.slideIndex)
        },
        async discardProposal() {
          if (store.get().annotationBatch) return annotationWorkflow.actions.discardAnnotations()
          const current = store.get()
          const requestId = current.proposal?.requestId ?? current.pendingRequestId
          if (!requestId) return
          ++aiWaitTokenRef.current
          ++sendEpochRef.current
          store.set({ sending: true, aiPhase: '正在取消请求…' })
          try {
            const result = await callApi('discard', { requestId })
            if (store.get().pendingRequestId !== requestId && store.get().proposal?.requestId !== requestId) return
            if (result.status === 'applied') {
              await finishRegionSaved(result, result.summary)
              store.set({ sending: false, aiPhase: '' })
              return
            }
            store.set({ proposal: null, pendingRequestId: null, sending: false, aiPhase: '', error: null })
            toast('已放弃本次区域方案', { detail: '原文件未修改，修改要求和框选仍保留。' })
          } catch (error) {
            if (['notFound', 'staleRev'].includes(error.code) && (store.get().pendingRequestId === requestId || store.get().proposal?.requestId === requestId)) {
              store.set({ proposal: null, pendingRequestId: null, sending: false, aiPhase: '', error: '旧区域请求已失效，已解除等待。修改要求仍保留，请检查当前文稿后重新框选。' })
              return
            }
            if (store.get().pendingRequestId === requestId || store.get().proposal?.requestId === requestId) store.set({ sending: false, aiPhase: '', error: describeError(error) })
          }
        },
        async confirmProposal() {
          if (store.get().annotationBatch) return annotationWorkflow.actions.confirmAnnotations()
          const current = store.get()
          if (current.sending || current.proposal?.status !== 'ready') return
          store.set({ sending: true, aiPhase: '正在保存区域修改…', error: null })
          try {
            const result = await callApi('confirm', { requestId: current.proposal.requestId })
            await finishRegionSaved(result, current.proposal.summary)
          } catch (error) {
            if (['network', 'badResponse'].includes(error.code)) {
              try {
                const result = await callApi(`proposal?requestId=${encodeURIComponent(current.proposal.requestId)}`)
                if (result.status === 'applied') { await finishRegionSaved(result, current.proposal.summary); return }
              } catch { /* keep the pending request for a later status query */ }
            }
            store.set({ error: describeError(error), ...(['staleRev', 'staleDeck', 'staleFile'].includes(error.code) ? { proposal: { ...current.proposal, status: 'stale' } } : {}) })
          } finally { store.set({ sending: false, aiPhase: '' }) }
        },
        async importDropped(snapshot) {
          const current = store.get()
          if (importRunningRef.current || current.loading || current.saving) {
            store.set({ error: '正在处理文稿，请稍后再拖入。' }); return
          }
          if (current.sending || current.pendingRequestId || current.annotationBatch || current.proposal) {
            store.set({ error: '请先确认或放弃当前 AI 修改方案，再打开新文稿。' }); return
          }
          let target
          try { target = fileImport.validateDrop(snapshot) }
          catch (error) { store.set({ error: describeError(error), open: true }); return }
          const request = { ...snapshot, importId: snapshot.importId ?? `import_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 12)}` }
          importRunningRef.current = true
          store.set({ loading: true, loadingLabel: `正在打开 ${target.name}…`, loadingFile: target.name, open: true, askPath: false, error: null, importRetry: request })
          try {
            const numberInput = doc.activeElement?.closest?.('.dsh-ppt-numfield')?.querySelector('input')
            if (numberInput) numberInput.blur()
            // Finish a native text edit before changing documents. A failed save
            // leaves both the edit and the dropped File available for retry.
            if (store.get().editingId) {
              doc.querySelector?.('.dsh-ppt-native-textedit')?.blur()
              const deadline = Date.now() + 5000
              while ((store.get().editingId || store.get().saving) && Date.now() < deadline) await new Promise(resolve => timeout(resolve, 50))
              if (store.get().editingId || store.get().saving) throw apiError('editPending', '当前文字尚未保存，请完成或取消编辑后重试打开。')
            }
            const editDeadline = Date.now() + 5000
            while (store.get().saving && Date.now() < editDeadline) await new Promise(resolve => timeout(resolve, 50))
            if (store.get().saving || store.get().geometryPreview || numberInput?.getAttribute?.('aria-invalid') === 'true') throw apiError('editPending', '当前数值尚未保存，请修正或取消后重试打开。')
            if (store.get().editingAnnotationId) annotationWorkflow.actions.finishAnnotation(store.get().editingAnnotationId)
            annotationWorkflow.persist()
            if (target.kind === 'path') return await actionsRef.current.openPath(target.path)
            store.set({ loadingLabel: `正在读取 ${target.name}…` })
            const selected = await fileImport.readFile(target.file)
            store.set({ loadingLabel: `正在导入 ${target.name}…` })
            return await actionsRef.current.openBytes(selected.name, selected.content, request.importId)
          } catch (error) { store.set({ error: describeError(error) }); return { ok: false, error } }
          finally { importRunningRef.current = false; store.set({ loading: false, loadingLabel: '' }) }
        },
        retryImport() {
          const retry = store.get().importRetry
          if (retry) return actionsRef.current.importDropped(retry)
        },
        async openDemo() {
          store.set({ loading: true, loadingLabel: '准备内置演示文稿…', loadingFile: '内置演示文稿', error: null })
          try {
            const next = await callApi('demo', {})
            adoptDeck(next)
            store.set({ importRetry: null })
            // 不自动展开面板：以前这里写 savePrefs({ open: true })，于是每次打开文稿
            // 画布都会自己弹出来挡住界面。现在只有用户点「PPT 画布」才会展开。
            logOp(`打开内置演示文稿（${next.slides.length} 页）`, 'ok')
          } catch (error) {
            store.set({ error: describeError(error) })
            toast('打开失败', { kind: 'error', detail: describeError(error) })
          } finally {
            store.set({ loading: false, loadingLabel: '' })
            await refreshHistory()
          }
        },
        async openPath(path) {
          if (!looksLikePptx(path)) {
            toast('这不是 .pptx 文件', { kind: 'warn', detail: `收到的是：${String(path).slice(0, 120)}` })
            return
          }
          store.set({ loading: true, loadingLabel: '解析 .pptx…', loadingFile: String(path).split(/[\\/]/).pop(), error: null })
          try {
            const next = await callApi('open', { path })
            adoptDeck(next)
            // 打开文档不自动展开画布（见 openDemo 的说明）
            savePrefs({ lastDir: path })
            store.set({ importRetry: null })
            logOp(`打开 ${next.file}（${next.slides.length} 页）`, 'ok')
            return { ok: true, deck: next }
          } catch (error) {
            store.set({ error: describeError(error) })
            return { ok: false, error }
          } finally {
            store.set({ loading: false, loadingLabel: '' })
            await refreshHistory()
          }
        },

        /**
         * 把「原生对话框选中的内容」交给 Host 打开：Host 落到托管目录后再按路径打开
         * （插件是按路径读写文件的，而标准 DOM 拿不到 File 的本地路径）。
         */
        async openBytes(name, content, importId) {
          store.set({ loading: true, loadingLabel: '读取所选文件…', loadingFile: name, error: null })
          try {
            const next = await callApi('files', { files: [{ name, content }], importId: importId ?? `import_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 12)}` })
            adoptDeck(next)
            savePrefs({ lastDir: next.file })
            store.set({ importRetry: null })
            // 打开文档不自动展开画布（见 openDemo 的说明）
            logOp(`打开 ${next.file}（${next.slides.length} 页）`, 'ok')
            return { ok: true, deck: next }
          } catch (error) {
            store.set({ error: describeError(error) })
            return { ok: false, error }
          } finally {
            store.set({ loading: false, loadingLabel: '' })
            await refreshHistory()
          }
        },

        /**
         * 普通应用的「打开文件」：先弹系统原生对话框；容器不支持时退回面板内浏览器。
         * @returns {Promise<void>}
         */
        async pickAndOpen() {
          let picked
          try {
            picked = await (pickPptx ?? fileImport.pickFile)()
          } catch (error) {
            toast('无法打开文件对话框', { kind: 'warn', detail: describeError(error) })
            store.set({ askPath: true })
            return
          }
          if (picked === null || picked === undefined) return // 用户取消
          if (picked.file) return actionsRef.current.importDropped({ files: [picked.file], paths: [] })
          if (typeof picked.path === 'string' && picked.path !== '') {
            await actionsRef.current.importDropped({ files: [], paths: [{ path: picked.path, name: picked.name, from: 'picker' }] })
            return
          }
          if (typeof picked.content === 'string' && picked.content !== '') {
            await actionsRef.current.openBytes(picked.name, picked.content)
            return
          }
          store.set({ askPath: true })
        },
        async reload() {
          store.set({ loading: true, loadingLabel: '重新读取文件…' })
          try {
            const next = await callApi('deck', { force: true })
            adoptDeck(next)
            logOp('已重新读取文件', 'ok')
          } catch (error) {
            toast('重载失败', { kind: 'error', detail: describeError(error) })
          } finally {
            store.set({ loading: false, loadingLabel: '' })
            await refreshHistory()
          }
        },
        async undo() {
          try {
            const next = await callApi('undo', { steps: 1 })
            adoptDeck(next)
            logOp('撤销一步', 'ok')
          } catch (error) {
            toast('撤销失败', { kind: 'error', detail: describeError(error) })
          } finally {
            await refreshHistory()
          }
        },
        async redo() {
          try {
            const next = await callApi('redo', { steps: 1 })
            adoptDeck(next)
            logOp('重做一步', 'ok')
          } catch (error) {
            toast('重做失败', { kind: 'error', detail: describeError(error) })
          } finally {
            await refreshHistory()
          }
        },
        async manual(ops, label, options = {}) {
          if (ops.length === 0) return
          if (store.get().annotationBatch) return { ok: false, error: { message: '请先处理本批方案，再调整文稿。' } }
          const file = store.get().deck?.file
          manualPendingRef.current++
          store.set({ saving: true })
          const run = async () => {
            const targetId = ops[0]?.id
            try {
              if (store.get().deck?.file !== file || store.get().annotationBatch) throw new Error('文稿已切换，请重新选择后调整。')
              const result = await callApi('apply', {
                patch: { summary: label ?? '手动调整', ops },
                source: 'user',
              })
              adoptDeck(result.deck)
              store.set({ manualRetry: null })
              highlightChanged(result.changedIds ?? (targetId === undefined ? [] : [targetId]))
              logOp(`手动调整：${label ?? ops.map(op => op.op).join('、')}`, 'user')
              return result
            } catch (error) {
              if (options.errorScope !== 'local') {
                const message = describeError(error)
                store.set({ error: message, manualRetry: { file, ops, label, message } })
              }
              return { ok: false, error }
            } finally {
              await refreshHistory()
              manualPendingRef.current--
              store.set({ saving: manualPendingRef.current > 0 })
            }
          }
          const task = manualQueueRef.current.then(run, run)
          manualQueueRef.current = task.catch(() => {})
          return task
        },
        addDraft() {
          const text = store.get().instruction.trim()
          if (text === '') return
          store.set(current => ({ drafts: current.drafts.concat([text]), instruction: '' }))
        },
        /** 连接到一个会话（标题栏会话菜单里的「连接到最近会话」）。 */
        async newSession() {
          store.set({ sessionMenuOpen: false })
          if (selectSession === null) {
            toast('无法连接会话', { kind: 'warn', detail: '宿主没有提供会话来源。' })
            return
          }
          const result = await connectNewSession()
          if (result.ok !== true) {
            toast('连接会话失败', { kind: 'error', detail: result.message })
            return
          }
          // **必须写进 store**：Panel 每次渲染都会用 state.sessionId 覆盖 sessionIdRef.current，
          // 只改 ref 不写 store 的话，下一帧就被重置回 ''，界面永远显示「未连接」。
          store.set({ sessionId: result.sessionId })
          savePrefs({ sessionId: result.sessionId })
          logOp(`已连接会话 ${result.sessionId}`, 'ok')
        },

        async send() {
          if (promptTo === null) {
            toast('这里不能发指令', { kind: 'warn', detail: '请在对话面板的「PPT 画布」里发送。' })
            return
          }
          const snapshot = store.get()
          if (snapshot.sending || snapshot.proposal?.status === 'ready') return
          if (snapshot.pendingRequestId) {
            toast('请先处理上一条区域请求', { kind: 'warn', detail: '可以继续等待，或停止本次请求后重新发送。' })
            return
          }
          const text = [snapshot.instruction.trim()].concat(snapshot.drafts).filter(item => item !== '').join('；')
          if (text === '' || snapshot.deck === null) return
          const isRegion = snapshot.selectionTool === 'region'
          if (isRegion ? !snapshot.region : snapshot.selectedIds.length === 0) {
            toast(isRegion ? '请先按住左键框选区域' : '请先选择元素', { kind: 'warn', detail: '框选后填写修改要求，再发送给 AI。' })
            return
          }
          store.set({ sending: true, error: null, aiPhase: isRegion ? '正在准备带框 PPT 截图…' : '正在发送指令…' })
          const sendEpoch = ++sendEpochRef.current
          const active = () => sendEpochRef.current === sendEpoch
          let requestId = null
          let posted = false
          let delivered = false
          try {
          let sessionId = typeof sessionIdRef.current === 'string' ? sessionIdRef.current : ''
          // 首次发送且还没连接：自动新建一个会话并连上（用户不需要先去别处点新建）。
          if (sessionId === '') {
            toast('正在连接会话…', { detail: '首次发送会自动连接到一个可用会话。' })
            const created = await connectNewSession()
            if (!active()) return
            if (created.ok !== true) {
              throw apiError('no-session', created.message ?? '连接会话失败')
            }
            sessionId = created.sessionId
            store.set({ sessionId })
            savePrefs({ sessionId })
            await ensureInWorkspace(sessionId)
            logOp(`已连接会话 ${sessionId}`, 'ok')
          }
          const currentDeck = snapshot.deck
          const slideIndex = snapshot.slideIndex
          const elements = snapshot.selectedIds
            .map(id => findShape(currentDeck, id))
            .filter(shape => shape !== null)
            .map(selectionElement)
          if (!isRegion && elements.length === 0) throw apiError('staleRev', '选中的元素已不存在，请重新选择')
          const capture = isRegion ? await captureRegionScreenshot(currentDeck, slideIndex, snapshot.region) : null
          if (!active()) return
          const live = store.get()
          if (live.deck?.file !== currentDeck.file || live.deck?.rev !== currentDeck.rev || live.slideIndex !== slideIndex) {
            throw apiError('staleRev', '准备请求期间文稿或页面已变化，请重新框选')
          }
          requestId = `req_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 8)}`
          const payload = {
            requestId,
            deckFile: currentDeck.file,
            deckRev: currentDeck.rev,
            instruction: text,
            selectionMode: isRegion ? 'region' : (elements.length > 1 ? 'multi' : 'single'),
            slideIndex,
            selectedIds: elements.map(element => element.id),
            elements,
            locale: 'zh-CN',
            createdAt: Date.now(),
            ...(isRegion ? { region: snapshot.region, deckFingerprint: capture.deckFingerprint, requiresApproval: true, screenshot: { mime: capture.mime, width: capture.width, height: capture.height, region: capture.region, renderedBy: capture.renderedBy } } : {}),
          }
          const accepted = await callApi('context', payload)
          if (!active()) return
          posted = true
          if (isRegion) store.set({ regionCapture: capture, pendingRequestId: requestId, pendingSlideIndex: slideIndex, aiPhase: '等待 AI 生成区域修改方案…' })
          const message = [
            isRegion ? '【PPT 协同编辑】请修改所附整页 PPT 截图中红框标记的区域。' : '【PPT 协同编辑】我在 PPT 画布上选中了 ' + elements.length + ' 个元素：',
            ...(isRegion ? [
              `页码：${slideIndex + 1}；幻灯片尺寸：${currentDeck.slideWidth} × ${currentDeck.slideHeight} px。`,
              '框选坐标（左上原点，幻灯片原始 px，与界面缩放无关）：' + JSON.stringify(accepted.context?.region ?? snapshot.region),
              '截图尺寸与红框像素坐标：' + JSON.stringify(payload.screenshot),
              '截图中的红色边框仅是选区标记，不属于 PPT 内容。只修改区域内符合要求的对象，保留区域外内容。',
              (accepted.context?.selectedIds ?? []).length === 0 ? '此区域未命中可编辑元素；请说明能力限制，不要猜测对象 ID 或修改其他区域。' : '',
            ] : []),
            (accepted.context?.elements ?? elements).map(element => `- ${element.name}（${element.id}，${element.kind}）`).join('\n'),
            '',
            '我的修改要求：' + text,
            '',
            '请先调用 ppt_canvas_context（requestId=' + requestId + '）取回这些元素的完整属性（位置、尺寸、样式、层级、文本），',
            '再据此生成最小必要的 ops，调用 ppt_canvas_apply（requestId=' + requestId + '）' + (isRegion ? '提交待确认方案。' : '应用；'),
            isRegion ? '该工具只生成候选预览，用户在画布确认后才保存。请勿使用其他工具直接改写文件或绕过确认。' : '如果方案不确定，先用 dryRun: true 试算。修改会在画布上实时呈现给用户。',
          ].join('\n')
          const result = await promptTo(message, sessionId, capture ? [{ mediaType: capture.mime, data: capture.data, name: `ppt-region-page-${slideIndex + 1}.png` }] : [])
          if (!active()) return
          if (result === undefined || result.ok !== true) {
            throw apiError(result?.error?.code ?? 'prompt-failed', result?.error?.message ?? 'AI 没有接受指令')
          }
          delivered = true
          if (!isRegion) store.set({ drafts: [], instruction: '', sending: true })
          logOp(`已发送指令给 AI：${text}`, 'ai')
          toast('已发送给 AI', { detail: isRegion ? '已包含带框截图和区域坐标，等待生成待确认方案。' : 'AI 正在生成修改方案，完成后画布会自动刷新。' })
          if (isRegion) await waitForRegion(requestId, slideIndex)
          else await waitForAi(requestId, currentDeck.rev)
          } catch (error) {
            if (!active()) return
            if (posted && !delivered && isRegion) {
              try { await callApi('discard', { requestId }) } catch { /* no source write is possible without confirmation */ }
            }
            store.set({ sending: false, aiPhase: '', pendingRequestId: null, error: describeError(error) })
            toast('未能完成发送', { kind: 'error', detail: describeError(error) })
          } finally {
            if (active() && !delivered) store.set({ sending: false, aiPhase: '' })
          }
        },
      }), [annotationWorkflow, adoptDeck, adoptAiResult, finishRegionSaved, logOp, refreshHistory, store, toast, waitForAi, waitForRegion])

      React.useEffect(() => {
        actionsRef.current = actions
        activeActions = actions
        return () => { if (activeActions === actions) activeActions = null }
      }, [actions])

      React.useEffect(() => {
        if (!state.pendingImport) return
        const dropped = state.pendingImport
        store.set({ pendingImport: null })
        void actions.importDropped(dropped)
      }, [state.pendingImport, actions, store])

      // 会话 id 变化（含会话自愈自动改连）时持久化，重启后不再拿到失效的旧 id。
      React.useEffect(() => {
        if (state.sessionId !== '') savePrefs({ sessionId: state.sessionId })
      }, [state.sessionId])

      // 快捷键：Ctrl+Z / Ctrl+Shift+Z
      React.useEffect(() => {
        const onKey = (event) => {
          if (!store.get().open) return
          if (event.defaultPrevented || event.isComposing || event.keyCode === 229) return
          if (!event.target?.closest?.('.dsh-ppt-panel')) return
          const tag = event.target?.tagName
          if (tag === 'INPUT' || tag === 'TEXTAREA' || event.target?.isContentEditable) return
          if ((event.ctrlKey || event.metaKey) && event.key.toLowerCase() === 'z') {
            event.preventDefault()
            if (store.get().annotationBatch || store.get().saving) return
            if (event.shiftKey) actions.redo()
            else actions.undo()
          }
          if (event.key === 'Escape' && !event.defaultPrevented) {
            const current = store.get()
            if (current.narrowPages) store.set({ narrowPages: false })
            else if (current.reanchorAnnotationId) store.set({ reanchorAnnotationId: null })
            else if (current.editingAnnotationId) actions.finishAnnotation(current.editingAnnotationId)
            else if (current.askPath || current.diagnosticsOpen || current.sessionMenuOpen || current.moreOpen) store.set({ askPath: false, diagnosticsOpen: false, sessionMenuOpen: false, moreOpen: false })
            else if (current.selectedIds.length || current.activeAnnotationId || current.marquee || current.region) store.set({ selectedIds: [], activeAnnotationId: null, region: null, regionCapture: null, marquee: null })
            else actions.minimize()
            event.preventDefault()
          }
        }
        win.addEventListener('keydown', onKey)
        return () => win.removeEventListener('keydown', onKey)
      }, [actions, store])

      // 首次打开：恢复上次的文件（面板模式还要恢复「上次是打开状态」）。
      const booted = React.useRef(false)
      React.useEffect(() => {
        if (booted.current) return
        booted.current = true
        if (store.get().pendingImport || store.get().loading) return
        if (prefs.open !== true) return
        if (typeof prefs.lastDir === 'string' && prefs.lastDir !== '') actions.openPath(prefs.lastDir)
        else actions.openDemo()
      }, [actions])

      React.useEffect(() => { void refreshHistory() }, [refreshHistory])

      // 外部改动检测：分两种来源，处理方式不同。
      //
      //  1. **磁盘被外部程序改过**（PowerPoint 保存过）—— 必须重载，否则下一次写入
      //     会基于旧 buffer 覆盖掉别人的修改（宿主侧 apply 现在会以 staleFile 拒绝，
      //     但更早发现更好）。判据是 mtime，不是 rev：外部保存不会动宿主的 rev。
      //  2. **rev 变了**（另一处面板 / AI 工具调过了）—— 直接取内存视图刷新即可。
      React.useEffect(() => {
        let stopped = false
        const tick = async () => {
          if (stopped) return
          const snapshot = store.get()
          if (!snapshot.open || snapshot.deck === null || snapshot.sending) return
          try {
            const status = await callApi('status')
            if (stopped) return
            // 顺便收下 render 令牌（首个轮询通常就能拿到；画布首帧可能还没带上，
            // 那一帧会 403 然后退回内置重画，下一帧自动恢复精确渲染）。
            if (typeof status.renderToken === 'string' && status.renderToken !== '') {
              renderTokenValue = status.renderToken
            }

            if (status.changed === true) {
              // 就地编辑中不抢画面：只提示一次，等编辑结束再处理。
              if (snapshot.editingId !== null && snapshot.editingId !== undefined) {
                if (snapshot.externalChangeWarned !== true) {
                  store.set({ externalChangeWarned: true })
                  toast('文件已被其他程序修改', {
                    kind: 'warn',
                    detail: '完成当前编辑后会自动重载。注意：若同时还在 PowerPoint 里改，双方可能互相覆盖。',
                  })
                }
                return
              }
              const next = await callApi('deck', { force: true })
              if (!stopped) {
                adoptDeck(next)
                store.set({ externalChangeWarned: false })
                logOp('检测到外部改动（文件被其他程序保存过），已自动重载', 'ok')
              }
              return
            }

            if (status.rev !== snapshot.deck.rev) {
              const next = await callApi('deck', {})
              if (!stopped) {
                adoptDeck(next)
                logOp(`检测到外部改动，已刷新到 rev ${next.rev}`, 'ok')
              }
            }
          } catch (error) { /* 静默：轮询失败不该打扰用户 */ }
        }
        const dispose = options.interval === undefined
          ? (() => { const handle = setInterval(tick, 4000); return () => clearInterval(handle) })()
          : options.interval(tick, 4000)
        return () => { stopped = true; dispose() }
      }, [adoptDeck, logOp, store, toast])

      const dropProps = fileImport.useDropSurface({ store })

      const panelRef = React.useRef(null)
      React.useLayoutEffect(() => { if (state.open) panelRef.current?.focus?.({ preventScroll: true }) }, [state.open])
      if (!state.open && !props.keepMounted) {
        return h('div', { className: 'dsh-ppt-launcherwrap', ...dropProps },
          h(PptPromptCard, { store, state, onOpen: () => store.set({ open: true, pptPrompt: null }) }),
          h('button', {
            className: 'dsh-ppt-launcher',
            title: '打开 PPT 协同编辑画布',
            onClick: () => store.set({ open: true, pptPrompt: null }),
          }, 'PPT 画布'),
        )
      }

      const shellClass = 'dsh-ppt-panel dsh-ppt-workspace'
      const legacy = state.selectionTool === 'region'
      const candidate = state.annotationBatch && state.proposal?.status === 'ready'
      const displayDeck = candidate && state.previewMode !== 'before' ? state.proposal.deck ?? deck : deck
      const displaySlide = displayDeck?.slides[state.slideIndex] ?? null
      return h('div', { ref: panelRef, className: shellClass, tabIndex: -1, 'aria-label': 'PPT 创作工作台', ...dropProps },
        h(workspaceUi?.Header ?? Header, {
          store, state, deck, actions, titleBar,
          sessionIds: availableSessions,
          // Header 里点会话条目会写日志；logOp 定义在 Panel 内，必须显式传下去
          // （历史上就是漏传导致点击即 ReferenceError）。
          logOp,
        }),
        workspaceUi ? h(workspaceUi.Toolbar, { store, state, deck, actions }) : null,
        // 失败原因必须可见：state.error 以前只写不读，用户只能看到 6 秒 toast，
        // 之后就无法知道刚才为什么失败（项目硬性要求：不允许静默）。
        state.error !== null && state.error !== undefined && state.error !== ''
          ? h('div', { className: 'dsh-ppt-errorbar', role: 'alert' },
              h('span', { className: 'dsh-ppt-errorbar-text' }, state.error),
              state.manualRetry && state.manualRetry.file === deck?.file && state.manualRetry.message === state.error
                ? h('button', { className: 'dsh-ppt-mini', disabled: state.loading || state.saving || !!state.annotationBatch, onClick: () => actions.manual(state.manualRetry.ops, state.manualRetry.label) }, '重试保存')
                : state.importRetry ? h('button', { className: 'dsh-ppt-mini', disabled: state.loading || state.saving, onClick: () => actions.retryImport() }, '重试打开') : null,
              state.pendingRequestId ? h('button', { className: 'dsh-ppt-mini', disabled: state.sending, onClick: () => actions.resumeRegion() }, '重新查询') : null,
              h('button', {
                className: 'dsh-ppt-errorbar-x',
                title: '关闭',
                onClick: () => store.set({ error: null }),
              }, '×'),
            )
          : null,
        state.draftStorageError ? h('div', { className: 'dsh-ppt-errorbar', role: 'alert' }, state.draftStorageError) : null,
        candidate ? h('div', { className: 'dsh-ppt-inline-review' },
          h('div', { className: 'dsh-ppt-segment', role: 'group', 'aria-label': '候选方案对比' },
            ['before', 'after'].map(mode => h('button', { key: mode, className: state.previewMode === mode ? 'is-on' : '', 'aria-pressed': state.previewMode === mode, onClick: () => store.set({ previewMode: mode }) }, mode === 'before' ? '修改前' : '修改后'))),
          h('span', null, (() => {
            const involved = [...new Set(state.annotationBatch.annotations.map(note => note.slideId))]
            const index = involved.indexOf(displaySlide?.id)
            return index >= 0 ? `第 ${index + 1}/${involved.length} 个涉及页面` : `本批涉及 ${involved.length} 页`
          })()),
        ) : null,
        h('div', { className: `dsh-ppt-body dsh-ppt-workspace-body${state.narrowPages ? ' has-page-drawer' : ''}${state.showThumbs ? '' : ' hide-wide-pages'}` },
          (state.showThumbs || state.narrowPages) && deck !== null ? h(MemoThumbRail, { store, deck, state, actions }) : null,
          h('div', { className: 'dsh-ppt-center' },
            deck === null
              ? h('div', { className: 'dsh-ppt-welcome' },
                  h('b', null, '从一份演示文稿开始'),
                  h('p', null, '拖入 .pptx，在画布上直接调整，或标注多处要求交给 AI。'),
                  h('p', null, '修改方案会先在原画布预览，确认后统一保存。'),
                  h('div', { className: 'dsh-ppt-btnrow' },
                    prefs.lastDir ? h('button', { className: 'dsh-ppt-btn', disabled: state.loading, title: prefs.lastDir, onClick: () => actions.openPath(prefs.lastDir) }, '继续上次文稿') : null,
                    h('button', { className: 'dsh-ppt-btn is-primary', onClick: () => actions.openDemo() }, '打开内置演示文稿'),
                    h('button', {
                      className: 'dsh-ppt-btn',
                      onClick: () => { void actions.pickAndOpen() },
                    }, '打开本地 .pptx'),
                  ),
                )
              : h(legacy ? LegacyCanvasPane : CanvasPane, { store, state: candidate ? { ...state, renderMode: 'fitted' } : state, deck: displayDeck, slide: displaySlide, actions, readOnly: Boolean(state.annotationBatch),
                  renderRequest: candidate && state.previewMode !== 'before' ? { requestId: state.proposal.requestId, rev: deck.rev, fingerprint: state.annotationBatch.fingerprint } : null }),
            state.loading
              ? h('div', { className: 'dsh-ppt-loading', role: 'status', 'aria-live': 'polite' },
                  h('div', { className: 'dsh-ppt-progress-card' }, h('span', { className: 'dsh-ppt-spinner', 'aria-hidden': true }),
                    h('div', null, h('b', null, state.loadingFile || '演示文稿'), h('p', null, state.loadingLabel || '正在打开…'))))
              : null,
          ),
          !workspaceUi && state.showInspector && deck !== null
            ? h(Inspector, { store, deck, state, onManualEdit: (ops, label, options) => actions.manual(ops, label, options) })
            : null,
          workspaceUi && deck ? h(workspaceUi.SidePanel, { store, state, deck, actions }) : null,
        ),
        legacy ? h(InstructionBar, { store, state, actions, sessionReady, sessionDiagnostics }) : null,
        workspaceUi ? h(workspaceUi.StatusBar, { store, state, deck, actions }) : null,
        !workspaceUi && state.log.length > 0
          ? h('div', { className: 'dsh-ppt-log' }, state.log.slice(0, 6).map(entry => h('div', {
              key: entry.id,
              className: `dsh-ppt-logrow is-${entry.kind}`,
            }, entry.text)))
          : null,
        h(PathDialog, {
          store,
          state,
          // 传入明确的路径（点列表项）或留空（用输入框里的路径）。
          // 注意：输入框绑的是 `pickerPath`，不是 `pathDraft`（后者只有点列表项时才写）。
          // 以前这里读 pathDraft，导致手动输入路径后打开的是上一次的值，空值时还静默无反应。
          onConfirm: (explicitPath) => {
            const typed = typeof explicitPath === 'string' && explicitPath !== ''
              ? explicitPath
              : String(store.get().pickerPath ?? '').trim()
            if (typed === '') {
              store.set({ error: '请先输入或选择一个 .pptx 路径' })
              return
            }
            store.set({ askPath: false })
            void actions.importDropped({ files: [], paths: [{ path: typed, from: 'picker' }] })
          },
        }),
        h(DropOverlay, { state }),
        state.proposal && !state.annotationBatch ? h(RegionReview, { state, actions }) : null,
        workspaceUi ? h(workspaceUi.Diagnostics, { state, store }) : null,
        h(Toasts, { store, state }),
      )
    }

    /** 两个高亮集合是否等价（避免无意义的重渲染）。 */
    /**
     * 找出两份 Deck 之间**真正变化**的元素 id。
     *
     * 为什么在客户端算：AI 是通过宿主工具直接写文件的，客户端拿不到 apply 返回的
     * `changedIds`（那条数据只存在于工具调用里）。以前把 changedIds 存在 ref 里等
     * 别人填，结果永远为空 —— 于是「AI 已应用修改，改动元素已高亮」这句就成了谎话。
     * 自己 diff 还有个好处：外部程序改动、撤销重做也能正确高亮。
     *
     * @param {object|null} before
     * @param {object|null} after
     * @returns {string[]}
     */
    function diffShapeIds(before, after) {
      if (before === null || before === undefined || after === null || after === undefined) return []
      const index = (deck) => {
        const map = new Map()
        for (const slide of deck.slides ?? []) {
          for (const shape of slide.shapes ?? []) {
            map.set(shape.id, shape)
          }
        }
        return map
      }
      const oldShapes = index(before)
      const newShapes = index(after)
      const changed = []
      for (const [id, next] of newShapes) {
        const prev = oldShapes.get(id)
        if (prev === undefined) { changed.push(id); continue }
        if ((prev.text?.plain ?? '') !== (next.text?.plain ?? '')) { changed.push(id); continue }
        const pg = prev.geometry ?? {}
        const ng = next.geometry ?? {}
        if (pg.x !== ng.x || pg.y !== ng.y || pg.w !== ng.w || pg.h !== ng.h || pg.rotation !== ng.rotation) { changed.push(id); continue }
        if ((prev.style?.fill?.color ?? null) !== (next.style?.fill?.color ?? null)) { changed.push(id); continue }
        if ((prev.style?.line?.color ?? null) !== (next.style?.line?.color ?? null)) { changed.push(id); continue }
        const rowKey = (shape) => JSON.stringify(shape.table?.cells ?? null)
        if (rowKey(prev) !== rowKey(next)) { changed.push(id); continue }
        const zPrev = prev.z
        const zNext = next.z
        if (zPrev !== zNext) changed.push(id)
      }
      return changed
    }

    function highlightsEqual(a, b) {
      const keysA = Object.keys(a)
      const keysB = Object.keys(b)
      if (keysA.length !== keysB.length) return false
      for (const key of keysA) if (b[key] !== a[key]) return false
      return true
    }

    /** 注入样式表（幂等）。 */
    function installStyles() {
      if (options.styles === undefined || options.styles === '') return
      if (doc.querySelector(`style[data-plugin-css="${STYLE_TAG_ID}"]`) !== null) return
      const tag = doc.createElement('style')
      tag.dataset.plugin = 'dsh-ppt-canvas'
      tag.dataset.pluginCss = STYLE_TAG_ID
      tag.textContent = options.styles
      doc.head.appendChild(tag)
    }

    /**
     * 挂载。返回 { store, openPanel, component, dispose }。
     * @param {object} [mountOptions]
     */
    // store 在 install() 里创建，client.js 取用。
    let store = null

    function install(mountOptions = {}) {
      installStyles()
      const created = createStore(initialState())
      // client.js 拿这个 store 实例给 FloatingPanel，
      // 侧边栏按钮也用它开面板，两者状态必须是一份。
      store = created

      // 全局错误可见化：未捕获的异常进面板日志（以前是「无声消失」，用户只看到画板没了）。
      const pushGlobalError = (text) => {
        try {
          created.set(current => ({
            log: [{ id: `e${Date.now()}${Math.random().toString(36).slice(2, 5)}`, text, kind: 'warn', at: Date.now() }]
              .concat(current.log).slice(0, 60),
          }))
        } catch { /* store 不可用时只留 console */ }
        console.error?.('[dsh-ppt-canvas]', text)
      }
      const onWinError = (event) => {
        const detail = event?.error?.stack ?? event?.message ?? String(event)
        pushGlobalError(`页面异常：${String(detail).slice(0, 300)}`)
      }
      const onRejection = (event) => {
        const reason = event?.reason
        pushGlobalError(`未处理的 Promise 异常：${String(reason?.stack ?? reason).slice(0, 300)}`)
      }
      win.addEventListener('error', onWinError)
      win.addEventListener('unhandledrejection', onRejection)

      const openPanel = () => {
        created.set({ open: true })
        // 不再把 open 写进 prefs：初始状态固定为最小化（见 initialState 的说明），
        // 写进去只会变成没人读的死配置。
      }

      if (mountOptions.root !== undefined && mountOptions.root !== null) {
            const root = mountOptions.root
        const ReactDOM = mountOptions.ReactDOM
        const element = h(PanelErrorBoundary, null, h(Panel, { store: created }))
        if (ReactDOM !== undefined && ReactDOM !== null && typeof ReactDOM.createRoot === 'function') {
          const reactRoot = ReactDOM.createRoot(root)
          reactRoot.render(element)
          return { store: created, openPanel, dispose: () => reactRoot.unmount() }
        }
        root.appendChild(element)
        return { store: created, openPanel, dispose: () => { root.innerHTML = '' } }
      }

      return { store: created, openPanel, component: h(PanelErrorBoundary, null, h(Panel, { store: created })), dispose: () => {} }
    }

    return {
      React,
      Panel,
      FloatingPanel,
      /** 状态容器（client.js 在 install 后取用）。 */
      store,
      createStore,
      initialState,
      install,
      savePrefs,
      extractDroppedPath,
      looksLikePptx,
      callApi,
      describeError,
      /**
       * 测试与诊断入口：真实的宿主是 React / 迷你渲染层，这里只暴露「不建 DOM 也能
       * 观察界面」的少量能力，避免测试去猜内部结构。
       */
      __forTests: {
        /** 渲染单个形状（用来核对 style 值，例如行距与内边距）。 */
        renderShape,
        /** 媒体 URL 的候选列表（核对图片地址拼得对不对）。 */
        mediaUrlCandidates,
        /**
         * 就地编辑器的定位/字号计算（**所有值都乘了 zoom**）。
         * 这是"编辑器错位"一类回归的核心公式，单独暴露出来才能精确断言。
         */
        textEditStyle,
        /**
         * 订阅 AI 事件流的实现（由 client.js 注入）。
         * 暴露出来才能测「ready 解析前就卸载 → 不得再订阅」这条泄漏回归。
         */
        watchAi,
        CanvasPane,
        LegacyCanvasPane,
        AiPane,
        normalizeRegion,
        captureRegionScreenshot,
        /**
         * 面板动作（send / newSession / openPath …）。
         * 测试用：发送后在 rev 推进时是否释放 sending，只能靠真实调用 send() 验证。
         */
        get actions() { return activeActions },
        /** 展开元素直到宿主标签（例如 'button' / 'div'）。 */
        renderToTag(element, depth = 0) {
          if (element === null || element === undefined || depth > 16) return null
          if (typeof element === 'string') return element
          if (typeof element !== 'object' || element.$$typeof !== 'element') return null
          if (typeof element.type === 'function') {
            let rendered = null
            try { rendered = element.type(element.props) } catch (error) { return null }
            return this.renderToTag(rendered, depth + 1)
          }
          return element.type
        },
        openPanel() { if (store !== null) store.set({ open: true }) },
        closePanel() { if (store !== null) store.set({ open: false }) },
        getStore() { return store },
      },
    }
  }

  /** File intake shared by the expanded workbench and its collapsed launcher. */
  function createPptImport({ React, win = globalThis.window, doc = win?.document ?? globalThis.document } = {}) {
    const MAX_FILE_BYTES = 80 * 1024 * 1024
    const error = (code, message) => Object.assign(new Error(message), { code })
    const windowsPath = value => /^[a-z]:[\\/]/i.test(value) || /^\\\\[^\\/]+[\\/][^\\/]+/.test(value)
    function absolutePath(value) {
      if (typeof value !== 'string' || !value || /[\0\r\n]/.test(value) || /^[a-z]:[\\/]fakepath[\\/]/i.test(value)) return null
      return windowsPath(value) || value.startsWith('/') ? value : null
    }
    const nameOf = path => (windowsPath(path) ? path.split(/[\\/]/) : path.split('/')).at(-1) || '演示文稿.pptx'
    function resolveFilePath(file) {
      if (!file) return null
      try {
        const bridge = win?.__DSH_HOST_PATHS__
        if (typeof bridge?.pathFor === 'function') {
          const path = absolutePath(bridge.pathFor(file))
          if (path) return path
        }
      } catch { /* Web-created File objects can have no backing native path. */ }
      try { return absolutePath(file.path) } catch { return null }
    }
    function parsePath(value) {
      if (typeof value !== 'string') return null
      const text = value.trim()
      if (!text || text.startsWith('#')) return null
      if (/^file:\/\//i.test(text)) {
        try {
          const url = new URL(text)
          if (url.protocol !== 'file:' || url.search || url.hash) return null
          let path = decodeURIComponent(url.pathname)
          if (url.hostname && url.hostname.toLowerCase() !== 'localhost') {
            if (!path.startsWith('/') || !path.slice(1).includes('/')) return null
            path = `\\\\${url.hostname}${path.replace(/\//g, '\\')}`
          } else if (/^\/[a-z]:[\\/]/i.test(path)) path = path.slice(1)
          return absolutePath(path)
        } catch { return null }
      }
      if (/^[a-z][a-z\d+.-]*:/i.test(text) && !/^[a-z]:[\\/]/i.test(text)) return null
      return absolutePath(text)
    }
    function transferPaths(transfer) {
      const paths = [], seen = new Set()
      for (const from of ['text/uri-list', 'text/plain', 'application/x-moz-file']) {
        let raw = ''
        try { raw = transfer?.getData?.(from) ?? '' } catch { /* protected drag mode */ }
        for (const line of String(raw).split(/\r?\n/)) {
          const path = parsePath(line)
          const key = path && (windowsPath(path) ? path.replace(/\\/g, '/').toLowerCase() : path)
          if (!path || seen.has(key)) continue
          seen.add(key); paths.push({ path, name: nameOf(path), from })
        }
      }
      return paths
    }
    function extractDroppedPath(event) {
      const transfer = event?.dataTransfer
      if (!transfer) return null
      let file
      try { file = transfer.files?.[0] ?? transfer.files?.item?.(0) } catch { /* protected mode */ }
      if (file) {
        const path = resolveFilePath(file)
        // File.name is presentation metadata, never a route to a local file.
        if (path) return { path, name: file.name || nameOf(path), from: 'file' }
        return null
      }
      return transferPaths(transfer)[0] ?? null
    }
    function snapshotDrop(event) {
      const transfer = event?.dataTransfer, files = [], paths = []
      if (!transfer) return { files, paths }
      try {
        for (let i = 0; i < (transfer.files?.length ?? 0); i++) {
          const file = transfer.files[i] ?? transfer.files.item?.(i)
          if (file) files.push(file)
        }
      } catch { /* Fall back to getAsFile while the drop event still owns access. */ }
      try {
        for (let i = 0; i < (transfer.items?.length ?? 0); i++) {
          const item = transfer.items[i] ?? transfer.items.item?.(i)
          if (item?.kind !== 'file') continue
          let entry
          try { entry = item.webkitGetAsEntry?.() ?? item.getAsEntry?.() } catch { /* optional metadata */ }
          if (entry?.isDirectory) paths.push({ path: null, name: entry.name ?? '文件夹', from: 'directory' })
        }
        if (!files.length) {
          for (let i = 0; i < (transfer.items?.length ?? 0); i++) {
            const item = transfer.items[i] ?? transfer.items.item?.(i)
            if (item?.kind !== 'file') continue
            let file
            try { file = item.getAsFile?.() } catch { /* unreadable native drag */ }
            if (file) files.push(file)
            else if (!paths.some(path => path.from === 'directory')) paths.push({ path: null, name: '', from: 'unreadable' })
          }
        }
      } catch { /* FileList and string paths remain usable. */ }
      // Never mix a path string with real File objects: the text can describe a
      // different object, and desktop drags commonly expose the same file twice.
      if (!files.length && !paths.length) paths.push(...transferPaths(transfer))
      return { files, paths }
    }
    function validateName(name) {
      if (/\.ppt$/i.test(name)) throw error('oldPpt', '这是旧版 .ppt 文件，请先在 PowerPoint 或 LibreOffice 中另存为 .pptx，再拖入。')
      if (!/\.pptx$/i.test(name)) throw error('unsupportedFile', '只支持 .pptx 演示文稿，请拖入一个 .pptx 文件。')
    }
    function validateFile(file) {
      if (!file || typeof file.name !== 'string') throw error('unreadableFile', '无法读取拖入的文件，请重新拖入，或使用“打开”。')
      validateName(file.name)
      if (!Number.isFinite(file.size) || file.size <= 0) throw error('emptyFile', '该文件为空或无法读取，请检查文件后重试。')
      if (file.size > MAX_FILE_BYTES) throw error('fileTooLarge', '演示文稿超过 80 MiB，无法导入。请减小文件后重试。')
    }
    function validateDrop(snapshot) {
      const files = snapshot?.files ?? [], paths = snapshot?.paths ?? []
      if (paths.some(path => path.from === 'directory')) throw error('directoryNotSupported', '请拖入一个 .pptx 文件，不能拖入文件夹。')
      if (paths.some(path => path.from === 'unreadable')) throw error('unreadableFile', '无法读取拖入的文件，请重新拖入，或使用“打开”。')
      if (files.length > 1 || (!files.length && paths.length > 1)) throw error('multipleFiles', '一次只能打开一份演示文稿，请只拖入一个 .pptx 文件。')
      if (files.length === 1) {
        const file = files[0]
        validateFile(file)
        const path = resolveFilePath(file)
        if (path) { validateName(nameOf(path)); return { kind: 'path', path, name: file.name } }
        return { kind: 'bytes', file, name: file.name }
      }
      if (paths.length === 1) {
        const path = absolutePath(paths[0].path)
        if (!path) throw error('invalidPath', '拖入的内容没有可用文件路径，请重新拖入文件，或使用“打开”。')
        validateName(nameOf(path))
        return { kind: 'path', path, name: paths[0].name || nameOf(path) }
      }
      throw error('noFile', '没有找到可打开的文件，请拖入一个 .pptx 演示文稿。')
    }
    function checkedContent(content, expectedSize) {
      if (typeof content !== 'string' || !content || content.length % 4 || !/^[A-Za-z\d+/]*={0,2}$/.test(content)) throw error('readFailed', '读取文件失败：文件内容不完整，请重试。')
      const padding = content.endsWith('==') ? 2 : content.endsWith('=') ? 1 : 0
      const alphabet = 'ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz0123456789+/'
      if ((padding === 2 && (alphabet.indexOf(content.at(-3)) & 15)) || (padding === 1 && (alphabet.indexOf(content.at(-2)) & 3))) throw error('readFailed', '读取文件失败：文件编码无效，请重试。')
      if (content.length / 4 * 3 - padding !== expectedSize) throw error('readFailed', '读取文件失败：内容长度与文件大小不一致，请重试。')
      return content
    }
    async function readFile(file) {
      validateFile(file)
      const Reader = win?.FileReader ?? globalThis.FileReader
      if (typeof Reader === 'function') {
        return new Promise((resolve, reject) => {
          let reader, settled = false
          const finish = (value, failure) => {
            if (settled) return
            settled = true
            if (reader) reader.onload = reader.onerror = reader.onabort = null
            if (failure) reject(failure); else resolve(value)
          }
          try {
            reader = new Reader()
            reader.onerror = () => finish(null, error('readFailed', '读取文件失败，请确认文件仍可访问后重试。'))
            reader.onabort = () => finish(null, error('readAborted', '文件读取已取消，原文稿未改变。'))
            reader.onload = () => {
              try {
                const result = String(reader.result ?? '')
                const comma = result.indexOf(',')
                if (comma < 0 || !/^data:[^,]*;base64,/i.test(result)) throw error('readFailed', '读取文件失败：无法识别文件内容。')
                finish({ name: file.name, content: checkedContent(result.slice(comma + 1), file.size) })
              } catch (failure) { finish(null, failure) }
            }
            reader.readAsDataURL(file)
          } catch { finish(null, error('readFailed', '读取文件失败，请重试。')) }
        })
      }
      if (typeof file.arrayBuffer !== 'function') throw error('readFailed', '当前环境无法读取文件，请使用“打开”重试。')
      try {
        const bytes = new Uint8Array(await file.arrayBuffer())
        if (bytes.byteLength !== file.size) throw error('readFailed', '读取文件失败：内容长度与文件大小不一致，请重试。')
        const encode = win?.btoa?.bind(win) ?? globalThis.btoa
        if (typeof encode !== 'function') throw error('readFailed', '当前环境无法编码文件内容。')
        const chunks = []
        // Every non-final chunk is a multiple of three. Encoding each bounded
        // chunk separately is canonical and never spreads a whole large file.
        for (let offset = 0; offset < bytes.length; offset += 24576) {
          let binary = ''
          const end = Math.min(bytes.length, offset + 24576)
          for (let at = offset; at < end; at++) binary += String.fromCharCode(bytes[at])
          chunks.push(encode(binary))
        }
        return { name: file.name, content: checkedContent(chunks.join(''), file.size) }
      } catch (failure) { throw failure?.code ? failure : error('readFailed', '读取文件失败，请确认文件仍可访问后重试。') }
    }
    function pickFile() {
      return new Promise((resolve, reject) => {
        let input, timer = null, settled = false
        const setTimer = win?.setTimeout?.bind(win) ?? setTimeout
        const clearTimer = win?.clearTimeout?.bind(win) ?? clearTimeout
        const cleanup = () => {
          if (timer !== null) clearTimer(timer)
          win?.removeEventListener?.('focus', focus)
          input?.removeEventListener?.('change', change); input?.removeEventListener?.('cancel', cancel)
          input?.remove?.()
        }
        const finish = (value, failure) => { if (settled) return; settled = true; cleanup(); if (failure) reject(failure); else resolve(value) }
        const selected = () => input?.files?.[0] ?? input?.files?.item?.(0) ?? null
        const change = () => { const file = selected(); finish(file ? { file, name: file.name } : null) }
        const cancel = () => finish(null)
        const focus = () => {
          if (timer !== null) clearTimer(timer)
          // No file decoding is inside this fallback timer: a change event
          // returns its real File immediately, even when later reading is slow.
          timer = setTimer(() => { const file = selected(); finish(file ? { file, name: file.name } : null) }, 800)
        }
        try {
          input = doc.createElement('input'); input.type = 'file'
          input.accept = '.pptx,application/vnd.openxmlformats-officedocument.presentationml.presentation'
          input.multiple = false; input.style.display = 'none'
          input.addEventListener('change', change); input.addEventListener('cancel', cancel)
          win?.addEventListener?.('focus', focus)
          doc.body.appendChild(input); input.click()
        } catch { finish(null, error('pickerUnavailable', '无法打开文件选择器，请直接把 .pptx 拖入画布。')) }
      })
    }
    function busyReason(state) {
      if (state.annotationBatch || state.pendingRequestId || state.sending || state.proposal) return '请先完成或停止当前 AI 修改请求，再导入另一份文稿。'
      if (state.saving) return '正在保存当前文稿，请保存完成后再导入。'
      if (state.loading || state.pendingImport || state.importing || state.importBusy) return '正在打开演示文稿，请完成后再导入。'
      return null
    }
    function accepts(event) {
      const transfer = event?.dataTransfer
      if (!transfer) return false
      try {
        if ((transfer.files?.length ?? 0) > 0 || Array.from(transfer.types ?? []).includes('Files')) return true
        for (let i = 0; i < (transfer.items?.length ?? 0); i++) if (transfer.items[i]?.kind === 'file') return true
      } catch { /* A known absolute path is still accepted below. */ }
      return transferPaths(transfer).length > 0
    }
    function useDropSurface({ store }) {
      const reset = () => { if (store.get().dragDepth || store.get().dropHint) store.set({ dragDepth: 0, dropHint: null }) }
      React?.useEffect?.(() => {
        win?.addEventListener?.('dragend', reset); win?.addEventListener?.('blur', reset)
        return () => { win?.removeEventListener?.('dragend', reset); win?.removeEventListener?.('blur', reset); reset() }
      }, [store])
      return {
        onDragEnter(event) {
          if (!accepts(event)) return
          event.preventDefault(); event.stopPropagation()
          store.set({ dragDepth: (store.get().dragDepth ?? 0) + 1, dropHint: busyReason(store.get()) })
        },
        onDragOver(event) {
          if (!accepts(event)) return
          event.preventDefault(); event.stopPropagation()
          try { event.dataTransfer.dropEffect = busyReason(store.get()) ? 'none' : 'copy' } catch { /* read-only carrier */ }
        },
        onDragLeave(event) {
          if (!store.get().dragDepth) return
          event.preventDefault(); event.stopPropagation()
          const depth = Math.max(0, store.get().dragDepth - 1)
          store.set({ dragDepth: depth, ...(depth === 0 ? { dropHint: null } : {}) })
        },
        onDrop(event) {
          if (!accepts(event)) return
          event.preventDefault(); event.stopPropagation()
          const snapshot = snapshotDrop(event)
          try {
            validateDrop(snapshot)
            const busy = busyReason(store.get())
            if (busy) throw error('importBusy', busy)
            store.set({ open: true, pendingImport: snapshot, dragDepth: 0, dropHint: null, pptPrompt: null, askPath: false, error: null })
          } catch (failure) { store.set({ open: true, error: failure.message, dragDepth: 0, dropHint: null }) }
        },
      }
    }
    return { resolveFilePath, extractDroppedPath, snapshotDrop, validateDrop, readFile, pickFile, useDropSurface, busyReason, MAX_FILE_BYTES }
  }


  /* Local annotation drafts are independent of PowerPoint comments. IDs, rather
   * than display numbers, bind each requirement to its server-authorized scope. */
  function createAnnotationWorkflow(deps) {
    const { store, win, doc, callApi, renderUrl, timeout, promptTo, connectNewSession,
      sessionIdRef, ensureInWorkspace, savePrefs, describeError, adoptDeck, refreshHistory } = deps
    const prefix = 'dsh_ppt_annotations_v2:'
    let epoch = 0
    let focusSequence = 0
    const clone = value => JSON.parse(JSON.stringify(value))
    const key = file => prefix + (/^[a-z]:[\\/]|^\\\\/i.test(file) ? file.replace(/\\/g, '/').toLowerCase() : file)
    const shapeOf = (deck, note) => deck?.slides.find(slide => slide.id === note.slideId)?.shapes.find(shape => shape.id === note.target.elementId)
    function signature(deck, note) {
      const slide = deck?.slides.find(item => item.id === note.slideId)
      if (!slide) return null
      if (note.target.kind === 'region') return JSON.stringify(slide.shapes)
      const shape = shapeOf(deck, note)
      if (!shape) return null
      const { geometry, ...content } = shape
      return JSON.stringify(content)
    }
    function reconcile(deck, notes) {
      return notes.map(note => {
        const current = signature(deck, note)
        return { ...note, status: current === null ? 'unanchored' : note.anchorSignature && note.anchorSignature !== current ? 'review' : (note.status === 'unanchored' ? 'review' : note.status ?? 'draft'), anchorSignature: note.anchorSignature ?? current }
      })
    }
    function persist() {
      const state = store.get()
      if (!state.deck) return
      try {
        win.localStorage.setItem(key(state.deck.file), JSON.stringify({ version: 2,
          fingerprint: state.deck.deckFingerprint, annotations: state.annotations.filter(note => note.instruction.trim()),
          nextNumber: state.nextAnnotationNumber, archives: state.annotationArchives,
          batch: state.annotationBatch, pendingRequestId: state.annotationBatch ? state.pendingRequestId : null,
        }))
        if (state.draftStorageError) store.set({ draftStorageError: null })
      } catch {
        if (!state.draftStorageError) store.set({ draftStorageError: '批注草稿暂时无法写入本机存储，可从“更多操作”导出批注记录。' })
      }
    }
    function restore(deck) {
      try {
        const saved = JSON.parse(win.localStorage.getItem(key(deck.file)) ?? 'null')
        if (saved?.version === 2 && Array.isArray(saved.annotations)) return {
          annotations: reconcile(deck, saved.annotations), nextAnnotationNumber: Math.max(saved.nextNumber ?? 1, ...saved.annotations.map(n => n.number + 1)),
          annotationArchives: saved.archives ?? [], annotationBatch: saved.batch ?? null,
          pendingRequestId: saved.pendingRequestId ?? null,
        }
      } catch { /* A damaged draft never blocks opening a presentation. */ }
      return { annotations: [], nextAnnotationNumber: 1, annotationArchives: [], annotationBatch: null, pendingRequestId: null }
    }
    const editable = () => !store.get().annotationBatch && !store.get().sending
    function update(id, patch) {
      if (!editable()) return
      store.set(s => ({ annotations: s.annotations.map(n => n.annotationId === id ? { ...n, ...patch } : n) }))
    }
    function finish(id) {
      if (!editable()) return
      store.set(s => ({ annotations: s.annotations.filter(n => n.annotationId !== id || n.instruction.trim()), editingAnnotationId: null, annotationEditorSelection: null }))
      persist()
    }
    function annotationBounds(deck, note) {
      if (note.target.kind === 'region') return note.target.rect
      const shape = shapeOf(deck, note)
      if (!shape) throw new Error(`批注 ${note.number} 的对象已失效，请重新定位`)
      const g = shape.geometry
      const radians = (g.rotation ?? 0) * Math.PI / 180
      const w = Math.abs(g.w * Math.cos(radians)) + Math.abs(g.h * Math.sin(radians))
      const h = Math.abs(g.w * Math.sin(radians)) + Math.abs(g.h * Math.cos(radians))
      const left = Math.max(0, g.x + g.w / 2 - w / 2), top = Math.max(0, g.y + g.h / 2 - h / 2)
      return { x: left, y: top, w: Math.max(1, Math.min(deck.slideWidth, g.x + g.w / 2 + w / 2) - left), h: Math.max(1, Math.min(deck.slideHeight, g.y + g.h / 2 + h / 2) - top) }
    }
    async function capturePage(deck, slideId, notes, fingerprint, index) {
      const page = deck.slides.findIndex(s => s.id === slideId) + 1
      const width = Math.max(320, Math.round(deck.slideWidth * Math.min(2, 1600 / Math.max(deck.slideWidth, deck.slideHeight))))
      const controller = new win.AbortController()
      const cancel = timeout(() => controller.abort(), 65000)
      let url
      try {
        const response = await win.fetch(renderUrl({ page, width, rev: deck.rev, file: deck.file, fingerprint }), { signal: controller.signal, cache: 'no-store' })
        if (!response.ok || !(response.headers.get('content-type') ?? '').startsWith('image/png')) throw new Error(`第 ${page} 页截图失败，请检查渲染组件后重试`)
        url = win.URL.createObjectURL(await response.blob())
        const image = new win.Image()
        await new Promise((resolve, reject) => {
          image.onload = resolve; image.onerror = () => reject(new Error('截图无法读取'))
          controller.signal.addEventListener('abort', () => reject(new Error('截图超时，请重试')), { once: true }); image.src = url
        })
        const canvas = doc.createElement('canvas'); canvas.width = image.naturalWidth; canvas.height = image.naturalHeight
        const ctx = canvas.getContext('2d')
        if (!ctx) throw new Error('当前环境无法标记截图')
        ctx.drawImage(image, 0, 0)
        const sx = canvas.width / deck.slideWidth, sy = canvas.height / deck.slideHeight
        const markers = [], labels = []
        for (const note of notes) {
          const bounds = annotationBounds(deck, note)
          const rect = { x: bounds.x * sx, y: bounds.y * sy, w: bounds.w * sx, h: bounds.h * sy }
          markers.push({ annotationId: note.annotationId, number: note.number, rect })
          ctx.lineWidth = 2; ctx.strokeStyle = '#2563eb'; ctx.fillStyle = 'rgba(37,99,235,.045)'
          ctx.fillRect(rect.x, rect.y, rect.w, rect.h)
          ctx.strokeRect(rect.x + 1, rect.y + 1, Math.max(0, rect.w - 2), Math.max(0, rect.h - 2))
          let x = Math.min(canvas.width - 26, Math.max(0, rect.x)), y = Math.max(0, rect.y - 26)
          while (labels.some(p => Math.abs(p.x - x) < 28 && Math.abs(p.y - y) < 28)) { x += 28; if (x > canvas.width - 26) { x = Math.max(0, rect.x); y = Math.min(canvas.height - 26, y + 28) } }
          labels.push({ x, y }); ctx.fillStyle = '#2563eb'; ctx.fillRect(x, y, 24, 24)
          ctx.fillStyle = '#fff'; ctx.font = 'bold 14px sans-serif'; ctx.textAlign = 'center'; ctx.textBaseline = 'middle'; ctx.fillText(String(note.number), x + 12, y + 12)
        }
        const data = canvas.toDataURL('image/png').split(',')[1]
        const bytes = data.length / 4 * 3 - (data.endsWith('==') ? 2 : data.endsWith('=') ? 1 : 0)
        if (bytes > 10 * 1024 * 1024) throw new Error('单页截图超过 10 MiB，请降低文稿图片大小后重试')
        return { metadata: { screenshotId: `page_${slideId}`, slideId, imageIndex: index, width: canvas.width, height: canvas.height, mime: 'image/png', renderedBy: 'libreoffice', markers }, image: { mediaType: 'image/png', data, name: `ppt-annotations-page-${page}.png` }, bytes }
      } finally { cancel(); if (url) win.URL.revokeObjectURL(url) }
    }
    async function saved(result) {
      const state = store.get(), batch = state.annotationBatch
      const deck = result.deck ?? await callApi('deck')
      const included = new Set(batch?.annotations.map(n => n.annotationId) ?? [])
      const remaining = state.annotations.filter(n => !included.has(n.annotationId))
      const archive = batch ? { id: batch.id, at: Date.now(), annotations: batch.annotations, results: result.annotationResults ?? [], summary: result.summary } : null
      store.set({ annotationBatch: null, proposal: null, pendingRequestId: null, sending: false, aiPhase: '', previewMode: 'after' })
      adoptDeck(deck)
      store.set({ annotations: reconcile(deck, remaining), annotationArchives: archive ? [...state.annotationArchives, archive].slice(-30) : state.annotationArchives,
        nextAnnotationNumber: remaining.length ? state.nextAnnotationNumber : 1,
        activeAnnotationId: null, editingAnnotationId: null, error: result.warnings?.some(w => w.code === 'historyUnavailable') ? '修改已保存，但撤销记录不可用，请另存备份。' : null })
      await refreshHistory(); persist()
    }
    async function poll(requestId, token) {
      const deadline = Date.now() + 120000
      while (epoch === token && store.get().pendingRequestId === requestId && Date.now() < deadline) {
        try {
          const result = await callApi(`proposal?requestId=${encodeURIComponent(requestId)}`)
          if (epoch !== token || store.get().pendingRequestId !== requestId) return
          if (result.status === 'applied') { await saved(result); return }
          if (['ready', 'blocked', 'stale'].includes(result.status)) {
            store.set({ proposal: result, sending: false, aiPhase: '', previewMode: 'after', previewReady: result.status !== 'ready' ? null : false, rightTab: 'annotations', rightOpen: true }); persist(); return
          }
          if (result.status === 'discarded') { store.set({ annotationBatch: null, pendingRequestId: null, proposal: null, sending: false, aiPhase: '' }); persist(); return }
        } catch (error) {
          if (!['network', 'badResponse', 'notFound'].includes(error.code)) { store.set({ sending: false, aiPhase: '', error: describeError(error) }); return }
        }
        await new Promise(resolve => timeout(resolve, 700))
      }
      if (epoch === token) { store.set({ sending: false, aiPhase: '', error: '尚未收到方案，草稿已保留。可继续等待或停止本批请求。' }); persist() }
    }
    const actions = {
      createAnnotation({ slideId, target }) {
        if (!editable()) return
        const current = store.get()
        if (current.reanchorAnnotationId) {
          const id = current.reanchorAnnotationId
          const note = current.annotations.find(n => n.annotationId === id)
          const next = { ...note, slideId, target, status: 'draft' }
          update(id, { slideId, target, status: 'draft', anchorSignature: signature(current.deck, next) })
          store.set({ reanchorAnnotationId: null }); actions.editAnnotation(id); return id
        }
        const existing = target.kind === 'element' ? current.annotations.find(n => n.slideId === slideId && n.target.kind === 'element' && n.target.elementId === target.elementId) : null
        if (existing) { actions.focusAnnotation(existing.annotationId); return existing.annotationId }
        const id = `ann_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`
        const note = { annotationId: id, number: current.nextAnnotationNumber, slideId, target, instruction: '', status: 'draft', included: true }
        note.anchorSignature = signature(current.deck, note)
        store.set({ annotations: current.annotations.concat(note), nextAnnotationNumber: current.nextAnnotationNumber + 1, activeAnnotationId: id, editingAnnotationId: id, rightTab: 'annotations', rightOpen: true })
        store.set({ annotationFocusRequest: { seq: ++focusSequence, id, edit: true }, annotationEditorSelection: null })
        return id
      },
      updateAnnotation: update, finishAnnotation: finish,
      removeAnnotation(id) {
        if (!editable()) return
        const state = store.get(), removed = state.annotations.find(n => n.annotationId === id)
        store.set({ annotations: state.annotations.filter(n => n.annotationId !== id), deletedAnnotation: removed, editingAnnotationId: null, activeAnnotationId: null }); persist()
      },
      undoAnnotationDelete() {
        if (!editable()) return
        const state = store.get()
        if (state.deletedAnnotation) store.set({ annotations: state.annotations.concat(state.deletedAnnotation).sort((a, b) => a.number - b.number), deletedAnnotation: null })
      },
      focusAnnotation(id, options = {}) {
        const edit = options.edit !== false && editable()
        if (store.get().editingAnnotationId && (store.get().editingAnnotationId !== id || !edit)) finish(store.get().editingAnnotationId)
        const state = store.get(), note = state.annotations.find(n => n.annotationId === id)
        if (!note) return
        const index = state.deck.slides.findIndex(s => s.id === note.slideId)
        store.set({ ...(index >= 0 ? { slideIndex: index } : {}), activeAnnotationId: id, editingAnnotationId: edit ? id : null,
          annotationFocusRequest: { seq: ++focusSequence, id, edit }, rightTab: 'annotations', rightOpen: true })
      },
      editAnnotation(id) { actions.focusAnnotation(id, { edit: true }) },
      reviewAnnotation(id) {
        const state = store.get(), note = state.annotations.find(n => n.annotationId === id)
        if (note && signature(state.deck, note) !== null) update(id, { status: 'draft', anchorSignature: signature(state.deck, note) })
      },
      reanchorAnnotation(id) { if (editable()) store.set({ reanchorAnnotationId: id, selectionTool: 'annotate', editingAnnotationId: null }) },
      async sendAnnotations() {
        if (!editable() || !promptTo) return
        finish(store.get().editingAnnotationId)
        const snapshot = store.get(), deck = snapshot.deck
        const notes = snapshot.annotations.filter(n => n.instruction.trim() && n.included !== false)
        if (!deck || !notes.length) return
        const invalid = notes.filter(n => n.status !== 'draft' || signature(deck, n) === null)
        if (invalid.length) { store.set({ error: `请先复核或重新定位批注 ${invalid.map(n => n.number).join('、')}`, activeAnnotationId: invalid[0].annotationId }); return }
        const pages = [...new Set(notes.map(n => n.slideId))]
        if (pages.length > 4) { store.set({ error: `本批涉及 ${pages.length} 页，一次最多 4 页。请在批注列表勾选本批范围，全部草稿已保留。`, rightTab: 'annotations', rightOpen: true }); return }
        const token = ++epoch
        const id = `batch_${Date.now().toString(36)}_${Math.random().toString(36).slice(2, 10)}`
        const batch = { id, file: deck.file, rev: deck.rev, fingerprint: deck.deckFingerprint, annotations: clone(notes), createdAt: Date.now() }
        store.set({ annotationBatch: batch, sending: true, editingAnnotationId: null, error: null, aiPhase: '准备带编号截图…' }); persist()
        let requestId, posted = false, delivered = false
        try {
          let sessionId = sessionIdRef.current
          if (!sessionId) {
            const result = await connectNewSession()
            if (!result.ok) throw new Error(result.message ?? '没有可用会话')
            sessionId = result.sessionId; store.set({ sessionId }); savePrefs({ sessionId }); await ensureInWorkspace(sessionId)
          }
          const status = await callApi('status')
          if (status.changed || status.file !== deck.file || status.rev !== deck.rev || (deck.deckFingerprint && deck.deckFingerprint !== status.deckFingerprint)) throw new Error('文稿在准备期间已变化，请重载并复核批注')
          deps.setRenderToken?.(status.renderToken)
          const captures = []
          for (const slideId of pages) {
            if (epoch !== token) return
            store.set({ aiPhase: `准备第 ${deck.slides.findIndex(s => s.id === slideId) + 1} 页截图…` })
            captures.push(await capturePage(deck, slideId, notes.filter(n => n.slideId === slideId), status.deckFingerprint, captures.length + 1))
          }
          if (captures.reduce((sum, c) => sum + c.bytes, 0) > 20 * 1024 * 1024) throw new Error('本批截图超过 20 MiB，请减少本批页面，全部草稿已保留')
          if (epoch !== token) return
          requestId = `req_${id}`
          const payload = { requestId, selectionMode: 'annotations', requiresApproval: true, deckFile: deck.file, deckRev: deck.rev, deckFingerprint: status.deckFingerprint,
            annotations: notes.map(n => ({ annotationId: n.annotationId, number: n.number, slideId: n.slideId, instruction: n.instruction.trim(), target: n.target, screenshotId: `page_${n.slideId}` })), screenshots: captures.map(c => c.metadata) }
          const accepted = await callApi('context', payload); posted = true
          if (epoch !== token) { await callApi('discard', { requestId }); return }
          store.set({ pendingRequestId: requestId, aiPhase: '等待 AI 生成整批方案…', annotationBatch: { ...batch, fingerprint: status.deckFingerprint, requestId } }); persist()
          const message = ['【PPT 协同编辑】请一次处理以下独立批注。截图编号仅为定位标记，不属于幻灯片内容。',
            `文稿：${deck.file}；尺寸：${deck.slideWidth} × ${deck.slideHeight} px。坐标为原始幻灯片像素，与缩放和DPR无关。`,
            ...payload.annotations.map(n => `批注 ${n.number}（annotationId=${n.annotationId}，第 ${deck.slides.findIndex(s => s.id === n.slideId) + 1} 页）：${n.instruction}\n目标：${JSON.stringify(n.target)}；截图：${n.screenshotId}`),
            `先调用 ppt_canvas_context(requestId=${requestId}) 获取每条授权范围；逐条生成 ops，每个 op 必须携带对应 annotationId。`,
            '每条批注必须在 patch.annotationResults 中返回 {annotationId,status:"changed"|"unchanged"|"unsupported",reason?}。矛盾或能力不足请明确指出，不能静默覆盖。',
            '调用 ppt_canvas_apply 提交整批待确认方案；用户在原画布确认后才保存，不可用其他工具直接改写文件。',
            '截图映射：' + JSON.stringify(payload.screenshots),
            '已授权对象：' + JSON.stringify(accepted.context?.annotations ?? []),
          ].join('\n\n')
          const result = await promptTo(message, sessionId, captures.map(c => c.image))
          if (epoch !== token) return
          if (result?.ok !== true) throw new Error(result?.error?.message ?? '会话没有接受本批要求')
          delivered = true; await poll(requestId, token)
        } catch (error) {
          if (epoch !== token) return
          if (posted && !delivered) {
            try { await callApi('discard', { requestId }) } catch { store.set({ sending: false, aiPhase: '', error: `${describeError(error)}。取消尚未确认，请重试停止请求。` }); return }
          }
          store.set({ annotationBatch: null, pendingRequestId: null, sending: false, aiPhase: '', error: describeError(error) }); persist()
        }
      },
      async resumeAnnotations() {
        const s = store.get(); if (!s.pendingRequestId || s.sending) return
        store.set({ sending: true, error: null, aiPhase: '查询本批方案…' }); await poll(s.pendingRequestId, ++epoch)
      },
      async discardAnnotations() {
        const s = store.get(); ++epoch
        const requestId = s.proposal?.requestId ?? s.pendingRequestId
        if (!requestId) { store.set({ annotationBatch: null, sending: false, aiPhase: '' }); persist(); return }
        store.set({ sending: true, aiPhase: '停止本批请求…' })
        try {
          const result = await callApi('discard', { requestId })
          if (result.status === 'applied') { await saved(result); return }
          store.set({ annotationBatch: null, pendingRequestId: null, proposal: null, sending: false, aiPhase: '', error: null }); persist()
        } catch (error) {
          if (['notFound', 'staleRev'].includes(error.code)) { store.set({ annotationBatch: null, pendingRequestId: null, proposal: null, sending: false, aiPhase: '', error: '旧方案已失效，要求已回到草稿。' }); persist() }
          else store.set({ sending: false, aiPhase: '', error: describeError(error) })
        }
      },
      async confirmAnnotations() {
        const s = store.get(); if (s.sending || s.proposal?.status !== 'ready' || s.previewReady === false) return
        store.set({ sending: true, aiPhase: '保存整批修改…', error: null })
        try { await saved(await callApi('confirm', { requestId: s.proposal.requestId })) }
        catch (error) {
          if (['network', 'badResponse'].includes(error.code)) {
            try { const receipt = await callApi(`proposal?requestId=${encodeURIComponent(s.proposal.requestId)}`); if (receipt.status === 'applied') { await saved(receipt); return } } catch { /* Retain exact request for retry. */ }
          }
          store.set({ sending: false, aiPhase: '', error: describeError(error), ...(['staleFile', 'staleRev', 'staleDeck'].includes(error.code) ? { proposal: { ...s.proposal, status: 'stale' } } : {}) }); persist()
        }
      },
    }
    return { actions, restore, reconcile, persist, signature, annotationBounds, dispose: () => { ++epoch } }
  }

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

    /* __DSH_PPT_APP_END__ */

  const PANEL_GEOM_KEY = 'dsh_ppt_canvas_geom'

  /** 面板几何（位置/尺寸）持久化在 localStorage：刷新后还在原处。 */
  function loadGeometry() {
    try {
      const raw = localStorage.getItem(PANEL_GEOM_KEY)
      const parsed = raw === null ? null : JSON.parse(raw)
      if (parsed === null || typeof parsed !== 'object') return null
      if (parsed.x !== null && parsed.x !== undefined && !Number.isFinite(parsed.x)) return null
      return parsed
    } catch (error) {
      return null
    }
  }

  function saveGeometry(geometry) {
    try { localStorage.setItem(PANEL_GEOM_KEY, JSON.stringify(geometry)) } catch (error) { /* 忽略 */ }
  }

  function apply(ctx) {
    const slots = ctx.get('slots')
    if (slots === undefined) return

    /**
     * 会话连接 —— **显式连接，不猜「当前会话」**。
     *
     *   1. 面板记住一个已连接的会话 id（首次发送时若为空就自动选一个）；
     *   2. 标题栏的会话按钮显示当前连的是哪个，点它可以在已有会话之间切换；
     *   3. 发送时用 `sessions.retain(id)` 取 binding，调 `binding.session.prompt(...)`。
     *
     * 会话列表与身份来源（都是**实测**出来的，不是从服务目录推的）：
     *
     *   - `ctx.get('uiWorkspace')` 在本机**不存在**（实测返回 undefined），
     *     所以一切依赖它的建会话路径都不可用 —— 代码里不再指望它。
     *   - 客户端 `sessions` 服务的真实实例上有 `list`（ObservableSnapshot 存储，
     *     形状 `{ ids, byId, phase, projectionsBySession }`），这是可靠的会话来源。
     *   - `sessions.create()` 存在但**不返回带 id 的会话**（实测），`fork` 也不返回 id。
     *     因此「新建会话」在本机没有可用入口 —— 面板改为**让用户在已有会话里选**，
     *     并且那个列表里就包含他自己正在用的会话。
     *
     * 发送契约（用 cordis_inspect_query 的 client/Service.listService 核对）：
     *
     *   sessions.retain(id, { source }) -> SessionReference
     *     reference.ready               -> Promise<SessionBinding>
     *     reference.release()           -> 释放引用（引用计数，必须还）
     *   binding.session（= ISession）
     *     .prompt(content, mode, signal?, requestId?) -> Promise<RemoteResult<{ok,value}>>
     */
    const promptSessions = ctx.get('sessions')
    let diag = promptSessions === undefined
      ? 'sessions 服务不存在'
      : (typeof promptSessions.retain === 'function' ? 'sessions.retain 可用' : 'sessions 服务没有 retain()')

    // 面板 store（install() 之后接上）。会话自愈要用它同步面板状态。
    let appStore = null

    /**
     * 会话自愈：retain 报 unknown session（宿主重启过 / 会话被清理，而面板还
     * 记着旧 id）时，从当前会话列表挑最新的一个顶上，并同步面板状态与偏好。
     * @param {string} failedId 已失效的会话 id
     * @returns {string | null} 顶上的新会话 id；列表为空则 null
     */
    const healStaleSession = (failedId) => {
      const ids = listSessionIds()
      const picked = ids.length > 0 ? ids[ids.length - 1] : null
      if (picked !== null && picked !== failedId) {
        diag = `会话 ${failedId} 已不存在（宿主可能重启过），已自动改连 ${picked}`
        if (appStore !== null) {
          try { appStore.set({ sessionId: picked, connectedSession: true, sessionMenuOpen: false }) } catch { /* 面板不可用也不影响重试 */ }
        }
      } else {
        diag = `会话 ${failedId} 已不存在（宿主可能重启过），当前没有可用会话 —— 请先在 DSH 里打开一个对话，再点标题栏的会话按钮连接`
      }
      return picked
    }

    /**
     * 读会话列表快照。`list` 是 ObservableSnapshot：有 `getSnapshot()` 就直接用，
     * 否则把实例本身当作快照（两种形态都兼容）。
     * @returns {{ ids: string[], byId: object } | null}
     */
    const sessionListSnapshot = () => {
      const store = promptSessions?.list
      if (store === undefined || store === null) return null
      let snapshot = store
      if (typeof store.getSnapshot === 'function') {
        try { snapshot = store.getSnapshot() } catch { return null }
      }
      if (snapshot === null || typeof snapshot !== 'object') return null
      const byId = snapshot.byId ?? {}
      const ids = Array.isArray(snapshot.ids) ? snapshot.ids.slice() : Object.keys(byId)
      return { ids, byId, phase: snapshot.phase }
    }

    /** 当前可选的会话 id 列表（最新在后）。 */
    const listSessionIds = () => {
      const snapshot = sessionListSnapshot()
      if (snapshot === null) return []
      const fromStore = snapshot.ids.map(id => snapshot.byId?.[id]?.id ?? id)
      return [...new Set(fromStore)].filter(id => typeof id === 'string' && id !== '')
    }

    /** 诊断文本（面板上会显示）。 */
    const sessionDiagnostics = () => diag

    /**
     * 对话转播 —— 把会话事件流还原成一条条消息（用户 / 助手）。
     *
     * 数据形状（实测自 `dsh-api-session-controller` 的客户端实现）：
     *
     *   reference.binding.eventSource        -> ObservableSnapshot
     *     .getSnapshot()                     -> { entries, hasMore, revision, change }
     *       entries[i] = { type: 'event'|'transient', event }
     *         'event' 条目：event.type === 'assistant/message'
     *                       event.data.message.content = [{ type:'reasoning'|'text', text }]
     *         'transient' 条目：event.data.chunk = { type:'reasoning'|'text', … }
     *                       text 分片是 text-delta（增量），reasoning 是整块 text。
     *
     * 订阅要在 retain 出来的 binding 上做；会话还没连接时没有可订阅的源，
     * 所以这里对外只暴露「最近一次读到的内容」，由面板按节拍读取。
     */
    const aiState = { messages: [], thinking: '', reply: '', error: null, sessionId: '' }

    /** 从 content 块数组里取纯文本（user / assistant 通用）。 */
    const contentText = (content) => (Array.isArray(content)
      ? content.filter(block => block?.type === 'text' && typeof block.text === 'string').map(block => block.text).join('')
      : '')

    /** 从 content 块数组里取推理文本。 */
    const contentThinking = (content) => (Array.isArray(content)
      ? content.filter(block => block?.type === 'reasoning' && typeof block.text === 'string').map(block => block.text).join('')
      : '')

    /**
     * 从一份事件窗口里抽出**对话消息**（用户 + 助手，按事件顺序）。
     *
     * 用户要的是「像普通对话一样转播内容」，所以这里不再拆成"思考/回复"两块，
     * 而是还原成一条条消息。用户消息的事件是 `user/message`，`event.data` 本身
     * 就是 message（带 content 数组）；助手是 `assistant/message`，内容在
     * `event.data.message.content`。
     */
    const extractTranscript = (window) => {
      const entries = Array.isArray(window?.entries) ? window.entries : []
      const messages = []
      let liveThinking = ''
      const liveText = new Map()
      for (const entry of entries) {
        const event = entry?.event
        if (event === null || event === undefined) continue
        if (event.type === 'user/message') {
          const text = contentText(event.data?.content ?? event.data?.message?.content)
          if (text.trim() !== '') messages.push({ role: 'user', text })
          continue
        }
        if (event.type === 'assistant/message') {
          const content = event.data?.message?.content ?? event.data?.content
          const text = contentText(content)
          const thinking = contentThinking(content)
          if (text.trim() !== '' || thinking !== '') messages.push({ role: 'assistant', text, thinking })
          continue
        }
        // 实时分片（当前这一轮还在跑）
        const chunk = event.data?.chunk
        if (chunk === null || chunk === undefined) continue
        if (chunk.type === 'reasoning' && typeof chunk.text === 'string') {
          liveThinking = chunk.text
        } else if (chunk.type === 'text-delta' && typeof chunk.text === 'string') {
          const index = typeof chunk.index === 'number' ? chunk.index : 0
          liveText.set(index, (liveText.get(index) ?? '') + chunk.text)
        }
      }

      // 正在生成的内容：作为最后一条临时助手消息，界面上就是"正在输入"
      const liveReply = [...liveText.entries()].sort((a, b) => a[0] - b[0]).map(pair => pair[1]).join('')
      if (liveReply !== '') messages.push({ role: 'assistant', text: liveReply, thinking: liveThinking, live: true })

      const lastAssistant = [...messages].reverse().find(message => message.role === 'assistant')
      return {
        messages,
        // 兼容：面板的空状态与测试仍会读这两个字段
        thinking: lastAssistant?.thinking ?? liveThinking,
        reply: lastAssistant?.text ?? '',
      }
    }

    /**
     * 订阅当前已连接会话的事件流。返回取消订阅的函数（拿不到会话就返回 no-op）。
     * @param {string} sessionId
     * @param {(state: {thinking: string, reply: string, error: string|null}) => void} emit
     * @param {boolean} [alreadyHealed] 自愈重试只做一次，防止无限循环
     */
    const watchAi = (sessionId, emit, alreadyHealed = false) => {
      if (promptSessions === undefined || typeof promptSessions.retain !== 'function') return () => {}
      if (typeof sessionId !== 'string' || sessionId === '') return () => {}
      let reference
      /**
       * 订阅句柄放进对象里、而不是闭包变量：cleanup 可能先于 `ready` 执行
       * （切换会话/关面板很快时）。用对象才能让 cleanup 读到「后来才赋上」的函数。
       */
      const subscription = { off: () => {} }
      /** cleanup 先跑时置真，阻止 ready 回调再订阅（否则订阅永不取消、内容串到新会话）。 */
      let cancelled = false
      let released = false
      const release = () => {
        if (released) return
        released = true
        try { subscription.off() } catch { /* 忽略 */ }
        try { reference?.release() } catch { /* 忽略 */ }
      }
      try {
        reference = promptSessions.retain(sessionId, { source: 'controllerOperation' })
        reference.ready.then((binding) => {
          if (cancelled) return // 已经卸载：不再订阅，也不再 emit
          const source = binding?.eventSource
          if (source === undefined || typeof source.subscribe !== 'function') {
            emit({ messages: [], thinking: '', reply: '', error: '会话没有事件源（eventSource）' })
            return
          }
          const publish = () => {
            try {
              const extracted = extractTranscript(source.getSnapshot())
              emit({ ...extracted, error: null })
            } catch (error) {
              emit({ messages: [], thinking: '', reply: '', error: error instanceof Error ? error.message : String(error) })
            }
          }
          publish()
          subscription.off = source.subscribe(publish)
        }, (error) => {
          if (cancelled) return
          emit({ thinking: '', reply: '', error: `取会话失败：${error instanceof Error ? error.message : String(error)}` })
        })
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error)
        // 面板记着的会话 id 在宿主侧已不存在（重启过/被清理）：自动改连最新会话并重试一次。
        if (!alreadyHealed && /unknown session/i.test(message)) {
          const picked = healStaleSession(sessionId)
          if (picked !== null && picked !== sessionId) {
            return watchAi(picked, emit, true)
          }
        }
        emit({ messages: [], thinking: '', reply: '', error: message })
      }
      return () => {
        cancelled = true
        release()
      }
    }

    /** 面板按节拍读取的接口。 */
    const aiSnapshot = () => ({ ...aiState })

    // PromptContentPart is the host's wire contract: image data is canonical base64,
    // not an image_url or a data URL. Keep local limits even when a host projection is
    // unavailable; the host remains authoritative for image/model admission.
    const IMAGE_MEDIA_TYPES = ['image/png', 'image/jpeg', 'image/webp', 'image/gif']
    const MAX_IMAGE_BYTES = 10 * 1024 * 1024
    const MAX_MESSAGE_IMAGE_BYTES = 20 * 1024 * 1024
    const MAX_MESSAGE_IMAGES = 4

    const preparePromptContent = (text, images, limits) => {
      const invalid = (message, reason = 'INVALID_IMAGE') => ({
        ok: false,
        error: { code: 'session/attachment-invalid', message, details: { reason } },
      })
      if (typeof text !== 'string') return { ok: false, error: { code: 'bad-prompt', message: '修改要求必须是文字' } }
      if (!Array.isArray(images)) return invalid('截图附件格式不正确')
      const maxCount = Math.min(MAX_MESSAGE_IMAGES, Number.isFinite(limits?.maxImagesPerMessage) ? limits.maxImagesPerMessage : MAX_MESSAGE_IMAGES)
      const maxBytes = Math.min(MAX_IMAGE_BYTES, Number.isFinite(limits?.maxImageBytes) ? limits.maxImageBytes : MAX_IMAGE_BYTES)
      const maxTotal = Math.min(MAX_MESSAGE_IMAGE_BYTES, Number.isFinite(limits?.maxMessageImageBytes) ? limits.maxMessageImageBytes : MAX_MESSAGE_IMAGE_BYTES)
      if (images.length > maxCount) return invalid(`一次最多发送 ${maxCount} 张截图`, 'TOO_MANY_IMAGES')
      const content = [{ type: 'text', text }]
      let totalBytes = 0
      for (const image of images) {
        if (image === null || typeof image !== 'object' || !IMAGE_MEDIA_TYPES.includes(image.mediaType)
          || (Array.isArray(limits?.mediaTypes) && !limits.mediaTypes.includes(image.mediaType))) {
          return invalid('截图须为 PNG、JPEG、WebP 或 GIF 图片', 'IMAGE_TYPE_MISMATCH')
        }
        const data = image.data
        if (typeof data !== 'string' || data.length === 0 || data.length % 4 !== 0) return invalid('截图编码无效，请重新框选')
        // Check the size before scanning or decoding a potentially large attachment.
        if (data.length > Math.ceil(maxBytes / 3) * 4) return invalid('截图过大，请缩小截图分辨率后重试', 'IMAGE_TOO_LARGE')
        const padding = data.endsWith('==') ? 2 : (data.endsWith('=') ? 1 : 0)
        const body = padding === 0 ? data : data.slice(0, -padding)
        if (/[^A-Za-z0-9+/]/.test(body)) return invalid('截图编码无效，请重新框选')
        const bytes = data.length / 4 * 3 - padding
        if (bytes <= 0) return invalid('截图为空，请重新框选')
        if (bytes > maxBytes) return invalid('截图过大，请缩小截图分辨率后重试', 'IMAGE_TOO_LARGE')
        totalBytes += bytes
        if (totalBytes > maxTotal) return invalid('截图总大小超过限制，请减少图片或降低分辨率', 'IMAGES_TOO_LARGE')
        content.push({ type: 'image', mediaType: image.mediaType, data,
          ...(typeof image.name === 'string' && image.name !== '' ? { name: image.name.slice(0, 160) } : {}) })
      }
      return { ok: true, content }
    }

    const promptFailure = (failure, fallback = '会话没有接受这条指令') => {
      const code = typeof failure?.code === 'string' ? failure.code : 'prompt-failed'
      const reason = failure?.details?.reason
      const message = reason === 'MODEL_DOES_NOT_SUPPORT_IMAGES'
        ? '当前会话模型不支持图片，请在 DSH 中切换支持图片的模型后重试；截图和修改要求仍保留'
        : (typeof failure?.message === 'string' && failure.message !== '' ? failure.message : fallback)
      return { ok: false, error: { code, message, ...(failure?.details === undefined ? {} : { details: failure.details }) } }
    }

    /**
     * prompt：给定会话 id 就投递。连不上或投递失败都返回结构化错误。
     * @param {string} text
     * @param {string} sessionId
     * @param {{mediaType:string,data:string,name?:string}[]} images canonical base64 images
     */
    const promptTo = promptSessions === undefined || typeof promptSessions.retain !== 'function'
      ? null
      : async (text, sessionId, images = [], alreadyHealed = false) => {
          if (typeof sessionId !== 'string' || sessionId === '') {
            return { ok: false, error: { code: 'no-session', message: '还没有连接会话' } }
          }
          const prepared = preparePromptContent(text, images)
          if (!prepared.ok) return prepared
          let reference
          try {
            reference = promptSessions.retain(sessionId, { source: 'controllerOperation' })
            const binding = await reference.ready
            let limits
            if (images.length > 0) {
              try { limits = binding.session.projections?.faceOf?.('imageLimits')?.getSnapshot?.() } catch { /* older hosts can omit this projection */ }
            }
            const checked = limits === undefined ? prepared : preparePromptContent(text, images, limits)
            if (!checked.ok) return checked
            const requestId = `ppt-${Date.now().toString(36)}-${Math.random().toString(36).slice(2, 8)}`
            // 'queue'：当前有回合在跑时排队，不打断它。
            const result = await binding.session.prompt(checked.content, 'queue', undefined, requestId)
            if (result !== null && typeof result === 'object' && result.ok === true) {
              diag = `已投递到 ${sessionId}`
              return { ok: true }
            }
            const failure = result?.error ?? {}
            if (!alreadyHealed && failure.code === 'session/not-found') {
              const picked = healStaleSession(sessionId)
              if (picked !== null && picked !== sessionId) return promptTo(text, picked, images, true)
            }
            const rejected = promptFailure(failure)
            diag = `投递被拒：${rejected.error.code} ${rejected.error.message}`
            return rejected
          } catch (error) {
            const message = error instanceof Error ? error.message : String(error)
            // 面板记着的会话 id 在宿主侧已不存在：自动改连最新会话并重试一次。
            if (!alreadyHealed && (error?.code === 'session/not-found' || /unknown session/i.test(message))) {
              const picked = healStaleSession(sessionId)
              if (picked !== null && picked !== sessionId) {
                return promptTo(text, picked, images, true)
              }
            }
            const rejected = promptFailure(error, message)
            diag = `投递失败：${rejected.error.message}`
            return rejected
          } finally {
            try { reference?.release() } catch { /* 释放失败不影响本次结果 */ }
          }
        }

    /**
     * 建会话：**按方法逐个试探**，不假设某个服务一定有哪些方法。
     *
     * 起因：服务目录（Service.listService）里 `uiWorkspace.startSession` 是文档化的方法，
     * 但实际运行时这个服务上没有它 —— 目录描述的是能力契约，不等于这个组合里真的注入了。
     * 所以这里不写死一条路，而是把几种候选依序试一遍，并把「实际可用的方法名」写进错误，
     * 让下一次能直接照实现改。
     *
     * @returns {Promise<{ ok: boolean, sessionId?: string, error?: { code: string, message: string } }>}
     */
    /**
     * 新建会话。
     *
     * **本机没有可用的建会话入口**（实测）：`uiWorkspace` 服务不存在，
     * `sessions.create()` / `sessions.fork()` 都不返回带 id 的会话。
     * 所以这里不再假装能建，而是**从真实会话列表里挑一个连上** —— 列表里就包含
     * 用户自己正在用的会话（`sessions.list` 是实测存在且可用的来源）。
     *
     * @returns {Promise<{ ok: boolean, sessionId?: string, error?: { code: string, message: string } }>}
     */
    const selectSession = () => {
      const ids = listSessionIds()
      if (ids.length === 0) {
        const keys = promptSessions === undefined ? "服务缺失" : Object.keys(promptSessions).join(",")
        const message = `宿主没有返回任何会话（sessions 上的键：[${keys}]）。`
          + "请先在左侧打开或新建一个对话，然后点标题栏的会话按钮选择它。"
        diag = message
        return { ok: false, error: { code: "no-session", message } }
      }
      const picked = ids[ids.length - 1]
      diag = `已连接会话 ${picked}（共 ${ids.length} 个）`
      return { ok: true, sessionId: picked }
    }

    /**
     * 把会话归入工作区，让它在左侧列表里和普通对话一样出现。
     *
     * 用 `workspaces.insertSessionBefore(workspaceId, sessionId, beforeSessionId?)`
     * —— 契约说明是「Move a Session within one Workspace account」，
     * `beforeSessionId` 省略即追加到末尾。工作区 id 由面板从 `useWorkspaces`
     * 快照里拿到（`workspaceId` → 逐个回退到服务试探）。
     *
     * 这是**尽力而为**：宿主不认这个会话（或没有工作区）时只记诊断，不报错 ——
     * 会话本身在 `sessions.list` 里，连接与发送都不受影响。
     *
     * @param {string} sessionId
     * @param {string} [workspaceId]
     * @returns {Promise<{ ok: boolean, message?: string }>}
     */
    const attachToWorkspace = async (sessionId, workspaceId) => {
      if (typeof sessionId !== 'string' || sessionId === '') {
        return { ok: false, message: '没有会话 id' }
      }
      const workspaces = ctx.get('workspaces')
      if (workspaces === undefined || typeof workspaces.insertSessionBefore !== 'function') {
        diag = '宿主的 workspaces 服务不可用，无法把会话归入工作区'
        return { ok: false, message: diag }
      }
      let target = typeof workspaceId === 'string' && workspaceId !== '' ? workspaceId : undefined
      if (target === undefined) {
        for (const method of ['list', 'views', 'all']) {
          if (typeof workspaces[method] !== 'function') continue
          try {
            const list = await workspaces[method]()
            const first = Array.isArray(list) ? list[0] : undefined
            target = first?.workspaceId ?? first?.id
            if (target !== undefined) break
          } catch { /* 换下一个 */ }
        }
      }
      if (target === undefined) {
        diag = '拿不到工作区 id，无法把会话归入工作区'
        return { ok: false, message: diag }
      }
      try {
        await workspaces.insertSessionBefore(target, sessionId)
        diag = `已把会话 ${sessionId} 归入工作区 ${target}`
        return { ok: true }
      } catch (error) {
        const message = error instanceof Error ? error.message : String(error)
        diag = `归入工作区失败：${message}`
        return { ok: false, message }
      }
    }

    /**
     * 走原生文件选择（返回绝对路径）。
     * 注意 `uiWorkspace` 在本机不存在（实测），所以这里必须容错：拿不到就返回 null，
     * 面板会自动退回「手动输入路径」的对话框。
     */
    const pickPath = async () => {
      const picker = ctx.get('uiWorkspace')
      if (picker === undefined || typeof picker.pickDirectory !== 'function') return null
      try {
        const picked = await picker.pickDirectory()
        return typeof picked === 'string' && picked !== '' ? picked : null
      } catch {
        return null
      }
    }

    /**
     * 用**系统原生的「打开文件」对话框**选一份 .pptx。
     *
     * 这是普通应用里那种打开方式：隐藏的 `<input type="file">` 加 `.click()`
     * 触发浏览器/Electron 的原生文件对话框 —— DSH 自己的输入框就是这么做的
     * （`filePicker.open()` 的实现就是 `fileInputRef.current?.click()`）。
     *
     * 文件选择与拖入共用导入器：优先宿主 pathFor(File) 桥，兼容 file.path，
     * 没有原始路径时读取真实内容并打开持久保存的导入副本。
     *
     * @returns {Promise<{name:string,file:File}|null>} 取消时为 null
     */
    const fileIntake = createPptImport({ React, win: window, doc: document })
    const pickPptx = () => fileIntake.pickFile()

    /**
     * 原生文件选择不可用时的目录浏览后备入口。
     * 省略 path 即宿主主目录。
     * @param {string} [path]
     */
    const listDirectory = async (path) => {
      const browser = ctx.get('uiWorkspace')
      if (browser === undefined || typeof browser.listDirectory !== 'function') return null
      const listing = await browser.listDirectory(path)
      return listing ?? null
    }

    const app = createPptApp({
      React,
      document,
      window,
      apiBase: '/dsh-ppt/api',
      mode: 'panel',
      storageKey: 'dsh_ppt_canvas_v1',
      styleTagId: 'dsh-ppt-canvas-style',
      styles: __STYLES__,
      promptTo,
      selectSession,
      listSessionIds,
      attachToWorkspace,
      watchAi,
      aiSnapshot,
      sessionDiagnostics,
      pickPath,
      pickPptx,
      listDirectory,
      timeout: (fn, ms) => ctx.timeout(fn, ms),
      interval: (fn, ms) => ctx.interval(fn, ms),
    })

    const installed = app.install()
    appStore = installed.store // 会话自愈（healStaleSession）用它同步面板状态

    /**
     * 面板外壳。
     *
     * 会话列表**直接问服务要**（`sessions.list` 实测存在且可用）。此前依赖
     * `shell.overlay` 的 `useSessions` hook —— 本机那条路拿不到数据（hook 能调、
     * 但快照为空），而服务面是确定可用的。
     */
    const FloatingPanel = (props) => {
      let sessionIds = []
      try {
        sessionIds = listSessionIds()
      } catch { sessionIds = [] }
      return React.createElement(app.FloatingPanel, {
        sessionIds,
        store: installed.store,
        openPanel: installed.openPanel,
        geometry: {
          load: loadGeometry,
          save: saveGeometry,
          initial: { width: 1180, height: 760 },
        },
        titleBar: {
          draggable: true,
        },
      })
    }

    // 侧边栏底部：打开画布的入口按钮
    const SidebarAction = (props) => {
      const dropProps = fileIntake.useDropSurface({ store: installed.store })
      return React.createElement('button', {
        className: 'dsh-ppt-footbtn',
        title: '打开 PPT 画布，也可将 .pptx 文件拖到这里',
        ...dropProps,
        onClick: () => installed.openPanel(),
      }, props?.wide === true ? '▦ PPT 画布' : '▦')
    }
    slots.inject('sidebar.footer.action', () => slots.register(
      { name: 'sidebar.footer.action', id: 'ppt-canvas', order: 62, label: 'PPT 画布' },
      (props) => React.createElement(SidebarAction, props ?? {}),
    ))

    // 全屏浮层：画布主体（点击穿透由 CSS 控制）
    slots.inject('shell.overlay', () => slots.register(
      { name: 'shell.overlay', id: 'ppt-canvas-panel', order: 90, label: 'PPT 协同编辑画布' },
      // slot 会把 ownerProps/standardProps（含 useSessions 等 hook）作为参数传进来，
      // 必须原样透传给面板外壳，否则拿不到当前会话。
      (props) => React.createElement(FloatingPanel, props ?? {}),
    ))

    // 诊断/测试入口（不参与正常渲染路径）
    return { app, store: installed.store }
  }

  return { inject, apply }
} })
