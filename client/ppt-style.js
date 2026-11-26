/* dsh-ppt-canvas — 客户端样式
 *
 * 由 tools/sync-client-css.mjs 内联进 plugin/client.js（DSH 的客户端 bundle
 * 只能通过 __ModuleLoader__ 的 require 取模块，取不到同目录的额外文件）。
 * 颜色全部走 DSW 主题变量，深浅色主题都能用。
 */

const CSS = `
.dsh-ppt-footbtn{border:0;background:transparent;color:inherit;cursor:pointer;font-size:12px;padding:6px 10px;border-radius:6px;display:flex;align-items:center;gap:6px;}
.dsh-ppt-footbtn:hover{background:rgba(128,128,128,.15);}

/* ---------------- 可拖动浮窗（对话面板） ---------------- */
.dsh-ppt-float{position:fixed;z-index:1200;pointer-events:auto;display:flex;flex-direction:column;
  background:var(--dsw-alias-bg-layer-1,#fff);color:var(--dsw-alias-label-primary,#111);
  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.35));border-radius:14px;
  box-shadow:0 24px 70px rgba(0,0,0,.42);overflow:hidden;}
.dsh-ppt-float{box-sizing:border-box;max-width:100vw;max-height:100vh;}
.dsh-ppt-float[hidden]{display:none;}
.dsh-ppt-float.is-dragging{box-shadow:0 30px 80px rgba(0,0,0,.5);}
.dsh-ppt-float>.dsh-ppt-panel{position:static!important;inset:auto!important;width:100%!important;height:100%!important;
  border:0;border-radius:0;box-shadow:none;max-width:none;max-height:none;z-index:auto;}
.dsh-ppt-header.is-draggable{cursor:grab;user-select:none;}
.dsh-ppt-float.is-dragging .dsh-ppt-header.is-draggable{cursor:grabbing;}
.dsh-ppt-resize{position:absolute;right:2px;bottom:2px;width:16px;height:16px;cursor:nwse-resize;z-index:5;
  background:linear-gradient(135deg,transparent 45%,var(--dsw-alias-border-l2,rgba(128,128,128,.55)) 45%,var(--dsw-alias-border-l2,rgba(128,128,128,.55)) 55%,transparent 55%,transparent 70%,var(--dsw-alias-border-l2,rgba(128,128,128,.55)) 70%,var(--dsw-alias-border-l2,rgba(128,128,128,.55)) 80%,transparent 80%);}

/* ---------------- 独立窗口模式 ---------------- */
/* 已移除：独立窗口功能（Electron 窗口）已归档到 archive/standalone-window/。 */

/* ---------------- 拖拽打开 ---------------- */
.dsh-ppt-drop{position:absolute;inset:0;z-index:60;display:flex;align-items:center;justify-content:center;
  background:rgba(26,115,232,.18);backdrop-filter:blur(1px);border:2px dashed var(--dsw-alias-brand-primary,#1a73e8);
  border-radius:inherit;pointer-events:none;}
.dsh-ppt-dropcard{display:flex;flex-direction:column;gap:4px;align-items:center;text-align:center;
  padding:18px 26px;border-radius:12px;background:var(--dsw-alias-bg-overlay,#fff);color:var(--dsw-alias-label-primary,#111);
  box-shadow:0 16px 40px rgba(0,0,0,.35);max-width:78%;}
.dsh-ppt-dropcard b{font-size:14px;}
.dsh-ppt-dropcard span{font-size:12px;color:var(--dsw-alias-label-secondary,#666);}

.dsh-ppt-panel{
  position:fixed;right:20px;bottom:20px;width:min(1180px,calc(100vw - 60px));height:min(760px,calc(100vh - 60px));
  display:flex;flex-direction:column;pointer-events:auto;overflow:hidden;z-index:1200;
  background:var(--dsw-alias-bg-layer-1,#fff);color:var(--dsw-alias-label-primary,#111);
  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.35));border-radius:14px;
  box-shadow:0 24px 70px rgba(0,0,0,.42);font-size:13px;line-height:1.5;
}
.dsh-ppt-launcher{
  position:fixed;right:20px;bottom:20px;pointer-events:auto;z-index:1200;border:0;cursor:pointer;
  padding:10px 16px;border-radius:999px;font-size:13px;font-weight:600;color:var(--dsw-alias-label-on-accent,#fff);
  background:var(--dsw-alias-brand-primary,#1a73e8);box-shadow:0 8px 26px rgba(0,0,0,.35);
}
/* 最小化容器：只作为提示卡与入口按钮的定位锚点，本身不占位 */
.dsh-ppt-launcherwrap{position:fixed;right:20px;bottom:20px;pointer-events:none;z-index:1200}
.dsh-ppt-launcherwrap .dsh-ppt-launcher{position:static;right:auto;bottom:auto;pointer-events:auto}
.dsh-ppt-drop.is-compact{position:absolute;inset:auto 0 44px auto;width:296px;min-height:112px;border-radius:12px;pointer-events:auto;background:var(--dsw-alias-bg-layer-1,#fff);box-shadow:0 8px 24px rgba(0,0,0,.12);}
.dsh-ppt-drop.is-compact .dsh-ppt-dropcard{box-shadow:none;max-width:none;padding:20px 16px;background:transparent;}
.dsh-ppt-launcherwrap.is-drop-ready .dsh-ppt-launcher{outline:3px solid rgba(37,99,235,.22);outline-offset:4px;}
.dsh-ppt-import-badge{font-size:11px;white-space:nowrap;padding:2px 6px;border:1px solid var(--ppt-line,#e3e6eb);border-radius:4px;color:var(--ppt-muted,#687180);}

/* 「看起来你在做 PPT」提示卡 */
.dsh-ppt-pptprompt{
  pointer-events:auto;margin-bottom:10px;width:260px;padding:12px 14px;border-radius:12px;
  background:var(--dsw-alias-bg-elevated,#fff);color:var(--dsw-alias-label-primary,#1f2328);
  border:1px solid var(--dsw-alias-border-l1,rgba(0,0,0,.1));
  box-shadow:0 12px 32px rgba(0,0,0,.28);font-size:13px;line-height:1.5;
}
.dsh-ppt-pptprompt-title{font-weight:600;margin-bottom:4px}
.dsh-ppt-pptprompt-quote{
  color:var(--dsw-alias-label-secondary,#5b6470);font-size:12px;margin-bottom:10px;
  display:-webkit-box;-webkit-line-clamp:2;-webkit-box-orient:vertical;overflow:hidden;
}
.dsh-ppt-pptprompt-actions{display:flex;gap:8px;justify-content:flex-end}
.dsh-ppt-pptprompt-actions button{
  border:1px solid var(--dsw-alias-border-l1,rgba(0,0,0,.12));background:transparent;cursor:pointer;
  padding:5px 12px;border-radius:8px;font-size:12px;color:inherit;
}
.dsh-ppt-pptprompt-actions button.is-primary{
  background:var(--dsw-alias-brand-primary,#1a73e8);border-color:transparent;
  color:var(--dsw-alias-label-on-accent,#fff);font-weight:600;
}

/* ---------------- 顶栏 ---------------- */
.dsh-ppt-header{display:flex;align-items:center;justify-content:space-between;gap:12px;padding:9px 12px;flex:none;
  border-bottom:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));background:var(--dsw-alias-bg-layer-2,rgba(128,128,128,.06));}
.dsh-ppt-title{display:flex;align-items:center;gap:10px;min-width:0;}
.dsh-ppt-logo{display:inline-flex;align-items:center;justify-content:center;width:30px;height:22px;border-radius:5px;
  background:var(--dsw-alias-brand-primary,#1a73e8);color:#fff;font-size:11px;font-weight:700;letter-spacing:.5px;flex:none;}
.dsh-ppt-titles{display:flex;flex-direction:column;min-width:0;}
.dsh-ppt-titles b{font-size:13px;font-weight:600;}
.dsh-ppt-sub{font-size:11px;color:var(--dsw-alias-label-secondary,#888);white-space:nowrap;overflow:hidden;text-overflow:ellipsis;max-width:44vw;}
.dsh-ppt-tools{display:flex;align-items:center;gap:6px;flex:none;}
.dsh-ppt-header .dsh-ppt-tools{flex:0 1 auto;min-width:0;overflow-x:auto;}
.dsh-ppt-header>.dsh-ppt-btn-close{flex:none;}
.dsh-ppt-sep{width:1px;height:16px;background:var(--dsw-alias-border-l2,rgba(128,128,128,.35));margin:0 2px;}
.dsh-ppt-btn{border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));background:transparent;color:inherit;
  cursor:pointer;font-size:12px;padding:4px 10px;border-radius:7px;white-space:nowrap;}
.dsh-ppt-btn:hover:not(:disabled){background:rgba(128,128,128,.14);}
.dsh-ppt-btn:disabled{opacity:.45;cursor:not-allowed;}
.dsh-ppt-btn.is-primary{background:var(--dsw-alias-brand-primary,#1a73e8);border-color:transparent;color:var(--dsw-alias-label-on-accent,#fff);font-weight:600;}
.dsh-ppt-btn-close{font-weight:700;padding:4px 9px;}
.dsh-ppt-revbadge,.dsh-ppt-sessionbadge{font-size:11px;padding:2px 8px;border-radius:999px;
  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.35));color:var(--dsw-alias-label-secondary,#888);}
.dsh-ppt-sessionbadge.is-ok{color:var(--dsw-alias-state-success-primary,#1f9d55);border-color:currentColor;}

/* ---------------- 主体 ---------------- */
/* 顶部错误条：失败原因常驻可见（不是 6 秒就消失的 toast） */
.dsh-ppt-errorbar{display:flex;align-items:flex-start;gap:8px;padding:7px 10px;flex:none;
  background:rgba(217,48,37,.1);border-bottom:1px solid rgba(217,48,37,.3);
  color:var(--dsw-alias-state-error-primary,#d93025);font-size:12px;line-height:1.5;}
.dsh-ppt-errorbar-text{flex:1;min-width:0;word-break:break-word;white-space:pre-wrap;}
.dsh-ppt-errorbar-x{border:0;background:transparent;color:inherit;cursor:pointer;
  font-size:15px;line-height:1;padding:0 4px;border-radius:4px;}
.dsh-ppt-errorbar-x:hover{background:rgba(217,48,37,.18);}.dsh-ppt-body{display:flex;flex:1;min-height:0;}
.dsh-ppt-thumbs{width:168px;flex:none;overflow-y:auto;padding:8px;display:flex;flex-direction:column;gap:8px;
  border-right:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));}
.dsh-ppt-thumb{position:relative;border:1px solid transparent;background:transparent;padding:0;border-radius:8px;cursor:pointer;text-align:left;}
.dsh-ppt-thumb.is-active{border-color:var(--dsw-alias-brand-primary,#1a73e8);box-shadow:0 0 0 2px rgba(26,115,232,.22);}
.dsh-ppt-thumbhead{display:flex;align-items:center;justify-content:space-between;padding:2px 4px 4px;}
.dsh-ppt-thumbno{font-size:11px;color:var(--dsw-alias-label-secondary,#888);}
.dsh-ppt-thumbpage{font-size:10px;border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));border-radius:5px;
  background:transparent;color:inherit;cursor:pointer;padding:1px 5px;}
.dsh-ppt-thumbpage:hover{background:rgba(128,128,128,.16);}
.dsh-ppt-thumbframe{position:relative;overflow:hidden;border-radius:4px;background:#fff;
  box-shadow:0 1px 4px rgba(0,0,0,.28);}
.dsh-ppt-thumbslide{position:absolute;left:0;top:0;pointer-events:none;}

.dsh-ppt-center{position:relative;flex:1;min-width:0;display:flex;flex-direction:column;background:var(--dsw-alias-bg-base,#f3f4f6);}
.dsh-ppt-canvaswrap{flex:1;min-height:0;overflow:auto;padding:18px;}
.dsh-ppt-canvasstage{position:relative;margin:0 auto;}
.dsh-ppt-canvas{position:relative;border-radius:4px;box-shadow:0 6px 26px rgba(0,0,0,.34);background:#fff;touch-action:none;}
.dsh-ppt-slidewrap{position:relative;margin:0 auto;}
.dsh-ppt-slide{position:relative;overflow:hidden;}
.dsh-ppt-canvasmeta{position:absolute;right:6px;bottom:-18px;font-size:11px;color:var(--dsw-alias-label-secondary,#888);}

/* ---------------- 精确渲染底图 + 只画高亮的覆盖层 ---------------- */
.dsh-ppt-rendered{position:absolute;left:0;top:0;display:block;user-select:none;pointer-events:none;
  image-rendering:auto;z-index:0;}
.dsh-ppt-slide.is-overlay{background:transparent;}
.dsh-ppt-el.is-overlay{background:transparent;cursor:move;}
.dsh-ppt-el.is-overlay.is-selected{outline:2px solid var(--dsw-alias-brand-primary,#1a73e8);outline-offset:-1px;
  background:rgba(26,115,232,.12);}
.dsh-ppt-el.is-overlay.is-hovered{outline:1.5px dashed rgba(26,115,232,.75);outline-offset:-1px;}
.dsh-ppt-el.is-overlay.is-ai-changed{outline:2px solid #F29900;outline-offset:-1px;background:rgba(242,153,0,.14);}

/* 就地文字编辑器：叠在形状几何位置上，半透明白底盖住底图里的旧文字 */
.dsh-ppt-textedit{position:absolute;z-index:400;resize:none;border:0;outline:2px solid var(--dsw-alias-brand-primary,#1a73e8);
  background:rgba(255,255,255,.92);box-shadow:0 4px 18px rgba(0,0,0,.25);cursor:text;overflow:hidden;}

/* ---------------- 元素 ---------------- */
.dsh-ppt-el{position:absolute;box-sizing:border-box;}
.dsh-ppt-el.kind-text{padding:2px 1px;}
.dsh-ppt-el.is-hovered{outline:1px dashed rgba(26,115,232,.75);outline-offset:0;}
.dsh-ppt-el.is-selected{outline:2px solid var(--dsw-alias-brand-primary,#1a73e8);outline-offset:0;background-color:rgba(26,115,232,.08);}
.dsh-ppt-el.is-selected::after{content:"";position:absolute;inset:-2px;border-radius:2px;pointer-events:none;
  background:
    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) left top/7px 2px no-repeat,
    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) left top/2px 7px no-repeat,
    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) right top/7px 2px no-repeat,
    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) right top/2px 7px no-repeat,
    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) left bottom/7px 2px no-repeat,
    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) left bottom/2px 7px no-repeat,
    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) right bottom/7px 2px no-repeat,
    linear-gradient(var(--dsw-alias-brand-primary,#1a73e8),var(--dsw-alias-brand-primary,#1a73e8)) right bottom/2px 7px no-repeat;
}
.dsh-ppt-el.is-ai-changed{animation:dshPptPulse 1.1s ease-in-out 3;background-color:rgba(255,229,143,.55);
  outline:2px solid #F2C200;outline-offset:0;}
@keyframes dshPptPulse{0%,100%{background-color:rgba(255,229,143,.22)}50%{background-color:rgba(255,229,143,.75)}}
.dsh-ppt-marquee{position:absolute;border:1px solid var(--dsw-alias-brand-primary,#1a73e8);
  background:rgba(26,115,232,.14);pointer-events:none;z-index:9999;}
.dsh-ppt-imfill{position:absolute;inset:0;pointer-events:none;}
.dsh-ppt-chartbadge,.dsh-ppt-groupbadge{position:absolute;left:50%;top:50%;transform:translate(-50%,-50%);
  font-size:11px;padding:2px 8px;border-radius:6px;background:rgba(128,128,128,.22);color:var(--dsw-alias-label-secondary,#666);white-space:nowrap;}
.dsh-ppt-cell{border:1px solid rgba(0,0,0,.22);padding:3px 5px;overflow:hidden;color:#222;background:#fff;}
.dsh-ppt-cell.is-head{background:#eef2f7;font-weight:600;}

/* ---------------- 属性检查器 ---------------- */
.dsh-ppt-inspector{width:262px;flex:none;overflow-y:auto;padding:10px 12px;
  border-left:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));display:flex;flex-direction:column;gap:9px;}
.dsh-ppt-inspector-head{display:flex;align-items:center;justify-content:space-between;font-weight:600;font-size:12px;
  color:var(--dsw-alias-label-secondary,#888);text-transform:uppercase;letter-spacing:.04em;}
.dsh-ppt-inspector-count{font-weight:500;text-transform:none;letter-spacing:0;}
.dsh-ppt-inspector-name{font-size:12px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
.dsh-ppt-inspector-foot{margin-top:auto;padding-top:8px;}
.dsh-ppt-empty{font-size:12px;color:var(--dsw-alias-label-secondary,#888);}

/* ---------------- 最右：AI 思考与回复（可折叠） ---------------- */
.dsh-ppt-aipane{width:288px;flex:none;display:flex;flex-direction:column;min-height:0;
  border-left:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));background:var(--dsw-alias-bg-layer-2,#fafbfc);}
/* 折叠态：一条 26px 的竖条，贴在右边缘，把宽度还给画布 */
.dsh-ppt-aipane.is-collapsed{width:26px;align-items:center;justify-content:center;gap:6px;padding:8px 0;
  border-left:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));border-top:0;border-right:0;border-bottom:0;
  background:var(--dsw-alias-bg-layer-2,#fafbfc);color:var(--dsw-alias-label-secondary,#888);cursor:pointer;}
.dsh-ppt-aipane.is-collapsed:hover{background:var(--dsw-alias-bg-layer-1,#fff);color:var(--dsw-alias-brand-primary,#1a73e8);}
.dsh-ppt-aipane-collapsed-label{writing-mode:vertical-rl;text-orientation:mixed;font-size:11px;letter-spacing:.08em;
  white-space:nowrap;user-select:none;}
.dsh-ppt-aipane-dot{width:6px;height:6px;border-radius:50%;background:var(--dsw-alias-brand-primary,#1a73e8);}
.dsh-ppt-aipane-dot.is-busy{animation:dsh-ppt-pulse 1.1s ease-in-out infinite;}
@keyframes dsh-ppt-pulse{0%,100%{opacity:.35;}50%{opacity:1;}}
.dsh-ppt-aipane-head{display:flex;align-items:center;justify-content:space-between;gap:8px;
  padding:9px 10px 9px 12px;font-weight:600;font-size:12px;color:var(--dsw-alias-label-secondary,#888);
  text-transform:uppercase;letter-spacing:.04em;border-bottom:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.2));}
.dsh-ppt-aipane-head-right{display:flex;align-items:center;gap:6px;text-transform:none;letter-spacing:0;}
.dsh-ppt-aipane-toggle{border:0;background:transparent;color:inherit;cursor:pointer;font-size:14px;line-height:1;
  padding:2px 5px;border-radius:5px;}
.dsh-ppt-aipane-toggle:hover{background:rgba(26,115,232,.14);color:var(--dsw-alias-brand-primary,#1a73e8);}
.dsh-ppt-aipane-live{font-weight:500;text-transform:none;letter-spacing:0;color:var(--dsw-alias-brand-primary,#1a73e8);}
.dsh-ppt-aipane-idle{font-weight:500;text-transform:none;letter-spacing:0;opacity:.7;}
.dsh-ppt-aipane-error{margin:8px 12px 0;padding:6px 8px;border-radius:6px;font-size:11px;
  background:rgba(217,48,37,.1);color:var(--dsw-alias-state-error-primary,#d93025);}
.dsh-ppt-aipane-sec{display:flex;flex-direction:column;min-height:0;flex:1;padding:8px 12px 4px;}
.dsh-ppt-aipane-sec.is-reply{flex:1.4;border-top:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.2));}
.dsh-ppt-aipane-title{font-size:11px;font-weight:600;color:var(--dsw-alias-label-secondary,#888);margin-bottom:4px;}
.dsh-ppt-aipane-body{flex:1;min-height:40px;overflow-y:auto;white-space:pre-wrap;word-break:break-word;
  font-size:12px;line-height:1.6;color:var(--dsw-alias-label-primary,#222);}
.dsh-ppt-aipane-empty{opacity:.5;font-style:italic;}

/* ---------------- 对话转播（替代原来的"思考/回复"两块）---------------- */
.dsh-ppt-chat{
  flex:1;min-height:0;overflow-y:auto;padding:10px 12px;display:flex;flex-direction:column;gap:10px;
  font-size:12px;line-height:1.6;
}
.dsh-ppt-chat-empty{opacity:.55;font-style:italic;color:var(--dsw-alias-label-secondary,#888);}
.dsh-ppt-chat-msg{display:flex;flex-direction:column;gap:2px;max-width:100%;}
.dsh-ppt-chat-role{
  font-size:10px;font-weight:600;letter-spacing:.04em;text-transform:uppercase;
  color:var(--dsw-alias-label-secondary,#888);display:flex;gap:6px;align-items:center;
}
.dsh-ppt-chat-live{
  font-size:10px;padding:0 6px;border-radius:999px;text-transform:none;letter-spacing:0;
  background:rgba(26,115,232,.12);color:var(--dsw-alias-brand-primary,#1a73e8);
}
.dsh-ppt-chat-text{
  white-space:pre-wrap;word-break:break-word;padding:8px 10px;border-radius:10px;
  background:var(--dsw-alias-bg-secondary,rgba(128,128,128,.08));
  color:var(--dsw-alias-label-primary,#222);
}
/* 用户消息靠右、用主色底，和普通对话一致 */
.dsh-ppt-chat-msg.is-user{align-items:flex-end;}
.dsh-ppt-chat-msg.is-user .dsh-ppt-chat-text{
  background:var(--dsw-alias-brand-primary,#1a73e8);color:var(--dsw-alias-label-on-accent,#fff);
  max-width:86%;
}
.dsh-ppt-chat-msg.is-ai .dsh-ppt-chat-text{max-width:96%;}
/* 推理过程：弱化，折叠一行高度，点开才读 */
.dsh-ppt-chat-thinking{
  font-size:11px;line-height:1.5;color:var(--dsw-alias-label-secondary,#8b949e);
  border-left:2px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));
  padding-left:8px;max-height:96px;overflow-y:auto;white-space:pre-wrap;word-break:break-word;
}
.dsh-ppt-chat-typing{font-size:11px;color:var(--dsw-alias-label-secondary,#888);font-style:italic;}
.dsh-ppt-aipane-hint{padding:6px 12px 10px;font-size:11px;opacity:.65;}
.dsh-ppt-field{display:flex;flex-direction:column;gap:4px;}
.dsh-ppt-field>label{font-size:11px;color:var(--dsw-alias-label-secondary,#888);}
.dsh-ppt-grid2{display:grid;grid-template-columns:1fr 1fr;gap:6px;}
.dsh-ppt-inline{display:flex;align-items:center;gap:6px;}
.dsh-ppt-btnrow{display:flex;flex-wrap:wrap;gap:5px;}
.dsh-ppt-input{width:100%;box-sizing:border-box;font:inherit;font-size:12px;padding:4px 7px;border-radius:6px;
  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));background:var(--dsw-alias-bg-base,transparent);color:inherit;}
.dsh-ppt-textarea{resize:vertical;min-height:52px;}
.dsh-ppt-numfield{display:flex;align-items:center;gap:4px;}
.dsh-ppt-numlabel{font-size:11px;color:var(--dsw-alias-label-secondary,#888);width:16px;flex:none;}
.dsh-ppt-num{padding:4px 5px;}
.dsh-ppt-color{width:32px;height:26px;padding:0;border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));
  border-radius:6px;background:transparent;cursor:pointer;flex:none;}
.dsh-ppt-mini{font-size:11px;padding:3px 8px;border-radius:6px;cursor:pointer;color:inherit;
  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));background:transparent;}
.dsh-ppt-mini:hover{background:rgba(128,128,128,.16);}
.dsh-ppt-mini.is-on{background:var(--dsw-alias-brand-primary,#1a73e8);border-color:transparent;color:#fff;font-weight:600;}
.dsh-ppt-mini.is-danger{color:var(--dsw-alias-state-error-primary,#d93025);border-color:currentColor;}

/* ---------------- 指令栏 ---------------- */
.dsh-ppt-instruction{flex:none;border-top:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));padding:8px 12px 10px;
  display:flex;flex-direction:column;gap:6px;background:var(--dsw-alias-bg-layer-2,rgba(128,128,128,.05));}
.dsh-ppt-instr-head{display:flex;align-items:center;gap:10px;font-size:11px;}
.dsh-ppt-instr-title{font-weight:600;}
.dsh-ppt-instr-sel{color:var(--dsw-alias-label-secondary,#888);}
.dsh-ppt-instr-draft{color:var(--dsw-alias-state-warn-primary,#b7791f);}
.dsh-ppt-instr-sending{color:var(--dsw-alias-brand-primary,#1a73e8);font-weight:600;}
.dsh-ppt-instr-body{display:flex;gap:8px;align-items:flex-end;}
.dsh-ppt-instr-input{flex:1;box-sizing:border-box;font:inherit;font-size:13px;padding:7px 9px;border-radius:8px;resize:vertical;
  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));background:var(--dsw-alias-bg-base,#fff);color:inherit;}
.dsh-ppt-instr-actions{display:flex;gap:6px;flex:none;}
.dsh-ppt-drafts{display:flex;flex-wrap:wrap;gap:6px;}
.dsh-ppt-chip{font-size:11px;padding:2px 9px;border-radius:999px;cursor:pointer;background:rgba(26,115,232,.14);
  border:1px solid rgba(26,115,232,.45);}
.dsh-ppt-chip:hover{background:rgba(26,115,232,.24);}
.dsh-ppt-warn{font-size:11px;color:var(--dsw-alias-state-warn-primary,#b7791f);}
.dsh-ppt-sessionmenu{position:absolute;top:38px;right:12px;z-index:40;min-width:220px;max-height:280px;overflow:auto;
  display:flex;flex-direction:column;gap:2px;padding:6px;border-radius:10px;
  background:var(--dsw-alias-bg-layer-1,#fff);color:var(--dsw-alias-label-primary,#111);
  border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.35));box-shadow:0 12px 34px rgba(0,0,0,.3);}
.dsh-ppt-sessionmenu-title{font-size:11px;opacity:.7;padding:2px 6px 4px;}
.dsh-ppt-sessionmenu-item{text-align:left;border:0;background:transparent;color:inherit;cursor:pointer;
  font-size:11px;padding:5px 7px;border-radius:6px;font-family:ui-monospace,Consolas,monospace;
  white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
.dsh-ppt-sessionmenu-item:hover{background:rgba(26,115,232,.14);}
.dsh-ppt-sessionmenu-item.is-current{font-weight:600;color:var(--dsw-alias-brand-primary,#1a73e8);}
.dsh-ppt-sessionmenu-item.is-new{margin-top:3px;border-top:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.28));border-radius:0 0 6px 6px;}
.dsh-ppt-sessionmenu-empty{font-size:10px;opacity:.6;padding:4px 7px;}
.dsh-ppt-sessionbadge{cursor:pointer;}
.dsh-ppt-diag{margin-top:4px;font-size:10px;opacity:.7;word-break:break-all;font-family:ui-monospace,Consolas,monospace;}
.dsh-ppt-histlist{display:flex;flex-direction:column;gap:2px;}
.dsh-ppt-histrow{display:flex;gap:8px;font-size:11px;color:var(--dsw-alias-label-secondary,#888);}
.dsh-ppt-histrev{flex:none;font-variant-numeric:tabular-nums;}
.dsh-ppt-histsum{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}

/* ---------------- 日志 / Toast / 弹窗 ---------------- */
.dsh-ppt-log{flex:none;max-height:96px;overflow-y:auto;padding:6px 12px;border-top:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.2));
  font-size:11px;color:var(--dsw-alias-label-secondary,#888);display:flex;flex-direction:column;gap:2px;}
.dsh-ppt-logrow.is-ok{color:var(--dsw-alias-state-success-primary,#1f9d55);}
.dsh-ppt-logrow.is-warn{color:var(--dsw-alias-state-warn-primary,#b7791f);}
.dsh-ppt-logrow.is-ai{color:var(--dsw-alias-brand-primary,#1a73e8);}
.dsh-ppt-toasts{position:absolute;right:14px;top:54px;display:flex;flex-direction:column;gap:8px;z-index:30;max-width:340px;}
.dsh-ppt-toast{display:flex;align-items:flex-start;gap:8px;padding:9px 11px;border-radius:10px;font-size:12px;
  background:var(--dsw-alias-bg-overlay,#fff);border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));
  box-shadow:0 12px 30px rgba(0,0,0,.3);}
.dsh-ppt-toast.is-ok{border-color:var(--dsw-alias-state-success-primary,#1f9d55);}
.dsh-ppt-toast.is-error{border-color:var(--dsw-alias-state-error-primary,#d93025);}
.dsh-ppt-toast.is-warn{border-color:var(--dsw-alias-state-warn-primary,#b7791f);}
.dsh-ppt-toast-body{display:flex;flex-direction:column;gap:2px;flex:1;}
.dsh-ppt-toast-body span{color:var(--dsw-alias-label-secondary,#888);}
.dsh-ppt-toast-x{border:0;background:transparent;color:inherit;cursor:pointer;font-size:14px;line-height:1;padding:0 2px;}
.dsh-ppt-modal-back{position:absolute;inset:0;background:rgba(0,0,0,.45);display:flex;align-items:center;justify-content:center;z-index:40;}
.dsh-ppt-modal{width:min(560px,86%);display:flex;flex-direction:column;gap:10px;padding:16px;border-radius:12px;
  background:var(--dsw-alias-bg-overlay,#fff);border:1px solid var(--dsw-alias-border-l2,rgba(128,128,128,.4));
  box-shadow:0 20px 50px rgba(0,0,0,.4);}
.dsh-ppt-modal-hint{font-size:12px;color:var(--dsw-alias-label-secondary,#888);}
/* ---------------- 打开演示文稿：面板内文件浏览器 ---------------- */
.dsh-ppt-modal.is-picker{width:min(620px,92vw);max-height:82vh;display:flex;flex-direction:column;}
.dsh-ppt-picker-bar{display:flex;gap:6px;margin:8px 0 6px;}
.dsh-ppt-picker-list{flex:1;min-height:120px;max-height:46vh;overflow-y:auto;margin-top:8px;
  border:1px solid var(--dsw-alias-border-l1,rgba(128,128,128,.25));border-radius:8px;padding:4px;}
.dsh-ppt-picker-row{display:block;width:100%;text-align:left;border:0;background:transparent;color:inherit;
  cursor:pointer;font-size:12.5px;padding:6px 8px;border-radius:6px;
  white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
.dsh-ppt-picker-row:hover{background:rgba(26,115,232,.14);}
.dsh-ppt-picker-row.is-dir{color:var(--dsw-alias-label-secondary,#666);}
.dsh-ppt-picker-row.is-pptx{font-weight:600;color:var(--dsw-alias-brand-primary,#1a73e8);}
.dsh-ppt-picker-more{padding:4px 8px;font-size:11px;opacity:.6;}.dsh-ppt-modal-actions{display:flex;justify-content:flex-end;gap:8px;}
.dsh-ppt-loading{position:absolute;left:0;right:0;top:0;bottom:0;display:flex;align-items:center;justify-content:center;gap:10px;
  background:rgba(0,0,0,.28);color:#fff;font-size:13px;z-index:20;}
.dsh-ppt-spinner{width:15px;height:15px;border-radius:50%;border:2px solid rgba(255,255,255,.35);border-top-color:#fff;
  animation:dshPptSpin .8s linear infinite;}
@keyframes dshPptSpin{to{transform:rotate(360deg)}}
.dsh-ppt-welcome{flex:1;display:flex;flex-direction:column;align-items:center;justify-content:center;gap:8px;padding:24px;text-align:center;}
.dsh-ppt-welcome b{font-size:15px;}
.dsh-ppt-welcome p{margin:0;font-size:12px;color:var(--dsw-alias-label-secondary,#888);}
.dsh-ppt-welcome .dsh-ppt-btnrow{margin-top:10px;}
.dsh-ppt-region-target{position:absolute;inset:0;z-index:12;cursor:crosshair;touch-action:none;user-select:none;}
.dsh-ppt-region-box{position:absolute;box-sizing:border-box;border:2px solid #ef4444;background:rgba(239,68,68,.08);pointer-events:none;}
.dsh-ppt-region-hint{display:flex;align-items:center;flex-wrap:wrap;gap:8px;font-size:12px;color:var(--dsw-alias-label-secondary,#666);padding-top:6px;}
.dsh-ppt-region-review{width:min(1000px,94%);max-height:90%;overflow:auto;}
.dsh-ppt-region-comparison{display:grid;grid-template-columns:1fr 1fr;gap:12px;}
.dsh-ppt-region-comparison figure{margin:0;min-width:0;}
.dsh-ppt-region-comparison figcaption{font-size:12px;margin-bottom:6px;color:var(--dsw-alias-label-secondary,#666);}
.dsh-ppt-region-comparison img{display:block;width:100%;max-height:45vh;object-fit:contain;background:#fff;border:1px solid var(--dsw-alias-border-l1,#ddd);border-radius:6px;}
@media(max-width:700px){.dsh-ppt-region-comparison{grid-template-columns:1fr}.dsh-ppt-region-comparison img{max-height:24vh}}

/* Workspace chrome. These tokens and controls do not reset slide artwork. */
.dsh-ppt-workspace{
  --ppt-bg:var(--dsw-alias-bg-layer-1,#fff);
  --ppt-raised:var(--dsw-alias-bg-overlay,#fff);
  --ppt-soft:var(--dsw-alias-bg-layer-2,#f7f8fa);
  --ppt-stage:var(--dsw-alias-bg-base,#f0f2f5);
  --ppt-text:var(--dsw-alias-label-primary,#242832);
  --ppt-muted:var(--dsw-alias-label-secondary,#687180);
  --ppt-line:var(--dsw-alias-border-l1,#e3e6eb);
  --ppt-line-strong:var(--dsw-alias-border-l2,#cdd3dd);
  --ppt-accent:var(--dsw-alias-brand-primary,#5066ed);
  --ppt-on-accent:var(--dsw-alias-label-on-accent,#fff);
  --ppt-success:var(--dsw-alias-state-success-primary,#28835c);
  --ppt-warning:var(--dsw-alias-state-warn-primary,#a66a18);
  --ppt-danger:var(--dsw-alias-state-error-primary,#c43c40);
  --ppt-ui-font:-apple-system,BlinkMacSystemFont,"Segoe UI Variable","Segoe UI","PingFang SC","Microsoft YaHei",sans-serif;
  box-sizing:border-box;container-type:inline-size;isolation:isolate;background:var(--ppt-bg);color:var(--ppt-text);font-family:var(--ppt-ui-font);line-height:1.45;
}
@media(prefers-color-scheme:dark){.dsh-ppt-workspace{
  --ppt-bg:var(--dsw-alias-bg-layer-1,#22252b);--ppt-raised:var(--dsw-alias-bg-overlay,#292d34);
  --ppt-soft:var(--dsw-alias-bg-layer-2,#272b32);--ppt-stage:var(--dsw-alias-bg-base,#181b20);
  --ppt-text:var(--dsw-alias-label-primary,#eceef3);--ppt-muted:var(--dsw-alias-label-secondary,#a4adbb);
  --ppt-line:var(--dsw-alias-border-l1,#373d47);--ppt-line-strong:var(--dsw-alias-border-l2,#505867);
  --ppt-accent:var(--dsw-alias-brand-primary,#8c9aff);--ppt-on-accent:var(--dsw-alias-label-on-accent,#181d31);--ppt-success:var(--dsw-alias-state-success-primary,#66c89b);
  --ppt-warning:var(--dsw-alias-state-warn-primary,#e4b46c);--ppt-danger:var(--dsw-alias-state-error-primary,#ee878b);
}}
.dsh-ppt-float.is-workbench{border:0;border-radius:0;box-shadow:none;}
.dsh-ppt-workspace-header,.dsh-ppt-workspace-toolbar,.dsh-ppt-workspace-side,.dsh-ppt-workspace-status,
.dsh-ppt-workspace-diagnostics,.dsh-ppt-workspace .dsh-ppt-annotation-editor{
  box-sizing:border-box;font-family:var(--ppt-ui-font);font-size:13px;color:var(--ppt-text);
}
.dsh-ppt-inline-review{box-sizing:border-box;}
.dsh-ppt-workspace-header *,.dsh-ppt-workspace-toolbar *,.dsh-ppt-workspace-side *,
.dsh-ppt-workspace-status *,.dsh-ppt-workspace-diagnostics *{box-sizing:border-box;}
.dsh-ppt-workspace-header{position:relative;display:flex;align-items:center;justify-content:space-between;gap:16px;
  height:48px;min-height:48px;flex:none;padding:0 16px;border-bottom:1px solid var(--ppt-line);background:var(--ppt-bg);z-index:40;}
.dsh-ppt-workspace-header.is-draggable{cursor:grab;user-select:none;}
.dsh-ppt-document-title{display:flex;align-items:center;gap:10px;flex:1;min-width:0;overflow:hidden;}
.dsh-ppt-document-title>strong{font-size:13px;font-weight:600;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0;}
.dsh-ppt-document-icon{display:flex;align-items:center;color:var(--ppt-accent);flex:none;}
.dsh-ppt-header-actions{display:flex;align-items:center;gap:4px;flex:none;}
.dsh-ppt-ui-icon{width:18px;height:18px;flex:none;display:block;}
.dsh-ppt-save-state{display:flex;align-items:center;gap:4px;font-size:12px;white-space:nowrap;color:var(--ppt-muted);flex:0 1 auto;min-width:0;overflow:hidden;text-overflow:ellipsis;}
.dsh-ppt-save-state.is-busy{max-width:280px;}
.dsh-ppt-save-state .dsh-ppt-ui-icon{width:14px;height:14px;color:var(--ppt-success);}
.dsh-ppt-save-state.is-warn{color:var(--ppt-warning);}
.dsh-ppt-save-state.is-busy{color:var(--ppt-accent);}
.dsh-ppt-ui-button{appearance:none;display:inline-flex;align-items:center;justify-content:center;gap:6px;min-width:32px;height:32px;
  padding:0 10px;border:1px solid transparent;border-radius:6px;background:transparent;color:inherit;font:inherit;font-size:13px;
  white-space:nowrap;cursor:pointer;flex:none;transition:background-color 120ms ease,color 120ms ease,border-color 120ms ease;}
.dsh-ppt-ui-button:hover:not(:disabled){background:color-mix(in srgb,var(--ppt-text) 6%,transparent);}
.dsh-ppt-ui-button:active:not(:disabled){background:color-mix(in srgb,var(--ppt-text) 10%,transparent);}
.dsh-ppt-ui-button:disabled{opacity:.4;cursor:default;}
.dsh-ppt-ui-button.is-active{background:color-mix(in srgb,var(--ppt-accent) 12%,transparent);color:var(--ppt-accent);}
.dsh-ppt-ui-button.is-primary{background:var(--ppt-accent);border-color:transparent;color:var(--ppt-on-accent);font-weight:600;}
.dsh-ppt-ui-button.is-primary:hover:not(:disabled){background:color-mix(in srgb,var(--ppt-accent) 88%,#18213d);}
.dsh-ppt-ui-button.is-small{height:28px;min-width:28px;padding:0 8px;font-size:12px;}
.dsh-ppt-ui-button.is-quiet{color:var(--ppt-muted);}
.dsh-ppt-ui-button.is-quiet:hover:not(:disabled){color:var(--ppt-danger);}
.dsh-ppt-ui-divider{height:16px;width:1px;background:var(--ppt-line);margin:0 6px;flex:none;}
.dsh-ppt-flex-spacer{flex:1;min-width:0;}
.dsh-ppt-workspace-header button:focus-visible,.dsh-ppt-workspace-toolbar button:focus-visible,
.dsh-ppt-workspace-side button:focus-visible,.dsh-ppt-workspace-side input:focus-visible,
.dsh-ppt-workspace-side textarea:focus-visible,.dsh-ppt-workspace-status button:focus-visible,
.dsh-ppt-workspace-status input:focus-visible,.dsh-ppt-workspace-diagnostics button:focus-visible{
  outline:2px solid var(--ppt-accent);outline-offset:2px;}
.dsh-ppt-workspace-menu{position:absolute;right:44px;top:42px;width:248px;max-height:min(640px,calc(100vh - 96px));overflow:auto;
  padding:6px;border:1px solid var(--ppt-line);border-radius:10px;background:var(--ppt-raised);box-shadow:0 12px 36px rgba(0,0,0,.16);
  animation:dshPptWorkspaceMenu 160ms ease-out;cursor:default;}
@keyframes dshPptWorkspaceMenu{from{opacity:0;transform:translateY(-3px)}to{opacity:1;transform:translateY(0)}}
.dsh-ppt-menu-section-label{padding:10px 10px 4px;color:var(--ppt-muted);font-size:11px;font-weight:600;}
.dsh-ppt-menu-section-label:first-child{padding-top:4px;}
.dsh-ppt-workspace-menu-item{display:block;width:100%;min-height:32px;padding:6px 10px;text-align:left;border:0;border-radius:5px;
  color:var(--ppt-text);background:transparent;font:inherit;font-size:12px;cursor:pointer;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
.dsh-ppt-workspace-menu-item:hover:not(:disabled){background:color-mix(in srgb,var(--ppt-accent) 10%,transparent);color:var(--ppt-accent);}
.dsh-ppt-workspace-menu-item:disabled{opacity:.4;cursor:default;}
.dsh-ppt-workspace-menu{max-width:calc(100% - 16px);overscroll-behavior:contain;scrollbar-gutter:stable;}
.dsh-ppt-workspace-menu-item.has-submenu,.dsh-ppt-workspace-menu-item.is-back{display:flex;align-items:center;gap:8px;}
.dsh-ppt-workspace-menu-item.has-submenu>span{flex:1;}
.dsh-ppt-workspace-menu-item.has-submenu small{font-size:11px;color:var(--ppt-muted);}
.dsh-ppt-workspace-menu-item .dsh-ppt-ui-icon{width:14px;height:14px;}
.dsh-ppt-workspace-menu-item.is-back{font-weight:600;margin-bottom:4px;border-bottom:1px solid var(--ppt-line);border-radius:0;padding-bottom:9px;}
.dsh-ppt-menu-separator{height:1px;margin:5px 4px;background:var(--ppt-line);}
.dsh-ppt-workspace-toolbar{height:40px;min-height:40px;flex:none;display:flex;align-items:center;gap:12px;padding:4px 12px;
  background:var(--ppt-bg);border-bottom:1px solid var(--ppt-line);}
.dsh-ppt-canvas-tools{display:flex;align-items:center;gap:3px;flex:none;}
.dsh-ppt-canvas-tools .dsh-ppt-ui-button{height:30px;padding:0 8px;font-size:12px;}
.dsh-ppt-canvas-tools kbd{font-family:inherit;font-size:10px;opacity:.55;margin-left:2px;}
.dsh-ppt-toolbar-hint{color:var(--ppt-muted);font-size:12px;white-space:nowrap;overflow:hidden;text-overflow:ellipsis;min-width:0;}
.dsh-ppt-toolbar-panels{margin-left:auto;display:flex;gap:2px;flex:none;}
.dsh-ppt-pages-compact,.dsh-ppt-compact-history,.dsh-ppt-workspace-body.hide-wide-pages>.dsh-ppt-thumbs{display:none;}
.dsh-ppt-workspace-body{position:relative;overflow:hidden;min-width:0;}
.dsh-ppt-workspace .dsh-ppt-thumbs{box-sizing:border-box;width:176px;padding:14px 12px;gap:12px;background:var(--ppt-bg);border-color:var(--ppt-line);}
.dsh-ppt-workspace .dsh-ppt-thumb{padding:4px;border-radius:7px;}
.dsh-ppt-workspace .dsh-ppt-thumb.is-active{border-color:var(--ppt-accent);box-shadow:0 0 0 1px var(--ppt-accent);background:color-mix(in srgb,var(--ppt-accent) 6%,transparent);}
.dsh-ppt-workspace .dsh-ppt-thumbframe{box-shadow:0 1px 4px rgba(0,0,0,.1);}
.dsh-ppt-workspace .dsh-ppt-thumbhead{height:22px;padding:0 1px 6px;color:var(--ppt-muted);}
.dsh-ppt-workspace .dsh-ppt-thumbpage{border:0;font-size:11px;background:transparent;color:var(--ppt-muted);opacity:0;transition:opacity 120ms ease;}
.dsh-ppt-workspace .dsh-ppt-thumb:hover .dsh-ppt-thumbpage,.dsh-ppt-workspace .dsh-ppt-thumb:focus-within .dsh-ppt-thumbpage{opacity:1;}
.dsh-ppt-workspace .dsh-ppt-thumb:focus-visible{outline:2px solid var(--ppt-accent);outline-offset:2px;}
.dsh-ppt-workspace .dsh-ppt-thumb-annotations{display:inline-flex;align-items:center;justify-content:center;min-width:18px;height:18px;padding:0 4px;
  border-radius:9px;font-size:10px;background:color-mix(in srgb,var(--ppt-accent) 12%,transparent);color:var(--ppt-accent);margin-left:auto;margin-right:5px;}
.dsh-ppt-workspace .dsh-ppt-center{background:var(--ppt-stage);}
.dsh-ppt-workspace .dsh-ppt-el.kind-text{padding:0;}
.dsh-ppt-workspace .dsh-ppt-native-viewport{padding:0;overscroll-behavior:contain;scrollbar-gutter:stable;}
.dsh-ppt-workspace .dsh-ppt-native-canvas{border-radius:0;box-shadow:0 4px 18px rgba(0,0,0,.12);}
.dsh-ppt-workspace .dsh-ppt-native-selection,.dsh-ppt-workspace .dsh-ppt-native-handle,
.dsh-ppt-workspace .dsh-ppt-native-rotate{border-color:var(--ppt-accent)!important;}
.dsh-ppt-workspace .dsh-ppt-native-status{font-family:var(--ppt-ui-font);color:var(--ppt-muted);border:1px solid var(--ppt-line);}
.dsh-ppt-workspace .dsh-ppt-annotation-pin{display:flex;align-items:center;justify-content:center;width:28px;height:28px;padding:4px;border:0;background:transparent;color:var(--ppt-accent);font:600 11px/1 var(--ppt-ui-font);border-radius:50%;}
.dsh-ppt-workspace .dsh-ppt-annotation-pin-dot{display:flex;align-items:center;justify-content:center;width:20px;height:20px;box-sizing:border-box;border:1px solid var(--ppt-line-strong);border-radius:50%;background:var(--ppt-raised);color:var(--ppt-muted);transition:background-color 120ms ease,border-color 120ms ease,color 120ms ease;}
.dsh-ppt-workspace .dsh-ppt-annotation-pin:hover .dsh-ppt-annotation-pin-dot{color:var(--ppt-accent);border-color:var(--ppt-accent);}
.dsh-ppt-workspace .dsh-ppt-annotation-pin.is-active .dsh-ppt-annotation-pin-dot,.dsh-ppt-workspace .dsh-ppt-annotation-pin[aria-pressed=true] .dsh-ppt-annotation-pin-dot{background:var(--ppt-accent);border-color:var(--ppt-accent);color:var(--ppt-on-accent);}
.dsh-ppt-workspace .dsh-ppt-annotation-pin:focus-visible{outline:2px solid var(--ppt-accent);outline-offset:1px;}
.dsh-ppt-workspace .dsh-ppt-annotation-editor{padding:12px;border:1px solid var(--ppt-line);border-radius:12px;background:var(--ppt-raised);color:var(--ppt-text);box-shadow:0 6px 20px rgba(0,0,0,.1);}
.dsh-ppt-workspace .dsh-ppt-annotation-input{appearance:none;font:14px/1.55 var(--ppt-ui-font);padding:9px 10px;border:1px solid var(--ppt-line-strong);border-radius:6px;resize:none;
  background:var(--ppt-bg);color:var(--ppt-text);caret-color:var(--ppt-accent);}
.dsh-ppt-workspace .dsh-ppt-annotation-input:focus{outline:0;border-color:var(--ppt-accent);box-shadow:0 0 0 2px color-mix(in srgb,var(--ppt-accent) 12%,transparent);}
.dsh-ppt-workspace .dsh-ppt-annotation-editor strong{font-size:13px;font-weight:600;color:var(--ppt-text);}
.dsh-ppt-workspace .dsh-ppt-annotation-editor button{height:28px;padding:0 9px;border:1px solid var(--ppt-line);border-radius:6px;background:var(--ppt-bg);color:var(--ppt-text);font:12px var(--ppt-ui-font);cursor:pointer;}
.dsh-ppt-workspace .dsh-ppt-annotation-editor small{font-size:11px;color:var(--ppt-muted);}
.dsh-ppt-workspace-side{width:300px;min-width:300px;max-width:300px;flex:none;display:flex;flex-direction:column;min-height:0;
  background:var(--ppt-bg);border-left:1px solid var(--ppt-line);z-index:32;}
.dsh-ppt-side-tabs{height:44px;min-height:44px;display:flex;align-items:center;gap:4px;padding:6px 10px;border-bottom:1px solid var(--ppt-line);}
.dsh-ppt-side-tabs>button[role=tab]{border:0;border-radius:6px;display:flex;align-items:center;justify-content:center;gap:6px;flex:1;height:30px;
  background:transparent;color:var(--ppt-muted);font:500 13px var(--ppt-ui-font);cursor:pointer;}
.dsh-ppt-side-tabs>button[aria-selected=true]{background:var(--ppt-soft);color:var(--ppt-text);font-weight:600;}
.dsh-ppt-tab-count{font-size:10px;padding:0 5px;min-width:16px;border-radius:8px;background:color-mix(in srgb,var(--ppt-text) 7%,transparent);}
.dsh-ppt-side-properties{margin:0;padding:0;border:0;min-width:0;overflow:auto;flex:1;}
.dsh-ppt-side-properties:disabled{opacity:.65;}
.dsh-ppt-workspace-side .dsh-ppt-inspector{box-sizing:border-box;width:100%;border:0;padding:16px;gap:16px;overflow:visible;min-height:100%;}
.dsh-ppt-workspace-side .dsh-ppt-inspector-head{font-size:12px;letter-spacing:0;text-transform:none;color:var(--ppt-muted);}
.dsh-ppt-workspace-side .dsh-ppt-inspector-name{font-size:13px;color:var(--ppt-text);}
.dsh-ppt-workspace-side .dsh-ppt-field{gap:7px;}
.dsh-ppt-workspace-side .dsh-ppt-field>label{font-size:12px;color:var(--ppt-muted);}
.dsh-ppt-workspace-side .dsh-ppt-input{height:32px;padding:6px 8px;font-size:13px;color:var(--ppt-text);background:var(--ppt-bg);border-color:var(--ppt-line-strong);border-radius:6px;}
.dsh-ppt-workspace-side .dsh-ppt-textarea{height:auto;min-height:80px;line-height:1.5;}
.dsh-ppt-workspace-side .dsh-ppt-num{font-variant-numeric:tabular-nums;}
.dsh-ppt-workspace-side .dsh-ppt-numlabel{font-size:12px;width:16px;}
.dsh-ppt-workspace-side .dsh-ppt-numfield{flex-wrap:wrap;}
.dsh-ppt-workspace-side .dsh-ppt-numfield>.dsh-ppt-input{flex:1;min-width:0;width:0;}
.dsh-ppt-workspace-side .dsh-ppt-field-error{flex-basis:100%;font-size:11px;line-height:1.4;color:var(--ppt-danger);}
.dsh-ppt-workspace-side .dsh-ppt-numfield:has(.dsh-ppt-numlabel)>.dsh-ppt-field-error{padding-left:20px;}
.dsh-ppt-workspace-side .dsh-ppt-inline>.dsh-ppt-numfield{flex:0 1 96px;min-width:72px;}
.dsh-ppt-workspace-side .dsh-ppt-grid2{gap:8px 12px;}
.dsh-ppt-workspace-side .dsh-ppt-mini{height:28px;padding:0 8px;font-size:12px;background:var(--ppt-bg);border-color:var(--ppt-line);}
.dsh-ppt-workspace-side .dsh-ppt-mini.is-on{background:color-mix(in srgb,var(--ppt-accent) 12%,transparent);border-color:transparent;color:var(--ppt-accent);}
.dsh-ppt-workspace-side .dsh-ppt-color{height:32px;width:34px;border-color:var(--ppt-line-strong);}
.dsh-ppt-workspace-side .dsh-ppt-empty{font-size:13px;line-height:1.6;color:var(--ppt-muted);}
.dsh-ppt-annotations-panel{display:flex;flex-direction:column;flex:1;min-height:0;}
.dsh-ppt-side-scroll{flex:1;overflow-y:auto;min-height:0;padding:14px 12px;scrollbar-gutter:stable;}
.dsh-ppt-side-empty{display:flex;flex-direction:column;align-items:flex-start;gap:12px;padding:24px 16px;color:var(--ppt-muted);line-height:1.6;}
.dsh-ppt-side-empty strong{font-size:14px;color:var(--ppt-text);font-weight:600;}
.dsh-ppt-side-empty p{font-size:13px;margin:0;}
.dsh-ppt-empty-icon{width:40px;height:40px;display:flex;align-items:center;justify-content:center;border-radius:10px;background:color-mix(in srgb,var(--ppt-accent) 8%,transparent);color:var(--ppt-accent);}
.dsh-ppt-side-notice{border-radius:7px;border:1px solid var(--ppt-line);background:var(--ppt-soft);padding:10px 12px;margin:0 0 14px;font-size:12px;line-height:1.6;}
.dsh-ppt-side-notice strong{font-size:12px;font-weight:600;}
.dsh-ppt-side-notice p{margin:4px 0 0;color:var(--ppt-muted);}
.dsh-ppt-side-notice.is-warning{border-color:color-mix(in srgb,var(--ppt-warning) 35%,transparent);color:var(--ppt-warning);background:color-mix(in srgb,var(--ppt-warning) 5%,var(--ppt-bg));}
.dsh-ppt-annotation-page{margin:0 0 20px;}
.dsh-ppt-annotation-page>h3{display:flex;align-items:center;justify-content:space-between;font-size:12px;font-weight:600;color:var(--ppt-muted);margin:0 2px 10px;}
.dsh-ppt-annotation-page>h3 span{font-size:11px;font-weight:400;}
.dsh-ppt-annotation-card{border:1px solid var(--ppt-line);border-radius:8px;margin-bottom:10px;padding:10px;background:var(--ppt-bg);transition:border-color 120ms ease;}
.dsh-ppt-annotation-card.is-active{border-color:color-mix(in srgb,var(--ppt-accent) 65%,var(--ppt-line));box-shadow:0 0 0 1px color-mix(in srgb,var(--ppt-accent) 10%,transparent);}
.dsh-ppt-annotation-card-top{display:flex;align-items:center;gap:6px;margin-bottom:8px;min-height:24px;}
.dsh-ppt-annotation-card-top input[type=checkbox]{margin:0;width:14px;height:14px;accent-color:var(--ppt-accent);flex:none;}
.dsh-ppt-annotation-locate{display:flex;align-items:center;gap:6px;min-width:0;flex:1;padding:0;border:0;background:transparent;color:var(--ppt-muted);font:12px var(--ppt-ui-font);cursor:pointer;text-align:left;}
.dsh-ppt-annotation-locate>span:last-child{white-space:nowrap;overflow:hidden;text-overflow:ellipsis;}
.dsh-ppt-annotation-number{display:inline-flex;align-items:center;justify-content:center;width:22px;height:22px;flex:none;border-radius:6px;background:color-mix(in srgb,var(--ppt-accent) 12%,transparent);color:var(--ppt-accent);font-size:12px;font-weight:600;font-variant-numeric:tabular-nums;}
.dsh-ppt-note-state{font-size:12px;white-space:nowrap;color:var(--ppt-muted);}
.dsh-ppt-note-state.is-success{color:var(--ppt-success);}
.dsh-ppt-note-state.is-warn{color:var(--ppt-warning);}
.dsh-ppt-annotation-requirement{display:block;width:100%;min-height:76px;max-height:220px;resize:vertical;padding:7px 8px;border:1px solid transparent;border-radius:5px;
  color:var(--ppt-text);background:var(--ppt-soft);font:14px/1.55 var(--ppt-ui-font);}
.dsh-ppt-annotation-requirement:focus{background:var(--ppt-bg);border-color:var(--ppt-accent);outline:0!important;}
.dsh-ppt-annotation-requirement:disabled{opacity:1;color:var(--ppt-text);-webkit-text-fill-color:var(--ppt-text);}
.dsh-ppt-annotation-requirement::placeholder{color:var(--ppt-muted);opacity:.8;}
.dsh-ppt-annotation-card-actions{display:flex;align-items:center;gap:4px;margin-top:8px;}
.dsh-ppt-annotation-card-actions .dsh-ppt-ui-icon{height:15px;width:15px;}
.dsh-ppt-annotation-summary{display:-webkit-box;-webkit-line-clamp:3;-webkit-box-orient:vertical;overflow:hidden;white-space:pre-wrap;width:100%;padding:0;border:0;background:transparent;color:var(--ppt-text);font:13px/1.65 var(--ppt-ui-font);text-align:left;cursor:pointer;overflow-wrap:anywhere;}
.dsh-ppt-annotation-summary:focus-visible{outline:2px solid var(--ppt-accent);outline-offset:3px;border-radius:3px;}
.dsh-ppt-annotation-card-actions{margin-top:6px;min-height:28px;}
.dsh-ppt-annotation-card-actions>.dsh-ppt-ui-button{color:var(--ppt-muted);}
.dsh-ppt-annotation-card-actions>.dsh-ppt-ui-button:hover{color:var(--ppt-accent);}
.dsh-ppt-editor-hint{font-size:11px;color:var(--ppt-muted);}
.dsh-ppt-note-menu-wrap{position:relative;flex:none;}
.dsh-ppt-note-menu{position:absolute;right:0;bottom:32px;z-index:12;width:148px;padding:4px;border:1px solid var(--ppt-line);border-radius:8px;background:var(--ppt-raised);box-shadow:0 8px 24px rgba(0,0,0,.14);}
.dsh-ppt-note-menu>button{display:flex;align-items:center;gap:8px;width:100%;min-height:32px;padding:6px 8px;border:0;border-radius:5px;background:transparent;color:var(--ppt-text);font:12px var(--ppt-ui-font);cursor:pointer;}
.dsh-ppt-note-menu>button:hover{background:var(--ppt-soft);}
.dsh-ppt-note-menu>button.is-danger{color:var(--ppt-danger);}
.dsh-ppt-review-navigation{display:flex;align-items:center;justify-content:space-between;margin-top:10px;padding-top:8px;border-top:1px solid var(--ppt-line);font-size:12px;font-variant-numeric:tabular-nums;color:var(--ppt-muted);}
.dsh-ppt-preview-feedback{display:flex;align-items:center;justify-content:space-between;gap:8px;font-size:12px;line-height:1.5;color:var(--ppt-muted);margin-bottom:10px;}
.dsh-ppt-preview-feedback.is-warning,.dsh-ppt-copy-error{color:var(--ppt-warning);}
.dsh-ppt-annotation-result{font-size:12px;color:var(--ppt-muted);margin-top:8px;padding-top:8px;border-top:1px solid var(--ppt-line);line-height:1.6;}
.dsh-ppt-annotation-result p{margin:0 0 3px;}
.dsh-ppt-annotation-footer{flex:none;padding:12px;border-top:1px solid var(--ppt-line);background:var(--ppt-bg);}
.dsh-ppt-annotation-footer>p{font-size:12px;line-height:1.5;color:var(--ppt-muted);margin:0 0 10px;}
.dsh-ppt-annotation-footer>p.is-warning{color:var(--ppt-warning);}
.dsh-ppt-send-batch{width:100%;height:36px;}
.dsh-ppt-annotation-footer>small{display:block;font-size:12px;line-height:1.6;text-align:center;color:var(--ppt-muted);margin-top:8px;}
.dsh-ppt-batch-progress{display:flex;align-items:center;gap:8px;font-size:12px;color:var(--ppt-accent);margin-bottom:12px;}
.dsh-ppt-ui-spinner{width:12px;height:12px;border:1.5px solid color-mix(in srgb,var(--ppt-accent) 20%,transparent);border-top-color:var(--ppt-accent);border-radius:50%;animation:dshPptSpin 900ms linear infinite;flex:none;}
.dsh-ppt-batch-actions{display:flex;align-items:center;gap:8px;}
.dsh-ppt-batch-actions .dsh-ppt-ui-button{border-color:var(--ppt-line);font-size:12px;padding:0 8px;flex:1;min-width:0;}
.dsh-ppt-batch-actions .dsh-ppt-ui-button.is-primary{border-color:transparent;}
.dsh-ppt-deleted-note{display:flex;align-items:center;justify-content:space-between;font-size:12px;color:var(--ppt-muted);margin-bottom:12px;}
.dsh-ppt-annotation-archives{border-top:1px solid var(--ppt-line);padding-top:12px;color:var(--ppt-muted);font-size:12px;}
.dsh-ppt-annotation-archives>summary{cursor:pointer;list-style:none;display:flex;align-items:center;justify-content:space-between;padding:4px 2px;}
.dsh-ppt-annotation-archives>summary:before{content:'›';margin-right:6px;}
.dsh-ppt-annotation-archives>summary span{margin-left:auto;font-size:11px;}
.dsh-ppt-archive-entry{margin:10px 0 0;padding:8px;border-radius:6px;background:var(--ppt-soft);}
.dsh-ppt-archive-entry>summary{cursor:pointer;line-height:1.5;}
.dsh-ppt-archive-entry time{margin-left:6px;font-size:10px;white-space:nowrap;}
.dsh-ppt-archive-entry>div{display:flex;align-items:flex-start;flex-wrap:wrap;gap:6px;margin-top:10px;}
.dsh-ppt-archive-entry p{flex:1;min-width:0;margin:0;white-space:pre-wrap;overflow-wrap:anywhere;}
.dsh-ppt-archive-entry small{width:100%;font-size:10px;padding-left:23px;}
.dsh-ppt-archive-number{font-size:10px;min-width:17px;height:17px;border-radius:4px;background:var(--ppt-line);text-align:center;line-height:17px;}
.dsh-ppt-workspace-status{height:28px;min-height:28px;display:flex;align-items:center;justify-content:space-between;padding:0 12px;
  border-top:1px solid var(--ppt-line);background:var(--ppt-bg);font-size:11px;color:var(--ppt-muted);flex:none;}
.dsh-ppt-status-info{display:flex;align-items:center;gap:14px;min-width:0;}
.dsh-ppt-status-info>span{white-space:nowrap;}
.dsh-ppt-zoom-controls{display:flex;align-items:center;gap:1px;flex:none;}
.dsh-ppt-zoom-controls .dsh-ppt-ui-button{height:24px;min-width:24px;font-size:11px;padding:0 5px;}
.dsh-ppt-zoom-controls .dsh-ppt-ui-icon{height:14px;width:14px;}
.dsh-ppt-zoom-input{position:relative;display:flex;align-items:center;justify-content:center;gap:2px;width:61px;color:var(--ppt-text);}
.dsh-ppt-workspace .dsh-ppt-zoom-error{position:absolute;right:0;bottom:30px;width:192px;padding:8px 10px;box-sizing:border-box;border:1px solid var(--ppt-danger,#c43838);border-radius:6px;background:var(--ppt-raised);color:var(--ppt-danger,#c43838);font:12px/1.5 var(--ppt-ui-font);z-index:50;}
.dsh-ppt-workspace .dsh-ppt-zoom-input input[aria-invalid=true]{border-color:var(--ppt-danger,#c43838);}
.dsh-ppt-zoom-input input{width:38px;height:22px;padding:1px 2px;border:1px solid transparent;border-radius:4px;background:transparent;color:inherit;text-align:right;font:12px var(--ppt-ui-font);font-variant-numeric:tabular-nums;}
.dsh-ppt-zoom-input input:focus{border-color:var(--ppt-accent);background:var(--ppt-soft);outline:0;}
.dsh-ppt-inline-review{height:40px;min-height:40px;padding:4px 16px;display:flex;align-items:center;gap:16px;background:color-mix(in srgb,var(--ppt-accent) 5%,var(--ppt-bg));
  border-bottom:1px solid color-mix(in srgb,var(--ppt-accent) 20%,var(--ppt-line));font:12px var(--ppt-ui-font);color:var(--ppt-muted);}
.dsh-ppt-inline-review>b{color:var(--ppt-text);font-weight:600;}
.dsh-ppt-segment{display:flex;align-items:center;border:1px solid var(--ppt-line);border-radius:6px;padding:2px;background:var(--ppt-bg);}
.dsh-ppt-segment button{height:24px;border:0;border-radius:4px;padding:0 10px;background:transparent;color:var(--ppt-muted);font:12px var(--ppt-ui-font);cursor:pointer;}
.dsh-ppt-segment button.is-on{background:color-mix(in srgb,var(--ppt-accent) 10%,transparent);color:var(--ppt-accent);}
.dsh-ppt-workspace-diagnostics-back{position:absolute;inset:0;z-index:100;background:rgba(10,15,25,.28);display:flex;align-items:center;justify-content:center;padding:24px;}
.dsh-ppt-workspace-diagnostics{display:flex;flex-direction:column;width:min(680px,100%);max-height:calc(100% - 24px);padding:20px;border:1px solid var(--ppt-line);border-radius:12px;background:var(--ppt-raised);box-shadow:0 16px 48px rgba(0,0,0,.18);}
.dsh-ppt-diagnostics-head{display:flex;align-items:center;justify-content:space-between;gap:12px;}
.dsh-ppt-diagnostics-head h2{font-size:16px;font-weight:600;margin:0;}
.dsh-ppt-workspace-diagnostics>p{color:var(--ppt-muted);font-size:12px;line-height:1.6;}
.dsh-ppt-workspace-diagnostics pre{overflow:auto;min-height:80px;padding:12px;border:1px solid var(--ppt-line);border-radius:6px;background:var(--ppt-soft);font:11px/1.6 ui-monospace,Consolas,monospace;white-space:pre-wrap;overflow-wrap:anywhere;}
.dsh-ppt-diagnostics-actions{display:flex;justify-content:flex-end;gap:8px;margin-top:8px;}
.dsh-ppt-workspace .dsh-ppt-welcome{font-family:var(--ppt-ui-font);gap:12px;}
.dsh-ppt-workspace .dsh-ppt-welcome b{font-size:20px;font-weight:600;color:var(--ppt-text);}
.dsh-ppt-workspace .dsh-ppt-welcome p{font-size:13px;color:var(--ppt-muted);max-width:420px;line-height:1.6;}
.dsh-ppt-workspace .dsh-ppt-loading{background:color-mix(in srgb,var(--ppt-stage) 68%,transparent);color:var(--ppt-text);padding:24px;}
.dsh-ppt-progress-card{display:flex;align-items:center;gap:14px;max-width:min(440px,100%);padding:20px 24px;border:1px solid var(--ppt-line);border-radius:12px;background:var(--ppt-raised);box-shadow:0 8px 30px rgba(0,0,0,.1);box-sizing:border-box;}
.dsh-ppt-progress-card>div{min-width:0;}
.dsh-ppt-progress-card b{display:block;max-width:320px;overflow:hidden;text-overflow:ellipsis;white-space:nowrap;color:var(--ppt-text);font:600 13px/1.5 var(--ppt-ui-font);}
.dsh-ppt-progress-card p{margin:4px 0 0;color:var(--ppt-muted);font:12px/1.5 var(--ppt-ui-font);min-height:18px;}
.dsh-ppt-progress-card .dsh-ppt-spinner{width:18px;height:18px;flex:none;border-color:color-mix(in srgb,var(--ppt-accent) 20%,transparent);border-top-color:var(--ppt-accent);}
.dsh-ppt-workspace .dsh-ppt-el.is-ai-changed{animation:dshPptWorkspaceChanged 600ms ease-out 1;}
@keyframes dshPptWorkspaceChanged{from{background-color:rgba(80,102,237,.16)}to{background-color:transparent}}
@container(max-width:1120px){
  .dsh-ppt-workspace-body>.dsh-ppt-thumbs{display:none;}
  .dsh-ppt-pages-wide{display:none;}.dsh-ppt-pages-compact{display:inline-flex;}
  .dsh-ppt-workspace-body.has-page-drawer>.dsh-ppt-thumbs{display:flex;position:absolute;inset:0 auto 0 0;z-index:33;max-width:80%;}
  .dsh-ppt-toolbar-hint{display:none;}
}
@container(max-width:900px){
  .dsh-ppt-workspace-side{position:absolute;right:0;top:0;bottom:0;max-width:calc(100% - 96px);min-width:0;width:300px;
    box-shadow:-8px 0 28px rgba(0,0,0,.1);animation:dshPptWorkspaceDrawer 180ms ease-out;}
  .dsh-ppt-document-title{gap:8px;}.dsh-ppt-save-state{font-size:11px;}
  .dsh-ppt-inline-review>span{display:none;}
}
@container(max-width:600px){
  .dsh-ppt-header-actions .dsh-ppt-history-tool,.dsh-ppt-header-actions .dsh-ppt-ui-divider{display:none;}
  .dsh-ppt-compact-history{display:block;}
  .dsh-ppt-workspace-menu{right:8px;}
  .dsh-ppt-workspace-header{padding:0 10px;gap:8px;}.dsh-ppt-save-state{display:none;}
  .dsh-ppt-workspace-toolbar{padding:4px 8px;gap:4px;}.dsh-ppt-canvas-tools kbd{display:none;}
  .dsh-ppt-canvas-tools .dsh-ppt-tool-label{display:none;}.dsh-ppt-render-state,.dsh-ppt-status-hint{display:none;}
}
@keyframes dshPptWorkspaceDrawer{from{opacity:0;transform:translateX(12px)}to{opacity:1;transform:translateX(0)}}
@media(prefers-reduced-motion:reduce){
  .dsh-ppt-workspace-menu,.dsh-ppt-workspace-side,.dsh-ppt-ui-spinner,.dsh-ppt-workspace .dsh-ppt-el.is-ai-changed{animation:none!important;}
  .dsh-ppt-ui-button,.dsh-ppt-annotation-card,.dsh-ppt-annotation-pin-dot,.dsh-ppt-workspace .dsh-ppt-thumbpage{transition:none!important;}
  .dsh-ppt-workspace .dsh-ppt-spinner{animation:none!important;}
}
`

export { CSS }
