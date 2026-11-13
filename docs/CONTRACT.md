# dsh-ppt-canvas — 冻结契约 (v1)

本文件是三个实现面之间**唯一**的接口权威。任何一方改动这里的内容，必须先改本文件。

- **Host engine**（`host/`）：读/写 `.pptx`、生成渲染模型、应用补丁、维护修订历史。
- **Host API**（`host/api.js` + `host/tools.js`）：HTTP 路由与模型工具，是 Client 与 AI 的入口。
- **Client half**（`client/client.js`）：画布渲染、选择、指令输入、撤销重做 UI。

单位约定：JSON 里所有几何量都是 **px（96 DPI）**，`1 px = 9525 EMU`；旋转是**度**。
颜色统一用 `#RRGGBB`（不带 alpha）；`null` 表示"未显式设置 / 继承母版"。

---

## 1. Deck 文档模型（Host → Client）

```jsonc
{
  "file": "C:/path/to/Deck.pptx",   // 绝对路径
  "rev": 7,                          // 单调递增；每次成功写盘 +1
  "deckFingerprint": "<SHA256>",      // 当前完整 PPTX 字节的 SHA256，实际为 64 位小写十六进制
  "fileMtimeMs": 1791972496787,       // 打开时记录的磁盘 mtime；与 /api/status 的 mtimeMs
                                      // 不一致 = 文件被外部程序改过（客户端据此自动重载）
  "slideWidth": 960,                 // px
  "slideHeight": 540,
  "openedAt": 1760000000000,
  "media": {
    "image3": { "url": "/dsh-ppt/media/<deckKey>/image3.png", "mime": "image/png",
                "width": 800, "height": 450 }
  },
  "slides": [
    {
      "index": 0,                    // 0-based
      "id": "s1",                    // pptx 里的 slide part 名，稳定标识
      "name": "幻灯片 1",
      "background": "#FFFFFF",
      "shapes": [ /* Shape[] 见 §2 */ ]
    }
  ],
  "warnings": ["..."]                // 解析期降级说明，可选
}
```

## 2. Shape（画布元素 = 可选择组件）

```jsonc
{
  "id": "s1:5",          // `<slideId>:<shapeId>`；全局唯一、跨 rev 稳定
  "shapeId": "5",        // pptx `<p:cNvPr id="5">` 的 id，字符串
  "name": "Title 1",
  "kind": "text",        // text | shape | image | line | group | table | chart | media | unknown
  "type": 17,            // MSO_SHAPE_TYPE 数值（17=文本框, 1=自选图形, 13=图片, 14=占位符, 6=组合, 9=线, 19=表格, 3=图表）
  // z = 绘制顺序（paint order），0 = 画在最底下，越大越靠上。
  // 与 OOXML 的 p:spTree 子元素顺序【一致】：第一个可选子元素 = z 0（最底），最后一个 = 最顶。
  // （依据：python-pptx shapetree.py "The first shape in the sequence is the backmost in z-order
  //   and the last shape is topmost"，并用 LibreOffice 实际渲染取重叠像素复核过。）
  // Client 直接用它当 CSS z-index。
  "z": 3,
  "geometry": { "x": 60, "y": 40, "w": 840, "h": 120, "rotation": 0, "flipH": false, "flipV": false },
  "placeholder": null,   // 非占位符为 null，否则 { "idx": "0", "type": "title" }
  "style": {
    "fill": { "type": "solid", "color": "#1F4E79" },
    // type: solid | gradient | none | image | inherit
    // fill、渐变 stop 和 line 可包含 alpha: 0..1（仅解析显式 a:alpha）；缺省表示 1。
    // 颜色仍使用 #RRGGBB；修改工具的颜色参数不变，不新增透明度写入接口。
    "gradient": null,    // { "angle": 90, "stops": [{ "pos": 0, "color": "#FFFFFF", "alpha": 0.5 }, ...] }
    "line": { "color": "#333333", "width": 1, "dash": "solid" },   // 可为 null；显式 noFill 为 {type:"none",color:null,width:0,dash:"solid"}
    "shadow": false,
    "opacity": 1,        // 保留整体透明度字段；填充与描边分别使用其 alpha
    "cornerRadius": 0,   // px；roundRect/ellipse 的圆角半径，Client 用它做圆角
    "prst": "rect"       // a:prstGeom/@prst 原始值，诊断用
  },
  "text": {
    "plain": "季度复盘",                 // 全部段落文本拼接（AI 主要读这个）
    "align": "center",                  // left | center | right | justify | null
    "anchor": "middle",                 // top | middle | bottom | null（垂直对齐）
    "color": "#FFFFFF",                 // 形状级默认字色
    "fontSize": 32,                     // 形状级默认字号 px
    "bold": true, "italic": false, "fontFamily": "微软雅黑",
    "insets": { "left": 9.6, "top": 4.8, "right": 9.6, "bottom": 4.8 },  // px；a:bodyPr 的 lIns/tIns/rIns/bIns
    "autofit": "shape",                 // shape | norm | none | null（a:spAutoFit / a:normAutofit / a:noAutofit）
    "paragraphs": [
      { "level": 0, "align": "center",
        "lnSpc": 1.25,                  // 行距；倍数（lnSpcIsPx=false）或绝对 px（lnSpcIsPx=true）
        "lnSpcIsPx": false,
        "spaceBefore": null,            // 段前间距 px（a:spcBef/**a:spcPts**），没有就是 null
        "spaceBeforePct": null,         // 段前间距比例（a:spcBef/**a:spcPct**，0.2 = 20%）
        "spaceAfterPct": null,          // 段后间距比例（同上，相对字号）
        "spaceAfter": null,             // 段后间距 px（a:spcAft/a:spcPts）
        "indent": null,                 // 左缩进 px（a:pPr/@marL）
        "runs": [
        { "text": "季度复盘", "color": "#FFFFFF", "fontSize": 32, "bold": true,
          "italic": false, "fontFamily": "微软雅黑", "underline": false }
      ] }
    ]
  },
  // kind == "image" 时：
  "image": { "mediaId": "image3", "url": "/dsh-ppt/media/<deckKey>/image3.png",
             "crop": { "l": 0, "t": 0, "r": 0, "b": 0 } },
  "table": null,          // kind == "table"：{ "rows": 2, "cols": 3, "cells": [{ "r":0,"c":0,"text":"A" }] }
  "children": null        // kind == "group"：Shape[]（组合内元素，选择到组合即选中整体）
}
```

## 3. Client → Host 选择上下文（发给 AI 的原文）

客户端在用户点击「发送给 AI」时，把下面的对象 POST 给 `/dsh-ppt/api/context`，Host 保存为一次性上下文并返回 `requestId`。

```jsonc
{
  "requestId": "req_1729140000000_ab12",   // 客户端生成
  "deckRev": 7,
  "instruction": "把标题改成红色并右对齐",     // 用户自然语言指令原文
  "selectionMode": "multi",                 // single | multi | region
  "slideIndex": 0,
  "selectedIds": ["s1:5", "s1:7"],
  "elements": [ /* SelectionElement[] 见 §4，由客户端截取 */ ],
  "locale": "zh-CN",
  "createdAt": 1760000000000
}
```

### 3.1 区域框选上下文

`selectionMode: "region"` 表示按住左键绘制的截图区域，与普通元素多选分开。客户端必须提交当前 `deckFile`、`deckRev`、`deckFingerprint`、0 基 `slideIndex`、幻灯片坐标 `region` 和整页截图的元数据 `screenshot`。指纹取自截图对应的 Deck／`GET /api/status`，不能仅凭版本号复用旧截图。以下为 Host 规范化后的上下文示例（`<SHA256>` 为示意占位，实际须发送 Host 返回的完整指纹）：

```jsonc
{
  "requestId": "req_region_example",
  "deckFile": "C:/work/Deck.pptx",
  "deckRev": 7,
  "deckFingerprint": "<SHA256>",
  "instruction": "把红框中的标题改为品牌蓝",
  "selectionMode": "region",
  "requiresApproval": true,
  "slideIndex": 0,
  "slideId": "s1",
  "region": {
    "x": 240, "y": 108, "w": 480, "h": 216,
    "slideWidth": 960, "slideHeight": 540,
    "unit": "px",
    "normalized": { "x": 0.25, "y": 0.2, "w": 0.5, "h": 0.4 }
  },
  "screenshot": {
    "mime": "image/png",
    "width": 1600, "height": 900,
    "region": { "x": 400, "y": 180, "w": 800, "h": 360 },
    "renderedBy": "libreoffice"
  },
  "selectedIds": ["s1:5"],
  "elements": [ /* Host 按真实当前页重新计算，不采信客户端传入的元素 */ ],
  "locale": "zh-CN",
  "createdAt": 1760000000000
}
```

- `region` 原点为幻灯片左上角，单位为未缩放的 px（96 DPI），与 CSS 缩放和设备像素比无关。`w/h > 0`，矩形必须位于当前页内，全部数值必须有限。
- `screenshot` 是 LibreOffice 渲染的**完整当前页**，客户端在 PNG 上绘制红框及轻微半透明填充；不截取聊天栏或桌面。其宽高为正整数，均不超过 16384。
- 图片的 `x`、`w` 分别为对应幻灯片值乘以 `screenshot.width / slideWidth`；`y`、`h` 分别乘以 `screenshot.height / slideHeight`。Host 校验四个值的映射误差均不超过 2 个图片像素。`normalized` 由 Host 分别除以页宽／页高生成。
- Host 使用旋转后轴对齐外接矩形与框选区域相交的规则，计算当前页顶层元素的 `selectedIds/elements`。图片内部的文字不会因此变成可编辑文本；区域修改仍使用已有的元素级补丁。
- PNG 的 base64 **不放入上下文 JSON**，而是与指令通过同一次 `session.prompt` 发送，见 §8。上下文存储只保留截图元数据，继续遵守 512KB 上限。
- 区域请求绑定打开的文稿实例、原始字节、`deckFingerprint` 和版本。指纹按当前完整 PPTX 字节计算；即使撤销后走入另一个内容不同、`rev` 相同的分支，旧截图也不能被接受。未知请求、切换文稿、外部修改、撤销分支或任何改变源内容的操作都会使旧请求失效。AI 补丁只能引用该请求授权的 `selectedIds`。

## 4. SelectionElement（选中元素及其属性，含位置/尺寸/样式/层级/文本）

```jsonc
{
  "id": "s1:5",
  "name": "Title 1",
  "kind": "text",
  "z": 3,
  "geometry": { "x": 60, "y": 40, "w": 840, "h": 120, "rotation": 0 },
  "style": { "fill": { "type": "solid", "color": "#1F4E79" },
             "line": null, "opacity": 1 },
  "text": { "plain": "季度复盘", "fontSize": 32, "color": "#FFFFFF",
            "bold": true, "align": "center", "fontFamily": "微软雅黑" },
  "image": null
}
```

## 5. Patch（AI 产出的修改方案）

```jsonc
{
  "summary": "把标题改红并右对齐",       // 必填，一句话说明
  "ops": [
    { "op": "setText",     "id": "s1:5", "paragraphs": [ { "runs": [ { "text": "季度复盘" } ] } ] },
    { "op": "setTextStyle","id": "s1:5", "color": "#D93025", "bold": true, "fontSize": 34,
                           "align": "right", "fontFamily": "微软雅黑", "italic": false, "underline": false },
    { "op": "setFill",     "id": "s1:5", "color": "#FFF2CC" },
    { "op": "setLine",     "id": "s1:5", "color": "#D93025", "width": 2, "dash": "solid" },
    { "op": "setGeometry", "id": "s1:5", "x": 60, "y": 40, "w": 840, "h": 120, "rotation": 0 },
    { "op": "move",        "id": "s1:5", "dx": 20, "dy": -10 },
    { "op": "resize",      "id": "s1:5", "dw": 100, "dh": 0 },
    { "op": "align",       "ids": ["s1:5","s1:7"], "mode": "left" },   // left|hcenter|right|top|vcenter|bottom|distributeH|distributeV
    { "op": "setZ",        "id": "s1:5", "z": 9 },
    { "op": "bringToFront","id": "s1:5" },
    { "op": "sendToBack",  "id": "s1:5" },
    { "op": "remove",      "id": "s1:5" },
    { "op": "duplicate",   "id": "s1:5", "dx": 20, "dy": 20 }
  ]
}
```

**规则**

1. `ops` 至少 1 条；每条 `op` 必须属于上表；未知 op → 校验失败。
2. `id` 必须存在于当前 deck；`align` 的 `ids` 至少 2 个。
3. 颜色只接受 `#RRGGBB`；`fontSize`/`width`/`x`… 必须是有限数；越界（负尺寸）→ 校验失败。
4. `move`、`resize`、`duplicate` 等相对或新增操作不可任意重放。区域方案的同一 `requestId` 重复确认返回首次结果，不重复执行补丁。
4b. `setZ` 的 `z` 是**绘制顺序**（0 = 最底，越大越靠上），与 `p:spTree` 子元素顺序一致。`bringToFront` = 移到最后一个子元素位置；`sendToBack` = 插到 `p:nvGrpSpPr`/`p:grpSpPr` 之后的第一位。
5. 校验先于写入：任何一条 op 失败 → 整个 patch 不落盘，返回 `validationFailed` 与逐条原因。

## 6. HTTP API（Host，同源，前缀 `/dsh-ppt`）

所有响应：`{ "ok": true, "value": <T> }` 或 `{ "ok": false, "error": { "code": "...", "message": "...", "details": {...} } }`。

错误码与 HTTP 状态：

| code | HTTP | 含义 |
|---|---|---|
| `badRequest` | 400 | 参数/JSON 非法（POST 还要求 `content-type: application/json`，否则 415） |
| `forbiddenOrigin` | 403 | `Origin` 不在白名单（`dsh-app://*` 或 loopback）；CSRF 防护 |
| `notFound` | 404 | 文件/元素/媒体不存在 |
| `noDeck` | 409 | 还没有打开任何演示文稿 |
| `validationFailed` | 422 | 补丁校验失败，`details.violations` 逐条给出 |
| `staleRev` | 409 | 指令捕获后**宿主内存**里的 rev 变了（重新发送即可） |
| `staleFile` | 409 | **磁盘文件被外部程序改过**（如 PowerPoint 保存）；写入已中止，请重载 |
| `staleDeck` | 409 | 排队期间**文档被切换**；本次写入已放弃 |
| `nothingToUndo` / `nothingToRedo` | 409 | 撤销/重做栈空 |
| `ioFailed` | 500 | 读写磁盘失败 |
| `internal` | 500 | 未分类 |
| `rendererMissing` / `renderFailed` | 500 | 精确渲染失败（未装 LibreOffice、转换失败） |

| method | path | body | value |
|---|---|---|---|
| POST | `/dsh-ppt/api/open` | `{ "path": "D:/x.pptx", "createDemo": false }` | `Deck`(§1) |
| POST | `/dsh-ppt/api/demo` | `{ "dir": "D:/tmp" }`（可省） | `Deck` |
| POST | `/dsh-ppt/api/files` | `{ "importId"?: "import_...", "files": [{ "name": "x.pptx", "content": "<base64>" }] }` | `Deck`（持久导入副本；见 §11） |
| POST | `/dsh-ppt/api/deck` | `{ "force": true }`（可省；force 才重读磁盘） | `Deck` |
| POST | `/dsh-ppt/api/close` | — | `{ ok }` |
| GET  | `/dsh-ppt/api/status` | — | `{ file, rev, deckFingerprint, mtimeMs, openedMtimeMs, changed, renderToken }` |
| GET  | `/dsh-ppt/api/render?page=N&w=1600` | — | `image/png`（LibreOffice 精确渲染） |
| GET  | `/dsh-ppt/api/requests` | — | 诊断：最近请求 + `health`（工具注册状态） |
| POST | `/dsh-ppt/api/context` | §3 | `{ "requestId": "...", "context": <原文> }` |
| GET  | `/dsh-ppt/api/context?requestId=...` | — | `{ "context": <原文>, "consumed": bool }` |
| POST | `/dsh-ppt/api/apply` | `{ "patch": §5, "dryRun": true, "requestId": "..." }`（`source` 目前**被忽略**，仅为兼容保留） | `ApplyResult` |
| GET  | `/dsh-ppt/api/proposal?requestId=...` | — | `Proposal`，区域请求的待确认状态与候选 Deck |
| POST | `/dsh-ppt/api/confirm` | `{ "requestId": "..." }` | `ApplyResult`；用户确认后才提交候选 |
| POST | `/dsh-ppt/api/discard` | `{ "requestId": "..." }` | `Proposal`；放弃待确认方案，不写文稿 |
| POST | `/dsh-ppt/api/undo` | `{ "steps": 1 }` | `Deck` |
| POST | `/dsh-ppt/api/redo` | `{ "steps": 1 }` | `Deck` |
| GET  | `/dsh-ppt/api/history` | — | `{ "rev": 7, "canUndo": true, "canRedo": false, "entries": [...] }` |
| GET  | `/dsh-ppt/media/<deckKey>/<mediaId>.<ext>` | — | 二进制图片 |
| GET  | `/dsh-ppt/api/selftest` | — | 引擎自检报告 |

```jsonc
// ApplyResult
{
  "applied": true,
  "dryRun": false,
  "rev": 8,
  "summary": "把标题改红并右对齐",
  "changedIds": ["s1:5"],
  "ops": [ { "op": "setTextStyle", "id": "s1:5", "status": "applied", "note": null } ],
  "warnings": [ { "code": "textOverflow", "id": "s1:5", "message": "文本可能溢出形状" } ],
  "deck": { /* 仅 dryRun=false 时附带新 Deck */ }
}
```

区域请求调用 `apply` 且 `dryRun=false` 时返回待确认结果，不直接保存：

```jsonc
{
  "applied": false,
  "dryRun": false,
  "pendingApproval": true,
  "requestId": "req_region_example",
  "rev": 7,                       // 仍为原文稿版本
  "summary": "将区域内标题改为品牌蓝",
  "changedIds": ["s1:5"],
  "ops": [ /* 校验过的操作结果 */ ],
  "warnings": [],
  "deck": null
}
```

`Proposal` 为 `{ status, requestId, baseRev, summary, changedIds, ops, warnings, deck }`；状态为 `waiting | ready | applied | discarded | stale`。`ready` 时 `deck` 为候选模型；`applied` 时 `deck` 为实际保存后的模型，另带最终 `rev`，便于确认响应丢失时恢复；其他状态为 `null`。

原件截图使用 `/dsh-ppt/api/render?page=N&w=1600&file=...&rev=N&fp=<deckFingerprint>&t=<renderToken>`，其中 `fp` 为原件内容指纹。候选精确预览在该地址加 `requestId=...`，`rev` 使用方案的 `baseRev`，`fp` 仍使用**截图时原件的指纹**，不能改用候选 Deck 自身的 `deckFingerprint`。渲染接口接受可选 `file`、`rev`、`fp` 约束；区域截图与候选预览应携带全部约束，渲染前后均校验文稿和内容绑定，避免同版本号下内容已经改变却返回旧图。

确认只通过 HTTP 界面动作提交，不提供模型确认工具。确认时重新验证文稿与源字节，在写队列内提交预览对应的候选内容；成功后重复确认不重复写入。确认前，源文稿及撤销历史不变；放弃或过期方案不能再确认。`dryRun=true` 仍仅执行校验，不代表生成了真实候选预览。

## 7. Host 模型工具（AI 调用）

| 工具 | 参数 | 返回 |
|---|---|---|
| `ppt_canvas_open` | `{ "path": string }` | `{ file, rev, slideCount, slideSize: {w,h}, shapes: [{index,name,shapeCount}] }` |
| `ppt_canvas_context` | `{ "requestId": string }` | `{ context: §3 的完整上下文, guidance: 生成 patch 的提示 }` |
| `ppt_canvas_apply` | `{ "patch": §5, "dryRun"?: boolean, "requestId"?: string }` | `ApplyResult`（不带 deck）；区域请求必须携带有效 `requestId`，返回待确认方案 |
| `ppt_canvas_history` | `{ "action": "undo"\|"redo"\|"status", "steps"?: number }` | `Deck` 摘要 / 历史状态 |

## 8. 客户端动作语义

- **选择**：普通模式中点击元素 = 单选；`Shift/Ctrl/Cmd + 点击` = 增删多选；空白处拖拽 = 元素框选（相交即选中）；点击页面缩略图左上角 = 整页选中。
  区域模式用覆盖在整页上的交互层接收左键拖动，可从任意元素上开始，不触发元素移动或文字编辑；反向拖动会规范为正宽高矩形，越界部分限制到页内。发送上下文时普通选择使用 `single/multi`，区域模式使用 `region`。
- **高亮**：选中 = 2px 主色描边 + 8% 主色填充 + 四角把手；悬停 = 1px 虚线；AI 刚改动的元素 = 3 秒淡黄色 `#FFE58F` 呼吸高亮
  （客户端通过**自己 diff 前后两份 Deck** 得出改动集合 —— AI 走宿主工具写文件，客户端拿不到 apply 的 `changedIds`）。
- **指令**：`Enter` = **发送**；`Shift + Enter` = 换行；`Ctrl/Cmd + Enter` = 也发送。
  待发列表用「加入待发」按钮显式添加（用户明确要求 Enter 的优先级高于加入待发）。
  发送链路是 `sessions.retain(id,{source})` → `reference.ready` → `binding.session.prompt(content, 'queue', signal?, requestId?)` → `reference.release()`。
- **区域图片发送**：`content` 在同一次提交中包含文字指令和 `{ type: 'image', mediaType: 'image/png', data: '<纯base64>', name?: string }`。`data` 不带 `data:image/...;base64,` 前缀，也不使用 `image_url`。文字中同时给出页号、两套区域坐标及工具取回上下文所用的 `requestId`。
  客户端调用 `promptTo(text, sessionId, images=[])`；图片先做编码、格式、数量及体积检查，有宿主 `imageLimits` 投影时遵守其更小限制。会话自愈重试保留相同图片与指令。截图失败或图片被拒绝时不降级为纯文字发送，保留草稿并显示原因。
- **依赖与模型**：区域截图要求可用 LibreOffice；模型必须支持图片输入。宿主返回 `session/attachment-invalid` 且 `details.reason=MODEL_DOES_NOT_SUPPORT_IMAGES` 时提示在 DSH 中切换支持图片的模型，不将失败显示为已发送成功。
- **区域预览**：AI 生成候选后显示修改清单与候选预览；用户确认才保存，放弃不改文件。切换页面／文稿需重新框选，源文稿被改动时旧方案失效。
- **撤销/重做**：`Ctrl+Z` / `Ctrl+Shift+Z` 走 Host 历史（写盘级），本地乐观预览在写盘成功后以 Host 返回的 Deck 为准（三方同步以 Host 为唯一权威）。
- **同步**：写盘成功后 Client 必须用返回的 Deck 覆盖本地模型；`rev` 不一致时以 Host 的 `rev` 为准并丢弃本地乐观状态。
- **外部改动**：Client 轮询 `GET /api/status`，`changed=true`（磁盘 mtime 变了，例如 PowerPoint 保存过）时**自动重载**；就地编辑中只提示不打断。


## 9. 错误处理

| 场景 | 表现 |
|---|---|
| 未打开文件 | 画布显示「打开 PPTX」空态，指令框禁用 |
| 指令发送时无会话 | 提示「当前会话不可用」，保留指令草稿 |
| 区域截图失败／缺少 LibreOffice | 不发送指令，显示截图失败原因并保留修改要求 |
| 模型不支持图片 | 显示切换图片模型的提示，保留截图与指令，不退为纯文字 |
| 区域方案待确认 | 显示候选预览与变更清单，原文件不动 |
| 区域请求或方案过期 | 拒绝确认，提示重新框选并发送，避免误写其他文稿 |
| patch 校验失败 | 卡片显示逐条原因，画布不动，指令可重发 |
| 写盘失败（文件被占用等） | Toast + 保留 patch，提供「重试」 |
| AI 未产出 patch | 显示「AI 未返回修改方案」，提供「重试 / 手动改」 |
| rev 冲突 | 提示「文件已被其他程序修改」，提供「重新载入」 |

## 10. 编号批注与跨页批次（`selectionMode: "annotations"`）

本节扩展 §3、§5–8，不替换旧的 `single`、`multi` 和 `region` 协议。普通元素选择与旧区域请求继续使用原有字段、工具名和 HTTP 地址；只有 `selectionMode: "annotations"` 使用下述逐条授权、结果和整批确认规则。编号批注是插件的本地修改要求，不是 PowerPoint 文件中的原生评论。

### 10.1 本地草稿与稳定身份

客户端草稿 `AnnotationDraft`：

```jsonc
{
  "annotationId": "ann_example_a",       // 稳定身份；操作和结果按它关联，不按显示编号关联
  "number": 1,                           // 当前一轮内的正整数显示编号
  "slideId": "s1",                       // 来自当前 Deck；切页或重排时不改成页面数组下标
  "target": {
    "kind": "element",
    "elementId": "s1:5",
    "point": { "x": 120, "y": 60 }       // 可选：对象内的定位点，原始幻灯片 px
  },
  "instruction": "精简这一处标题，保留字号与对齐方式",
  "status": "draft",                     // draft | review | unanchored
  "included": true,                      // 是否勾选进入下一批；false 的草稿仍保留
  "anchorSignature": "<客户端内容签名>"    // 本地复核依据，不是文稿 SHA-256，也不是 Host 授权
}
```

区域目标为 `target: { "kind": "region", "rect": { "x": 60, "y": 200, "w": 400, "h": 120 } }`。所有定位值使用原始幻灯片 px，与 CSS zoom 和设备像素比无关。

- 新批注取得稳定 `annotationId` 与递增 `number`；删除、切页、编辑要求不会重排其余编号。同一对象已有草稿时再次点选会定位到该条，不另建一个重复对象批注。
- `draft` 可发送；对象内容变化时标记 `review`，目标不存在时标记 `unanchored`。对象批注的内容签名不包含几何位置，因此对象正常移动不会自动变成失效目标；区域批注比较该页形状内容。复核或重新定位后才能再次发送。
- `activeAnnotationId` 表示当前定位条目，`editingAnnotationId` 表示正在输入的条目，`reanchorAnnotationId` 表示等待重新定位的条目。它们是界面状态，不参与 Host 授权。
- `Ctrl/Cmd+Enter` 只完成当前批注，不发送给 AI。显式完成一条空白要求会移除该条空草稿。
- 发送只收集 `instruction.trim()` 非空且 `included !== false` 的条目；若其中存在待复核或失效目标，保留草稿并拒绝发送。整批保存后移除已提交条目，未勾选条目继续保留；没有剩余草稿时，新一轮编号重新从 1 开始。

### 10.2 前端冻结批次

点击统一发送后，客户端在截图和模型请求开始前建立 `state.annotationBatch`：

```jsonc
{
  "id": "batch_example",
  "file": "C:/work/Deck.pptx",
  "rev": 7,
  "fingerprint": "<原件 SHA-256>",
  "annotations": [ /* 本批 AnnotationDraft 的深拷贝 */ ],
  "createdAt": 1791972496787,
  "requestId": "req_batch_example"        // 上下文提交成功后补入
}
```

这是本批要求的逻辑冻结快照，不是后续可编辑草稿的引用。存在批次时，新增、删除、改要求、勾选和重定位均锁定；仍可切页、缩放和平移浏览。`pendingRequestId` 用于恢复查询，`aiPhase` 表示真实处理阶段；`proposal` 表示 Host 返回的结果。未收到方案而等待超时后，批次仍冻结，用户可以继续等待或停止本批请求，不能在原请求上悄悄替换要求。

`proposal.status === "ready"` 时，主画布用 `previewMode: "before" | "after"` 展示同一批次的前后状态；`previewReady === false` 时不允许确认。停止或放弃后解除冻结并保留要求；已经保存成功的请求即使确认响应丢失，也按 `applied` 回执恢复，不能当作“尚未修改”。

### 10.3 上下文与截图映射

继续向 `POST /dsh-ppt/api/context` 提交 JSON；以下示例有同一页上的两条批注，因此只需一张整页截图。示例对象 ID 必须替换为当前 Deck 中的真实 ID，指纹必须使用截图对应的真实原件指纹。

```jsonc
{
  "requestId": "req_batch_example",
  "deckFile": "C:/work/Deck.pptx",
  "deckRev": 7,
  "deckFingerprint": "<原件 SHA-256>",
  "selectionMode": "annotations",
  "requiresApproval": true,
  "annotations": [
    {
      "annotationId": "ann_example_a", "number": 1, "slideId": "s1",
      "instruction": "精简这一处标题，保留字号与对齐方式",
      "target": { "kind": "element", "elementId": "s1:5", "point": { "x": 120, "y": 60 } },
      "screenshotId": "page_s1"
    },
    {
      "annotationId": "ann_example_b", "number": 2, "slideId": "s1",
      "instruction": "把这一区域中的说明文字改成品牌蓝",
      "target": { "kind": "region", "rect": { "x": 60, "y": 200, "w": 400, "h": 120 } },
      "screenshotId": "page_s1"
    }
  ],
  "screenshots": [
    {
      "screenshotId": "page_s1", "slideId": "s1", "imageIndex": 1,
      "width": 1920, "height": 1080, "mime": "image/png", "renderedBy": "libreoffice",
      "markers": [
        { "annotationId": "ann_example_a", "number": 1, "rect": { "x": 120, "y": 80, "w": 1680, "h": 240 } },
        { "annotationId": "ann_example_b", "number": 2, "rect": { "x": 120, "y": 400, "w": 800, "h": 240 } }
      ]
    }
  ]
}
```

示例按 960×540 的原始页面和 §2 中标题对象的几何构造；截图放大两倍。跨页批次在 `screenshots` 中为每个涉及的页面增加一项，每页只允许一张整页图。规则如下：

- `annotationId` 在批内唯一，`number` 在批内唯一且为正整数。`slideId`、对象目标必须属于当前原件；对象目标只授权该对象，区域目标由 Host 按真实形状几何重新计算相交对象。
- `screenshotId`、截图的 `slideId`、`imageIndex` 均不得重复。`imageIndex` 从 **1** 开始，是同一次模型提交中第几张图片，**不是页码，也不是包含文字的 content 数组下标**。其取值组成 `1..screenshots.length`，Host 按此排序。客户端 `images` 必须以相同顺序发送。
- `markers[].rect` 使用**截图像素**；`target.rect`、对象定位点与 Host 计算的 `bounds` 使用**原始幻灯片 px**。矩形必须是页面或图片内的非空有限矩形。截图像素矩形须与原始 `bounds` 按图片/幻灯片尺寸换算后的值匹配，每个字段容许最多 2 个图片像素的误差。
- 每条批注恰好对应一个标记；标记的 `annotationId`、`number`、所属截图须与该条要求一致，不得有游离标记或没有批注引用的截图。对象标记采用裁切到页内的旋转轴对齐包围框；区域标记采用其原始区域。
- 图片必须是 LibreOffice 生成的整页 PNG。编号和框线只是定位标记，不属于幻灯片内容；标记颜色不承担协议语义。
- JSON 只保存图片尺寸、来源、标记和映射。`screenshots` 不允许包含 `data`、`base64`、`content`、`dataUrl`；PNG 字节通过 §8 的同一次 `promptTo(text, sessionId, images)` 发送，图片对象仍为 `{ mediaType: "image/png", data: "<纯base64>", name?: string }`。

Host 验证原件字节与指纹后规范化上下文，为每条批注补入 `slideIndex`（0 基）、`bounds` 和该条权威 `selectedIds`；顶层 `selectedIds`、`elements` 是所有批注授权对象的去重并集。Host 不信任客户端提供的对象列表，并深拷贝规范化结果，后续修改前端对象不能扩大既有授权。

### 10.4 资源预算

| 资源 | 当前上限与超限行为 |
|---|---|
| 一批涉及页面 / 图片 | 1–4 页，每页一张；超过 4 页需重新勾选本批范围，不自动拆批、不丢弃其余草稿 |
| 每张 PNG | 解码后最多 10 MiB |
| 同一次提交的全部图片 | 解码后合计最多 20 MiB |
| 上下文 JSON | 输入与 Host 规范化后各最多 512 KiB（UTF-8 字节数）；规范化后可能因真实对象数据较多而被拒绝 |
| 截图像素尺寸 | 每边为 1–16384 的整数；附件还须满足前述字节预算 |

宿主会话 `imageLimits` 提供更小的图片数量、单图或整条消息体积限制时，采用更小限制。截图失败、图片超限或模型不支持图片时，整批不退化为纯文字提交；保留草稿并显示原因。上限是拒绝边界，不是吞掉某条要求或静默压缩文字的理由。

### 10.5 模型输出与每条授权

模型继续调用 `ppt_canvas_context(requestId)` 读取权威上下文，然后通过 `ppt_canvas_apply` 一次提交整个批次。该批次的 `patch` 扩展为：

```jsonc
{
  "summary": "精简标题并统一说明文字颜色",
  "ops": [
    { "annotationId": "ann_example_a", "op": "setText", "id": "s1:5", "paragraphs": [{ "runs": [{ "text": "季度复盘" }] }] },
    { "annotationId": "ann_example_b", "op": "setTextStyle", "id": "s1:7", "color": "#2563EB" }
  ],
  "annotationResults": [
    { "annotationId": "ann_example_a", "status": "changed" },
    { "annotationId": "ann_example_b", "status": "changed" }
  ]
}
```

- 每个 `op` 必须携带本批有效 `annotationId`；普通操作的 `id` 或 `align.ids` 中**每一个对象**都必须来自该条批注自己的 `selectedIds`。顶层并集不是任意一条批注的授权范围，不得借用另一条批注的对象。
- 操作能力、数值与颜色校验仍沿用 §5，不新增任意 OOXML、任意脚本或按图片猜测对象 ID 的入口。
- `annotationResults` 必须为上下文中每个 `annotationId` **恰好**返回一个结果，不得漏报、重复或夹带别的批注。有效状态为 `changed | unchanged | unsupported`，可附字符串 `reason`。
- `changed` 必须至少有一个属于该条批注的操作；`unchanged`、`unsupported` 不得携带该条的修改操作。客户端展示 `reason`；`unsupported` 没有说明时，Host 补用通用能力限制说明。
- 本模式允许 `ops: []` 用于说明整批没有改动，这是 §5“至少一条操作”的模式特例；它返回 `blocked/noChanges`，不能伪装成有可保存的方案。
- Host 先验证逐条归属与结果一致性，再剥离 `annotationId` 交给原写入引擎；返回的操作结果会补回各自 `annotationId`。任一非法操作使整批 `validationFailed`，不部分保存。

### 10.6 `ready`、`blocked` 与冲突结果

`ApplyResult` / `Proposal` 在批次模式增加：

```jsonc
{
  "status": "blocked",
  "requestId": "req_batch_example",
  "baseRev": 7,
  "annotationResults": [ /* 每条批注的完整结果 */ ],
  "issues": [
    {
      "annotationIds": ["ann_example_a", "ann_example_b"],
      "code": "annotationConflict",
      "message": "同一对象被要求设置为不同值，请调整相关批注。"
    }
  ],
  "affectedSlideIds": ["s1"],
  "slideIds": ["s1"],                    // 与 affectedSlideIds 相同，兼容别名
  "deck": null
}
```

`affectedSlideIds` 由实际操作归属计算，不等于本批全部涉及页面。批次状态为 `waiting | ready | blocked | applied | discarded | stale`；旧区域协议不新增逐条批注字段的必填要求。

- 无冲突且可生成候选时：`apply` 返回 `status: "ready"`、`applied: false`、`pendingApproval: true`、原件 `rev` 和 `deck: null`；通过 GET `proposal` 取得候选 Deck 和逐条结果。
- 能力不足、跨批注操作冲突或没有实际操作时：返回 `status: "blocked"`、`applied: false`、`pendingApproval: false`、`deck: null`，并保留完整 `annotationResults` 与 `issues`。`blocked` 不是成功修改，也不是可确认的候选；整批没有写盘或新增撤销记录。
- 当前 `issues.code` 包含 `unsupportedAnnotation`、`annotationConflict`、`noChanges`。冲突检查覆盖跨批注对同一字段设置不同值、相对几何操作的执行依赖、对象删除/复制影响其他要求，以及同页层级调整间的依赖。同一条批注内部仍遵守原写入引擎的操作顺序。
- 遇到 `blocked`，用户可以查看逐条原因，放弃本批候选、调整草稿后重新提交。不得绕过缺失项，仅保存“看起来成功”的条目。GET `proposal` 的 `ready`/`blocked` 在源文稿不再匹配时会转为 `stale`。
- `dryRun: true` 仍不生成可确认候选；发现上述问题时返回 `blocked` 和逐条原因，普通操作非法仍返回 `validationFailed`。

### 10.7 不可变原件绑定、确认与撤销

批次沿用 §6 的 `context → apply → proposal → confirm/discard` 地址与既有四个模型工具，不新增模型确认工具。

1. Host 接收上下文时校验当前文稿路径、`deckRev`、原件 SHA-256 指纹和磁盘精确字节，绑定当时的 `OpenDeck` 与源 buffer。对象授权、截图和要求属于这一固定版本；相同 `rev` 不代表可以复用不同内容的原件。
2. AI 生成的是一个整批候选字节流，所有有效批注一起形成一份候选。`ready` 前后都不写原件或撤销历史；同一请求已有 `ready` 时，完全相同的补丁返回原候选，另一份补丁不能覆盖正在审阅的候选。
3. 候选预览使用 §6 的 `render` 约束和 `requestId`，`fp` 仍是**原件**指纹。渲染前后验证源版本与候选身份，不能把候选指纹当作原件指纹。
4. 用户通过 HTTP `confirm` 确认后，Host 在串行写队列中再次检查上下文与磁盘字节，提交**实际预览的同一份候选 buffer**，不重新运行模型或重新计算补丁。正常成功时原件只增加一次修订，并记录一个整批撤销点；一次撤销恢复整批前的完整字节，重做恢复整批后的字节。
5. 待确认、冲突、过期或放弃的方案不能被当作已保存。停止/放弃与确认进入同一写队列；若确认已完成，`discard` 返回 `applied`，不得再提示“原文件未修改”。
6. 同一宿主仍保留上下文和回执时，重复确认返回首次提交结果，不重放相对操作。确认响应丢失时，客户端查询 `proposal` 的 `applied` 状态、最终 `rev` 与已保存的 Deck，再刷新历史。
7. 极端情况下文件已保存但撤销快照记录失败，严格确认路径返回 `warnings[].code: "historyUnavailable"`。客户端必须说明“已保存但暂不能撤销”；不能承诺该次仍可一步撤销，也不能把已写文件伪报为未修改。

Host 上下文和候选在内存中：未终结请求约 30 分钟后失效，上下文缓存最多 64 项；候选还受最多 4 份和合计 160 MiB 的内存预算约束，旧候选可能转为 `stale`。宿主重启或缓存驱逐后，不能仅凭客户端持久化的 `requestId` 宣称已恢复候选或确认回执。

### 10.8 本机恢复与已完成批次记录的边界

当前客户端使用当前浏览器配置中的 `localStorage`，以 `dsh_ppt_annotations_v2:<文稿路径键>` 保存如下记录：

```jsonc
{
  "version": 2,
  "fingerprint": "<上次保存本地草稿时的原件指纹>",
  "annotations": [ /* 当前 AnnotationDraft[] */ ],
  "nextNumber": 3,
  "archives": [
    {
      "id": "batch_completed", "at": 1791972496787,
      "annotations": [ /* 当时提交的冻结要求 */ ],
      "results": [ /* 当时的 annotationResults */ ],
      "summary": "上轮修改摘要"
    }
  ],
  "batch": null,                           // 或本地冻结 Batch 元数据
  "pendingRequestId": null                 // 仅存在未结束批次时保留
}
```

- 草稿订阅以约 200ms 合并持久化，完成输入或流程收尾时也保存；页面隐藏、离开或卸载时尝试刷新。重开文稿时按当前对象重新复核锚定，`fingerprint` 只是本地记录依据，不替代 Host 的版本与字节检查。
- 本地记录不保存 PNG/base64、候选文稿字节或完整已保存文稿，也不把这些批注写入 `.pptx` 评论。仍存在的 Host 请求可以按 `pendingRequestId` 继续查询；已不存在的请求需要停止旧批次，回到保留的草稿重新生成。
- `annotationArchives` 每个文稿最多保留**最近 30 个成功保存批次**；第 31 个成功批次进入后，最早记录被移除。这些记录只包含要求、结果和摘要，不是永久审计日志，不提供独立的文件版本恢复；文件撤销仍由 Host 历史负责。
- 这是**本机、当前浏览器配置的存储，不是账号云同步**。不同设备、DSH 配置或浏览器 origin 不保证共享；清理站点数据、重置配置或移动/改名文稿可能无法找到原草稿。Windows 路径键统一斜杠并忽略大小写，POSIX 路径保留大小写。
- 存储空间不足时显示 `draftStorageError`，保留当前内存中的要求；界面不能显示为已可靠同步或已备份。已结束批次记录、本地草稿和 Host 的内存候选是三种不同的保留边界。


## 11. 文件拖入与持久导入副本

文件选择器、最小化启动器、侧栏入口与工作台共用同一入口。客户端以实际 File 为准：优先调用宿主 __DSH_HOST_PATHS__.pathFor(file)，再兼容 File.path；仅接受真实绝对路径。不根据 File.name 推断原件位置。真实 File 与拖拽字符串冲突时使用 File，不以字符串替换它。没有路径时读取真实内容并调用 files。

POST /dsh-ppt/api/files 的 JSON 必须恰好包含一个文件，name 为 .pptx，content 为规范 base64（纯内容，无 data: 前缀），解码后非空且不超过 80 MiB。编码长度和 pad bits 在分配解码内存前检查；Host 再验证有效 PPTX 包。多文件、文件夹、旧二进制 .ppt、空文件、损坏内容和超限均明确拒绝，不能默取第一份。旧协议不带 importId 时仍可调用。

可选 importId 为 1–128 位字母、数字、下划线或短横线；同一客户端投递与通道重试沿用相同值。也兼容 files[0].importId，但两处同时提供时必须一致。相同 ID、原始名称与上传内容 SHA256 复用现有副本；不覆盖副本中后续编辑，不重置其历史。ID 对应其他内容、名称或不可信目录时返回 importConflict（HTTP 409）。

副本原子发布至 DSH_PPT_DATA_ROOT/imports/<importId>/<安全文件名>.pptx；未指定数据根目录时默认 ~/.dsh/ppt-canvas/imports/。同目录 import.json 保存 kind、importId、originalName、fileName、importedAt（ISO 字符串）和原始上传 SHA256。名称仅作显示和命名，剥离两种路径分隔符，兼容 Windows 保留名称／非法字符与 UTF-8 长度限制。创建失败只回滚本次确切新目录，不覆盖或清理其他副本；旧临时 picked 文件不主动迁移或删除。

返回 Deck 可选附加 importInfo: { kind: 'copy', originalName: string, importedAt: string }。仅识别托管根目录下有效记录；普通 path 打开不凭名称打“副本”标识。应用、候选预览、撤销重做与重新打开均保留该字段。标题栏明确显示“导入副本”；导入内容的原始文件不被反向覆盖。通过真实原件路径打开仍沿用原件编辑语义。

拖入后立即展开，pendingImport 只在内存保留 File 引用，不保存到 localStorage 或发给模型。先完成当前文字／数值编辑，失败保留输入与待打开 File，提供重试；成功切换前持久化当前批注草稿。AI 批次或请求未结束、保存中或已有导入进行时拒绝另一份拖入，保留现稿及全部要求。普通文字、HTTP URL 拖动不由导入器接管。

## 12. 工作台临时交互状态

- `annotationFocusRequest: {seq,id,edit}` 每次显式定位均产生新序号；`focusAnnotation(id,{edit:false})` 只定位，`editAnnotation(id)` 进入编辑。旧调用未传选项仍进入编辑，保持兼容。
- `annotationEditorPlacement: 'canvas' | 'sidebar'` 由可见画布空间决定。同一时刻只有一个编辑器；`annotationEditorSelection: {annotationId,start,end,direction}` 在迁移时保存选区。这些临时状态不写入批注协议或本机持久草稿。
- 每页视角缓存使用文稿坐标中的中心点、连续精度倍率及适应模式；恢复时根据当前视口重算滚动位置，不能复用旧容器的滚动像素。
- 数值字段以独立编辑 token 管理预览，并按顺序提交。旧响应只能清理自己的 token，卸载只结束临时预览；已排队的保存仍完成。原生画布和数值输入自行展示局部错误，其余手动操作使用工作台统一错误及重试入口。
- 文字失焦提交不改变用户新选定的焦点；显式完成仅在焦点仍属于该编辑会话时返回画布。编辑模式隐藏轻量预览的旧文字，保留对象填充和独立描边，透明输入框避免叠加透明度。
