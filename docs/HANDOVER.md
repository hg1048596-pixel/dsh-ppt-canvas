# HANDOVER — dsh-ppt-canvas 交接文档

> 给接手的 agent。本文档只写**实测验证过的**事实，凡属推测会明确标注。
> 最后更新：**2026-11-14**（原生手感与视觉精修开发版；Mac 与 DSH/AI 按约定仿真验收）。
> 前一版 2026-10-17 由完成「原生 PPT 级就地编辑」十轮迭代的 agent 写下，技术章节沿用。
> 逐轮过程记录在 WorkBuddy 工作区日志：
> `C:\Users\<user>\WorkBuddy\2026-10-15-00-23-54\.workbuddy\memory\2026-10-15.md`

---

## 0. 现状快照与接手清单（2026-11-12 核实）

### 2026-11-14：1.1.0 公开发布（最新）

- README 与 `README.en.md` 按 `hg1048596-pixel/dsh-incremental` 的统一结构整理：居中图标／标题、语言切换、四项徽章、快捷入口、工作方式、安装、使用、文档与开发。原详细技术说明移入 `docs/DEVELOPMENT.md`。
- `assets/` 更新浅色／深色工作台，并新增候选检查与窄窗截图；`screenshots.json` 指向四张新图。图像使用隔离的真实 PPTX 与 LibreOffice，候选固定仿真在图内说明，未调用模型或保存候选。
- `npm run screenshots` 可重新生成四张原图；发布包版本为 1.1.0，中英 README、图标、四张图片与截图索引随包提供，运行时依赖仍为零。
- npm `dsh-ppt-canvas@1.1.0` 已公开，`latest` 为 1.1.0；注册表重新下载的 664,814 字节包与验证包 SHA512 完全一致，34 项载荷完整。源码、截图和双语说明已推送 GitHub，功能发布提交为 `a08f81697fc2db6c30e5f833f006a23eb77eee55`；干净检出 `sync --check` 通过。
- 市场原收录 PR #8014 已合并；新版已提交后续 [PR #15077](https://github.com/awesome-dsh-plugin/awesome-dsh-plugin/pull/15077)，当前待合并。只更新既有 YAML 条目，不修改市场自动生成的 README。
- 本轮发布包验证与回执见 [release-1.1.0-package-verification.json](acceptance/release-1.1.0-package-verification.json)。实际 DSH profile 未改动。

### 2026-11-14：原生手感与视觉精修

- 保留现有工作台布局；批注改为摘要阅读、显式编辑及单一主编辑器，目标旁卡片不足空间或容器小于 900px 时迁入侧栏，保留焦点、光标和选择范围。重复定位使用独立序号；候选结果增加上一处／下一处与计数，确认区保持唯一。
- 触控板微量缩放不再取整丢失，按帧累计并固定连续手势锚点；逐页缓存文稿中心坐标，跨页调整窗口／侧栏后仍保持关注点。轮廓命中、固定屏幕容差、抓取状态和旋转缩放光标已补齐。
- 文字保存不抢失焦目的地，双击选词；数值预览使用会话 token、排队提交及卸载清理，覆盖同字段回改原值和失败后切对象。属性保存失败有可见错误与唯一重试入口，缩放比例非法值有行内说明。
- 修复轻量对象填充／描边遗漏，描边改为独立 SVG，不挤占文字；增加透明度解析、基础多边形及显式无线条语义。渐变 RGB 与 alpha 分别插值，避免浏览器默认预乘造成变色。主题继承阴影及复杂混排仍属于近似边界，详见验收记录。
- 浅深主题统一圆形批注编号、输入卡、导入阶段卡、菜单和焦点状态。More 首层六项，二级菜单按工作台高度约束；补页签方向键、诊断弹窗焦点及减少动态效果。
- 最终覆盖 **382/382 项通过、0 跳过**，24 个测试套件与 sync 校验；比原有 337 项新增 45 项。首次全量唯一失败是旧 Mac 两位小数缩放期望，修正测试后专项 6/6 复验通过，初次与最终结果分别留档。验收与原始指标见 [UI-POLISH-ACCEPTANCE.md](UI-POLISH-ACCEPTANCE.md)。交互样板与正式插件使用相同组件；真实 DSH profile 仍不改动，未发布 npm／GitHub。

### 2026-11-14：拖入导入优化

- `client/import.js` 统一入口、最小化浮窗、工作台和原生文件选择。优先真实宿主 `window.__DSH_HOST_PATHS__.pathFor(File)`，其次兼容 `File.path`；没有路径时读取真实 File 内容，不从文件名猜路径，不弹出手动路径输入。
- `FloatingPanel` 最小化分支和 sidebar.footer.action 现在都接拖放；拖入一个 `.pptx` 自动展开并打开。普通文字拖放不拦截；文件类型、单文件和 80 MiB 预检在读取前执行。
- `host/import-copy.js` 将字节导入落在 `DSH_PPT_DATA_ROOT/imports/<importId>/`，默认 `~/.dsh/ppt-canvas/imports/`，保留安全文件名和 `import.json`。不再把新导入副本放到临时 picked 目录；旧目录不主动清理。原始路径打开仍直接编辑原件。
- `POST files` 保持兼容，新增可选 importId；严格校验单文件、规范 base64、80 MiB 和有效 PPTX。相同 ID、原始内容与名称重试复用既有副本，不覆盖后续编辑或重置历史；不一致返回 importConflict。Deck.importInfo 标明导入副本并在应用、候选和撤销后保留。
- 切文稿前完成原生文字保存，失败保留文字、文件和重试入口；原文稿批注先持久化。未结束的 AI 批次、写盘及打开过程中不接管另一个文件。
- 新增 import-client、import-host、import-browser 三个套件；Mac 和 DSH 仍按已约定的仿真方式验收，不修改真实 profile 或发布状态。当前仅支持 `.pptx`，旧二进制 `.ppt` 明确提示另存，不自动转换。
- 最终全量 **337/337 通过**，21 套件与同步校验全部通过；包括新增 55 项导入专项和实际经典分发包的侧栏拖入场景。记录见 [IMPORT-ACCEPTANCE.md](IMPORT-ACCEPTANCE.md)，分发包 dry-run 28 条目，未发布。

### 2026-11-14：多点批注工作台（当前开发版）

- 已实施用户确认的设计：默认最小化，展开使用宿主空间，More 可切浮窗；48px 文件栏、40px 工具栏、176px 页面栏、300px 属性／批注共享侧栏、28px 状态栏。响应依据工作台容器宽度，1120px 下收页面栏、900px 下右栏为抽屉，浅深主题跟随宿主。
- 新画布单击选择、双击／Enter／F2 编辑；文字 Ctrl／Cmd+Enter 提交、Esc 取消。3 CSS px 拖动阈值、真实内容预览、八点缩放与旋转、6 屏幕 px 吸附、Alt 关闭吸附、Shift 方向锁定、方向键精调、20%–400% 指针锚定缩放、抓手／空格／中键平移、逐页视角均已实现。
- 多点批注可从对象或任意区域建立；稳定 ID 与编号，逐条要求、跨页分组、区域移动与八点调整、复核与重新定位。本机 localStorage 草稿按文稿隔离，不存 PNG；成功记录保留最近 30 批。Ctrl／Cmd+Enter 只完成当前条，发送必须显式点击底部按钮。
- 同页所有批注共用一张带编号的实际 LibreOffice 整页 PNG。每批通常最多 4 页，实际图片 10 MiB/张、20 MiB/批，宿主更低额度照常拒绝；不拆批、不截断、不删草稿。
- 每个模型操作携带 annotationId，服务端逐条授权；每条必须返回处理结果。属性矛盾、重复相对移动、删除／复制与其他操作干扰等整批 blocked。候选绑定原件指纹与不可变 buffer，原画布前后切换、精确图加载成功后才允许确认；整批保存一次、一步撤销，响应丢失和取消竞争保持保护。
- 模块边界：`client/canvas.js` 管手势与就地编辑，`client/annotations.js` 管草稿／截图／批次生命周期，`client/workspace-ui.js` 管工作台外框与队列；`client/app.js` 仍保留兼容单区域画布。构建器将这些工厂内联为经典脚本，不新增运行时依赖。
- `npm run preview` 可运行同组件的交互设计样板，使用临时演示文稿与明确的固定模型仿真（右移 12px）。正常插件的 prompt 适配器保持真实 DSH 契约。
- 新增 `annotations-host`、`annotations-client`、`native-canvas`、`workbench-browser` 检查，旧检查保留并按新工具标签／焦点归属适配；完整证据与性能记录见 [SIMULATION-ACCEPTANCE.md](SIMULATION-ACCEPTANCE.md)。
- 本轮只实现与测试用户方案；未发布 npm/GitHub，未启用、重启或改写实际 DSH profile。后文历史部署操作是背景资料，不是本轮已执行步骤。

以下 §0.0 记录此前单区域功能与 216 项基线；新工作台与多点批注以本节和最新验收记录为准。

> 这一节是**当前事实**，与后文的技术章节分开读。所有条目都当场验证过，验证方式附在括号里。

### 0.0 区域框选开发版（本轮新增，尚未公开发布）

- 顶栏新增「区域框选」，左键可从文字或图片上开始拖框；反向拖动、边界裁剪、缩放和高 DPI 已用真实浏览器验证。
- 一次 AI 消息同时包含修改要求和整页带红框 PNG；上下文包含幻灯片原始 px、截图像素坐标和归一化坐标。图片块使用 DSH 的 `{type:'image',mediaType,data,name}` 契约，`data` 是纯 base64。
- 区域请求以路径、版本、SHA256 指纹和打开的 buffer 身份绑定。服务端重新计算相交元素，不信任前端授权列表。
- 区域 AI 工具只生成待确认候选，GET `proposal` 查询；界面 `confirm` 才写入候选原字节，`discard` 放弃。确认幂等，原有普通点选仍沿用旧流程。
- 新增 `region-host`、`prompt-images`、`region-browser` 测试；浏览器覆盖真实 React、HTTP API、LibreOffice 和像素红框。模型使用固定记录器，不能据此宣称真实 AI 或 DSH Desktop 已联调通过。
- 2026-11-12 回归：原有 137 项 + region-host 21 + prompt-images 13 + region-browser 15 = **186 项通过**；11 个测试套件及 sync 校验全部通过，无跳过。
- 2026-11-14 用户明确取消 Mac 实机测试，要求 Mac 和联调按仿真通过即可。新增 mac-platform 18、mac-interaction 6、dsh-simulation 6，专项 **30/30 通过**；记录见 [SIMULATION-ACCEPTANCE.md](SIMULATION-ACCEPTANCE.md)。Mac 实机或真实模型不再列为当前验收阻塞，结果仍如实标记为仿真。
- 仿真复现并修复标准 profile 文件 URL 编码、POSIX 文稿媒体和历史身份问题；保留 Windows 原有快照键兼容。
- 2026-11-14 最终全量 **216/216 通过**，14 个测试套件及 sync 校验全部通过，无跳过；可运行 `npm run test:simulation` 只复跑 30 项专项及同步校验。
- 完整 2.0 制作能力仍待后续。npm/GitHub 尚未发布本轮改动，当前 profile 的禁用状态没有被修改。
- 运行 `npm ci`、`npm run build`、`npm test`；测试隔离 HOME/profile/临时区，普通用户文稿不参与测试。精确截图需要 LibreOffice，发送需要支持图片的模型，失败不会降为纯文字。

### 0.1 三个「已上线」状态（此前发布记录）

| 渠道 | 状态 | 证据 |
|---|---|---|
| GitHub | `https://github.com/hg1048596-pixel/dsh-ppt-canvas`，46 次提交，HEAD `e7bd969`（2026-10-18），与 `origin/main` 一致 | `git rev-parse HEAD` == `git ls-remote origin` |
| npm | `dsh-ppt-canvas@1.0.0`，`latest → 1.0.0`，`repository` 已指回 GitHub | `npm view dsh-ppt-canvas version` |
| awesome-dsh-plugin | **已合并**：PR **#8014**，条目在 `data/plugins/hg1048596-pixel__dsh-ppt-canvas.yml`，`category: ui` | 上游 `refs/pull/8014/head` = 本地提交 `5ffcd2d`；raw 取上游 main 该文件 200 |

### 0.2 原发布版测试基线（区域功能加入前；新结果见 §0.0）

```
engine 40 | concurrency 9 | api 33 | client 26 | css 4 | no-window 6 | host-load 10 | render 9
= 137 项，9 个套件全 OK，sync in sync，退出码 0
node v22.23.2（C:\Program Files\nodejs\node.exe，系统 node 就够用，不必找 .dsh 里的运行时）
```

### 0.3 ⚠️ 当前实例里插件是**关闭**状态（接手第一件事）

profile 的 `cordis.patch.yml` 第 474 行把它关掉了：

```yaml
- id: ppt-canvas
  disabled: true      # ← 这就是原因
```

因此：

- `http://127.0.0.1:<GUI 端口>/dsh-ppt/api/status` → **404**
- `http://127.0.0.1:19488` → **不监听**
- 但入口模块本身没问题：`import('.../plugin/host.js')` 正常导出 `DeckStore / apply / inject([]) / name`

**恢复步骤**：把 profile `cordis.patch.yml` 里那两行改成 `disabled: false`（或走插件管理界面重新启用）→ 重启 DSH → 确认：

```powershell
(Invoke-WebRequest "http://127.0.0.1:19488/dsh-ppt/api/requests" -UseBasicParsing).Content
# health.toolRegistration 必须是 "ok"，registeredTools 应有 4 个
```

### 0.4 环境相对上一版的变化（旧值已失效，别再照抄）

| 项 | 2026-10-17 的旧值 | **现在** |
|---|---|---|
| DSH checkout | `D:\deepseek harness desktop official\resources\app.asar\dsh\` | `D:\DeepSeek-Harness-rc5\resources\app.asar\dsh\` |
| GUI | 固定 19387 | **每次启动随机**（本次 62185），且有鉴权（401） |
| Node | `.dsh\dsh-runtimes\...\node.exe` | 系统 `C:\Program Files\nodejs\node.exe`（v22.23.2） |
| 插件安装 | junction 到 profile `node_modules` | 仍是 junction（`link:D:/deepseek harness plugin/dsh-ppt-canvas`），但**被 disabled** |

### 0.5 工作区根目录里的东西（哪些该留）

```
D:\deepseek harness plugin\
  dsh-ppt-canvas\              插件开发树（唯一的正式代码仓）
  .pr-awesome\                 收录 PR 用的克隆（分支 add-dsh-ppt-canvas，已推 fork）
  awesome-dsh-plugin\          你自己 fork 的克隆（当前在 update-dsh-recall-unread 分支）
  awesome-dsh-plugin-submission\  用途不明，未发现条目文件 → 疑似残留，可删
  _audit\ .work\ .tooling\ .mcp\ .pnpm-store\ .npm-cache*\  各种中间产物
  %SystemDrive%\                 ← 目录名就是字面量 %SystemDrive%，疑似某次命令写错留下的，可删
```

> 清前建议先看一眼内容；`dsh-ppt-canvas` 之外的可删，别误删 `debug/repro.pptx`（里面有用户文件副本，见 6.5）。

---

## 1. 这个项目是什么

一个 **DSH（DeepSeek Harness）插件**，功能是「用户与 AI 协同编辑 PPT」：

- 在画布上**点选 / Shift 多选 / 框选** PPT 元素（文字、色块、图片、表格…）
- **单击文字形状就地编辑**（光标落在点击行，直接打字，Esc 取消）——2026-10-15 新增
- **拖动移动元素**（含多选整组，ghost 预览，松手提交 move op）——2026-10-15 新增
- 把「选中元素属性 + 自然语言指令」交给 AI，AI 通过工具调用返回**结构化修改方案**
- 方案直接落到 `.pptx` 文件并刷新画布；**提交后 DOM 桥接**（立即看到新文字，PNG 好了自动切回）
- 支持撤销重做、错误处理；**渲染异常有错误边界兜底（不再整面板消失）**

**当前状态：核心链路可用，就地编辑体验经过三轮真实管线验证；遗留项见第 6 节。**

---

## 2. 环境与运行时事实（最重要，先读这节）

| 项 | 值 |
|---|---|
| 工作区（插件开发树） | `D:\deepseek harness plugin\dsh-ppt-canvas` |
| DSH checkout | `D:\DeepSeek-Harness-rc5\resources\app.asar\dsh\`（2026-11-12 核实；旧路径 `deepseek harness desktop official` 已失效） |
| DSH profile | `C:\Users\<user>\.dsh\profiles\desktop` |
| 插件安装位置 | `<profile>\node_modules\dsh-ppt-canvas` |
| 安装方式 | `package.json` 里 `"dsh-ppt-canvas": "link:..."`（junction，**不是拷贝**） |
| 启用状态 | **profile `cordis.patch.yml` 里是 `disabled: true`** → 当前不生效，见 §0.3 |
| GUI | 每次启动**随机端口**（本次 62185），有鉴权（401；自动化测试别走这条路，见 4.7） |
| 独立通道（插件自起 HTTP） | `http://127.0.0.1:19488`（占用则顺延 19489-19492）；插件被 disabled 时不监听 |
| Node | `C:\Program Files\nodejs\node.exe`（v22.23.2 已够用）；旧值 `C:\Users\<user>\.dsh\dsh-runtimes\...\node.exe` |
| 版本控制 | **有 git**（2026-10-15 初始化）。提交身份用 `git -c user.name=... -c user.email=...` 临时指定，**不要动全局配置** |

### 2.1 五个必须知道的坑

> ⚠️ **写操作的四条不变量**（2026-10-17 审计补，改动 deck-store 前必读）：
> 1. apply/undo/redo 都走 `enqueueMutation`（串行）；
> 2. 入队前捕获目标 `open`，回调里校验 `this.current === open`（否则 `staleDeck`）；
> 3. 落盘前 `assertUnchangedOnDisk`（否则 `staleFile`），且**必须在动 history 游标之前**；
> 4. 外部 mtime 变化后 `open()` 会 `history.reset`，避免撤销写回旧快照。


1. **`plugin/index.js` 绝对不能存在**（历史事故：目录包解析优先命中旧副本且无报错）。
   `tools/sync-plugin.mjs` 会主动删除它。
2. **改 host 代码必须重启 DSH**（HMR 忽略 node_modules）。client 改动刷新页面即可。
   **重启方式（2026-11-12 核实：程序实际在 `D:\DeepSeek-Harness-rc5\`）**：
   ```powershell
   Get-Process -Name 'DeepSeek Harness' -ErrorAction SilentlyContinue | Stop-Process -Force
   Start-Sleep -Seconds 3
   explorer.exe 'D:\DeepSeek-Harness-rc5\DeepSeek Harness.exe'
   Start-Sleep -Seconds 16   # 然后轮询 health
   ```
   旧路径 `D:\deepseek harness desktop official\...` 已不存在；另有
   `%LOCALAPPDATA%\Programs\DeepSeek Harness\` 也可作为候选。**启动前先 `Get-Process` 看实际 `Path`**。
   **GUI 程序一律走 `explorer.exe` 启动**——shell 会话注入的 `ELECTRON_RUN_AS_NODE` /
   `NODE_OPTIONS` 会让 Electron 以纯 Node 模式启动即退（无窗口无报错）。
3. **`inject` 数组会让插件永久挂起**（历史事故）。`host/index.js` 保持 `inject=[]`。
4. **CSS 是普通字符串，语法错误完全静默**（`tests/css.test.mjs` 守着）。
5. **模型 API 的 function schema 按严格模式**（2026-10-15 两轮实测）：
   - 参数不能用 `type:'json'`（编译成无 type 节点，API 报 `got 'type: null'`）
   - **布尔 `additionalProperties: true` 也会被 API 拒**（同样报 type: null）——
     必须**完整声明 properties + `additionalProperties: false`**，数组 items 内不放 `required`
   - 根节点必须是 `type: 'object'`
   - **`host/tools.js` 里现在有两条写法，别混**：
     - `ppt_canvas_apply` 的 `patch` 是**手写完整 schema**（嵌套 `additionalProperties:false` 全显式）
     - 其余三个工具的 `parameters` 写**简写**（`{ path: {type:'string'} }`、属性里 `required:true`），
       由 `registerTools` 出口的 `parameterSchema()`/`compileSchema()` **编译**成合法 JSON Schema
       （`host/tools.register` 对 parameters 是**原样透传**，不编译 —— 简写直传会让根节点没有 type 而被 API 拒）
     - 简写里的 `required: true` 会被上提成父级 `required` 数组；**属性自己的 schema 里不能留布尔 required**
   - 验证只看 `health.toolRegistration`（**不要**用 `Tool.listTools`，它只返回 Agent 可见的工具）
   - 快速自检（不重启也能验）：用一个只收集的桩跑 `registerTools`，打印各工具的
     `parameters.type` / `required` / `properties` 数量，见 7 节命令

### 2.2 宿主能力：实测「有」与「没有」

**可用：**
- `ctx.get('tools')` → 工具注册（`register` / `get` / `schemas`；**没有 `call`**）
- 客户端 `sessions`：`retain(id,{source})` → `reference.ready` → `binding.session.prompt(content,'queue',signal?,requestId?)`，用完 `release()`
- 客户端 `sessions.list` → ObservableSnapshot（`{ ids, byId, phase, projectionsBySession }`）
- 客户端 `uiWorkspace`：`listDirectory` / `pickDirectory` / `insertSessionBefore`（条目**无 kind 字段**，目录/文件按名字里有无 `.` 启发式区分）

**没有 / 不可用：**
- 宿主 `/dsh-ppt` 路由 404（DSH Desktop 准入层）→ 主通道是自起 loopback 19488
- **没有「新建会话」入口**（startSession/create/fork 实测都拿不到 id）→ 现状是"从真实列表选一个连上"
  - **会话自愈（2026-10-15 新增）**：`retain` 报 `unknown session`（宿主重启后面板记着旧 id）时，
    自动改连列表里最新的会话、同步 store 并持久化、重试一次；列表空时给可操作提示
- 没有选择文件的系统对话框（只有目录）；PowerPoint COM 打不开受保护视图的文件

---

## 3. 命令速查

```powershell
# 2026-11-12 核实：系统 node 就够（v22.23.2）
$node = "C:\Program Files\nodejs\node.exe"
$dev  = "D:\deepseek harness plugin\dsh-ppt-canvas"
# 全部测试 + 同步检查（健康度基线：9 套件 137 项）
& $node "$dev\tools\test-all.mjs"
& $node "$dev\tools\sync-plugin.mjs"          # 改完源码必须跑
& $node "$dev\tools\inspect-deck.mjs" <deck.pptx> [--json]
& $node "$dev\tools\probe-xml.mjs" <deck.pptx> <匹配文本> [slideN]
& $node "$dev\tools\probe-runs.mjs" <deck.pptx> <slideN> <形状名片段>   # 逐 run dump 样式
& $node "$dev\tools\probe-damage.mjs" <deck.pptx>                    # 扫可疑字号切分
& $node "$dev\tools\debug-copy.mjs"           # 复制当前文档到 debug/ 供诊断

# 诊断插件装配（重启 DSH 后看这个）
(Invoke-WebRequest "http://127.0.0.1:19488/dsh-ppt/api/requests" -UseBasicParsing).Content
# → health.toolRegistration 应为 "ok"，4 个工具

# 不重启验证 schema 是否合法（用一个只收集不注册的桩）
& $node --input-type=module -e "const m=await import('file:///D:/deepseek%20harness%20plugin/dsh-ppt-canvas/host/tools.js');const c=[];m.registerTools({register:d=>{c.push(d);return()=>{}}},{},{emit(){}},{info(){},warn(){}});for(const d of c)console.log(d.name.padEnd(22),'type='+d.parameters.type,'required='+JSON.stringify(d.parameters.required??null))"
```

**当前测试基线（全绿）：**

```
engine 37 | concurrency 9 | api 33 | client 18 | css 4 | no-window 6 | host-load 10 | render 8 | sync OK（共 125 项）
```

> 注意 `render` 的端到端 3 条**需要装有 LibreOffice**；没装时该套件会打印 skip 并以 0 退出
> （`test-all` 仍显示 OK）—— 这是已知的假绿点，尚未加 CI 闸门。

engine 里 3 个用例守着**文字样式保真管线**（逐段样式沿用 + 空行不带 run + 逐字符 diff 映射，见 5.5）；
另有 2 条守**母版继承**、1 条守**占位符二级几何继承**、2 条守**带 `<p:ph>` 的课件能读**。

**2026-10-17 审计后新增的机制（务必先读）：**

| 机制 | 位置 | 要点 |
|---|---|---|
| 外部改动检测 | `GET /api/status` + `deck.fileMtimeMs` | 客户端每 4s 轮询；`changed=true` 自动 `deck{force:true}` 重载。**外部保存不会改宿主 rev**，所以判据是 mtime 不是 rev |
| 写入守卫 `staleFile` | `deck-store.assertUnchangedOnDisk` | apply/undo/redo 落盘前比对 mtime；文件被 PowerPoint 保存过就拒绝写入（409），不覆盖别人的修改 |
| 排队绑定 `staleDeck` | `deck-store.apply/undo/redo` | 入队前捕获目标文档；排队期间 `/api/open` 换了文档就放弃本次写入（否则会写到另一份文件上） |
| 写操作串行化 | `deck-store.enqueueMutation` | apply/undo/redo 串行执行，防 lost update（并发双写会丢改动、历史出现重复 rev） |
| CSRF 两道闸 | `api.js isAllowedOrigin` + `hasJsonContentType` | 非白名单 Origin 一律 403；POST 必须 `application/json`（强制浏览器走预检）。**只省 CORS 头挡不住副作用** |
| 占位符几何继承 | `pptx-read.readLayoutPlaceholders` | slideLayout → slideMaster 两级。真实 PPT 的占位符`<p:spPr/>` 没有 `a:xfrm` |
| 占位符**写入**基线 | `pptx-write.baseGeometry` | 无 xfrm 时用 deck 模型（含继承）的几何做 move/resize/align/duplicate 的基准，绝不物化 0×0；取不到就拒绝 |
| render 令牌 | `api.js renderToken` + `GET /api/status` | render 是 GET 且有重副作用（spawn LibreOffice）；跨站 `<img>` 不带 Origin，只能靠令牌区分。令牌经 CORS 保护的 status 下发 |
| render 串行化 | `api.js renderQueue` | 同时只起一个 soffice，避免抢同一个 profile |
| zip 预算 | `zip.js MAX_ENTRY_INFLATED_BYTES` / `MAX_TOTAL…` | 单条 256MB、全包 1GB，并校验 CRC；防 zip 炸弹 |
| 临时区清理 | `host/temp-sweep.js` | 启动时删除超过 7 天的 picked/render/历史快照（此前无界增长） |
| 面板错误条 | `app.js` `.dsh-ppt-errorbar` | `state.error` 常驻可见（不是 6s 消失的 toast） |


---

## 4. 架构

### 4.1 目录与职责

```
dsh-ppt-canvas/
├── host/                 ← 宿主半端真源码
│   ├── pptx-write.js     ★ setTextBody：文字样式保真管线（本任期核心，见 5.5）
│   ├── tools.js          ★ 4 个模型工具（schema 必须严格模式，见 2.1.5）
│   ├── api.js / deck-store.js / pptx-read.js / render.js / history.js
│   ├── xml.js / zip.js / selftest.js / demo.js / standalone-server.js
├── client/
│   ├── app.js            ★ createPptApp()：全部 UI（就地编辑/拖动/DOM 桥接/错误边界）
│   ├── client.js         ★ 会话适配层（retain/promptTo + 会话自愈）
│   └── ppt-style.js
├── plugin/               ← 构建产物（sync 生成），不要直接改
├── tests/                engine / api / client-harness / css / no-window / host-load / render
├── tools/                构建、同步、测试、诊断
├── docs/CONTRACT.md      ★ 冻结契约
└── debug/                诊断产物（含用户文件副本 repro.pptx，注意隐私）
```

**外部复现环境（本任期搭建，WorkBuddy 托管 node 工作区）**：
`C:\Users\<user>\.workbuddy\binaries\node\workspace\`
- 已装：react@18.3.1、react-dom、jsdom、playwright-core；系统 Chrome 在
  `C:/Program Files/Google/Chrome/Application/chrome.exe`（playwright 用 `executablePath` 指定）
- `repro-server.mjs`：静态页挂 bundle + React UMD + 用户 deck；**/real-apply 跑真 applyPatch**（真实写入管线）；bundle 每请求从磁盘读（改 client 刷新即生效）
- `repro-shrink.mjs`：playwright 真实鼠标点击 + N 轮编辑 + 逐段 dump 字号
- `repro-real.mjs`：jsdom + 真 React 渲染（抓渲染期异常）
- ⚠️ 坑：**孤儿进程占 19999** 会让新服务 EADDRINUSE 静默失效、复现打到旧状态——
  每次起服务前 `netstat -ano | grep 19999` 查一下；复现前先确认初始状态干净
- ⚠️ jsdom 坑：HTMLElement 缺 `oninput` 探针 → React 误走 IE 垫片报 attachEvent 错；
  修复：`Object.defineProperty(HTMLElement.prototype, 'oninput', {...})`（repro-real.mjs 里有）

### 4.2 客户端 bundle 加载约定

`plugin/client.js` 是 **classic script**，`window.__ModuleLoader__?.load({ id, factory })`，
factory 只收 `require`、返回值即 exports（`return { inject, apply }`）。**绝不能引用 module/exports**。

### 4.3 通道选择

`callApi` 按 `channelChoice` 择一（host `/dsh-ppt/api` → standalone 19488），
`network`/`badResponse` 才换通道；业务错误原样抛。

### 4.4 精确渲染（render.js）—— 决定性实测

1. LibreOffice `--convert-to png` **只导出第 1 页**且忽略 PageRange → 逐页渲染要把第 N 页**外科式提升**为第 1 页（只动 slide1.xml + rels，其余部件逐字节不动，render.test.mjs 断言）
2. 每页约 **1.3 秒**（预热后）；两个 LibreOffice 共用 profile 会互相卡死 → 独立 profile
3. 缓存键 = `路径|size|mtime|page|width` sha1 前 16 位

### 4.5 画布缩放 —— 三个实测坑（都踩过）

1. **`.dsh-ppt-slidewrap` 用 CSS `zoom`**（`transform: scale()` 不改布局尺寸，无法居中）
2. **textarea 不继承 zoom 容器的缩放**（Chromium 对表单控件的 zoom 继承不可靠，实测）——
   所以就地编辑器渲染在**未缩放的 `.dsh-ppt-canvas`** 里，坐标/字号/内边距由
   `textEditStyle(shape, zoom)` **手动 ×zoom**。放进 slidewrap 会按幻灯片原尺寸错位。
3. `localPoint` = `getBoundingClientRect()`（已含缩放）`/ zoom` → 幻灯片坐标。

### 4.6 坐标空间

`shape.geometry` 是幻灯片 px（EMU/9525），原点幻灯片左上角。命中测试/框选/高亮框/编辑器同坐标系。

### 4.7 就地编辑器（本任期核心特性，架构一句话）

单击带文字的形状（无拖动、非加选）→ `state.editingId` 置位 → 在 `.dsh-ppt-canvas` 里
叠一个 `textarea`（`textEditStyle` 手动 ×zoom 定位到形状几何上）→ 聚焦打字 →
失焦提交 `setText`（走 apply → 撤销历史 → PNG 重渲染）→ **DOM 桥接期** DOM 全量渲染顶上，
新 PNG `onLoad` 后切回精确渲染。Esc 取消不提交。

关键细节（全部实测踩过）：
- **光标放到点击的「有字的行」**（`state.editCaret` 记点击点的幻灯片坐标）——
  文本框常以空行开头，光标若落第 0 字符，打字会进无样式空段
- **编辑器字号用整框 dominant 主字号**（`dominantRunStyle` 跨段统计），
  空首行不会把整框拉成 18px 默认
- **`focus({ preventScroll: true })` + 滚动复位**：Chromium 对 zoom 容器内聚焦会按
  未缩放坐标 scroll-into-view，把画布容器滚出内容区（表现为"画板消失"）
- **垂直锚点补偿**：middle/bottom 按 行数×行高 推首行位置（textEditStyle 与
  光标行计算两处同公式，改一处必须同步另一处）
- **编辑器底色**：形状有纯色填充用填充色，否则半透明白盖住底图旧文字

### 4.8 错误边界（防整面板消失）

`PanelErrorBoundary`（class 组件）包住 Panel 的三个挂载点（FloatingPanel / install×2）。
渲染异常显示在面板上（含重试/刷新），`componentDidCatch` 同步堆栈到 console；
`install()` 另挂全局 `error`/`unhandledrejection` 钩子把异常打进面板日志。
背景：就地编辑上线时一个残留 `ref` 引用让整棵树卸载、面板无声消失——
**harness 的假 React 抓不到这类错**（不下钻函数组件），需要真 React（4.7 的复现环境）。

---

## 5. 关键约定

### 5.1 Deck 模型 / 补丁格式是**冻结契约**

`docs/CONTRACT.md`。要点：坐标 px（EMU/9525）；z-order = spTree 子顺序（首个 = 底层）；
`setText` 用 `paragraphs:[{runs:[{text}]}]`；`apply` body = `{patch:{summary,ops}}`；颜色 `#RRGGBB`。

### 5.2 排版继承链：排版信息大量在母版里

`readMasterTextDefaults()` → `context.masterText` → 按 kind 选 titleStyle/bodyStyle。
规则：段落自己写了用段落的；没写用母版的；都没有就 null **绝不编造**。
两项回归测试守着（其中一项断言"至少一个段落从母版承接到了缩进"——**断言被调用，不只断言存在**）。

### 5.3 修排版问题的正确工作流

1. `tools/debug-copy.mjs` 复制用户实际文件进 debug/
2. `tools/probe-xml.mjs` 看原始 OOXML
3. `tools/inspect-deck.mjs --json` 看 Deck 模型
4. 文件里有但模型没有 = 读取丢（改 reader）；模型有但画布不对 = 渲染问题（改 renderer）
5. 给差异写测试再修

> 本任期验证：这条流程 + 真实浏览器复现（4.7 外部环境）是唯一有效路径。
> 凡是"用户报症状 → 凭经验猜 → 改错地方"的轮次全部返工。

### 5.4 沟通与用户偏好

- 中文回复；**不接受猜测式修复**，每轮要可验证结论
- 简短指令推进多步骤流程（"改"、"先别插图"）；关键技术决策先确认再执行
- 失败原因要**直接可见**（界面上/health/日志），不接受"无声消失"

### 5.5 文字样式保真管线（`pptx-write.js setTextBody`，本任期核心，逐条都是实测教训）

客户端 `setText` 只发 `{runs:[{text}]}`（就地编辑/属性面板/AI 三条路径都一样），
**所有格式保真都在写入端**。当前实现的四条规则（每条对应一个用户报过的 bug）：

1. **逐段映射**：新段落 i 对应旧段落 i（越界沿用最后一个旧段），
   pPr 与 run rPr 克隆保留。—— 否则空首行把整框拉平成默认值（"改一个字丢排版"）
2. **空行不带 run**：拼接文本为空的段落只输出骨架（pPr 照旧）——
   空 run 会按继承到的字号把空行撑高一行，内容整体下移（"内容整体下降一行"）。
   例外：该行原本有带格式文字（被清空）→ 用 `endParaRPr` 克隆原格式保行高（PowerPoint 存法）
3. **兜底链**：映射段首 run rPr → 该段 endParaRPr（**必须真带格式**：有 sz 或 solidFill，
   否则继续）→ 向后/向前找最近带样式 run 的段 —— 否则空行打字渲染成母版默认字号
   （"打两轮字突然变小"）
4. **前缀/后缀 diff 逐字符映射**：公共前缀/后缀的字符各守原 run 样式（边界不动）；
   被替换区域取**光标前一个字符**的样式（PowerPoint 语义：新输入沿用插入点之前的格式）。
   —— 之前用 `min(i, 旧长-1)` 的偏移 clamp 映射，中间插入/删除会把样式边界整体推移
   一格，混排行全乱（"字体忽大忽小排版全乱"，用户文件实际受损，见 6.2）

op 里显式给的样式字段（color/fontSize/…）一律优先于映射结果。
**任何改动先跑 engine 里那 3 个保真用例。**

---

## 6. 已知问题与未完成项（★ 接手重点）

### 6.1 ~~用户文件里的既有损伤~~ → 已核实为**误判**（2026-10-17 复核）

上一版这里写着「损坏写进了用户文件，需修复」。**经复核，该结论不成立**，证据如下（全部可复现）：

| 检查 | 结果 | 含义 |
|---|---|---|
| `debug/repro.pptx`（10-15 00:52 副本）与 `C:\Users\<user>\Desktop\Industrial_Agents_Cognitive_Manufacturing.pptx` 的 SHA256 | **完全相同** | 自副本以来文件未被写过 |
| 桌面原件文件系统 mtime | **2026-02-04 20:10**（10 月从未变过） | `writeAtomic` 用 `writeFile`+`rename`、**不保留 mtime**，写过就必然是 10 月 |
| 撤销历史快照目录是否有该文件的 key（`8f70718f52d8`） | **没有**（目录里只有 4 个别的 key） | 历史在首次落盘时创建；没有 = 从没 apply 过补丁 |
| 文本层面 | p3 的 `'t o`（多出空格）、p1 的 `technologies   enables` | 样式边界 bug **只改字符归属哪个 run，不会增删字符** |

即：`textbox 132` / `textbox 176` 里那些「同段多字号」是**作者原始排版**（p7 run5-8 是作者把半句调成 32，
p10 同理），`'Automated't o` 这类是**作者原始笔误**，都早于插件存在。

> ⚠️ 试过但**无效**的判据（避免下一位重复走）：ZIP 条目时间戳。我们的 `writeZip` 固定写
> `DOS_DATE=0x0021`（1980-01-01，为了确定性输出），与 PowerPoint 自己写的值相同，**无法区分**。
> 判断「文件有没有被我们写过」用上面三条（哈希 / mtime / 历史快照），不要用 ZIP 时间。

**结论：不需要处理，也不要再向用户提「修你文件里的损伤」** —— 那是他原本的内容。
若用户主动说某处文字不对，按正常改字流程处理即可。

复核工具：`tools/probe-damage.mjs`（扫可疑切分）、`tools/probe-runs.mjs`（逐 run dump 样式）。

### 6.2 架构边界（与原生 PPT 的差距，已向用户如实说明）

| 边界 | 现状 | 突破条件 |
|---|---|---|
| 打字不逐键重渲染 | 提交（blur）才落盘；DOM 桥接把感知差缩到最小 | LibreOffice 1.3s/页，逐键渲染不现实；要实时重排需内置排版引擎 |
| 编辑器字体度量近似 | 用模型 fontFamily + dominant 字号；模型缺主题字体（`+mj-lt`/`+mn-lt` 未解析，6.3）时回退 | 解析主题字体（6.3），或内嵌字体 |
| 单 textarea 无法逐段显示不同字号 | 用 dominant 主字号近似 | 需 contentEditable/富文本引擎 |
| 多行增删时段落样式按 index 映射整体平移 | 单次编辑场景无感知 | 需按编辑位置的树级 diff |

### 6.3 未完成：其他 OOXML 特性

项目符号 `a:buChar/buAutoNum`、悬挂缩进、**主题字体 `+mj-lt`/`+mn-lt`**（做编辑器字体匹配的前置）、
`normAutofit` 缩字号、表格单元格填充/边框、形状旋转在 Client 的应用确认。
精确渲染模式下对"看"影响小；对 DOM 桥接期（全量 renderShape）仍有影响。

> **完整、逐条带证据的缺陷清单在 [`docs/AUDIT.md`](AUDIT.md)**（架构/正确性/安全/健壮性/性能/测试/
> 文档一致性七层，含已修项与 §8 已知限制）。2026-10 那轮重构按它修了约 35 项，测试从 111 增到 137。
> 其中**多母版的主题色已按页解析**，但**母版文本默认值仍只取第一份 master**（多母版时会输出 warning）。

### 6.4 已解决（历史条目，勿重复排查）

- 工具注册（`health.toolRegistration = ok`，4 工具，已多轮验证）
- 母版文本默认值继承（5.2，已修，回归测试在）
- 画布居中/对齐、图片显示、精确渲染（用户已确认）
- 面板消失、编辑器 zoom 错位、突然变小、内容下移、字体忽大忽小（本任期逐个修复，git 历史可查）
- `sessions.retain: unknown session`（会话自愈已实现）

### 6.5 可清理的临时产物

- `debug/`（含用户文件副本 repro.pptx，**清理前确认隐私**）
- `.windowtest/`、`tools/_*.js`（宿主源码摘录，只读参考）、`tools/.probe/`、`tools/_scdir/`
- 工作区根目录的非插件目录（`.pr-awesome`、`awesome-dsh-plugin*`、`_audit`、`%SystemDrive%` 等），
  详见 §0.5 —— 都**不在** git 仓库里，删了不影响插件

### 6.6 单文档限制

同一时间一份演示文稿；被 PowerPoint 占用时写盘失败（有明确报错）。

---

## 7. 一次典型改动的完整流程

```powershell
$node = "C:\Program Files\nodejs\node.exe"
$dev  = "D:\deepseek harness plugin\dsh-ppt-canvas"

# 1) 只改 host/ 与 client/（plugin/ 是 sync 产物）
# 2) 同步 + 全部测试
& $node "$dev\tools\sync-plugin.mjs"
& $node "$dev\tools\test-all.mjs"
# 3) host 改动 → 重启 DSH（见 2.1.2）；client 改动 → 刷新页面
# 4) 验证 health + 实际点一遍；需要真实渲染验证时用 4.7 的复现环境
# 5) git 提交（-c 指定身份）
```

**任何时候都不要用 PowerShell 的 `Set-Content`/字符串替换重写源码**（历史上多次破坏
UTF-8 中文与反引号）。一律用编辑工具或 `tools/*.mjs`。
**测试 harness 的假 React 抓不到真实渲染期错误**——涉渲染树改动的验证要过 4.7 的
真 React/jsdom 或 playwright 环境。

---

## 8. 快速定位表

| 症状 | 先查 |
|---|---|
| 面板整个消失/白屏 | 面板日志条 + console（PanelErrorBoundary 会显示错误）；用 4.7 真 React 复现 |
| 点击文字没反应/编辑器错位 | `textEditStyle` 的 ×zoom；textarea 是否在未缩放 canvas 里（4.5.2） |
| 改字后排版/字号乱 | `setTextBody` 四条规则（5.5）；engine 3 个保真用例 |
| 内容整体下移 | 空行是否带了 run（5.5 规则 2） |
| 工具调用被 API 拒（type: null） | 参数 schema 是否有布尔 additionalProperties/无 type 节点（2.1.5） |
| unknown session | 会话自愈是否生效；`sessions.list` 快照是否为空 |
| 按钮灰、无反应 | 界面原因文本 + `sessionDiagnostics` + `health` |
| 插件完全不工作 | **先看 profile `cordis.patch.yml` 是否 `disabled: true`（§0.3）**；`plugin/index.js`；inject 非空；host 改后是否重启 |
| 高亮框错位 | slidewrap 缩放方式（必须 zoom）；localPoint /zoom；textarea 是否漏乘 zoom |
| 排版不对 | 5.3 流程：原始 XML ↔ Deck 模型对照 |
| 样式静默失效 | `tests/css.test.mjs` |
| 干净克隆下 `sync --check` 报 out of date | 换行符被转成 CRLF；确认 `.gitattributes` 存在且 `* text=auto eol=lf`（§9.6） |

---

## 9. 发布与收录（2026-10 新增的运维流程）

> 这一节是「代码写完之后」的事：推 GitHub、发 npm、进 awesome 列表。全部经过实操。

### 9.1 推 GitHub —— 必须带 SSL 后端参数

这台机器的 git 默认走 schannel，对 GitHub 会报
`schannel: AcquireCredentialsHandle failed: SEC_E_NO_CREDENTIALS`。**所有 git 网络操作都要加**：

```powershell
git -c http.sslBackend=openssl push
git -c http.sslBackend=openssl clone <url> <dir>
```

（读操作如 `clone` / `ls-remote` 不需要凭据；`push` 需要，而**本会话的进程拿不到**用户的
凭据管理器条目 —— 会报 `could not read Username`。所以 push 要么用户自己跑，要么给 token。）

### 9.2 发 npm —— 账号开了 staged publishing，坑很多

实测踩到的顺序问题：

1. **包名要事先确认**：`npm view <name> version` 返回 404 才代表名字可用。
2. **`~/.npmrc` 里的 token 可能是过期的**。症状很有欺骗性：`npm publish` 报
   `E404 Not Found - PUT https://registry.npmjs.org/<pkg>` —— 看似包名问题，其实是**未认证**
   （npm 对未认证的 PUT 故意返回 404）。先 `npm whoami` 确认。
3. **账号启用了分阶段发布（staged publishing）**：
   - 普通 `npm publish` 只会留下一个 `0.0.0-stage` 占位包（描述是
     "Temporary package placeholder for staged publishing"），真版本进入暂存区；
   - `npm view` 默认**隐藏**暂存版本（`include-staged=false`），所以看起来像「只发了个空包」；
   - 加 `--include-staged` 才能看到真相：`npm view <pkg> versions --include-staged`。
4. **本地 npm 10.9.8 没有 `stage` 子命令**（需 npm 11+）：
   `npx --yes npm@latest stage list|approve <uuid> ...`
5. **2FA**：Publish 类型的 token 一律要 OTP（`EOTP`），只有 Automation 类型免；而 npm 已在
   收紧「绕过 2FA」。OTP 只有约 30 秒寿命，**跨会话转述基本来不及** —— 让用户在自己终端跑最快。
6. **沙箱写不了默认 npm cache**（`%LOCALAPPDATA%\npm-cache` → EPERM）。所有 npm 命令都要加：

```powershell
npm publish --cache "$env:TEMP\dsh-npm-cache" --otp=<6位码>
```

发布后的验证（比 `npm view` 更可信）：

```powershell
npm pack <pkg>            # 默认安装会拿到什么
npm install <pkg> --prefix <临时目录>   # 真装一遍，核对文件清单与 dsh.bundle
```

### 9.3 进 awesome 列表

- 贡献指南：<https://github.com/awesome-dsh-plugin/awesome-dsh-plugin/blob/main/contributing.md>
- **只加一个文件**：`data/plugins/<owner>__<repo>.yml`（本插件：`hg1048596-pixel__dsh-ppt-canvas.yml`）
- 两个 README 由脚本生成，**不要手改**
- 描述里的 `: `（冒号+空格）必须加引号，否则 YAML 解析成嵌套键
- 硬性门槛：`package.json` 有 `dsh.bundle`、仓库**创建满 1 天**、加 `dsh-plugin` topic
- 本插件 PR：**#8014（已合并）**，条目文件内容与仓库 `awesome-entry.yml` 一致

条目定稿（改了描述时两处要同步：仓库 About 与条目 `description.en`）：

```yaml
url: https://github.com/hg1048596-pixel/dsh-ppt-canvas
name: hg1048596-pixel/dsh-ppt-canvas
category: ui
description:
  en: 'Element-level PowerPoint canvas that edits the opened .pptx in place: click, marquee-select or pick a whole slide, describe the change, and the AI writes byte-preserving OOXML patches with undo and redo.'
  zh: '元素级 PPT 画布，就地改写已打开的 .pptx：点选、框选或整页选中后用自然语言描述改动，AI 以字节保真的 OOXML 补丁写入，支持撤销与重做。'
```

> 查重：列表里已有多个 PPT 插件，最接近的是 `yunfeizhu/dsh-pptx-editor`（浏览器内编辑 + 下载，
> 其 README 自述「不写、不覆盖 .pptx」）。本插件的差异是**就地改写磁盘文件 + 元素级画布选区 +
> 未触碰部件逐字节复制**，描述里刻意点明这点。

### 9.4 截图

市场详情页读仓库根的 `screenshots.json`（1-8 张，路径相对、不能跳出目录）：

```json
["assets/screenshot-1.png"]
```

换图只需推自己的仓库，不用改列表。不声明也可以（市场会从 README 抽图）。

### 9.5 npm 包的边界

- `files` 只含 `plugin/`、`cordis.patch.yml`、`README.md`、`LICENSE`（20 个文件，约 166 KB）
- `screenshots.json` 与 `assets/` **刻意不打包**（市场从 GitHub 读图，包体保持精简）
- 发布前务必确认没有第三方源码混入（历史问题见 §9.6）

### 9.6 ⚠️ 换行符坑（会让任何干净克隆的 `sync --check` 失败）

仓库必须保留 `.gitattributes`：

```gitattributes
* text=auto eol=lf
*.pptx binary
*.png  binary
```

原因：Windows 的 `core.autocrlf=true` 会把源码检出成 CRLF，而 `tools/sync-plugin.mjs` 是**逐字节**
比对的、构建又把源码原样内联进 `plugin/client.js` → 干净克隆必然报
`plugin/client.js is out of date`，构建也不可复现。加了属性后 `git worktree`/克隆检出均为 LF。

### 9.7 开源前的清理（已做过，别再引入）

- `tools/_*.js`（约 1.2 MB）是从 `app.asar` 抽出的 **DeepSeek 自家代码**（`dsh-client-ui-conversation`
  bundle、typert 生成物）→ 已移出跟踪并写进 `.gitignore`，本地需要时用 `tools/asar-extract.mjs` 重抽
- 文档里的本机用户名（`C:\Users\<user>`）已脱敏
- 发布前自检：

```powershell
git -C $dev grep -n -E "Hanson Gao|ghp_|github_pat_|sk-[A-Za-z0-9]{10}"   # 应为空
```
