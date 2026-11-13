# 开发与维护

本文保留原 README 中仍有用的技术说明，面向维护者。普通安装与使用见[中文首页](https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/README.md)。协议以 [CONTRACT](CONTRACT.md) 为准，历史调查见 [HANDOVER](HANDOVER.md) 与 [AUDIT](AUDIT.md)；历史环境结论不自动构成当前宿主兼容保证。

## 源码与构建

运行时只依赖 Node.js 内建模块；React 等客户端能力由 DSH 注入。React 18、jsdom 与 Playwright 仅用于开发验证。Node.js 22+、本机 Chromium 与 LibreOffice 构成当前复跑环境。

| 目录／文件 | 职责 |
| --- | --- |
| `host/index.js`、`host/api.js` | 插件装配、HTTP 路由与模型工具 |
| `host/deck-store.js` | 打开文稿、上下文、候选、串行修改与原子写盘 |
| `host/pptx-read.js`、`host/pptx-write.js` | OOXML 与 Deck／补丁转换 |
| `host/zip.js`、`host/xml.js` | ZIP 读写与保留命名空间前缀的 XML 解析 |
| `host/render.js`、`host/history.js` | LibreOffice 精确图与字节快照历史 |
| `client/app.js`、`client/canvas.js` | 状态、动作、原生画布手势与文字编辑 |
| `client/annotations.js`、`client/import.js` | 批注草稿／确认流程与文件导入 |
| `client/workspace-ui.js`、`client/ppt-style.js` | 工作台界面与主题 |
| `client/client.js` | DSH 模块、插槽、会话与能力注入 |
| `plugin/` | DSH 实际加载的分发产物，由源码同步生成 |
| `tools/build-client.mjs`、`tools/sync-plugin.mjs` | 内联工厂、CSS 与 Host 代码同步 |

实现改动从 `host/` 和 `client/` 开始，再生成分发目录：

```powershell
npm ci
npm run build
npm run check:sync
npm test
```

Host 代码更新后需重新加载 DSH 进程。客户端 bundle 刷新页面后更新；客户端声明、插件加载行或新增安装需要重启宿主。不要将某一版本的热更新行为当作所有 DSH 版本的保证。

## 架构与数据流

客户端通过 HTTP 获取 Deck，调用 DSH 会话发送要求；模型通过 `ppt_canvas_open`、`ppt_canvas_context`、`ppt_canvas_apply`、`ppt_canvas_history` 与 Host 交互。默认批注流程只提交候选，用户确认后才写盘；手动调整直接保存。

- Host 与磁盘内容是文稿的权威。写盘返回新 Deck，客户端以返回内容刷新；几何草稿只作临时预览。
- 上下文先暂存，再用 `requestId` 关联图片、指纹、页码及逐条授权。坐标使用幻灯片原始 px，不依赖界面缩放或 DPI。
- 补丁先在内存校验并生成候选；确认保存时复核文稿身份和内容，写入已验证的同一组字节。
- 修改原始 XML 树，保留未知属性、扩展和关系。未修改页面保持字节不变；撤销／重做回放完整快照，而非尝试逆算补丁。

插件优先连接自身的 loopback API：默认 `127.0.0.1:19488`，占用时顺延；宿主 `/dsh-ppt/api` 路由作为另一通道。实际连接地址应以运行状态为准。`client/app.js` 通过构造参数接收宿主能力，便于用真实 React、HTTP Host 与文稿副本测试。

## 补丁能力

| 操作 | 内容 |
| --- | --- |
| `setText`、`setTextStyle` | 文字及颜色、字号、字体、粗斜体、下划线、对齐 |
| `setFill`、`setLine` | 填充及描边；纯色为 `#RRGGBB`，显式 `null` 移除 |
| `setGeometry`、`move`、`resize` | 位置、尺寸与旋转；坐标为 96 DPI 的 px |
| `align` | 对齐与等距分布 |
| `setZ`、`bringToFront`、`sendToBack` | 绘制层级 |
| `duplicate`、`remove` | 复制与删除已有对象 |

`1 px = 9525 EMU`。可读的填充透明度／渐变不等于可写的全部样式；模型必须遵守实际补丁字段，不能据预览能力推断额外编辑能力。完整字段、错误码、预算和确认协议见 [CONTRACT](CONTRACT.md)。

## 本地安装与自检

普通用户优先使用市场或官方 CLI。源码联调可在项目目录运行本地 helper，参数中的双连字符必须保留：

```powershell
node tools/install-profile.mjs --profile desktop
node tools/install-profile.mjs --profile desktop --uninstall
```

helper 将 profile 的 `node_modules/dsh-ppt-canvas` 链接到源码，并调整该 profile 的依赖和 `dsh.profile.bundles`；因此只在明确选择本地安装时运行，不能用于测试套件或借机修改其他 profile。旧环境曾出现 pnpm store 位置不一致，该记录不是所有机器都需要手工绕过官方安装器的理由。

读取安装健康信息可请求 `/dsh-ppt/api/selftest`；不要把 Host 已加载与客户端已刷新混为一件事。通过“更多操作 → 高级与帮助 → 诊断与操作记录”查看文件、连接、渲染与错误。诊断可能包含本地路径和会话标识，提交 issue 前按需脱敏。

## 测试、样板与隔离

```powershell
npm test
npm run test:browser
npm run test:simulation
npm run preview
node tools/preview-workbench.mjs --check
```

`npm test` 固定运行 24 个套件与一次分发同步校验。缺少 LibreOffice 的跳过状态默认不算通过；若维护者有意接受环境缺项，可显式运行 `node tools/test-all.mjs --allow-skip`，报告必须保留跳过事实。

汇总器为每个套件创建独立 home、临时目录、DSH 数据根和渲染缓存，不能访问或清理用户的真实 profile、文稿与撤销历史。浏览器使用临时上下文，不接管现有浏览器会话。性能回归单进程运行，避免多个 Chromium／LibreOffice 任务互相争抢资源。

需要截图时，将 `DSH_PPT_TEST_ARTIFACTS` 设为绝对目录；需要指定浏览器时使用 `DSH_PPT_BROWSER_EXECUTABLE` 或 `CHROMIUM_PATH`。不要提交 `.npm-cache`、`test-artifacts`、本地 profile 或用户文件副本。

`npm run preview` 使用正式组件与真实文档引擎，编辑临时演示文稿。AI 响应固定为仿真候选，用于检查批注与整批确认，不调用付费模型。正常插件仍使用 DSH 会话；样板不证明真实 DSH 或 Mac 实机已验收。

截至本轮，最终覆盖为 382/382、0 跳过。首次完整运行的旧 Mac 缩放期望修正后，该专项另行复验通过；各次结果分开保留。性能、原始记录与透明渐变控制实验见 [UI-POLISH-ACCEPTANCE](UI-POLISH-ACCEPTANCE.md)，平台边界见 [SIMULATION-ACCEPTANCE](SIMULATION-ACCEPTANCE.md)。

## 素材与排障

演示素材保存在 `tests/fixtures/demo.pptx`。`tools/build-demo-pptx.py` 和 `tools/demo-deck.json` 用于生成素材，需要 Python 与 python-pptx，但插件运行时不依赖 Python。100 页／5,000 对象基准由 `node tools/build-benchmark.mjs` 生成。

```powershell
node tools/inspect-deck.mjs tests/fixtures/demo.pptx
node tools/inspect-deck.mjs tests/fixtures/demo.pptx --json
node tools/probe-status.mjs
```

- 页面不刷新：先区分源码、`plugin/` 分发目录与实际安装目标，核对 `npm run check:sync`，再检查加载状态。
- 精确图或截图失败：检查 LibreOffice、当前文件与错误记录。截图失败不能降级为无图片的 AI 请求。
- 保存失败：工作台保留失败说明与恢复入口；检查文件占用、外部修改和原文件／导入副本身份，不强制覆盖新内容。
- 排版近似：先比较精确 PNG，再定位轻量预览中的对象。主题阴影、复杂图表和混合字体存在已知边界，不据此重写 PPT 内容。
- 文档命令与表格：只做结构化编辑，保留文件名与 CLI 的连字符。`tools/fix-readme-commands.mjs` 记录过往损坏模式，不能代替逐条核实参数；禁止对 README 全局删除连字符。

导入数据、草稿、批次记录与历史边界见 [CONTRACT](CONTRACT.md)；导入响应丢失、重试与副本复用的验证见 [IMPORT-ACCEPTANCE](IMPORT-ACCEPTANCE.md)。发布与市场流程由维护者按当次实际状态执行，历史交接文档不作为自动发布命令。
