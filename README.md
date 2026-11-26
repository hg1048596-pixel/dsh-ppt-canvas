<p align="center">
  <img src="https://raw.githubusercontent.com/hg1048596-pixel/dsh-ppt-canvas/main/assets/icon.svg" alt="dsh-ppt-canvas" width="112" height="112">
</p>
<h1 align="center">dsh-ppt-canvas</h1>

<p align="center">
  <strong>简体中文</strong> · <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/README.en.md">English</a>
</p>

<p align="center">
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/package.json"><img src="https://img.shields.io/badge/version-1.1.0-2563eb?style=flat-square" alt="Version 1.1.0"></a>
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/SIMULATION-ACCEPTANCE.md"><img src="https://img.shields.io/badge/DSH-Desktop%2FWeb%20simulation-0f766e?style=flat-square" alt="DSH Desktop / Web：仿真验收"></a>
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/package.json"><img src="https://img.shields.io/badge/Node-22%2B-337a48?style=flat-square&amp;logo=nodedotjs&amp;logoColor=white" alt="Node 22+"></a>
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/LICENSE"><img src="https://img.shields.io/badge/license-MIT-64748b?style=flat-square" alt="MIT license"></a>
</p>

<p align="center">
  <strong>在原画布标出要改的地方，检查 AI 方案，再整批保存。</strong><br>
  DeepSeek Harness 的 PPT 编辑工作台。
</p>

<p align="center">
  <a href="#quick-start"><img src="https://img.shields.io/badge/Quick_Start-2563eb?style=for-the-badge" alt="快速开始"></a>
  <a href="#how-it-works"><img src="https://img.shields.io/badge/How_It_Works-0f766e?style=for-the-badge" alt="工作方式"></a>
  <a href="#documentation"><img src="https://img.shields.io/badge/Documentation-334155?style=for-the-badge" alt="文档"></a>
  <a href="https://github.com/hg1048596-pixel/dsh-ppt-canvas/issues"><img src="https://img.shields.io/badge/Issues-334155?style=for-the-badge" alt="问题反馈"></a>
</p>

---

当前版本 **v1.1.0**，面向 DSH desktop／web profile。Windows 使用本机 Chromium、真实文档引擎与 LibreOffice 验证；Mac 交互、路径及 DSH／AI 会话链路按仿真验收，尚未据此声明 Mac 实机或真实 DSH 全平台验证。

- **直接编辑**：选择、移动、缩放和旋转对象，双击修改文字，支持多选、对齐及字节级撤销。
- **跨页批注**：点选对象或拖出区域，每处单独填写要求；整批发送真实页面截图、编号与坐标。
- **先检查后保存**：在原画布比较修改前后，逐条检查结果，确认后整批写盘，一步撤销。
- **连续操控**：指针中心缩放、触控板平移、逐页视角记忆，深浅主题与本机批注草稿。

<a id="how-it-works"></a>

## 工作方式

打开 `.pptx` → 直接调整或标注多处要求 → 发送给 DSH 会话 → 检查候选 → 确认保存。

![浅色工作台：画布、页面列表与批注摘要](https://raw.githubusercontent.com/hg1048596-pixel/dsh-ppt-canvas/main/assets/workbench-light.png)

<details>
<summary>深色主题、方案检查与窄窗口</summary>

![深色工作台](https://raw.githubusercontent.com/hg1048596-pixel/dsh-ppt-canvas/main/assets/workbench-dark.png)

![原画布候选检查与整批确认](https://raw.githubusercontent.com/hg1048596-pixel/dsh-ppt-canvas/main/assets/annotation-review.png)

![窄窗口侧栏与批注输入](https://raw.githubusercontent.com/hg1048596-pixel/dsh-ppt-canvas/main/assets/workbench-compact.png)

</details>

截图来自相同组件与真实文档引擎的本机样板；方案检查图使用固定 AI 仿真候选，不代表真实模型效果。操控期间使用轻量预览，精确图就绪后接管；复杂主题阴影、图表与混合排版以精确预览为准。

<a id="quick-start"></a>

## 安装

在插件市场搜索 npm 包名 **`dsh-ppt-canvas`**，安装到实际使用的 profile；也可用官方 CLI 安装或升级：

```powershell
dsh plugin --profile desktop add dsh-ppt-canvas@1.1.0
```

使用网页版时将 `desktop` 换成 `web`，完成后重启对应 DSH。准备 **Node.js 22+** 与 **LibreOffice**；精确页面预览和发给 AI 的截图需要 LibreOffice，AI 会话需选用支持图片输入的模型。插件运行时不额外安装 npm 依赖。

源码联调、安装自检及本地 helper 见[开发指南][development]。

## 在 DSH 中使用

1. 点击侧边栏底部 **PPT 画布**，或将一个 `.pptx` 拖到入口／最小化按钮／工作台。也可在“更多操作 → 打开本地演示文稿”选择文件。
2. 单击选择对象，双击、Enter 或 F2 编辑文字；拖动把手调整大小，属性栏可修改位置和样式。手动编辑直接保存。
3. 按 **A** 添加批注：点击对象或拖出区域，在目标旁填写要求；可跨页继续添加。Enter 换行，Ctrl／⌘ + Enter 完成当前条，**不会发送 AI**。窄窗口或空间不足时，唯一编辑框移入右栏并保留光标选区。
4. 在右栏勾选本批要求，点击“发送 N 条修改要求”；用“修改前／修改后”和“上一处／下一处”检查方案，最后确认整批保存。生成或放弃候选不会写入文稿。
5. 点击右上角 **返回 DSH** 收起画布。焦点在画布时，Esc 会先退出当前操作或清除选择，再按可收起。重新打开后可以继续编辑。

标题栏显示修改保存到了哪份文稿。编辑导入副本时，从 **更多操作 → 导出已保存的 PPTX** 取回文件。草稿和已完成的批注可用同一菜单导出为 JSON。下次启动后，点 **继续上次文稿** 可找回副本和本机草稿。

| 操作 | 快捷键 |
| --- | --- |
| 选择／批注／抓手 | V／A／H |
| 多选 | Shift、Ctrl／⌘ + 点击 |
| 完成编辑／取消 | Ctrl／⌘ + Enter／Esc |
| 撤销／重做 | Ctrl／⌘ + Z／Ctrl／⌘ + Shift + Z |
| 缩放／平移 | Ctrl／⌘ + 滚轮；触控板双指滚动、空格 + 拖动或中键 |

**文件与能力边界：**仅支持 `.pptx`，单文件最多 **80 MiB**，同时打开一份文稿。能取得真实本地路径时直接编辑原件；浏览器只提供文件内容时，打开持久保存的**导入副本**，标题栏明确标记。副本默认在 `~/.dsh/ppt-canvas/imports/`，可用 `DSH_PPT_DATA_ROOT` 指定数据根目录。

批注通常每批最多 **4 页**，宿主图片额度更低时跟随其限制；超额、不支持、冲突或失效定位会提示，草稿保留。草稿与最近 30 轮批次记录保存在当前设备的 localStorage，不是云同步或 PPT 原生评论；撤销最多 50 步。当前用于编辑已有文稿，不提供从主题／大纲生成整稿、新建页面或插入本地图片等完整制作功能。详见[协议与能力边界][contract]。

<a id="documentation"></a>

## 文档

- [开发指南][development]：目录、构建、自检、排障与测试隔离。
- [协议与能力][contract]：Deck、补丁、批注授权、确认写盘及存储边界。
- [界面精修验收][polish] · [导入验收][import] · [Mac 与 DSH 仿真范围][simulation]。

## 开发

```powershell
npm ci
npm run build
npm test
npm run preview
```

需要本机 Chromium 和 LibreOffice。样板编辑临时演示文稿，AI 使用固定仿真响应；正常插件连接 DSH 会话。最终覆盖 **382/382 项通过、0 跳过**；首次全量中的旧 Mac 缩放期望修正后专项复验通过，完整过程与性能边界见[验收记录][polish]，不将复验表述为首次全绿。

[问题反馈](https://github.com/hg1048596-pixel/dsh-ppt-canvas/issues) · [MIT License](https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/LICENSE)

[development]: https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/DEVELOPMENT.md
[contract]: https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/CONTRACT.md
[polish]: https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/UI-POLISH-ACCEPTANCE.md
[import]: https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/IMPORT-ACCEPTANCE.md
[simulation]: https://github.com/hg1048596-pixel/dsh-ppt-canvas/blob/main/docs/SIMULATION-ACCEPTANCE.md
