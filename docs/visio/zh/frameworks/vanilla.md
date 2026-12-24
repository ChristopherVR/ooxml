# 原生 JavaScript

`visio-vanilla-viewer` 在不使用框架的情况下提供共享的 `<visio-viewer>`：一个控制器对象，带有句柄、状态、事件、设置器和 `destroy()`；以及构建模块的挂载函数，每个函数都返回一个销毁器（disposer）。

## 安装 {#install}

```bash
npm install visio-vanilla-viewer
```

## 用法 {#usage}

```ts
import { createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.getElementById('diagram')!, {
	theme: 'auto',
	onReady: () => console.log('mounted'),
	onDirtyChange: (dirty) => (saveButton.disabled = !dirty),
	onModeChange: (mode) => console.log('now', mode),
	onError: console.error,
});
fileInput.addEventListener('change', () => {
	const file = fileInput.files?.[0];
	if (file) void viewer.load(file);
});
const stop = viewer.subscribe((state) => (pageLabel.textContent = `Page ${state.pageIndex + 1}`));
// 稍后：
stop();
viewer.destroy(); // 幂等
```

宿主元素需要设置高度。你也可以直接使用元素（`<visio-viewer>`，由 `registerVisioViewer()` 注册），或使用 `mountViewer(host, options)`，这是各框架共享的较底层绑定（仅提供 `update()` 和 `destroy()`）。

## 选项 {#options}

`createVisioViewer(host, options)` 接受下面列出的每个属性、`events` 映射以及具名的回调槽。`update(patch)` 可以随后更改其中任何一项；省略的项保持原值。

| 选项            | 类型                                | 作用                                                                                                                                         |
| --------------- | ----------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------- |
| `document`      | `VisioDocument \| null`             | 要显示的已解析绘图，或用 `null` 清除它。若要传入字节、`Blob` 或 `File`，请使用 `load()`。                                                    |
| `pageIndex`     | `number`                            | 要显示的页面，从零开始。                                                                                                                     |
| `zoom`          | `number`                            | 缩放比例，其中 `1` 表示 100%（10% 到 800%）。                                                                                                |
| `showToolbar`   | `boolean`                           | 显示或隐藏功能区。                                                                                                                           |
| `canEdit`       | `boolean`                           | 编辑权限。除非传入 `false`，否则查看器可编辑。                                                                                               |
| `readOnly`      | `boolean`                           | `true` 使绘图只读，并优先于 `canEdit`；省略它则只解除这一限制。                                                                              |
| `locale`        | `string`                            | 界面语言，例如 `fr` 或 `zh-CN`。为空时依次使用“文件 > 选项”、`lang`、页面和浏览器的语言。                                                    |
| `theme`         | `'light' \| 'dark' \| 'auto'`       | 仅为此查看器设定 Office 主题；`auto`（默认值，删除该属性时也是如此）跟随页面。参见[主题](/zh/theming#the-theme-and-themecolors-properties)。 |
| `themeColors`   | `VisioThemeColors \| null`          | `--vv-*` 颜色覆盖项，例如 `{ accent: '#0f6cbd' }`；删除该属性会移除它们。                                                                    |
| `ribbonAddIns`  | `RibbonAddInTab[]`                  | 宿主在“帮助”之后添加的选项卡，与 Office 加载项的做法相同。                                                                                   |
| `collaboration` | `VisioCollaborationOptions \| null` | 设置期间在房间中共享已打开的绘图；设为 `null` 则保持不变。                                                                                   |
| `storage`       | `DocumentStorage \| null`           | 由宿主负责的保存、打开和自动恢复，取代下载和 IndexedDB。                                                                                     |
| `fileProviders` | `CloudFileProvider[]`               | “文件 > 打开”中的云端位置，例如 OneDrive。                                                                                                   |
| `customization` | `VisioCustomization \| null`        | 功能、隐藏的功能区选项卡、宿主“文件”选项卡页面以及右键菜单命令。                                                                             |
| `fonts`         | `HostFontsOption`                   | 由你的应用提供的字体文件：用于绘制、打印并嵌入 PDF。                                                                                         |
| `limits`        | `Partial<VisioPackageLimits>`       | 适用于之后打开的绘图的软件包限制；删除该属性则恢复默认值。                                                                                   |
| `events`        | `ViewerCallbacks`                   | 以事件名称为键的事件回调映射。从 `file-command` 返回 `false` 即可取消该命令。                                                                |

| 回调槽              | 调用时传入                                                |
| ------------------- | --------------------------------------------------------- |
| `onReady`           | 实例，挂载完成后调用（在 `createVisioViewer` 返回之前）。 |
| `onLoad`            | 已加载的 `VisioDocument`。                                |
| `onError`           | 一个 `Error`。                                            |
| `onDirtyChange`     | `true` 或 `false`，每次状态转换调用一次。                 |
| `onModeChange`      | `'edit'` 或 `'view'`。                                    |
| `onPageChange`      | 页面索引。                                                |
| `onZoomChange`      | 缩放比例。                                                |
| `onSelectionChange` | 选中的形状。                                              |

## 事件 {#events}

每个事件都会依次到达 `events` 映射、上面的回调槽，以及任何 `on(name, listener)` 监听器。若要取消“文件”命令，请从 `events['file-command']` 返回 `false`。

| 事件                   | 载荷                                                                                          |
| ---------------------- | --------------------------------------------------------------------------------------------- |
| `document-load`        | 已加载的 `VisioDocument`。                                                                    |
| `document-change`      | `{ document, dirty, kind }`，其中 `kind` 为 `edit`、`undo`、`redo`、`remote` 或 `save`。      |
| `document-error`       | 一个 `Error`，其消息使用查看器的语言。                                                        |
| `dirty-change`         | 出现未保存的更改时为 `true`，保存后（或撤销回已保存的位置）为 `false`。每次状态转换触发一次。 |
| `mode-change`          | `'edit'` 或 `'view'`：绘图变为可编辑或只读（权限、`viewer` 角色、只读文件、旧版绘图）。       |
| `page-change`          | 新的页面索引。                                                                                |
| `zoom-change`          | 新的缩放比例，每次缩放手势触发一次。                                                          |
| `shape-select`         | 主选形状，或 `null`。                                                                         |
| `selection-change`     | 所有选中的形状，按顺序排列。                                                                  |
| `office-ribbon-add-in` | 你的某个 `ribbonAddIns` 选项卡中的命令被选中。                                                |
| `collaboration-change` | 共享已开始、已停止，或其状态、同步或参与者发生变化。                                          |
| `live-status`          | 存储提供实时更改时，自动保存对绘图的处理状态。                                                |
| `file-command`         | 即将执行“新建”“打开”“保存”或“共享”；可通过 `events` 取消。                                    |

## 控制器 {#controller}

实例拥有每个句柄成员，一旦被销毁，这些成员就会抛出异常（或拒绝）：

| 成员                                           | 作用                                                                                                                                       |
| ---------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------ |
| `element`                                      | `<visio-viewer>` 元素（仅元素可用的成员，例如 `googleFonts`、`collaborationState`、`reconnectCollaboration()` 和 `stopCollaboration()`）。 |
| `controller`                                   | 状态控制器：`state`、`subscribe(listener)`、`markClean()`、`commitTextEdit()`。                                                            |
| `load(source, fileName?)`                      | 打开 `File`、`Blob`、`Uint8Array` 或 `ArrayBuffer`。                                                                                       |
| `createBlankDrawing(options?)`                 | 新建空白绘图。                                                                                                                             |
| `openCloudFile(file)`                          | 从 `CloudFileProvider` 打开文件，与“文件 > 打开”的做法相同。                                                                               |
| `applyEdits(edits)`                            | 经核心验证的编辑，合为一个撤销步骤。                                                                                                       |
| `replacePlainText(pageId, shapeId, text)`      | 替换形状的纯文本。                                                                                                                         |
| `selectShapes(shapes)`                         | 按页面范围内的标识选择形状。                                                                                                               |
| `selectAll()`                                  | 选择页面上的所有形状。                                                                                                                     |
| `clearSelection()`                             | 清除选择。                                                                                                                                 |
| `duplicateSelection()`                         | 复制选中的内容。                                                                                                                           |
| `copySelection()`                              | 复制选中的内容（需要用户手势）。                                                                                                           |
| `cutSelection()`                               | 剪切选中的内容（需要用户手势）。                                                                                                           |
| `pasteSelection()`                             | 粘贴形状（需要用户手势）。                                                                                                                 |
| `undo()`                                       | 撤销一步。                                                                                                                                 |
| `redo()`                                       | 重做一步。                                                                                                                                 |
| `cancelEdit()`                                 | 取消正在进行的编辑。                                                                                                                       |
| `exportVsdx()`                                 | 返回 `{ bytes, dirty, diagnostics }`；从不更改 `dirty`。                                                                                   |
| `saveDrawing()`                                | 与 `exportVsdx()` 相同，还会写入待处理的 VBA 项目编辑。                                                                                    |
| `fit()`                                        | 将页面适配到窗口。                                                                                                                         |
| `setLayerVisibility(pageId, layerId, visible)` | 仅在此视图中显示或隐藏图层。                                                                                                               |
| `resetLayerVisibility(pageId?)`                | 恢复已保存的图层可见性。                                                                                                                   |
| `exportSvg(options?)`                          | 当前页面的静态 SVG。                                                                                                                       |
| `createPrintSnapshot(options?)`                | 冻结的、可打印的页面。                                                                                                                     |

此外还有以下它自己的成员：

| 成员                                                                 | 作用                                                                    |
| -------------------------------------------------------------------- | ----------------------------------------------------------------------- |
| `getState()`                                                         | 控制器的状态；销毁后为 `null`。                                         |
| `subscribe(listener)`                                                | 立即调用一次 `listener`，并在每次状态变化时再次调用；返回取消订阅函数。 |
| `on(event, listener)`                                                | 监听一个事件；返回取消订阅函数。                                        |
| `update(patch)`                                                      | 更改属性和回调；省略的项保持原值。                                      |
| `setTheme(theme, colors?)`                                           | 设置 `theme`，并在给出时设置 `themeColors`。                            |
| `setLocale(locale)`, `setEditable(canEdit)`, `setReadOnly(readOnly)` | `update` 的简写形式。                                                   |
| `destroyed`                                                          | `destroy()` 是否已运行。                                                |
| `destroy()`                                                          | 卸载查看器并移除所有监听器；可以安全地调用两次。                        |

## 构建模块 {#building-blocks}

`createViewerBuildingBlocks(options)` 返回控制器、`toolbarProps`、`state`、`loading`、`error`、`mode`、`update(options)`、`subscribe(listener)`、`markClean()`、`commitTextEdit()`，以及各自返回销毁器的挂载函数：`mountCanvas(host)`、`mountToolbar(host, include?)`、`mountPageNavigation(select)`、`mountInspector(host)` 和 `mountShapes(host)`。`destroy()` 会销毁仍处于挂载状态的所有部件。

```ts
const blocks = createViewerBuildingBlocks({ content: bytes, canEdit: true, onDirtyChange });
const disposeCanvas = blocks.mountCanvas(canvasHost);
blocks.mountToolbar(toolbarHost, ['history', 'zoom']);
const paste = blocks.toolbarProps.actions.paste; // 形如 { available, reason?, needsHostUi }
```

`toolbarProps` 携带页面列表、缩放、选择、查找、本地化的 `labels`、`can...` 标志、每个操作回调，以及 `actions`：每个操作的可用性及其失败代码（`not-ready`、`read-only`、`no-selection` 等；参见[操作可用性](/zh/building-blocks#action-availability)）。在你传入 `canEdit: true` 之前，这些构建模块都是只读的。`onDirtyChange` 和 `onModeChange` 在每次状态转换时各触发一次，`markClean()` 用于确认保存。

## 清理 {#cleanup}

宿主消失时，请对查看器和构建模块调用 `destroy()`；两者都是幂等的。每个挂载函数返回的销毁器只移除它自己的部分。

## 协作 {#collaboration}

设置 `collaboration` 选项（或 `update({ collaboration })`）即可在房间中共享已打开的绘图；设为 `null` 则保持不变。共享状态以 `collaboration-change` 事件的形式到达，句柄的 `element` 则提供 `collaborationState`、`reconnectCollaboration()` 和 `stopCollaboration()`。参见[协作](/zh/collaboration)。

## 主题 {#theming}

`theme` 仅为此查看器选择浅色或深色，`themeColors` 覆盖其 `--vv-*` 颜色；两者都不会重新加载绘图，也不会改变其颜色。若二者都未设置，查看器会跟随页面共享的 `--office-*` 令牌（以及文档根元素上的 `data-office-theme`）。参见[主题](/zh/theming)。

## 协作、默认设置与助手 {#collaboration-defaults-and-the-assistant}

`visio-vanilla-viewer` 导出 `createVisioCollaboration()` 和 `createVisioAssistant(options?)`。二者各返回一个控制器：`follow(target)` 接收 `createVisioViewer` 的结果或 `<visio-viewer>` 元素，`subscribe` 和 `getSnapshot` 读取状态，`release` 停止跟随。这里没有默认值提供者：请在每个查看器上设置 `theme`、`themeColors` 和 `locale`。助手不发出任何网络请求，该包也不附带聊天面板。

```js
import { createVisioCollaboration, createVisioViewer } from 'visio-vanilla-viewer';

const viewer = createVisioViewer(document.querySelector('#diagram'));
const sharing = createVisioCollaboration();
sharing.follow(viewer);
sharing.subscribe(() => console.log(sharing.getSnapshot().status));
sharing.join({ roomId: 'plan' });
```

规则与限制请参阅[协作、默认设置与助手](/zh/host-features)。

另见：[绑定约定](/zh/bindings)、[查看器 API](/zh/api)、[构建模块](/zh/building-blocks)。[试用原生 JavaScript 演示](/demo/){target="_self"}。
