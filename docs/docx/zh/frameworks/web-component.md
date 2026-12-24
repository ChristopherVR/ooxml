# Web 组件

每个绑定挂载的都是同一个 `<docx-editor>` 自定义元素。当你的页面没有使用框架，或使用的框架没有对应的适配器时，可以直接使用它。`docx-vanilla-viewer` 会注册它（`registerDocxEditor()`）；`ooxml-ui/docx` 则是同一个元素。

[试用演示](/demo-vanilla/) · [绑定契约](/zh/bindings) · [元素 API](/zh/api)

## 安装 {#install}

```bash
npm install docx-vanilla-viewer
```

对等依赖：无框架依赖。该包会引入 `docx-core`、`ooxml-core` 和 `ooxml-ui`，并重新导出 Word 模型 API（`createDocument`、`loadDocument`、`loadDocx`、`saveDocx` 及相关类型），因此安装一个包即可。每个应用只使用一个 Word 编辑器包：它们注册的都是同一个 `<docx-editor>` 元素。编辑器在自己的 Shadow Root 中自行设置样式；请为其宿主设置高度。

## 用法 {#usage}

```html
<docx-editor id="editor" file-name="Report.docx" locale="de" theme="dark"></docx-editor>
<script type="module">
	import { registerDocxEditor } from 'docx-vanilla-viewer';
	registerDocxEditor();
	const editor = document.querySelector('#editor');
	editor.addEventListener('document-load', (event) => console.log(event.detail.fileName));
	editor.addEventListener('zoom-change', (event) => console.log(`${event.detail}%`));
	const bytes = await (await fetch('/report.docx')).arrayBuffer();
	await editor.load(bytes);
</script>
```

特性（attribute）包括：`locale`、`read-only`、`file-name`、`review-author`、`review-display`、`theme`、`show-thumbnails` 和 `show-toolbar`（`DOCX_EDITOR_ATTRIBUTES`）。其他一切都是属性（property）。

## 属性 {#props}

每个属性都是可选的。

| 属性                          | 类型                                         | 默认值             | 作用                                                                                                            |
| ----------------------------- | -------------------------------------------- | ------------------ | --------------------------------------------------------------------------------------------------------------- |
| `documentModel`               | `DocumentModel`                              | 无（一个空白文档） | 要显示的文档。不同的对象会替换文档；编辑器发出的模型永远不会被回写赋值。                                        |
| `readOnly`                    | `boolean`                                    | `false`            | 宿主的只读开关。`viewer` 角色、`capabilities.edit` 关闭、已签名的文档或无法编辑的云文件同样会使编辑器变为只读。 |
| `fileName`                    | `string`                                     | `Document1.docx`   | 标题栏中的名称，由保存和下载使用。设置或更改时会被转发。                                                        |
| `reviewAuthor`                | `string`                                     | `Author`           | 修订和批注的作者。                                                                                              |
| `reviewDisplay`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`            | 修订的显示方式。                                                                                                |
| `locale`                      | `string`                                     | `'en'`             | 界面语言：`en`、`fr`、`de`、`es`、`zh-CN`、`ja`、`ko` ，或映射到其中之一的语言标签。                            |
| `theme`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`           | 界面配色方案；参见[主题](/zh/theming)。                                                                         |
| `themeColors`                 | `Partial<EditorTheme>`                       | 无                 | 以 `--dve-*` 自定义属性形式应用的覆盖值。                                                                       |
| `showToolbar`                 | `boolean`                                    | `true`             | 显示功能区。                                                                                                    |
| `showThumbnails`              | `boolean`                                    | `false`            | 页面缩略图栏（打印版式）。                                                                                      |
| `hiddenActions`               | `RibbonActionInput[]`                        | `[]`               | 按 id 隐藏的功能区控件（`RIBBON_ACTION_IDS`）。                                                                 |
| `ribbonAddIns`                | `RibbonAddInTab[]`                           | 无                 | 位于 Word 自带选项卡之后的宿主功能区选项卡。                                                                    |
| `customization`               | `WordCustomization \| null`                  | `null`             | 功能、隐藏的选项卡、后台页面、上下文菜单命令。请保持该对象稳定。                                                |
| `atomicFields`                | `boolean`                                    | `false`            | 每个正文域作为一个整体单元。                                                                                    |
| `highlightEditableControls`   | `boolean`                                    | `false`            | 在打印版式中为可编辑的内容控件着色。                                                                            |
| `contentLockAllowsFormatting` | `boolean`                                    | `false`            | 允许在内容锁定的控件内设置字符格式。                                                                            |
| `fieldShading`                | `'never' \| 'always' \| 'selected'`          | `'never'`          | Word 的域底纹（仅用于显示）。                                                                                   |
| `decorations`                 | `DocxDecoration[]`                           | `[]`               | 宿主在打印版式中于目标上方绘制的方框（仅用于显示）。                                                            |
| `readAloud`                   | `ReadAloudOptions \| null`                   | `null`             | 朗读选项（`stopOnEdit`）。                                                                                      |
| `collaboration`               | `DocxCollaborationOptions \| null`           | `null`             | 设置后即在一个房间中共享文档；`null` 则离开。请保持该对象稳定。                                                 |
| `storage`                     | `DocumentStorage \| null`                    | `null`             | 用于“文件 > 保存”和“打开”的宿主存储。                                                                           |
| `fileProviders`               | `CloudFileProvider[] \| null`                | `null`             | “文件 > 打开”中的云位置。                                                                                       |
| `onlineVideoHosts`            | `string[] \| null`                           | `null`             | “插入 > 联机视频”可以嵌入的站点。                                                                               |
| `onlineVideoSearch`           | `OnlineVideoSearchProvider \| null`          | `null`             | 宿主的视频搜索。                                                                                                |
| `buildingBlocksStore`         | `WordBuildingBlocksStore \| null`            | `null`             | 所有文档共享的构建基块。                                                                                        |
| `fieldFileSource`             | `WordFieldFileSource \| null`                | `null`             | 更新域时打开 INCLUDETEXT 和 INCLUDEPICTURE 指定的文件。                                                         |
| `documentSigner`              | `PackageSigner \| null`                      | `null`             | 用于“签名”的签名密钥。                                                                                          |
| `fonts`                       | `HostFontsOption`                            | 无                 | 在排版前注册、并在 PDF 导出中嵌入的字体文件。                                                                   |
| `limits`                      | `DocxLoadLimits`                             | 核心默认值         | 之后加载所使用的包限制。                                                                                        |

`collaboration`、`customization`、`storage`、`fileProviders` 等对象在对象变化时才会被转发，因此请保持它们稳定，而不要在每次更新时都创建新的字面量。不同的 `documentModel` 对象会替换文档；切勿原地修改模型。

## 事件 {#events}

| DOM 事件               | 载荷                                             | 触发时机                                                     |
| ---------------------- | ------------------------------------------------ | ------------------------------------------------------------ |
| `document-change`      | `DocumentModel`                                  | 文档被编辑。                                                 |
| `document-error`       | `Error`                                          | 加载、保存、打印或编辑失败。                                 |
| `document-warning`     | `string`                                         | 非致命的提示。                                               |
| `document-load`        | `{ model, fileName, source }`                    | 文档已显示并就绪（`source` 为 `file`、`cloud` 或 `model`）。 |
| `live-status`          | `{ state, connection, received }`                | 实时更改已开始，或其状态已改变（自动保存）。                 |
| `dirty-change`         | `boolean`                                        | 出现或清除了未保存的更改。                                   |
| `page-change`          | `{ page, pageCount }`                            | 打印版式的页码或总页数发生变化。                             |
| `zoom-change`          | `number`                                         | 缩放比例（百分比）发生变化。                                 |
| `mode-change`          | `{ mode, view }`                                 | 编辑模式或文档视图发生变化。                                 |
| `readonly-change`      | `(readOnly, { readOnly, locked, hostReadOnly })` | “编辑/查看”发生变化；请镜像 `hostReadOnly`。                 |
| `selection-change`     | `DocxSelectionRange \| null`                     | 正文选区发生移动。                                           |
| `field-select`         | `FieldSelection`                                 | 选区移到了另一个正文域上。                                   |
| `file-command`         | `CustomEvent<FileCommandDetail>`                 | 可取消：调用 `preventDefault()` 即可接管“文件”命令。         |
| `ribbon-action`        | `RibbonAction`                                   | 使用了某个功能区控件。                                       |
| `ribbon-customize`     | `string[]`                                       | 显示的功能区命令发生了变化；请持久化这些 id。                |
| `office-ribbon-add-in` | `{ tab, command }`                               | 选择了宿主选项卡中的某个命令。                               |
| `collaboration-change` | `DocxCollaborationState`                         | 共享已开始、已停止、已重新连接，或参与者发生变化。           |

`readonly-change` 携带 `{ readOnly, locked, hostReadOnly }`；`file-command` 本身就是可取消的事件。在镜像 `readOnly` 时，请保存 `hostReadOnly`，这样共享房间中的 `viewer` 角色就不会变成你自己的设置。

## 命令式句柄 {#the-imperative-handle}

元素本身就是它自己的句柄。它的方法即为句柄的方法（`getSelection` 除外，在元素上为 `getSelectionRange()`），此外还包括[元素 API](/zh/api) 中的其余方法：`saveBytes()`、`exportPdf()`、`reveal()`、`applyDocumentModel()`、`focusText()` 以及协作相关方法。

```ts
editor.goToPage(2);
editor.setMode('view');
console.log(editor.getZoom(), editor.getView(), editor.dirty);
```

| 成员                                                     | 返回值                       | 作用                                                       |
| -------------------------------------------------------- | ---------------------------- | ---------------------------------------------------------- |
| `element`                                                | `DocxEditorElement`          | `<docx-editor>`，用于[元素 API](/zh/api)。                 |
| `load(bytes)`                                            | `Promise<void>`              | 打开 `.docx`、`.doc` 或 PDF 字节。                         |
| `save()`                                                 | `Promise<Blob>`              | 已保存的 `.docx`；在 `markClean()` 之前 `dirty` 保持不变。 |
| `download(fileName?)`                                    | `Promise<void>`              | 保存、下载并标记为已保存。                                 |
| `markClean()`                                            | `void`                       | 声明内容已保存。                                           |
| `openCloudFile(file)`                                    | `Promise<void>`              | 从 `CloudFileProvider` 打开文件。                          |
| `setLiveEnabled(isEnabled)`                              | `void`                       | 打开或关闭自动保存和实时更改。                             |
| `dirty`                                                  | `boolean`                    | 未保存的更改（在 `dirty-change` 时重新读取）。             |
| `getPage()`, `getPageCount()`                            | `number`                     | 打印版式的页码与总页数；没有页面时为 `1`。                 |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | 页面导航；无处可去时为 `false`。                           |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | 以百分比表示的缩放（25 到 200，每步 10）。                 |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | 历史记录；只读、加载中或无事可做时为 `false`。             |
| `getSelection()`                                         | `DocxSelectionRange \| null` | 以自动化位置表示的正文选区。                               |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | 当前有效的编辑模式；`setMode` 设置宿主的开关。             |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | `print`、`draft`、`web`、`read`、`outline` 或 `focus`。    |

在挂载之前和卸载之后，这些方法会抛出 `Editor is not mounted`（异步方法则返回被拒绝的 Promise），`markClean()` 不做任何事，`dirty` 读取为 `false`。需要文档的代码应在 document-load 事件中运行：那时页数、缩放和选区都已反映该文档。

## 响应式状态 {#reactive-state}

监听事件即可；每个事件都会说明应重新读取哪个 getter。元素的事件映射（`DocxEditorEventMap`）为 `addEventListener` 提供 TypeScript 类型。若要获得一个能跟随所有这些事件的快照，可对自己创建的元素使用 `docx-vanilla-viewer` 中的 `createWordEditorState(element)`：其提供 `current`、`subscribe(run)` 和 `dispose()`。

## 构建块 {#building-blocks}

`mountEditorSurface(host, options)`（来自任一框架包）只挂载文档表面，不包含功能区；原生的[构建块](/zh/building-blocks#vanilla)即以它为基础。

有关每个字段和 `actions` 模型，参见[构建块](/zh/building-blocks)。

## 清理 {#cleanup}

将元素从页面中移除会释放其视图、弹出层和宿主字体；其加入的房间会在元素离开超过当前任务后被离开（在父级之间移动则会保留房间）。若要立即离开，请自行调用 `stopCollaboration()`。

## 协作 {#collaboration}

设置 `collaboration` 可在房间中共享已加载的文档，将其设为 `null` 则离开；`collaboration-change` 报告状态（`{ active, roomId, status, synced, people }`），构建块则将其保存为 `collaboration`。`viewer` 角色会锁定编辑（`getMode()` 读取为 `view`）。参见[协作](/zh/collaboration)。

## 主题 {#theming}

`theme` 可取 `light`、`dark` 或 `auto`（跟随最近的 `data-office-theme` 作用域，然后跟随系统）。界面读取共享的 `--office-*` 令牌，因此 `data-office-theme` 祖先会让编辑器与页面其余部分使用同一主题；`themeColors` 则在其上应用 Word 的 `--dve-*` 覆盖值。主题切换永远不会改变文档。参见[主题](/zh/theming)。

## 协作、默认值与助手

`<docx-editor>` 元素没有框架 hook。对于房间和助手，请使用 `docx-vanilla-viewer` 中的辅助函数并跟随该元素：`createWordCollaboration()` 和 `createWordAssistant(options?)`，每个都带有 `follow(element)`。元素的 `collaboration` 属性按[协作](/zh/collaboration)所述共享文档。

```js
import { createWordAssistant } from 'docx-vanilla-viewer';
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(element); // <docx-editor> 元素
```

规则、模式和限制见[协作、默认值与助手](/zh/host-features)。
