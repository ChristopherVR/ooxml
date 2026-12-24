# Angular

`WordEditorComponent`（`<word-editor>`）是一个独立组件：每个编辑器属性对应一个 `@Input`，每个事件对应一个 `@Output`，句柄成员位于组件实例上。

[试用演示](/demo-angular/) · [绑定契约](/zh/bindings) · [元素 API](/zh/api)

## 安装 {#install}

```bash
npm install docx-angular-viewer
```

对等依赖：`@angular/core` 19 或更高版本。该包会引入 `docx-core`、`ooxml-core` 和 `ooxml-ui`，并重新导出 Word 模型 API（`createDocument`、`loadDocument`、`loadDocx`、`saveDocx` 及相关类型），因此安装一个包即可。每个应用只使用一个 Word 编辑器包：它们注册的都是同一个 `<docx-editor>` 元素。编辑器在自己的 Shadow Root 中自行设置样式；请为其宿主设置高度。

## 用法 {#usage}

```ts
import { Component, viewChild } from '@angular/core';
import { createDocument, WordEditorComponent } from 'docx-angular-viewer';

@Component({
	standalone: true,
	imports: [WordEditorComponent],
	template: `
		<button (click)="editor().zoomIn()">放大 ({{ zoom }}%)</button>
		<word-editor
			class="editor"
			[documentModel]="model"
			[(readOnly)]="readOnly"
			(documentChange)="model = $event"
			(zoomChange)="zoom = $event"
			(documentLoad)="onLoad()"
		/>
	`,
})
export class EditorComponent {
	readonly editor = viewChild.required(WordEditorComponent);
	model = createDocument();
	readOnly = false;
	zoom = 100;
	onLoad() {
		console.log(this.editor().getPageCount());
	}
}
```

## 属性 {#props}

每个属性都是可选的。

| 输入                            | 类型                                         | 默认值             | 作用                                                                                                            |
| ------------------------------- | -------------------------------------------- | ------------------ | --------------------------------------------------------------------------------------------------------------- |
| `[documentModel]`               | `DocumentModel`                              | 无（一个空白文档） | 要显示的文档。不同的对象会替换文档；编辑器发出的模型永远不会被回写赋值。                                        |
| `[readOnly]`                    | `boolean`                                    | `false`            | 宿主的只读开关。`viewer` 角色、`capabilities.edit` 关闭、已签名的文档或无法编辑的云文件同样会使编辑器变为只读。 |
| `[fileName]`                    | `string`                                     | `Document1.docx`   | 标题栏中的名称，由保存和下载使用。设置或更改时会被转发。                                                        |
| `[reviewAuthor]`                | `string`                                     | `Author`           | 修订和批注的作者。                                                                                              |
| `[reviewDisplay]`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`            | 修订的显示方式。                                                                                                |
| `[locale]`                      | `string`                                     | `'en'`             | 界面语言：`en`、`fr`、`de`、`es`、`zh-CN`、`ja`、`ko` ，或映射到其中之一的语言标签。                            |
| `[theme]`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`           | 界面配色方案；参见[主题](/zh/theming)。                                                                         |
| `[themeColors]`                 | `Partial<EditorTheme>`                       | 无                 | 以 `--dve-*` 自定义属性形式应用的覆盖值。                                                                       |
| `[showToolbar]`                 | `boolean`                                    | `true`             | 显示功能区。                                                                                                    |
| `[showThumbnails]`              | `boolean`                                    | `false`            | 页面缩略图栏（打印版式）。                                                                                      |
| `[hiddenActions]`               | `RibbonActionInput[]`                        | `[]`               | 按 id 隐藏的功能区控件（`RIBBON_ACTION_IDS`）。                                                                 |
| `[ribbonAddIns]`                | `RibbonAddInTab[]`                           | 无                 | 位于 Word 自带选项卡之后的宿主功能区选项卡。                                                                    |
| `[customization]`               | `WordCustomization \| null`                  | `null`             | 功能、隐藏的选项卡、后台页面、上下文菜单命令。请保持该对象稳定。                                                |
| `[atomicFields]`                | `boolean`                                    | `false`            | 每个正文域作为一个整体单元。                                                                                    |
| `[highlightEditableControls]`   | `boolean`                                    | `false`            | 在打印版式中为可编辑的内容控件着色。                                                                            |
| `[contentLockAllowsFormatting]` | `boolean`                                    | `false`            | 允许在内容锁定的控件内设置字符格式。                                                                            |
| `[fieldShading]`                | `'never' \| 'always' \| 'selected'`          | `'never'`          | Word 的域底纹（仅用于显示）。                                                                                   |
| `[decorations]`                 | `DocxDecoration[]`                           | `[]`               | 宿主在打印版式中于目标上方绘制的方框（仅用于显示）。                                                            |
| `[readAloud]`                   | `ReadAloudOptions \| null`                   | `null`             | 朗读选项（`stopOnEdit`）。                                                                                      |
| `[collaboration]`               | `DocxCollaborationOptions \| null`           | `null`             | 设置后即在一个房间中共享文档；`null` 则离开。请保持该对象稳定。                                                 |
| `[storage]`                     | `DocumentStorage \| null`                    | `null`             | 用于“文件 > 保存”和“打开”的宿主存储。                                                                           |
| `[fileProviders]`               | `CloudFileProvider[] \| null`                | `null`             | “文件 > 打开”中的云位置。                                                                                       |
| `[onlineVideoHosts]`            | `string[] \| null`                           | `null`             | “插入 > 联机视频”可以嵌入的站点。                                                                               |
| `[onlineVideoSearch]`           | `OnlineVideoSearchProvider \| null`          | `null`             | 宿主的视频搜索。                                                                                                |
| `[buildingBlocksStore]`         | `WordBuildingBlocksStore \| null`            | `null`             | 所有文档共享的构建基块。                                                                                        |
| `[fieldFileSource]`             | `WordFieldFileSource \| null`                | `null`             | 更新域时打开 INCLUDETEXT 和 INCLUDEPICTURE 指定的文件。                                                         |
| `[documentSigner]`              | `PackageSigner \| null`                      | `null`             | 用于“签名”的签名密钥。                                                                                          |
| `[fonts]`                       | `HostFontsOption`                            | 无                 | 在排版前注册、并在 PDF 导出中嵌入的字体文件。                                                                   |
| `[limits]`                      | `DocxLoadLimits`                             | 核心默认值         | 之后加载所使用的包限制。                                                                                        |

`collaboration`、`customization`、`storage`、`fileProviders` 等对象在对象变化时才会被转发，因此请保持它们稳定，而不要在每次更新时都创建新的字面量。不同的 `documentModel` 对象会替换文档；切勿原地修改模型。

## 事件 {#events}

| 输出                    | 载荷                                             | 触发时机                                                     |
| ----------------------- | ------------------------------------------------ | ------------------------------------------------------------ |
| `(documentChange)`      | `DocumentModel`                                  | 文档被编辑。                                                 |
| `(documentError)`       | `Error`                                          | 加载、保存、打印或编辑失败。                                 |
| `(documentWarning)`     | `string`                                         | 非致命的提示。                                               |
| `(documentLoad)`        | `{ model, fileName, source }`                    | 文档已显示并就绪（`source` 为 `file`、`cloud` 或 `model`）。 |
| `(liveStatus)`          | `{ state, connection, received }`                | 实时更改已开始，或其状态已改变（自动保存）。                 |
| `(dirtyChange)`         | `boolean`                                        | 出现或清除了未保存的更改。                                   |
| `(pageChange)`          | `{ page, pageCount }`                            | 打印版式的页码或总页数发生变化。                             |
| `(zoomChange)`          | `number`                                         | 缩放比例（百分比）发生变化。                                 |
| `(modeChange)`          | `{ mode, view }`                                 | 编辑模式或文档视图发生变化。                                 |
| `(readOnlyChange)`      | `(readOnly, { readOnly, locked, hostReadOnly })` | “编辑/查看”发生变化；请镜像 `hostReadOnly`。                 |
| `(selectionChange)`     | `DocxSelectionRange \| null`                     | 正文选区发生移动。                                           |
| `(fieldSelect)`         | `FieldSelection`                                 | 选区移到了另一个正文域上。                                   |
| `(fileCommand)`         | `CustomEvent<FileCommandDetail>`                 | 可取消：调用 `preventDefault()` 即可接管“文件”命令。         |
| `(ribbonAction)`        | `RibbonAction`                                   | 使用了某个功能区控件。                                       |
| `(ribbonCustomize)`     | `string[]`                                       | 显示的功能区命令发生了变化；请持久化这些 id。                |
| `(ribbonAddIn)`         | `{ tab, command }`                               | 选择了宿主选项卡中的某个命令。                               |
| `(collaborationChange)` | `DocxCollaborationState`                         | 共享已开始、已停止、已重新连接，或参与者发生变化。           |
| `(ready)`               | `EditorHandle`                                   | 编辑器挂载后立即触发一次（在文档加载之前）。                 |
| `(error)`               | `Error`                                          | `(documentError)` 的共享名称。                               |

`file-command` 处理函数接收的是可取消的事件本身；其他处理函数接收的是 detail。在镜像 `readOnly` 时，请保存 `hostReadOnly`，这样共享房间中的 `viewer` 角色就不会变成你自己的设置。

最后几行是所有产品绑定共用的标准生命周期回调；每个回调与其对应的 Word 事件名同时触发，每个事件只触发一次。没有 `(load)` 输出：`load` 是打开字节的句柄方法，因此请监听 `(documentLoad)`。

## 命令式句柄 {#the-imperative-handle}

组件实例本身就是句柄：通过 `viewChild(WordEditorComponent)`（或 `@ViewChild`）获取它。在视图初始化之前 `element` 为 `undefined`，且此前调用方法会抛出异常。

```ts
this.editor().setMode('view');
const page = this.editor().getPage();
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

组件的 `state` 是一个 signal，其中保存 `WordEditorState` 快照（`loading`、`dirty`、`mode`、`view`、`zoom`、`page`、`pageCount`、`canUndo`、`canRedo`、`selection`、`collaboration` 和 `fileName`）；在视图初始化之前以及销毁之后它为 `null`，并且在没有任何变化时保持同一个对象。`handle` 则是作为单个对象的句柄。

```ts
readonly editor = viewChild.required(WordEditorComponent);
readonly saved = computed(() => !this.editor().state()?.dirty);
```

`state` 是只读的（`Signal`，而非 `WritableSignal`）：编辑器负责写入，宿主只负责读取。

`WordEditorComponent` 的输入和输出是 `@Input` / `EventEmitter` 字段，因此宿主可以在代码中为输入赋值（`editor.readOnly = true`），也可以用 RxJS 管道处理输出。模板绑定、`setInput` 和 `[(readOnly)]` 的用法与任何组件相同，而 `toSignal(editor.zoomChange)` 可以把输出转换为 signal。

### Signal 组件 {#signal-component}

`WordEditorSignalsComponent`（`<word-editor-signals>`）是用 signal 编写的同一个编辑器：每个输入都是 `input()`，`readOnly` 是 `model()`（因此 `[(readOnly)]` 可用），每个输出都是 `output()`，状态是同样只读的 `state` signal，句柄则是其 `handle` 字段，而不是类上的方法。它的输入和输出名称与 `WordEditorComponent` 相同，包括 `documentLoad`。请在模板中绑定其输入，或使用 `setInput` 绑定（输入 signal 无法在代码中赋值），并使用 `subscribe` 订阅输出；`subscribe` 返回的是 `OutputRefSubscription` 而非 RxJS 订阅（`outputToObservable` 可以将其转换）。`WordEditorComponent` 没有任何改动，因此现有宿主仍可正常工作；二者任选其一即可。

```ts
@Component({
	standalone: true,
	imports: [WordEditorSignalsComponent],
	template: `
		<word-editor-signals
			#editor
			[documentModel]="model()"
			[(readOnly)]="locked"
			(documentLoad)="opened($event)"
		/>
		<button (click)="editor.handle.undo()" [disabled]="!editor.state()?.canUndo">撤销</button>
	`,
})
export class DocumentComponent {
	readonly model = input<DocumentModel>();
	readonly locked = signal(false);
	opened(detail: DocxDocumentLoadDetail) {
		console.log(detail);
	}
}
```

该包在编译时不使用 Angular 编译器，因此每个 signal 字段还会携带编译器原本会添加的装饰器元数据（一个 signal `@Input` 和一个 `@Output`，通过提前编译会忽略的别名应用）；它在 AOT 和 JIT 应用中都能正常工作。

## 构建块 {#building-blocks}

为每个宿主组件提供 `ViewerBuildingBlocks`，并在注入上下文中调用 `createViewerBuildingBlocks(() => options)`。它暴露只读 signal `toolbarProps`、`navigationProps`、`statusProps`、`loading`、`error`、`mode`、`dirty`、`selection`、`collaboration` 和 `actions`，用于 `<word-document-canvas>` 的 `canvasProps`，以及 `handle` 和 `documentChange`、`documentError`、`dirtyChange`、`pageChange` 发射器。

```html
<button [disabled]="!blocks.actions().availability.undo" (click)="blocks.actions().undo()">
	撤销
</button>
<word-document-canvas [canvasProps]="blocks.canvasProps" />
```

有关每个字段和 `actions` 模型，参见[构建块](/zh/building-blocks)。

## 清理 {#cleanup}

`ngOnDestroy` 会销毁编辑器：移除监听器，离开绑定加入的房间，并移除元素。构建块服务通过 `DestroyRef` 释放。

## 协作 {#collaboration}

设置 `collaboration` 可在房间中共享已加载的文档，将其设为 `null` 则离开；`collaboration-change` 报告状态（`{ active, roomId, status, synced, people }`），构建块则将其保存为 `collaboration`。`viewer` 角色会锁定编辑（`getMode()` 读取为 `view`）。参见[协作](/zh/collaboration)。

## 主题 {#theming}

`theme` 可取 `light`、`dark` 或 `auto`（跟随最近的 `data-office-theme` 作用域，然后跟随系统）。界面读取共享的 `--office-*` 令牌，因此 `data-office-theme` 祖先会让编辑器与页面其余部分使用同一主题；`themeColors` 则在其上应用 Word 的 `--dve-*` 覆盖值。主题切换永远不会改变文档。参见[主题](/zh/theming)。

## 协作、默认值与助手

从 `docx-angular-viewer` 导入：`injectWordCollaboration`、`injectWordAssistant`、`provideOfficeDefaults` 和 `injectOfficeDefaults`。在注入上下文中调用注入函数，例如在字段初始化器中，并传入编辑器的 `viewChild` signal。`WordEditorComponent` 和 `WordEditorSignalsComponent` 都接受默认值。

```ts
providers: [provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' }))];

export class HostComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly sharing = injectWordCollaboration(this.editor);
	protected readonly assistant = injectWordAssistant(this.editor, () => ({ mode: 'review' }));
}
```

两者的 `state` 都是 signal。`locale` 和 `theme` 输入在设置之前读取为 `undefined`；编辑器仍以 `en` 和 `auto` 启动。规则、模式和限制见[协作、默认值与助手](/zh/host-features)。
