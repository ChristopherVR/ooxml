# Angular

`visio-angular-viewer` 把共享的 `<visio-viewer>` 提供为两个独立的 Angular 组件，它们拥有相同的输入、输出、只读的 `state` 信号，以及实例上的句柄成员：

- `VisioViewerComponent`（选择器 `visio-viewer-host`）使用装饰器：`@Input()` 字段既可以在模板中绑定，也可以在代码中赋值；`EventEmitter` 输出可以用 RxJS 的 `pipe()` 处理；并使用 `ngOnChanges`。
- `VisioViewerSignalsComponent`（选择器 `visio-viewer-signals`）使用信号编写：信号形式的 `input()`（在代码中通过调用来读取，如 `viewer.zoom()`；代码无法对其赋值）和 `output()`（使用 `subscribe`，或用 `outputToObservable` 转换为 RxJS）。一个 `effect()` 负责转发输入的变化。

模板绑定（`[zoom]`、`(dirtyChange)`）和 `ComponentRef.setInput` 在两者上的工作方式相同，因此只需更改导入和选择器即可切换。

## 安装 {#install}

```bash
npm install visio-angular-viewer @angular/core
```

## 用法 {#usage}

```ts
import { Component, signal, viewChild } from '@angular/core';
import { VisioViewerComponent, type VisioViewerMode } from 'visio-angular-viewer';

@Component({
	selector: 'app-diagram',
	imports: [VisioViewerComponent],
	template: `
		<input type="file" accept=".vsdx,.vsd" (change)="open($event)" />
		<span>Page {{ (viewer().state()?.pageIndex ?? 0) + 1 }}</span>
		<visio-viewer-host
			theme="auto"
			(dirtyChange)="dirty.set($event)"
			(modeChange)="mode.set($event)"
			(documentError)="onError($event)"
		/>
	`,
	styles: ['visio-viewer-host { display: block; height: 600px }'],
})
export class Diagram {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly dirty = signal(false);
	readonly mode = signal<VisioViewerMode>('view');
	async open(event: Event) {
		const file = (event.target as HTMLInputElement).files?.[0];
		if (file) await this.viewer().load(file);
	}
	onError(error: Error) {
		console.error(error);
	}
}
```

选择器为 `visio-viewer-host`（信号组件则为 `visio-viewer-signals`）；请为它设置 `display: block` 和高度。使用信号时，`viewChild.required(VisioViewerSignalsComponent)` 和相同的模板无需任何改动即可工作。

## 输入 {#inputs}

| 输入            | 类型                                | 作用                                                                                                                                         |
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

## 输出 {#outputs}

每个输出都在对应的 `events` 回调之后触发。`fileCommand` 只报告“文件”命令：若要取消它，请从 `events['file-command']` 回调返回 `false`。

| 输出                  | 载荷                                                                                          |
| --------------------- | --------------------------------------------------------------------------------------------- |
| `documentLoad`        | 已加载的 `VisioDocument`。                                                                    |
| `documentChange`      | `{ document, dirty, kind }`，其中 `kind` 为 `edit`、`undo`、`redo`、`remote` 或 `save`。      |
| `documentError`       | 一个 `Error`，其消息使用查看器的语言。                                                        |
| `dirtyChange`         | 出现未保存的更改时为 `true`，保存后（或撤销回已保存的位置）为 `false`。每次状态转换触发一次。 |
| `modeChange`          | `'edit'` 或 `'view'`：绘图变为可编辑或只读（权限、`viewer` 角色、只读文件、旧版绘图）。       |
| `pageChange`          | 新的页面索引。                                                                                |
| `zoomChange`          | 新的缩放比例，每次缩放手势触发一次。                                                          |
| `shapeSelect`         | 主选形状，或 `null`。                                                                         |
| `selectionChange`     | 所有选中的形状，按顺序排列。                                                                  |
| `ribbonAddIn`         | 你的某个 `ribbonAddIns` 选项卡中的命令被选中。                                                |
| `collaborationChange` | 共享已开始、已停止，或其状态、同步或参与者发生变化。                                          |
| `liveStatus`          | 存储提供实时更改时，自动保存对绘图的处理状态。                                                |
| `fileCommand`         | 即将执行“新建”“打开”“保存”或“共享”；可通过 `events` 取消。                                    |

## 生命周期回调 {#lifecycle-callbacks}

上面的输出就是所有 OOXML 查看器绑定都提供的标准生命周期回调（`documentLoad`、`documentError`、`dirtyChange`、`modeChange`、`zoomChange`、`selectionChange`），每个事件各触发一次。`(ready)` 补充了最后一个：视图初始化完成且其成员可用后，它会发出句柄。该句柄即 Visio（以及 Word）的 `onReady` 参数；Excel 传递其编辑器元素，Teams 则传递 `teams-ready` 的详情。

```html
<visio-viewer-host (ready)="$event.fit()" (dirtyChange)="dirty.set($event)" />
```

## 命令式句柄 {#imperative-handle}

句柄成员位于组件实例上（`viewChild(VisioViewerComponent)` 或信号组件），而 `viewer.handle` 则是同一个句柄对象。它们在 `ngAfterViewInit` 之前和 `ngOnDestroy` 之后会抛出异常（或拒绝）。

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

## 响应式状态 {#reactive-state}

`viewer.state` 是控制器状态（页面、缩放、选择、查找、编辑和撤销状态）的只读信号；在视图初始化之前以及销毁之后，它为 `null`。

```ts
readonly canUndo = computed(() => this.viewer().state()?.edit.canUndo ?? false);
```

## 构建模块 {#building-blocks}

在编辑器宿主上提供 `ViewerBuildingBlocks`，然后使用 `DiagramCanvasComponent`、`ToolbarComponent`、`PageNavigationComponent`、`InspectorComponent` 和 `ShapesPaneComponent`；也可以把它们包装在 `<visio-building-blocks>`（`ViewerBuildingBlocksComponent`）中，它带有 `content`、`canEdit`、`locale` 和 `onOpen...` 输入，以及 `documentChange`、`dirtyChange`、`modeChange` 和 `documentError` 输出。`createViewerBuildingBlocks(() => ({ content: bytes(), canEdit: allowed() }))` 可在注入上下文中连接信号。该服务暴露 `state`、`toolbarProps`、`loading`、`error` 和 `mode` 信号。

`toolbarProps` 携带页面列表、缩放、选择、查找、本地化的 `labels`、`can...` 标志、每个操作回调，以及 `actions`：每个操作的可用性及其失败代码（`not-ready`、`read-only`、`no-selection` 等；参见[操作可用性](/zh/building-blocks#action-availability)）。在你传入 `canEdit: true` 之前，这些构建模块都是只读的。`onDirtyChange` 和 `onModeChange` 在每次状态转换时各触发一次，`markClean()` 用于确认保存。

## 清理 {#cleanup}

`ngOnDestroy` 会销毁查看器，并把 `state` 重置为 `null`。构建模块服务随提供它的注入器一起销毁，因此请为每个编辑器宿主分别提供。

## 协作 {#collaboration}

设置 `collaboration` 输入即可在房间中共享已打开的绘图；设为 `null` 则保持不变。共享状态以 `collaboration-change` 事件的形式到达，句柄的 `element` 则提供 `collaborationState`、`reconnectCollaboration()` 和 `stopCollaboration()`。参见[协作](/zh/collaboration)。

## 主题 {#theming}

`theme` 仅为此查看器选择浅色或深色，`themeColors` 覆盖其 `--vv-*` 颜色；两者都不会重新加载绘图，也不会改变其颜色。若二者都未设置，查看器会跟随页面共享的 `--office-*` 令牌（以及文档根元素上的 `data-office-theme`）。参见[主题](/zh/theming)。

## 协作、默认设置与助手 {#collaboration-defaults-and-the-assistant}

`visio-angular-viewer` 导出 `injectVisioCollaboration(viewer)`、`injectVisioAssistant(viewer, options)`、`provideOfficeDefaults(source)` 和 `injectOfficeDefaults()`。请在注入上下文（例如字段初始化器）中调用注入函数。它们接收一个返回查看器的函数（例如 `viewChild` signal），并返回带有命令的 `state` signal。助手不发出任何网络请求，该包也不附带聊天面板。

```ts
import { Component, viewChild } from '@angular/core';
import { VisioViewerComponent, injectVisioCollaboration } from 'visio-angular-viewer';

@Component({
	selector: 'app-sharing',
	imports: [VisioViewerComponent],
	template: `
		<button (click)="sharing.join({ roomId: 'plan' })">Share ({{ sharing.state().status }})</button>
		<visio-viewer-host style="display: block; height: 600px" />
	`,
})
export class SharingComponent {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly sharing = injectVisioCollaboration(this.viewer);
}
```

规则与限制请参阅[协作、默认设置与助手](/zh/host-features)。

另见：[绑定约定](/zh/bindings)、[查看器 API](/zh/api)、[构建模块](/zh/building-blocks)。[试用 Angular 演示](/demo-angular/){target="_self"}。
