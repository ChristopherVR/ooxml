# React

`visio-react-viewer` 把共享的 `<visio-viewer>` 提供为原生的 React 组件，带有命令式句柄、钩子，以及供你自己的界面使用的构建模块钩子。

## 安装 {#install}

```bash
npm install visio-react-viewer react
```

需要 React 18 或更高版本。软件包内含元素、其 Worker 和样式；无需导入样式表。

## 用法 {#usage}

```tsx
import { useRef, useState } from 'react';
import { VisioViewer, useVisioViewerState, type ViewerHandle } from 'visio-react-viewer';

export function Diagram() {
	const viewer = useRef<ViewerHandle>(null);
	const state = useVisioViewerState(viewer);
	const [dirty, setDirty] = useState(false);
	return (
		<>
			<input
				type="file"
				accept=".vsdx,.vsd"
				onChange={(event) => {
					const file = event.currentTarget.files?.[0];
					if (file) void viewer.current?.load(file);
				}}
			/>
			<span>
				Page {(state?.pageIndex ?? 0) + 1}
				{dirty ? ' (unsaved)' : ''}
			</span>
			<VisioViewer
				ref={viewer}
				theme="auto"
				style={{ height: 600 }}
				events={{
					'dirty-change': setDirty,
					'mode-change': (mode) => console.log('now', mode),
					'document-error': console.error,
				}}
			/>
		</>
	);
}
```

`<VisioViewer>` 是一个 `forwardRef` 组件。请通过 `className` 或 `style` 为它设置高度；`aria-label` 同样会交给宿主元素。省略的属性会保留查看器的当前状态，因此无关的重新渲染不会撤销加载操作或用户的缩放。

## 属性 {#props}

| 属性            | 类型                                | 作用                                                                                                                                         |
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
| `className`     | `string`                            | 宿主元素的类名。                                                                                                                             |
| `style`         | `CSSProperties`                     | 宿主元素的样式；它需要设置高度。                                                                                                             |
| `aria-label`    | `string`                            | 宿主的无障碍名称。                                                                                                                           |

## 事件 {#events}

事件通过 `events` 属性传入，以事件名称为键。从 `file-command` 返回 `false` 即可取消该命令，并由你自己处理。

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

## 生命周期回调 {#lifecycle-callbacks}

这是所有 OOXML 查看器绑定以相同名称提供的标准生命周期回调（Word、Excel、PowerPoint 和 Visio）。每个回调每个事件调用一次，在对应的 `events` 回调之后调用，并且从不转发给元素。

| 回调                | 调用时传入                                     |
| ------------------- | ---------------------------------------------- |
| `onReady`           | 句柄，每次挂载调用一次，其成员一旦可用即调用。 |
| `onLoad`            | 已加载的 `VisioDocument`（`document-load`）。  |
| `onError`           | 一个 `Error`（`document-error`）。             |
| `onDirtyChange`     | `true` 或 `false`（`dirty-change`）。          |
| `onModeChange`      | `'edit'` 或 `'view'`（`mode-change`）。        |
| `onZoomChange`      | 新的缩放比例（`zoom-change`）。                |
| `onSelectionChange` | 所有选中的形状（`selection-change`）。         |

```tsx
<VisioViewer
	ref={viewer}
	onReady={(handle) => handle.fit()}
	onDirtyChange={setDirty}
	onModeChange={setMode}
/>
```

## 命令式句柄 {#imperative-handle}

`ref` 接收的是 `ViewerHandle`。在查看器挂载之前和卸载之后，每个成员都会抛出异常（或拒绝）。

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

`useVisioViewerState(ref)` 通过 `useSyncExternalStore` 返回控制器的状态（页面、缩放、选择、查找、编辑和撤销状态、`canEdit`、加载和错误）。在查看器挂载之前它为 `null`，会跟随重新挂载，并在服务端返回 `null`。

```tsx
const state = useVisioViewerState(viewer);
const canUndo = state?.edit.canUndo ?? false;
```

## 构建模块 {#building-blocks}

`useViewerBuildingBlocks(options)` 返回 `canvasProps`、`toolbarProps`、`inspectorProps`、`shapesProps`、`loading`、`error`、`mode`、`markClean()` 和 `commitTextEdit()`，供 `DiagramCanvas`、`Toolbar`、`PageNavigation`、`Inspector` 和 `ShapesPane` 组件使用。传入 `handle`（一个 ref）即可接收控制器。

```tsx
const blocks = useViewerBuildingBlocks({ content, canEdit, onDirtyChange: setDirty });
<DiagramCanvas {...blocks.canvasProps} />;
<Toolbar {...blocks.toolbarProps} include={['history', 'zoom']} />;
```

`toolbarProps` 携带页面列表、缩放、选择、查找、本地化的 `labels`、`can...` 标志、每个操作回调，以及 `actions`：每个操作的可用性及其失败代码（`not-ready`、`read-only`、`no-selection` 等；参见[操作可用性](/zh/building-blocks#action-availability)）。在你传入 `canEdit: true` 之前，这些构建模块都是只读的。`onDirtyChange` 和 `onModeChange` 在每次状态转换时各触发一次，`markClean()` 用于确认保存。

## 清理 {#cleanup}

卸载组件会销毁查看器、其 Worker 和监听器；此后句柄会抛出异常。被保留的 `controller` 或 `element` 会随之一起释放。构建模块钩子会在组件卸载时销毁其控制器（StrictMode 的双重挂载是安全的）。

## 协作 {#collaboration}

设置 `collaboration` 属性即可在房间中共享已打开的绘图；设为 `null` 则保持不变。共享状态以 `collaboration-change` 事件的形式到达，句柄的 `element` 则提供 `collaborationState`、`reconnectCollaboration()` 和 `stopCollaboration()`。参见[协作](/zh/collaboration)。

## 主题 {#theming}

`theme` 仅为此查看器选择浅色或深色，`themeColors` 覆盖其 `--vv-*` 颜色；两者都不会重新加载绘图，也不会改变其颜色。若二者都未设置，查看器会跟随页面共享的 `--office-*` 令牌（以及文档根元素上的 `data-office-theme`）。参见[主题](/zh/theming)。

## 协作、默认设置与助手 {#collaboration-defaults-and-the-assistant}

`visio-react-viewer` 导出 `useVisioCollaboration(ref)`、`useVisioAssistant(ref, options)`、`OfficeDefaultsProvider`、`useOfficeDefaults()` 和 `useAssistantBridge(bridge)`。这些钩子接收查看器的 ref（而不是 `ref.current`），并返回其状态与命令。助手不发出任何网络请求，该包也不附带聊天面板。

```tsx
import { useRef } from 'react';
import {
	OfficeDefaultsProvider,
	VisioViewer,
	useVisioCollaboration,
	type ViewerHandle,
} from 'visio-react-viewer';

export function Sharing() {
	const ref = useRef<ViewerHandle>(null);
	const sharing = useVisioCollaboration(ref);
	return (
		<OfficeDefaultsProvider locale="de">
			<button onClick={() => void sharing.join({ roomId: 'plan' })}>
				Share ({sharing.status})
			</button>
			<VisioViewer ref={ref} style={{ height: 600 }} />
		</OfficeDefaultsProvider>
	);
}
```

规则与限制请参阅[协作、默认设置与助手](/zh/host-features)。

另见：[绑定约定](/zh/bindings)、[查看器 API](/zh/api)、[构建模块](/zh/building-blocks)。[试用 React 演示](/demo-react/){target="_self"}。
