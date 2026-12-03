---
title: 构件块
description: 用画布、紧凑工具栏和幻灯片缩略图栏在 Angular 中组合你自己的 PowerPoint 外壳，并通过共享的构件块操作，用你自己的界面完成选择器和对话框工作流。
---

# 构件块

`ViewerBuildingBlocks` 是 React 的 [`useViewerBuildingBlocks`](/zh/react/hooks#public-hooks) 在 Angular 中的对应实现，也对应原生版的 [`createViewerBuildingBlocks`](/zh/vanilla/building-blocks)。它在三个独立组件后面运行查看器自身的编辑服务，并允许你自行放置这些组件：

| 构件       | 组件                           | 说明                                                     |
| ---------- | ------------------------------ | -------------------------------------------------------- |
| 幻灯片画布 | `pptx-building-blocks-canvas`  | 演示文稿随构件一起加载。支持选择、行内文本、手势和撤消。 |
| 紧凑工具栏 | `pptx-building-blocks-toolbar` | 历史、插入、编辑、视图和导航控件（`[include]`）。        |
| 幻灯片窗格 | `pptx-slides-pane`             | 缩略图栏；选择缩略图即显示对应幻灯片。                   |

每个组件都通过 `[blocks]` 接收构件。画布没有命名为 `pptx-slide-canvas`，因为公开的 `SlideCanvasComponent` 已占用该标签。

```ts
import {
	BuildingBlocksCanvasComponent,
	BuildingBlocksSlidesPaneComponent,
	BuildingBlocksToolbarComponent,
	createViewerBuildingBlocks,
	VIEWER_BUILDING_BLOCKS_PROVIDERS,
} from 'pptx-angular-viewer';

@Component({
	selector: 'my-shell',
	standalone: true,
	// 每个宿主组件使用一组组合：编辑服务的作用域限定于该组件。
	providers: [...VIEWER_BUILDING_BLOCKS_PROVIDERS],
	imports: [
		BuildingBlocksToolbarComponent,
		BuildingBlocksSlidesPaneComponent,
		BuildingBlocksCanvasComponent,
	],
	template: `
		<pptx-building-blocks-toolbar [blocks]="blocks" />
		<pptx-slides-pane [blocks]="blocks" />
		<pptx-building-blocks-canvas [blocks]="blocks" />
	`,
})
export class MyShell {
	readonly content = signal<Uint8Array | null>(null);
	readonly blocks = createViewerBuildingBlocks(() => ({
		content: this.content(),
		canEdit: true,
		onRequest: (request) => this.openMyPicker(request),
		onDirtyChange: (dirty) => (this.saveDisabled = !dirty),
	}));
}
```

`createViewerBuildingBlocks(() => options)` 必须在注入上下文中运行（字段初始化器或构造函数）；它会让选项与该函数读取的信号保持同步。`blocks.update(options)` 可手动完成同样的操作。在设置 `canEdit: true` 之前，构件都是只读视图，与所有绑定一致。

`content`、`canEdit`、所有回调、`onRequest`、`fileLimits`、`hiddenActions`、`listConversionScope`、`fonts`、`googleFonts`、`allowExternalContent`（两者还会锁定其信任中心设置）和 `collaboration` 会立即生效，无需重新挂载画布；`limits` 和 `initialSlide` 对下一次加载生效。将 `content` 改为另一个文件会重新加载演示文稿。演示文稿中链接的图片和媒体会一直被隐藏，直到用户在你渲染的安全栏中选择“启用内容”（见[链接的图片和媒体](#linked-pictures-and-media)），或设置 `allowExternalContent: true` 或信任中心选项允许它们显示。

## 状态与操作

两者都是信号：

- `blocks.state()` 的结构为 `{ mode, loading, error, slideIndex, slideCount, canUndo, canRedo, dirty, shellState, collaborationState }`（在获得编辑权限之前，`mode` 读取为 `preview`）；`blocks.mode()`、`blocks.loading()`、`blocks.error()`、`blocks.shellState()` 和 `blocks.collaborationState()` 都由它计算得出。
- `blocks.actions()` 是共享的 `ViewerBuildingBlockActions`（只要其报告的任何内容发生变化，就会返回新对象），其结构与其他所有绑定的完全一致。

## 协作与外壳状态

`collaboration` 接受与完整查看器相同的配置，包括[宿主自有的 Yjs 会话](/zh/guide/host-owned-collaboration)（`externalSession`）。设置它会加入房间，传入新的配置对象会重新加入，清除它则会离开；已打开的演示文稿、其中的编辑和画布都会保留。远程光标和选区会绘制在画布上。`blocks.state()` 还包含外壳信息：

- `shellState`：`{ canEdit, status, failure, remoteUsers, connectedCount }`，即实际生效的编辑权限（你设置的 `canEdit` 是上限；`viewer` 角色或尚未同步的房间会取消该权限，此时 `mode` 读取为 `preview`）以及连接状态。将它传给 `describeCollaborationShellState` 可获得本地化的状态行；`failure` 说明处于 `error` 状态的会话为何无法启动（`collaborationFailureMessageKey` 会将其映射为翻译键）。
- `collaborationState`：共享的 `CollaborationState`（`active`、`roomId`、`status`、`synced`、`people`），未共享时 `status: 'off'`；即完整查看器的协作变更事件所报告的值。

## 链接的图片和媒体 {#linked-pictures-and-media}

与 Microsoft PowerPoint 一样，链接了网络图片或媒体的演示文稿会在不下载它们的情况下打开。演示文稿保留这些链接：保存时会将其写回，协作者也会收到它们。画布不绘制 PowerPoint 的安全栏：`blocks.externalContent()`（一个包含 `{ barVisible, allowed, enable, close }` 的信号）说明何时显示它。渲染导出的 `ExternalContentBarComponent`（`pptx-external-content-bar`，或你自己的组件），并将其 `(enable)` 输出连接到 `enable()`，`(closeBar)` 连接到 `close()`。

“启用内容”只会为本查看器重绘画布和幻灯片窗格中的链接内容。不会重新加载：屏幕上的幻灯片、未保存的编辑、未保存标记、撤消历史、自动保存和协作会话都会继续，每位协作者各自决定是否启用。`allowed` 表示构件现在是否绘制链接内容；自行绘制幻灯片的宿主需要传递该值，例如传给 `pptx-slide-thumbnail` 的 `[linkedContent]`。选择“关闭”会继续隐藏内容，下一个演示文稿会再次询问。`allowExternalContent` 选项（`true` 或 `false`）会替用户作答，此时安全栏永远不会显示。

```html
@if (blocks.externalContent().barVisible) {
<pptx-external-content-bar
	(enable)="blocks.externalContent().enable()"
	(closeBar)="blocks.externalContent().close()"
/>
}
<!-- 宿主自己绘制的缩略图在“启用内容”时也会重绘。 -->
<pptx-slide-thumbnail
	[slide]="slide"
	[canvasSize]="blocks.shell.loader.canvasSize()"
	[linkedContent]="blocks.externalContent().allowed"
/>
```

## 宿主自有的工作流

构件不挂载文件输入框，也不挂载对话框。需要它们的工具栏控件或画布手势会改为发出一个请求：调用 `onRequest(request)`，并且 `blocks.actions().pending` 会保存该请求，直到你用对应操作完成它，或调用 `actions().cancel()`。

| 请求                                 | 触发来源                                   | 完成方式                                   |
| ------------------------------------ | ------------------------------------------ | ------------------------------------------ |
| `{ kind: 'image' }`                  | 图片                                       | `actions().insertImage(file)`              |
| `{ kind: 'media' }`                  | 媒体                                       | `actions().insertMedia(file)`              |
| `{ kind: 'chart' }`                  | 图表                                       | `actions().chart.insert(kind, options)`    |
| `{ kind: 'smartArt' }`               | SmartArt                                   | `actions().smartArt.insert(layout, items)` |
| `{ kind: 'equation', existingOmml }` | 公式，或双击公式                           | `actions().equation.insert / update`       |
| `{ kind: 'hyperlink' }`              | 链接，Ctrl+K                               | `actions().hyperlink.apply / remove`       |
| `{ kind: 'shortcuts', open }`        | `?`、Ctrl+/、`actions().shortcuts.setOpen` | 渲染 `actions().shortcuts.catalogue`       |

画布上的 Ctrl+F 和 Ctrl+H 会打开查找栏（`actions().findReplace.open`）；请从 `actions().findReplace` 渲染它。画布本身会标出匹配的文本，与完整查看器和 React 一致：每个匹配项都是运行内的一个 `<mark data-pptx-find-match>`（当前匹配为 `current`，其他为 `match`），由共享的 `findTextHighlightsByElement` / `highlightFindMatches` 决定。当焦点位于画布或页面正文时，键盘快捷键即会生效。

文件和幻灯片放映对话框同样是 `actions()` 上的分组：`passwordProtection`、`documentProperties`、`fontEmbedding`、`digitalSignatures`、`setUpSlideShow`、`customShows`、`broadcast`（会报告不受支持）和 `shortcuts`。应用版式和重置分别为 `actions().layout.apply(path)` 和 `actions().layout.reset()`。每个操作都返回 `{ ok: true }` 或 `{ ok: false, code }`；`actions().availability` 说明哪些操作现在可以运行以及不能运行的原因。各操作的详细说明见 [React 的构件块](/zh/react/hooks#picker-dialog-and-layout-workflows)。

## 工具栏分组与隐藏控件

`<pptx-building-blocks-toolbar [include]="['history', 'insert']" />` 只渲染这些分组。`hiddenActions` 与完整查看器一样可移除控件：`undo`、`redo`、`insert`、`zoom` 和 `navigation`。控件是 `<span data-group="...">` 内部普通的 `<button data-control="...">` 元素。

## 元素渲染错误

渲染器抛出错误的幻灯片元素会被单独排除：其相邻元素、幻灯片和查看器本身都会保留，画布、缩略图、幻灯片放映、阅读视图和预览都是如此。文档不会被修改。传入 `onElementRenderError`（在 `createViewerBuildingBlocks` 选项中；它会传给画布和幻灯片窗格构件）即可接收该错误的通知；完整查看器也接受同一选项。它会收到错误以及一个 `ElementRenderErrorContext`（`elementId`、`elementType`，以及在该表面可知时的 `slideId`；两种类型都已导出）。未提供该选项时，查看器会调用 `console.error(error, context)`；回调抛出错误时也会回退到此行为，因此出错的报告函数不会使查看器崩溃。

Angular 没有错误边界，因此每个元素都通过 `*pptxElementBoundary` 渲染：每当检查幻灯片时，它都会在 try/catch 中创建并检查元素视图。替换失败的元素对象（即使 id 相同）或更改其 id 会重新渲染它；对同一个失败对象重新渲染不会重试。未被捕获的是：事件处理函数中的错误（与 React 相同），以及因为其中的信号发生变化、Angular 仅刷新该元素时抛出的错误；这些错误会交给你的 `ErrorHandler`。

## 不包含的内容

构件不渲染任何对话框、窗格、功能区、状态栏、备注或演示文稿外观。开始自定义放映（`actions().customShows.start`）会选中该放映并显示其第一张幻灯片；构件不会挂载幻灯片放映覆盖层。无法通过构件运行联机演示（`actions().unmountedDialogActions`）。需要内置外观的宿主应使用 `<pptx-viewer>`。
