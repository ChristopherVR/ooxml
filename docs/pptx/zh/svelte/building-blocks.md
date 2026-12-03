---
title: 构件块
description: 用画布、紧凑工具栏和幻灯片缩略图栏在 Svelte 5 中组合你自己的 PowerPoint 外壳，并通过共享的构件块操作，用你自己的界面完成选择器和对话框工作流。
---

# 构件块

`createViewerBuildingBlocks` 是 React 的 [`useViewerBuildingBlocks`](/zh/react/hooks#public-hooks) 在 Svelte 中的对应实现。它在关闭外观的幻灯片画布后面构建完整的查看器状态，并提供三个组件供你自行放置：

| 构件       | 组件                       | 说明                                                   |
| ---------- | -------------------------- | ------------------------------------------------------ |
| 幻灯片画布 | `BuildingBlocksCanvas`     | 演示文稿在此加载。选择、行内文本、手势和撤消均可使用。 |
| 紧凑工具栏 | `BuildingBlocksToolbar`    | 历史、插入、编辑、视图和导航控件。                     |
| 幻灯片窗格 | `BuildingBlocksSlidesPane` | 缩略图栏；选择缩略图即显示对应幻灯片。                 |

请在渲染这些构件的组件的脚本中同步调用一次 `createViewerBuildingBlocks`（它会创建查看器状态，并注册副作用和 Svelte 上下文，因此构件必须由该组件或其后代渲染），并传入一个返回当前选项的函数。它返回的所有内容都是基于 runes 的 getter，因此读取它们的模板会跟踪编辑器的变化。

```svelte
<script lang="ts">
	import {
		BuildingBlocksCanvas,
		BuildingBlocksSlidesPane,
		BuildingBlocksToolbar,
		createViewerBuildingBlocks,
	} from 'pptx-svelte-viewer';

	let { content }: { content: Uint8Array } = $props();
	let dirty = $state(false);

	const blocks = createViewerBuildingBlocks(() => ({
		content,
		canEdit: true,
		onRequest: (request) => openMyPicker(request),
		onDirtyChange: (value) => (dirty = value),
	}));
</script>

<BuildingBlocksToolbar {blocks} />
<div style="display: flex; height: 600px">
	<div style="width: 200px"><BuildingBlocksSlidesPane {blocks} /></div>
	<div style="flex: 1"><BuildingBlocksCanvas {blocks} /></div>
</div>
<button disabled={!dirty}>Save</button>
```

与所有绑定一致，在设置 `canEdit: true` 之前，构件都是只读视图，在此之前 `blocks.state.mode` 读取为 `preview`。选项函数会被实时读取，因此 `content`、`canEdit`、`locale`、`hiddenActions`、`fileLimits`、`onRequest`、`fonts`、`googleFonts`、`allowExternalContent`（两者还会锁定其信任中心设置）、`collaboration` 和所有回调都会立即生效，无需重新挂载画布；`limits` 和 `initialSlide` 对下一次加载生效。`blocks.state` 的结构为 `{ mode, loading, error, slideIndex, slideCount, canUndo, canRedo, dirty, shellState, collaborationState }`，可用于你的状态栏；`blocks.viewerState` 是画布背后的完整查看器状态（其 `deck`、`editingApi` 和 `exportingApi`），用于保存、导出及其他所有操作。除非传入 `autosave: true`，否则不会生成自动恢复快照。

`BuildingBlocksToolbar` 可接受可选的 `include`（`['history', 'insert']`），只渲染部分分组。`BuildingBlocksCanvas` 可接受可选的 `theme`（一个 `ViewerTheme`）；未提供时，画布会继承你的设计令牌。

## 协作与外壳状态

`collaboration` 接受与完整查看器相同的配置，包括[宿主自有的 Yjs 会话](/zh/guide/host-owned-collaboration)（`externalSession`）。设置它会加入房间，传入新的配置对象会重新加入，清除它则会离开；已打开的演示文稿、其中的编辑和画布都会保留。远程光标和选区会绘制在画布上。`blocks.state` 还包含外壳信息：

- `shellState`：`{ canEdit, status, failure, remoteUsers, connectedCount }`，即实际生效的编辑权限（你设置的 `canEdit` 是上限；`viewer` 角色或尚未同步的房间会取消该权限，此时 `mode` 读取为 `preview`）以及连接状态。将它传给 `describeCollaborationShellState` 可获得本地化的状态行；`failure` 说明处于 `error` 状态的会话为何无法启动（`collaborationFailureMessageKey` 会将其映射为翻译键）。
- `collaborationState`：共享的 `CollaborationState`（`active`、`roomId`、`status`、`synced`、`people`），未共享时 `status: 'off'`；即完整查看器的协作变更事件所报告的值。

## 链接的图片和媒体

与 Microsoft PowerPoint 一样，链接了网络图片或媒体的演示文稿会在不下载它们的情况下打开。演示文稿会保留这些链接（保存时写回），只有实际绘制的内容会将其排除。画布不绘制 PowerPoint 的安全栏：`blocks.externalContent`（一个实时的 `{ barVisible, allowed, enable, close }`）说明何时显示它。渲染导出的 `ExternalContentBar`（或你自己的组件），并传入 `onenable={blocks.externalContent.enable}` 和 `onclose={blocks.externalContent.close}`。“启用内容”只会为本查看器用链接内容重绘画布和幻灯片窗格：不会重新加载，未保存的编辑、撤消历史、屏幕上的幻灯片、自动保存和协作会话都会继续。新的演示文稿会再次询问。`allowExternalContent` 选项（`true` 或 `false`）会替用户作答，此时安全栏永远不会显示；修改该选项会立即生效。

`allowed` 表示本查看器是否绘制链接内容。宿主的缩略图栏应将其作为 `SlideThumbnail` 的 `linkedContent` 传入（`createSlidesPaneProps` 已包含为 `linkedContent`），这样其缩略图在“启用内容”时也会重绘。

```svelte
{#if blocks.externalContent.barVisible}
	<ExternalContentBar
		onenable={blocks.externalContent.enable}
		onclose={blocks.externalContent.close}
	/>
{/if}
```

## 宿主自有的工作流

构件不挂载文件输入框，也不挂载对话框。需要它们的工具栏控件或画布手势会改为发出一个请求：调用 `onRequest(request)`，并且 `blocks.actions.pending` 会保存该请求，直到你用对应操作完成它，或调用 `actions.cancel()`。

| 请求                                 | 触发来源                                 | 完成方式                                 |
| ------------------------------------ | ---------------------------------------- | ---------------------------------------- |
| `{ kind: 'image' }`                  | 图片                                     | `actions.insertImage(file)`              |
| `{ kind: 'media' }`                  | 媒体                                     | `actions.insertMedia(file)`              |
| `{ kind: 'chart' }`                  | 图表                                     | `actions.chart.insert(kind, options)`    |
| `{ kind: 'smartArt' }`               | SmartArt                                 | `actions.smartArt.insert(layout, items)` |
| `{ kind: 'equation', existingOmml }` | 公式，或双击公式                         | `actions.equation.insert / update`       |
| `{ kind: 'hyperlink' }`              | 链接，Ctrl+K                             | `actions.hyperlink.apply / remove`       |
| `{ kind: 'shortcuts', open }`        | `?`、Ctrl+/、`actions.shortcuts.setOpen` | 渲染 `actions.shortcuts.catalogue`       |

画布上的 Ctrl+F 和 Ctrl+H 会打开查找栏（`actions.findReplace.open`）；请从 `actions.findReplace` 渲染它（查询、选项、匹配项、`next`、`previous`、`replaceCurrent`、`replaceAll`）。画布本身会标出匹配的文本，与完整查看器和 React 一致：每个匹配项都是运行内的一个 `<mark data-pptx-find-match>`（当前匹配为 `current`，其他为 `match`），由共享的 `findTextHighlightsByElement` / `highlightFindMatches` 决定。

文件和幻灯片放映对话框同样是 `actions` 上的分组，结构与 React 的相同：`passwordProtection`、`documentProperties`、`fontEmbedding`、`digitalSignatures`、`setUpSlideShow`、`customShows`、`broadcast`（会报告不受支持）和 `shortcuts`。请根据它们的状态渲染你自己的界面，并通过它们应用修改；宿主从自己的控件发出这些请求。应用版式和重置分别为 `actions.layout.apply(path)` 和 `actions.layout.reset()`。

每个操作都返回 `{ ok: true }` 或 `{ ok: false, code }`，并运行查看器自身的插入、查找和版式代码，因此历史和 `onDirtyChange` 的行为与完整查看器一致。`actions.availability` 说明哪些操作现在可以运行以及不能运行的原因（`read-only`、`protected`、`no-selection` 等）。`actions` 对象在每个绑定中的结构都相同；各操作的详细说明参见[React 的构件块](/zh/react/hooks#picker-dialog-and-layout-workflows)。

```svelte
<script lang="ts">
	$effect(() => {
		const { pending } = blocks.actions;
		if (pending?.kind === 'image') {
			pickFile('image/*').then((file) =>
				file ? blocks.actions.insertImage(file) : blocks.actions.cancel(),
			);
		}
	});
</script>
```

## 工具栏分组与隐藏控件

工具栏渲染的是 `<span data-group="...">` 内部的 `<button data-control="...">` 元素，因此你可以为它们设置样式；或者跳过 `BuildingBlocksToolbar`，根据 `blocks.toolbar`（共享的描述符：分组、控件、以字典键表示的标签、`disabled` 和 `pressed`）绘制自己的按钮，并通过 `blocks.runToolbarControl(id)` 运行它们。`hiddenActions` 与完整查看器一样可移除控件：`undo`、`redo`、`insert`（所有插入控件）、`zoom` 和 `navigation`。

## 元素渲染错误

渲染器抛出错误的幻灯片元素会被单独排除：其相邻元素、幻灯片和查看器本身都会保留，画布、缩略图、幻灯片放映、阅读视图和预览都是如此。文档不会被修改。传入 `onElementRenderError`（在 `createViewerBuildingBlocks` 选项中；它会传给画布和幻灯片窗格构件）即可接收该错误的通知；完整查看器也接受同一选项。它会收到错误以及一个 `ElementRenderErrorContext`（`elementId`、`elementType`，以及在该表面可知时的 `slideId`；两种类型都已导出）。未提供该选项时，查看器会调用 `console.error(error, context)`；回调抛出错误时也会回退到此行为，因此出错的报告函数不会使查看器崩溃。

每个元素都位于 `<svelte:boundary>` 中，它会捕获渲染和副作用中的错误。替换失败的元素对象（即使 id 相同）或更改其 id 会重新渲染它；对同一个失败对象重新渲染不会重试。事件处理函数中的错误不会被捕获，与 React 相同。

## 不包含的内容

构件不渲染任何对话框、窗格、功能区、状态栏、备注或演示文稿外观；紧凑工具栏也不包含“文件”和“幻灯片放映”对话框的控件（请从你自己的控件和 `actions` 分组中发出这些请求）。无法通过构件运行联机演示。需要内置外观的宿主应使用 `PowerPointViewer`。
