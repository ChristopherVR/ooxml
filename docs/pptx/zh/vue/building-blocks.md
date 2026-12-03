---
title: 构件块
description: 用画布、紧凑工具栏和幻灯片缩略图栏在 Vue 中组合你自己的 PowerPoint 外壳，并通过共享的构件块操作，用你自己的界面完成选择器和对话框工作流。
---

# 构件块

`useViewerBuildingBlocks` 是 React 的 [`useViewerBuildingBlocks`](/zh/react/hooks#public-hooks) 在 Vue 中的对应实现。它在关闭外观的幻灯片画布后面运行完整的查看器引擎，并允许你自行放置各个部分：

| 构件       | 组件                       | 说明                                                   |
| ---------- | -------------------------- | ------------------------------------------------------ |
| 幻灯片画布 | `BuildingBlocksCanvas`     | 演示文稿在此加载。选择、行内文本、手势和撤消均可使用。 |
| 紧凑工具栏 | `BuildingBlocksToolbar`    | 历史、插入、编辑、视图和导航控件（`groups` 属性）。    |
| 幻灯片窗格 | `BuildingBlocksSlidesPane` | 缩略图栏；选择缩略图即显示对应幻灯片。                 |

这些组件的命名与导出的底层 `SlideCanvas` 和 `SlidesPane` 不同，后两者保持原样。每个组件都将组合式函数的结果作为 `blocks` 接收。

```vue
<script setup lang="ts">
import {
	BuildingBlocksCanvas,
	BuildingBlocksSlidesPane,
	BuildingBlocksToolbar,
	useViewerBuildingBlocks,
} from 'pptx-vue-viewer';
import 'pptx-vue-viewer/styles';

const props = defineProps<{ bytes: Uint8Array }>();
const blocks = useViewerBuildingBlocks(() => ({
	content: props.bytes,
	canEdit: true,
	onRequest: (request) => openMyPicker(request),
	onDirtyChange: (dirty) => (saveDisabled.value = !dirty),
}));
</script>

<template>
	<BuildingBlocksToolbar :blocks="blocks" />
	<div style="display: flex; height: 600px">
		<div style="width: 200px; overflow: auto"><BuildingBlocksSlidesPane :blocks="blocks" /></div>
		<div style="flex: 1; position: relative"><BuildingBlocksCanvas :blocks="blocks" /></div>
	</div>
</template>
```

选项可以是对象、ref 或 getter。在设置 `canEdit: true` 之前，构件都是只读视图，在此之前 `mode` 读取为 `preview`。每个选项都会立即生效，其中 `limits` 和 `initialSlide` 对下一次加载生效；它们都不会重新挂载画布。结果包含 `actions`、`state`（`{ mode, loading, error, slideIndex, slideCount, canUndo, canRedo, dirty, shellState, collaborationState }`）、作为计算 ref 的 `mode`、`loading`、`error`、`shellState` 和 `collaborationState`，以及 `viewer`（完整查看器的命令式句柄，用于保存和导出；在画布挂载之前为 null）。与完整查看器一样，构件需要安装 `vue-i18n` 插件。

## 协作与外壳状态

`collaboration` 接受与完整查看器相同的配置，包括[宿主自有的 Yjs 会话](/zh/guide/host-owned-collaboration)（`externalSession`）。设置它会加入房间，传入新的配置对象会重新加入，清除它则会离开；已打开的演示文稿、其中的编辑和画布都会保留。远程光标和选区会绘制在画布上。`state` 还包含外壳信息：

- `shellState`：`{ canEdit, status, failure, remoteUsers, connectedCount }`，即实际生效的编辑权限（你设置的 `canEdit` 是上限；`viewer` 角色或尚未同步的房间会取消该权限，此时 `mode` 读取为 `preview`）以及连接状态。将它传给 `describeCollaborationShellState` 可获得本地化的状态行；`failure` 说明处于 `error` 状态的会话为何无法启动（`collaborationFailureMessageKey` 会将其映射为翻译键）。
- `collaborationState`：共享的 `CollaborationState`（`active`、`roomId`、`status`、`synced`、`people`），未共享时 `status: 'off'`；即完整查看器的协作变更事件所报告的值。

## 链接的图片和媒体

与 Microsoft PowerPoint 一样，链接了网络图片或媒体的演示文稿会在不下载它们的情况下打开。画布不绘制 PowerPoint 的安全栏：`blocks.externalContent`（一个包含 `{ barVisible, allowed, enable, close }` 的计算 ref）说明何时显示它。渲染导出的 `ExternalContentBar`（或你自己的组件），将其 `enable` 事件连接到 `enable()`，`close` 事件连接到 `close()`。“启用内容”会在不重新加载的情况下，用链接内容重绘画布和幻灯片窗格：屏幕上的幻灯片、未保存的编辑、撤消历史、自动保存和协作会话都会继续。`close()` 会隐藏安全栏并继续阻止内容。这一选择只属于本查看器和本演示文稿：新的演示文稿会再次询问，每位协作者各自决定。`allowExternalContent` 选项（`true` 或 `false`）会替用户作答，此时安全栏永远不会显示；修改该选项会立即生效。

`allowed` 表示构件是否绘制链接内容。自行绘制幻灯片的外壳应将其作为 `SlideThumbnail`、`SlidesPane` 或 `SlideCanvas` 的 `linkedContent` 属性传入；在查看器之外不传该属性时，链接内容会被隐藏。

```vue
<ExternalContentBar
	v-if="blocks.externalContent.value.barVisible"
	@enable="blocks.externalContent.value.enable"
	@close="blocks.externalContent.value.close"
/>
```

## 宿主自有的工作流

构件不挂载文件输入框，也不挂载对话框。需要它们的工具栏控件或画布手势会改为发出一个请求：调用 `onRequest(request)`，并且 `actions.pending` 会保存该请求，直到你用对应操作完成它，或调用 `actions.cancel()`。

| 请求                                 | 触发来源                                 | 完成方式                                 |
| ------------------------------------ | ---------------------------------------- | ---------------------------------------- |
| `{ kind: 'image' }`                  | 图片                                     | `actions.insertImage(file)`              |
| `{ kind: 'media' }`                  | 媒体                                     | `actions.insertMedia(file)`              |
| `{ kind: 'chart' }`                  | 图表                                     | `actions.chart.insert(kind, options)`    |
| `{ kind: 'smartArt' }`               | SmartArt                                 | `actions.smartArt.insert(layout, items)` |
| `{ kind: 'equation', existingOmml }` | 公式，或双击公式                         | `actions.equation.insert / update`       |
| `{ kind: 'hyperlink' }`              | 链接、Ctrl+K、元素菜单中的“链接”项       | `actions.hyperlink.apply / remove`       |
| `{ kind: 'shortcuts', open }`        | `?`、Ctrl+/、`actions.shortcuts.setOpen` | 渲染 `actions.shortcuts.catalogue`       |

画布上的 Ctrl+F 和 Ctrl+H 会切换你的查找栏（`actions.findReplace.open`）；请从 `actions.findReplace` 渲染它（查询、选项、匹配项、`next`、`previous`、`replaceCurrent`、`replaceAll`）。画布本身会标出匹配的文本，与完整查看器和 React 一致：每个匹配项都是运行内的一个 `<mark data-pptx-find-match>`（当前匹配为 `current`，其他为 `match`），由共享的 `findTextHighlightsByElement` / `highlightFindMatches` 决定。

文件和幻灯片放映对话框同样是 `actions` 上的分组，结构与 React 的相同：`passwordProtection`、`documentProperties`、`fontEmbedding`、`digitalSignatures`、`setUpSlideShow`、`customShows`、`broadcast`（会报告不受支持）和 `shortcuts`。应用版式和重置分别为 `actions.layout.apply(path)` 和 `actions.layout.reset()`。

每个操作都返回 `{ ok: true }` 或 `{ ok: false, code }`，并运行查看器自身的插入、查找和版式代码，因此历史和 `onDirtyChange` 的行为与完整查看器一致。`actions.availability` 说明哪些操作现在可以运行以及不能运行的原因。`actions` 对象在每个绑定中的结构都相同；参见[React 的构件块](/zh/react/hooks#picker-dialog-and-layout-workflows)。

```ts
watch(
	() => blocks.actions.value.pending,
	async (pending) => {
		if (pending?.kind === 'image') {
			const file = await pickFile('image/*');
			file ? await blocks.actions.value.insertImage(file) : blocks.actions.value.cancel();
		}
	},
);
```

## 工具栏分组与隐藏控件

`<BuildingBlocksToolbar :groups="['history', 'insert']" />` 只渲染这些分组。`hiddenActions` 与完整查看器一样可移除控件：`undo`、`redo`、`insert`、`zoom` 和 `navigation`。控件是 `<span data-group="...">` 内部普通的 `<button data-control="...">` 元素，因此你可以为它们设置样式，或用自己的按钮替换工具栏，让这些按钮调用 `actions` 和 `blocks.viewer`。

## 元素渲染错误

渲染器抛出错误的幻灯片元素会被单独排除：其相邻元素、幻灯片和查看器本身都会保留，画布、缩略图、幻灯片放映、阅读视图和预览都是如此。文档不会被修改。传入 `onElementRenderError`（在 `useViewerBuildingBlocks` 选项中；它会传给画布和幻灯片窗格构件）即可接收该错误的通知；完整查看器也接受同一选项。它会收到错误以及一个 `ElementRenderErrorContext`（`elementId`、`elementType`，以及在该表面可知时的 `slideId`；两种类型都已导出）。未提供该选项时，查看器会调用 `console.error(error, context)`；回调抛出错误时也会回退到此行为，因此出错的报告函数不会使查看器崩溃。

每个元素都位于 `ElementBoundary`（`onErrorCaptured`）中，它会捕获初始化、渲染和生命周期钩子中的错误。替换失败的元素对象（即使 id 相同）或更改其 id 会重新渲染它；对同一个失败对象重新渲染不会重试。事件处理函数中的错误不会被捕获，与 React 相同。

## 不包含的内容

构件不渲染任何对话框、窗格、功能区、状态栏、备注或演示文稿外观。无法通过构件运行联机演示（`actions.unmountedDialogActions`）。需要内置外观的宿主应使用 `PowerPointViewer`。
