---
title: 构件块
description: 用画布、紧凑工具栏和幻灯片缩略图栏在纯 JavaScript 中组合你自己的 PowerPoint 外壳，并通过共享的构件块操作，用你自己的界面完成选择器和对话框工作流。
---

# 构件块

`createViewerBuildingBlocks` 是 React 的 [`useViewerBuildingBlocks`](/zh/react/hooks#public-hooks) 在原生 JavaScript 中的对应实现。它在关闭外观的幻灯片画布后面运行完整的查看器引擎，并允许你自行放置各个部分：

| 构件       | 挂载方式                      | 说明                                                   |
| ---------- | ----------------------------- | ------------------------------------------------------ |
| 幻灯片画布 | `mountCanvas(host)`           | 演示文稿在此加载。选择、行内文本、手势和撤消均可使用。 |
| 紧凑工具栏 | `mountToolbar(host, groups?)` | 历史、插入、编辑、视图和导航控件。                     |
| 幻灯片窗格 | `mountSlidesPane(host)`       | 缩略图栏；选择缩略图即显示对应幻灯片。                 |

每个 `mount...` 都会返回其卸载函数；`destroy()` 会卸载所有仍处于挂载状态的部分。

```ts
import { createViewerBuildingBlocks } from 'pptx-vanilla-viewer';

import 'pptx-vanilla-viewer/styles.css';

const blocks = createViewerBuildingBlocks({
	content: bytes,
	canEdit: true,
	onRequest: (request) => openMyPicker(request),
	onDirtyChange: (dirty) => (saveButton.disabled = !dirty),
});
blocks.mountToolbar(document.querySelector('#toolbar')!);
blocks.mountSlidesPane(document.querySelector('#slides')!);
blocks.mountCanvas(document.querySelector('#canvas')!);
```

与所有绑定一致，在设置 `canEdit: true` 之前，构件都是只读视图，在此之前 `mode` 读取为 `preview`。`update(options)` 会立即将 `content`、`canEdit`、`locale`、`theme`、`customization`、`googleFonts`、`fonts`、`allowExternalContent`、`collaboration` 和所有回调应用到已挂载的画布上，并保留已打开的演示文稿；查看器在使用时才读取的选项（`listConversionScope`，以及下一次加载时的 `limits`）也会随之生效。`registry`、`availableThemes` 和 `availableLocales` 会在画布下一次挂载时生效。`subscribe(listener)` 会在每次变化后调用 `listener`；`getState()` 返回 `{ mode, loading, error, slideIndex, slideCount, canUndo, canRedo, dirty, shellState, collaborationState }`，可用于你的状态栏（见下文）。`blocks.viewer` 是画布背后的完整[查看器实例](/zh/vanilla/api)（在挂载之前为 null），用于保存、导出及其他所有操作。

## 协作与外壳状态

`collaboration` 接受与完整查看器相同的配置，包括[宿主自有的 Yjs 会话](/zh/guide/host-owned-collaboration)（`externalSession`）。设置它会加入房间，传入新的配置对象会重新加入，清除它则会离开；已打开的演示文稿、其中的编辑和画布都会保留。远程光标和选区会绘制在画布上。`getState()` 还包含外壳信息：

- `shellState`：`{ canEdit, status, failure, remoteUsers, connectedCount }`，即实际生效的编辑权限（你设置的 `canEdit` 是上限；`viewer` 角色或尚未同步的房间会取消该权限，此时 `mode` 读取为 `preview`）以及连接状态。将它传给 `describeCollaborationShellState` 可获得本地化的状态行；`failure` 说明处于 `error` 状态的会话为何无法启动（`collaborationFailureMessageKey` 会将其映射为翻译键）。
- `collaborationState`：共享的 `CollaborationState`（`active`、`roomId`、`status`、`synced`、`people`），未共享时 `status: 'off'`；即完整查看器的协作变更事件所报告的值。

`blocks.viewer.startCollaboration` 和 `stopCollaboration` 仍然可用；建议使用选项，这样 `update` 与查看器就不会对房间产生不同的认知。

## 链接的图片和媒体

与 Microsoft PowerPoint 一样，链接了网络图片或媒体的演示文稿会在不下载它们的情况下打开。画布不绘制 PowerPoint 的安全栏。`blocks.mountExternalContentBar(host)` 会将其挂载到 `host` 中（仅在需要时显示，并返回其卸载函数）；你也可以根据 `blocks.externalContent`（`{ barVisible, allowed, enable, close }`，在 `subscribe` 触发后重新读取）自行绘制。`enable()` 会在不重新加载的情况下绘制链接内容（编辑、未保存状态、屏幕上的幻灯片和撤消历史都保持不变；协作者各自决定），`close()` 会隐藏安全栏。自行绘制幻灯片的外壳应将 `allowed` 作为 `renderSlideStage`、`renderSlideThumbnail` 或 `createSlidesPane` 的 `linkedContent` 选项传入。新的演示文稿会再次询问。`allowExternalContent` 选项（`true` 或 `false`）会替用户作答，此时安全栏永远不会显示。

```ts
blocks.mountExternalContentBar(document.querySelector('#security-bar')!);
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
| `{ kind: 'hyperlink' }`              | 链接、Ctrl+K、元素菜单中的“链接”项       | `actions.hyperlink.apply / remove`       |
| `{ kind: 'shortcuts', open }`        | `?`、Ctrl+/、`actions.shortcuts.setOpen` | 渲染 `actions.shortcuts.catalogue`       |

画布上的 Ctrl+F 和 Ctrl+H 会打开查找栏（`actions.findReplace.open`）；请从 `actions.findReplace` 渲染它（查询、选项、匹配项、`next`、`previous`、`replaceCurrent`、`replaceAll`）。画布本身会标出匹配的文本，与完整查看器和 React 一致：每个匹配项都是运行内的一个 `<mark data-pptx-find-match>`（当前匹配为 `current`，其他为 `match`），由共享的 `findTextHighlightsByElement` / `highlightFindMatches` 决定。

文件和幻灯片放映对话框同样是 `actions` 上的分组，结构与 React 的相同：`passwordProtection`、`documentProperties`、`fontEmbedding`、`digitalSignatures`、`setUpSlideShow`、`customShows`、`broadcast`（会报告不受支持）和 `shortcuts`。请根据它们的状态渲染你自己的界面，并通过它们应用修改；宿主从自己的控件发出这些请求。应用版式和重置分别为 `actions.layout.apply(path)` 和 `actions.layout.reset()`。

每个操作都返回 `{ ok: true }` 或 `{ ok: false, code }`，并运行查看器自身的插入、查找和版式代码，因此历史和 `onDirtyChange` 的行为与完整查看器一致。`actions.availability` 说明哪些操作现在可以运行以及不能运行的原因（`read-only`、`protected`、`no-selection` 等）。`actions` 对象在每个绑定中的结构都相同；各操作的详细说明参见[React 的构件块](/zh/react/hooks#picker-dialog-and-layout-workflows)。

```ts
blocks.subscribe(() => {
	const { pending } = blocks.actions;
	if (pending?.kind === 'image') {
		pickFile('image/*').then((file) =>
			file ? blocks.actions.insertImage(file) : blocks.actions.cancel(),
		);
	}
});
```

## 工具栏分组与隐藏控件

`mountToolbar(host, ['history', 'insert'])` 只渲染这些分组。`hiddenActions` 与完整查看器一样可移除控件：`undo`、`redo`、`insert`（所有插入控件）、`zoom` 和 `navigation`。控件是 `<span data-group="...">` 内部普通的 `<button data-control="...">` 元素，因此你可以为它们设置样式，或用自己的按钮替换工具栏，让这些按钮调用 `actions` 和 `blocks.viewer`。

## 元素渲染错误

渲染器抛出错误的幻灯片元素会被单独排除：其相邻元素、幻灯片和查看器本身都会保留，画布、缩略图、幻灯片放映、阅读视图和预览都是如此。文档不会被修改。传入 `onElementRenderError`（在 `createViewerBuildingBlocks` 选项中；它会传给画布和幻灯片窗格构件）即可接收该错误的通知；完整查看器也接受同一选项。它会收到错误以及一个 `ElementRenderErrorContext`（`elementId`、`elementType`，以及在该表面可知时的 `slideId`；两种类型都已导出）。未提供该选项时，查看器会调用 `console.error(error, context)`；回调抛出错误时也会回退到此行为，因此出错的报告函数不会使查看器崩溃。

幻灯片舞台会在 try/catch 中构建每个元素（包括组内子元素），舞台重建时会先组装新舞台，再移除旧舞台，因此因其他原因失败的重建会让最后一个画布保留在屏幕上。表面会记住失败的元素，因此未变化的元素不会在每次重绘时被重试或再次报告。替换失败的元素对象（即使 id 相同）或更改其 id 会重新渲染它；对同一个失败对象重新渲染不会重试。功能区中的版式和模板预览也以同样方式处理，并报告给 `console.error`。`createSlidesPane` 和 `renderSlideThumbnail` 同样接受 `onElementRenderError`。

## 不包含的内容

构件不渲染任何对话框、窗格、功能区、状态栏、备注或演示文稿外观（没有“共享”对话框：请通过 `collaboration` 加入房间）。无法通过构件运行广播（`actions.unmountedDialogActions`）。需要内置外观的宿主应使用 `createPptxViewer`。
