# 原生 JavaScript

无需框架：`mountEditor(container, options)` 会在容器中创建 `<xlsx-editor>`，并返回句柄以及 `update(options)` 和 `destroy()`。所有框架绑定都以它为基础。

## 安装 {#install}

```sh
npm install xlsx-vanilla-viewer
```

没有对等依赖。该包还会注册普通元素（`defineXlsxEditor`），参见 [Web 组件](/zh/frameworks/web-component)，并重新导出工作簿模型 API。

## 挂载编辑器 {#mount-an-editor}

```ts
import { mountEditor } from 'xlsx-vanilla-viewer';

const editor = mountEditor(document.querySelector('#editor')!, {
	fileName: 'Budget.xlsx',
	onLoad: ({ fileName, sheetCount }) => console.log(fileName, sheetCount),
	onWorkbookError: (error) => console.error(error),
	onZoomChange: (zoom) => (zoomLabel.textContent = `${zoom}%`),
	onModeChange: (mode) => document.body.classList.toggle('viewing', mode === 'view'),
});
await editor.load(bytes, 'Budget.xlsx');
editor.setZoom(120);
editor.update({ readOnly: true, fileName: 'Budget.xlsx' });
const blob = await editor.save();
editor.destroy();
```

`update(options)` 每次都接收完整的选项集：未变化的属性不会被再次写入，回调则会被替换。

## 选项 {#options}

| 属性              | 类型                               | 说明                                                                                       |
| ----------------- | ---------------------------------- | ------------------------------------------------------------------------------------------ |
| `workbook`        | `Workbook`                         | 要显示的模型；仅在传入新对象时赋值，且不会回写。                                           |
| `bytes`           | `Uint8Array \| ArrayBuffer`        | 文件字节（.xlsx、.xlsm、.xltx、.xls、.csv）；每传入一个新数组就重新加载一次。              |
| `src`             | `string`                           | 变化时获取并打开的 URL；名称默认为 URL 的最后一段。                                        |
| `fileName`        | `string`                           | 标题栏和保存时使用的名称（默认 `Book1.xlsx`）；仅在你修改时转发。                          |
| `readOnly`        | `boolean`                          | 宿主的只读开关（默认 `false`）。                                                           |
| `locale`          | `string`                           | `en`、`fr`、`de`、`es`、`zh-CN`、`ja`、`ko` ，或映射到其中之一的标签（默认 `en`）。        |
| `theme`           | `'light' \| 'dark' \| 'auto'`      | 默认 `auto`（跟随操作系统）。                                                              |
| `authorName`      | `string`                           | 记录在新批注上（默认 `Author`）。                                                          |
| `validateReplace` | `boolean`                          | “替换”会检查数据验证（默认 `false`，与 Excel 一致）。                                      |
| `showToolbar`     | `boolean`                          | 功能区（默认 `true`）。                                                                    |
| `showFormulaBar`  | `boolean`                          | 名称框和编辑栏（默认 `true`）。                                                            |
| `hiddenActions`   | `string[]`                         | 按稳定 id 隐藏的功能区、标题栏和菜单命令。                                                 |
| `ribbonAddIns`    | `RibbonAddInTab[]`                 | 位于 Excel 自带选项卡之后的宿主选项卡（[加载项选项卡](/zh/bindings#ribbon-add-in-tabs)）。 |
| `themeColors`     | `XlsxThemeColors`                  | 令牌覆盖（[主题](/zh/theming)）。                                                          |
| `collaboration`   | `XlsxCollaborationOptions \| null` | 设置期间在房间中共享工作簿（[协作](/zh/collaboration)）。                                  |
| `storage`         | `DocumentStorage \| null`          | 宿主自有的保存、另存为和打开。                                                             |
| `fileProviders`   | `CloudFileProvider[]`              | “文件 > 打开”中的云位置（[OneDrive](/zh/onedrive)）；请保持该数组稳定。                    |
| `imageProvider`   | `ImageProvider`                    | 选择启用 `IMAGE` 公式。                                                                    |
| `googleFonts`     | `false \| { baseUrl }`             | 网页字体回退；未设置时由信任中心决定（关闭）。                                             |
| `fonts`           | `HostFont[]`                       | 宿主提供的字体文件，在排版和打印之前注册。                                                 |
| `limits`          | `XlsxLoadLimits`                   | 后续加载所用的包限制（`maxInputBytes` 等）。                                               |
| `customization`   | `ExcelCustomization \| null`       | 能力、隐藏的选项卡、“文件”页面和菜单命令；请保持其稳定。                                   |

## 回调 {#callbacks}

| 选项                    | 元素事件               | 参数                                            | 触发时机                                                                               |
| ----------------------- | ---------------------- | ----------------------------------------------- | -------------------------------------------------------------------------------------- |
| `onReady`               | （绑定）               | `<xlsx-editor>` 元素                            | 元素挂接之后触发一次。                                                                 |
| `onLoad`                | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | 文件打开完成（不包括 `newWorkbook()` 或模型）。                                        |
| `onWorkbookChange`      | `workbook-change`      | `Workbook`                                      | 编辑、加载或新建工作簿之后。                                                           |
| `onWorkbookError`       | `workbook-error`       | `Error`                                         | 加载、获取、保存或命令失败。                                                           |
| `onError`               | `workbook-error`       | `Error`                                         | 同一回调的标准名称：相同的 `Error`，每次失败调用一次。                                 |
| `onWorkbookWarning`     | `workbook-warning`     | `string[]`                                      | 加载器读取到但无法建模的内容。                                                         |
| `onDirtyChange`         | `dirty-change`         | `boolean`                                       | 未保存更改状态发生切换。                                                               |
| `onReadOnlyChange`      | `readonly-change`      | `boolean`，`{ readOnly, locked, hostReadOnly }` | 镜像 `hostReadOnly`，而不是 `readOnly`。                                               |
| `onModeChange`          | `mode-change`          | `'edit' \| 'view'`，`{ mode, locked }`          | 实际生效的模式发生切换。                                                               |
| `onZoomChange`          | `zoom-change`          | 百分比，`{ zoom, sheet }`                       | 当前显示工作表的缩放比例发生变化。                                                     |
| `onSelectionChange`     | `selection-change`     | `{ sheet, ref, active }`                        | 选区和活动单元格的 A1 文本。                                                           |
| `onSheetChange`         | `sheet-change`         | `{ index, name }`                               | 活动工作表发生变化。                                                                   |
| `onFileCommand`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | 可取消：调用 `preventDefault()` 即可接管该命令。                                       |
| `onRibbonAction`        | `ribbon-action`        | `{ id }`                                        | 某个命令已执行。                                                                       |
| `onRibbonCustomize`     | `ribbon-customize`     | `string[]`                                      | “自定义功能区”更改了隐藏的命令。                                                       |
| `onRibbonAddIn`         | `office-ribbon-add-in` | `{ tab, command }`                              | 选择了宿主选项卡的一个命令。                                                           |
| `onCollaborationChange` | `collaboration-change` | `XlsxCollaborationState`                        | 共享、连接或人员发生变化。                                                             |
| `onLiveStatus`          | `live-status`          | `LiveStatus`                                    | 实时更改（自动保存）的状态发生变化，例如已保存、正在保存、等待被锁定的文件或存在冲突。 |

## 句柄 {#handle}

返回的绑定即为句柄（另外还有 `update` 和 `destroy`）。

| 成员                        | 作用                                                                                   |
| --------------------------- | -------------------------------------------------------------------------------------- |
| `element`                   | `<xlsx-editor>` 元素                                                                   |
| `load(bytes, fileName?)`    | 打开 `.xlsx`、`.xlsm`、`.xls`、`.csv` 字节；失败时 reject。                            |
| `newWorkbook()`             | 空白的 `Book1.xlsx`。                                                                  |
| `save()`                    | 解析为 `.xlsx` Blob；不清除 `dirty`。                                                  |
| `saveBytes(format?)`        | `'xlsx'`（默认）、`'csv'`（活动工作表）或 `'ods'` 字节。                               |
| `download(fileName?)`       | 保存、下载并标记为已保存。                                                             |
| `markClean()`               | 在你持久化字节之后清除 `dirty`。                                                       |
| `openCloudFile(file)`       | 以其名称、只读状态和存储打开 `CloudFileProvider` 中的文件。                            |
| `select(ref)`               | 选中 `'B2:D8'` 或 `'Sheet2!A1'` 并滚动到该位置。                                       |
| `getSelection()`            | 以 A1 文本表示的选区。                                                                 |
| `setActiveSheet(index)`     | 切换工作表。                                                                           |
| `getActiveSheet()`          | 当前显示工作表的索引。                                                                 |
| `share()`                   | 打开“共享”对话框（或表面的 `onOpenShareDialog`）。                                     |
| `undo()`                    | 撤销上一次编辑；共享期间只撤销本窗口的编辑。                                           |
| `redo()`                    | 重做上一次撤销的编辑。                                                                 |
| `canUndo()`                 | `undo()` 此刻是否会生效。                                                              |
| `canRedo()`                 | `redo()` 此刻是否会生效。                                                              |
| `setLiveEnabled(isEnabled)` | 为打开的工作簿打开或关闭实时更改，与“自动保存”开关相同。对没有 `live` 的存储不起作用。 |
| `getZoom()`                 | 当前显示工作表的缩放比例（百分比）。                                                   |
| `setZoom(percent)`          | 设置缩放比例，限定在 10 到 400 之间；随工作表保存，且不计入撤销步骤。                  |
| `getMode()`                 | `'edit'` 或 `'view'`。                                                                 |
| `setMode(mode)`             | 设置宿主的只读开关；通过只读回调报告。                                                 |
| `dirty`                     | 未保存的编辑（挂载前为 `false`）。                                                     |

## 响应式状态 {#reactive-state}

`createSpreadsheetEditorState(binding)` 会一直跟随编辑器，直到你将其释放：`current` 是最新的快照，`subscribe(run)` 会立即调用一次 `run`，并在每次变化时再次调用（它同时也是一个 Svelte store）。

```ts
import { createSpreadsheetEditorState, mountEditor } from 'xlsx-vanilla-viewer';

const binding = mountEditor(host, { bytes });
const state = createSpreadsheetEditorState(binding);
const stop = state.subscribe((value) => {
	undoButton.disabled = !value?.canUndo;
	status.textContent = value?.dirty ? 'Unsaved changes' : 'Saved';
});
// Later:
stop();
state.dispose();
binding.destroy();
```

如果只需要网格并想自行提供控件，可使用 `createViewerBuildingBlocks`，它提供 `getState()` 和 `subscribe(listener)`。

状态包含以下字段：

| 字段          | 类型               | 含义                                                      |
| ------------- | ------------------ | --------------------------------------------------------- |
| `dirty`       | `boolean`          | 自上次加载、保存或 `markClean()` 以来的未保存更改。       |
| `readOnly`    | `boolean`          | 实际生效的只读状态（宿主开关、`viewer` 角色或能力设置）。 |
| `mode`        | `'edit' \| 'view'` | 编辑或查看。                                              |
| `zoom`        | `number`           | 当前显示工作表的缩放比例（百分比）。                      |
| `activeSheet` | `number`           | 当前显示工作表的索引。                                    |
| `selection`   | `string`           | 以 A1 文本表示的选区。                                    |
| `loading`     | `boolean`          | 正在打开文件。                                            |
| `canUndo`     | `boolean`          | 有可撤销的内容。                                          |
| `canRedo`     | `boolean`          | 有可重做的内容。                                          |
| `fileName`    | `string`           | 当前文件名。                                              |

只有当某个值发生变化时，快照才会是新对象，因此可以通过标识比较。编辑器挂载之前和卸载之后，它为 `null`。

## 构建模块 {#building-blocks}

`createViewerBuildingBlocks(options)` 仅挂载网格；`mountCanvas`、`mountToolbar`、`mountFormulaBar` 和 `mountSheetTabs` 各自返回一个释放函数，`getState()` 返回 `toolbarProps`、`loading`、`error`、`mode`、`dirty`、`selection`、`collaboration`、`editError` 和 `availability`。`toolbarModel`、`selectReference` 和 `runBlockAction` 作为导出项提供，供自定义渲染器使用。参见[构建模块](/zh/building-blocks#vanilla)。

## 清理 {#cleanup}

`destroy()` 会移除元素及其监听器、取消正在进行的 `src` 获取，并离开已共享的房间。调用两次也无妨。

## 协作 {#collaboration}

将 `collaboration` 选项设置为一个房间（`roomId`、`serverUrl` 或 `provider`、`user`）；传入新对象会重新加入，传入 `null` 则离开。`onCollaborationChange` 报告 `{ active, roomId, status, synced, people }`。`viewer` 角色会使编辑器变为只读：`onModeChange` 报告 `'view'` 且 `locked: true`，只读回调则保持 `hostReadOnly` 不变，因此受控的父组件永远不会保存这一锁定状态。卸载时会离开房间。参见[协作](/zh/collaboration)。

## 钩子与助手 {#hooks-and-the-assistant}

从包中导入控制器。`createExcelCollaboration()` 是一个 store，具有 `follow`、`subscribe`、`getSnapshot`、`join`、`leave`、`reconnect` 和 `release`。`createExcelAssistant(options)` 是同类的 store，具有 `describe`、`call`、`approve`、`reject` 和 `bridge`。二者都在 `follow` 中接受 `mountEditor` 的返回值或 `<xlsx-editor>` 元素。原生 JavaScript 没有默认值提供者：请在每次挂载的选项中设置 `theme` 和 `locale`。

```ts
import { createExcelAssistant, createExcelCollaboration, mountEditor } from 'xlsx-vanilla-viewer';

const editor = mountEditor(host, { src: '/files/budget.xlsx' });
const sharing = createExcelCollaboration();
sharing.follow(editor); // sharing.getSnapshot().active, await sharing.join({ roomId: 'budget-2026' })
const assistant = createExcelAssistant({ mode: 'review' });
assistant.follow(editor); // assistant.getSnapshot().pending, assistant.approve(id)
```

规则、状态字段和限制见[协作、默认值与助手](/zh/host-features)。

## 主题 {#theming}

`theme`（`'light'`、`'dark'` 或 `'auto'`）和 `themeColors`（令牌覆盖，以 `--xve-*` 自定义属性的形式应用）是选项；编辑器同时继承宿主的 `data-office-theme` 和 `--office-*` 令牌。更改其中任何一项都会保留已打开的工作簿、选区和撤销历史。参见[主题](/zh/theming)。

参见[完整的绑定契约](/zh/bindings)、[元素 API](/zh/api)，或[试用原生 JavaScript 演示](/demo-vanilla/)。
