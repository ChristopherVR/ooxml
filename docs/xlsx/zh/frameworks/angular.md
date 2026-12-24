# Angular

`SpreadsheetEditorComponent`（`<spreadsheet-editor>`）是一个独立组件，每个属性对应一个输入项，输出为驼峰命名，支持 `[(readOnly)]` 双向绑定，句柄位于组件实例上。它可以在无 Zone 的变更检测下工作。

## 安装 {#install}

```sh
npm install xlsx-angular-viewer
```

Angular 19 或更高版本是对等依赖。该包会重新导出工作簿模型 API。

## 使用组件 {#use-the-component}

```ts
import { Component, viewChild } from '@angular/core';
import { createWorkbook, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-editor',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<button (click)="editor().undo()">Undo</button>
		<button (click)="editor().setZoom(zoom + 10)">Zoom in ({{ zoom }}%)</button>
		<spreadsheet-editor
			#editor
			[workbook]="workbook"
			[(readOnly)]="readOnly"
			(workbookChange)="workbook = $event"
			(dirtyChange)="dirty = $event"
			(zoomChange)="zoom = $event"
			(workbookLoad)="opened($event.fileName)"
		/>
	`,
})
export class EditorComponent {
	readonly editor = viewChild.required<SpreadsheetEditorComponent>('editor');
	workbook = createWorkbook();
	readOnly = false;
	dirty = false;
	zoom = 100;
	opened(name: string) {
		console.log('opened', name);
	}
}
```

## 输入属性 {#inputs}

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

## 输出 {#outputs}

每个输出都会发出对应回调的第一个参数。

| 输出                    | 元素事件               | 参数                                            | 触发时机                                                                               |
| ----------------------- | ---------------------- | ----------------------------------------------- | -------------------------------------------------------------------------------------- |
| `(ready)`               | （绑定）               | `<xlsx-editor>` 元素                            | 元素挂接之后触发一次。                                                                 |
| `(workbookLoad)`        | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | 文件打开完成（不包括 `newWorkbook()` 或模型）。                                        |
| `(workbookChange)`      | `workbook-change`      | `Workbook`                                      | 编辑、加载或新建工作簿之后。                                                           |
| `(workbookError)`       | `workbook-error`       | `Error`                                         | 加载、获取、保存或命令失败。                                                           |
| `(error)`               | `workbook-error`       | `Error`                                         | 同一回调的标准名称：相同的 `Error`，每次失败触发一次。                                 |
| `(workbookWarning)`     | `workbook-warning`     | `string[]`                                      | 加载器读取到但无法建模的内容。                                                         |
| `(dirtyChange)`         | `dirty-change`         | `boolean`                                       | 未保存更改状态发生切换。                                                               |
| `(readOnlyChange)`      | `readonly-change`      | `boolean`，`{ readOnly, locked, hostReadOnly }` | 镜像 `hostReadOnly`，而不是 `readOnly`。                                               |
| `(modeChange)`          | `mode-change`          | `'edit' \| 'view'`，`{ mode, locked }`          | 实际生效的模式发生切换。                                                               |
| `(zoomChange)`          | `zoom-change`          | 百分比，`{ zoom, sheet }`                       | 当前显示工作表的缩放比例发生变化。                                                     |
| `(selectionChange)`     | `selection-change`     | `{ sheet, ref, active }`                        | 选区和活动单元格的 A1 文本。                                                           |
| `(sheetChange)`         | `sheet-change`         | `{ index, name }`                               | 活动工作表发生变化。                                                                   |
| `(fileCommand)`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | 可取消：调用 `preventDefault()` 即可接管该命令。                                       |
| `(ribbonAction)`        | `ribbon-action`        | `{ id }`                                        | 某个命令已执行。                                                                       |
| `(ribbonCustomize)`     | `ribbon-customize`     | `string[]`                                      | “自定义功能区”更改了隐藏的命令。                                                       |
| `(ribbonAddIn)`         | `office-ribbon-add-in` | `{ tab, command }`                              | 选择了宿主选项卡的一个命令。                                                           |
| `(collaborationChange)` | `collaboration-change` | `XlsxCollaborationState`                        | 共享、连接或人员发生变化。                                                             |
| `(liveStatus)`          | `live-status`          | `LiveStatus`                                    | 实时更改（自动保存）的状态发生变化，例如已保存、正在保存、等待被锁定的文件或存在冲突。 |

`(readOnlyChange)` 与 `[readOnly]` 配对用于 `[(readOnly)]`：它携带宿主自身的开关，并且只有在该值与输入项不同时才触发，因此 `viewer` 角色的锁定永远不会被回写。`(fileCommand)` 发出的是可取消的事件本身。`(workbookLoad)` 相当于其他绑定中的 `onLoad` 回调；`load` 在此类上是句柄的一个方法。

## 句柄 {#handle}

组件实例即为句柄：通过 `viewChild`（或模板引用）获取它，然后调用其成员。在视图初始化之前 `element` 为 `undefined`；在此之前调用方法会抛出 `Editor is not mounted`。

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
| `state`                     | 编辑器状态的信号（参见[响应式状态](#reactive-state)）；视图初始化之前为 `null`。       |

## 响应式状态 {#reactive-state}

两个组件都将编辑器状态作为信号 `state()` 公开：

```ts
@Component({
	selector: 'app-workbook',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<p>
			{{ editor().state()?.dirty ? 'Unsaved changes' : 'Saved' }} - {{ editor().state()?.zoom }}%
		</p>
		<spreadsheet-editor #editor [bytes]="bytes" />
	`,
})
export class WorkbookComponent {
	readonly editor = viewChild.required<SpreadsheetEditorComponent>('editor');
	readonly canUndo = computed(() => this.editor().state()?.canUndo ?? false);
	bytes?: Uint8Array;
}
```

### 信号组件 {#signal-component}

`SpreadsheetEditorSignalsComponent`（`<spreadsheet-editor-signals>`）是用信号编写的同一个编辑器：每个输入都是 `input()`，`readOnly` 是 `model()`（因此 `[(readOnly)]` 可用），每个输出都是 `output()`，句柄则是其 `handle` 字段，而非该类上的方法。它的输出与上表相同，只是 `onLoad` 为 `(load)`（该类上没有名为 `load` 的方法可与之冲突）。`SpreadsheetEditorComponent` 保持不变，因此现有模板仍可继续工作；两者任选其一即可。

```ts
@Component({
	standalone: true,
	imports: [SpreadsheetEditorSignalsComponent],
	template: `
		<spreadsheet-editor-signals
			#editor
			[bytes]="bytes()"
			[(readOnly)]="locked"
			(load)="opened($event)"
		/>
		<button (click)="editor.handle.undo()" [disabled]="!editor.state()?.canUndo">Undo</button>
	`,
})
export class WorkbookComponent {
	readonly bytes = input<Uint8Array>();
	readonly locked = signal(false);
	opened(detail: WorkbookLoadDetail) {
		console.log(detail.fileName, detail.sheetCount);
	}
}
```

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

为每个宿主提供 `ViewerBuildingBlocks`（也以 `SpreadsheetBuildingBlocks` 导出）并注入它。`options` 是一个可写信号；`toolbarProps`、`loading`、`error`、`mode`、`dirty`、`selection`、`collaboration`、`editError` 和 `availability` 是计算信号；`handle` 是常用的句柄。`<spreadsheet-canvas>`、`<spreadsheet-toolbar>`、`<spreadsheet-formula-bar>` 和 `<spreadsheet-sheet-tabs>` 接收 `[toolbarProps]`。参见[构建模块](/zh/building-blocks#angular)。

## 清理 {#cleanup}

`ngOnDestroy` 会移除元素及其监听器，并离开已共享的房间；构建模块服务则跟随其注入器的 `DestroyRef`。

## 协作 {#collaboration}

将 `collaboration` 输入设置为一个房间（`roomId`、`serverUrl` 或 `provider`、`user`）；传入新对象会重新加入，传入 `null` 则离开。`(collaborationChange)` 报告 `{ active, roomId, status, synced, people }`。`viewer` 角色会使编辑器变为只读：`(modeChange)` 报告 `'view'` 且 `locked: true`，只读回调则保持 `hostReadOnly` 不变，因此受控的父组件永远不会保存这一锁定状态。卸载时会离开房间。参见[协作](/zh/collaboration)。

## 钩子、默认值与助手 {#hooks-defaults-and-the-assistant}

从包中导入注入辅助函数和提供者，并在注入上下文中调用它们，例如字段初始化器。`injectExcelCollaboration(editor)` 返回 `{ state, join, leave, reconnect }`，其中 `state` 为一个信号。`injectExcelAssistant(editor, options)` 将工作簿工具提供给你自己的模型。`providers` 中的 `provideOfficeDefaults(source)` 设置 `theme`、`themeColors` 和 `locale`，`injectOfficeDefaults()` 读取这些值。两个辅助函数都适用于 `SpreadsheetEditorComponent` 和 `SpreadsheetEditorSignalsComponent`。

```ts
import { viewChild } from '@angular/core';
import { injectExcelCollaboration, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor); // sharing.state().active, sharing.join({ roomId })
}
```

规则、状态字段和限制见[协作、默认值与助手](/zh/host-features)。

## 主题 {#theming}

`theme`（`'light'`、`'dark'` 或 `'auto'`）和 `themeColors`（令牌覆盖，以 `--xve-*` 自定义属性的形式应用）是输入项；编辑器同时继承宿主的 `data-office-theme` 和 `--office-*` 令牌。更改其中任何一项都会保留已打开的工作簿、选区和撤销历史。参见[主题](/zh/theming)。

参见[完整的绑定契约](/zh/bindings)、[元素 API](/zh/api)，或[试用 Angular 演示](/demo-angular/)。
