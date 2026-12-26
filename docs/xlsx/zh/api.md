# 元素 API

`<xlsx-editor>`（类 `XlsxEditorElement`）是每个软件包挂载的唯一编辑器。使用 `defineXlsxEditor()` 注册它（每个软件包都会导出；注册是幂等的，没有 `customElements` 时什么也不做），或者让 `mountEditor` 和框架组件替你完成。

```ts
import { defineXlsxEditor } from 'xlsx-vanilla-viewer';

defineXlsxEditor();
const editor = document.createElement('xlsx-editor');
editor.fileName = 'Budget.xlsx';
document.body.append(editor);
await editor.load(bytes, 'Budget.xlsx');
```

## 特性与属性 {#attributes-and-properties}

| 特性               | 属性             | 类型                                                                  | 默认值       |
| ------------------ | ---------------- | --------------------------------------------------------------------- | ------------ |
| `locale`           | `locale`         | `en \| fr \| de \| es \| zh-CN \| ja \| ko`（任何标签都会映射到其一） | `en`         |
| `read-only`        | `readOnly`       | 布尔值                                                                | `false`      |
| `file-name`        | `fileName`       | 字符串                                                                | `Book1.xlsx` |
| `author-name`      | `authorName`     | 字符串                                                                | `Author`     |
| `theme`            | `theme`          | `light \| dark \| auto`                                               | `auto`       |
| `show-toolbar`     | `showToolbar`    | 布尔值（`"false"` 表示隐藏）                                          | `true`       |
| `show-formula-bar` | `showFormulaBar` | 布尔值（`"false"` 表示隐藏）                                          | `true`       |

将 `locale` 设置为法语、德语、西班牙语、简体中文、日语或韩语时，会按需加载该语言。编辑器在加载期间使用英语，并在就绪时重新标注正在运行的界面。

仅属性：

| 属性                 | 类型                               | 说明                                                                                                                                                                                                                                                     |
| -------------------- | ---------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `themeColors`        | `Partial<Record<...>>`             | 以 `--xve-*` 自定义属性应用的令牌覆盖（[主题](/zh/theming)）。                                                                                                                                                                                           |
| `validateReplace`    | `boolean`                          | “替换”和“全部替换”会检查数据验证；被拒绝的单元格保持不变（默认 `false`，与 Excel 一致）。                                                                                                                                                                |
| `hiddenActions`      | `string[]`                         | 按稳定 ID 隐藏的功能区控件、标题栏项目和右键菜单项。`file.encrypt` 会移除“文件 > 信息”中的“保护工作簿”卡片及“告诉我”中对应的“加密工作簿”命令（只读工作簿从不提供二者）。                                                                                 |
| `ribbonAddIns`       | `RibbonAddInTab[]`                 | 宿主在内置选项卡之后添加的选项卡（[绑定](/zh/bindings#ribbon-add-in-tabs)）。                                                                                                                                                                            |
| `workbook`           | `Workbook \| null`                 | 获取已打开的工作簿，或设置一个工作簿以替换它。                                                                                                                                                                                                           |
| `dirty`              | `boolean`（只读）                  | 存在未保存的编辑。                                                                                                                                                                                                                                       |
| `activeSheet`        | `number`                           | 当前可见工作表的从零开始的索引。                                                                                                                                                                                                                         |
| `zoom`               | `number`                           | 当前显示工作表的缩放比例（百分比，无工作簿时为 100）。设置时会像“视图 > 缩放”一样限定在 10 到 400 之间，并随工作表一同保存；不计入撤销步骤。会触发 `zoom-change`。                                                                                       |
| `mode`               | `'edit' \| 'view'`                 | Excel 的“编辑 / 查看”。设置它会同时设置 `readOnly`；当 `viewer` 角色、只读文件或 `capabilities.edit` 控制工作簿时，`edit` 仍保持为 `view`。会触发 `mode-change`。                                                                                        |
| `collaboration`      | `XlsxCollaborationOptions \| null` | 设置期间在房间中共享已打开的工作簿（[协作](/zh/collaboration)）。                                                                                                                                                                                        |
| `collaborationState` | `XlsxCollaborationState`（只读）   | 是否正在共享、连接状态以及房间中的人员。                                                                                                                                                                                                                 |
| `customization`      | `ExcelCustomization \| null`       | 能力（capabilities）、隐藏的功能区选项卡（包括“文件”）、宿主的“文件”选项卡页面和宿主菜单命令，以及 `proofing`（拼写检查、同义词库和翻译提供程序）、`account`（“文件 > 账户”配置文件）和 `help`（“帮助”、培训和反馈链接）（参见[下文](#customization)）。 |
| `googleFonts`        | `false \| { baseUrl }`             | 对读取器既未安装也未嵌入的字体，回退到网页字体。未设置时，采用读取器“信任中心”的选择（默认关闭）。                                                                                                                                                       |
| `fonts`              | `HostFont[] \| null`               | 宿主提供的字体文件：`{ family, data, bold?, italic? }` 字节、`FontFace` 对象或 `{ family, src }` URL。在加载的工作簿首次排版之前注册，并在打印时使用；更改后会替换字体并重新排版文本，移除元素时也会移除这些字体。除宿主指定的 URL 外，不下载任何内容。  |
| `surfaceOnly`        | 布尔值                             | 挂载前设置，以省略应用界面；与 `surfaceActions` 配合使用。                                                                                                                                                                                               |
| `surfaceActions`     | `SurfaceHostActions`               | 当设置了 `surfaceOnly` 时，代替对话框的宿主回调。没有回调的工作流会在 `getToolbarProps().enabled` 中报告为未启用。                                                                                                                                       |
| `loading`            | `boolean`（只读）                  | 工作簿是否正在打开。                                                                                                                                                                                                                                     |
| `limits`             | `XlsxLoadLimits \| undefined`      | 后续加载所用的包限制（例如 `maxInputBytes`）；省略的字段保留核心默认值。绑定会将其作为 `limits` 属性转发。                                                                                                                                               |

## 自定义 {#customization}

`customization` 接受一个 `ExcelCustomization` 对象，这是 `ooxml-core/embedding` 的共享契约，Word、PowerPoint 和 Visio 也使用它。每个绑定都会将其作为 `customization` 属性或输入项转发。对象标识变化时才会应用，因此请保持其稳定；传入 `null` 会恢复默认值。

```ts
editor.customization = {
	capabilities: { print: false, export: false, copy: false },
	backstage: { extraPages: [{ id: 'policies', label: 'Policies', render: 'acme-policies' }] },
	contextMenu: {
		extraCommands: [{ id: 'send', label: 'Send range', onSelect: ({ ref }) => send(ref) }],
	},
};
```

| 字段                        | 作用                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| --------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `capabilities`              | 设为 `false` 会移除通往该功能的所有路径（`EXCEL_CAPABILITY_IDS`）：`edit`（只读，与 `readOnly` 的值无关）、`open`（新建、打开）、`save`、`export`（另存为、导出）、`print`、`share`、`settings`（选项）、`copy`（复制、剪切，执行后不产生任何效果，编辑栏和对话框中的原生复制同样不可用）、`comment`（新建批注和删除批注）以及 `find`（查找、替换）。这些命令通过与 `hiddenActions` 相同的注册表隐藏（功能区、“告诉我”、右键菜单、快捷键、标题栏），且拒绝执行；其在“文件”选项卡中的页面也会消失。`hiddenActions` 保持不变，两者取并集。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                        |
| `ribbon.hiddenTabs`         | 要移除的原生功能区选项卡（`EXCEL_RIBBON_TAB_IDS`），包括上下文选项卡。`file` 会在任何宽度下移除“文件”选项卡及其后台视图：不显示快捷键提示（Alt、F），也没有其他界面路径能打开它；“信息”、“另存为”、“选项”和“加密工作簿”命令（包括“告诉我”）会被隐藏并拒绝执行，状态栏中的兼容性说明一并消失；已打开的后台视图会关闭并将焦点交还功能区。除非能力设置将其移除，否则“保存”、Ctrl+S、Ctrl+O、Ctrl+P、快速访问工具栏中的保存、`storage` 和 `file-command` 仍然可用。被隐藏的当前选项卡会移交给第一个剩余选项卡；宿主选项卡（`ribbonAddIns`）不受影响。签名标记和消息栏仍以文字形式显示验证状态，“告诉我”会省略只存在于隐藏选项卡上的命令。更改在运行时按实例生效。                                                                                                                                                                                                                                                                                                                                                                                                                                                   |
| `people`                    | 宿主的人员目录，用于线程批注中的 @提及：`{ search({ query, limit, signal }) }` 返回 `{ id, displayName, userId?, providerId?, email?, avatarUrl? }` 记录（同步返回或以 Promise 形式返回）。在批注或回复框中输入 `@` 会打开建议列表（方向键选择，Enter 或 Tab 确认，Escape 关闭）；选中的人员会保存为提及和人员记录。未提供时，`@` 只是普通文本，且不发出任何请求。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| `backstage.extraPages`      | 宿主在“文件”选项卡中的页面 `{ id, label, group?, order?, render }`，位于其分组内置页面之后。`render` 是挂载函数 `(container, context) => cleanup \| { update, destroy }`、自定义元素标签或 `{ element, properties }`；页面首次显示时挂载，接收 `ExcelRegionContext`（`editor`、`fileName`、`locale`、`canEdit`、`activeSheet`、`close`），页面被移除或编辑器断开连接时拆卸。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| `dataSources`               | 选择启用“数据 > 编辑链接”和“查询和连接”所列内容的刷新。`linkedWorkbooks.resolve({ target, index, purpose, signal })` 返回链接工作簿的字节以更新值；`connections.refresh({ connection, maxRows, maxColumns, signal })` 为连接的查询表返回 `{ columns?, rows }`（可选 `canRefresh(connection)` 可关闭某个连接）。`getData: { kinds, load({ kind, maxRows, maxColumns, signal }) }` 为所列 `kinds`（`web`、`database`、`other`）启用“获取数据”中的“自网站”、“自数据库”和“自其他源”：宿主显示自己的选择界面并返回 `{ name?, columns?, rows }`，成为新工作表上的表格；用户取消时返回 `undefined`。结果中带有 `connection: { name, description?, source? }` 时，工作簿会保留一个连接，“刷新”会再次向 `connections.refresh` 请求它，重新打开后也是如此。这些文本会保存在文件中，请勿包含密码或令牌。没有它们时这些命令保持禁用并说明原因；编辑器本身从不下载任何内容。调用 60 秒后超时，结果（行、列、单元格、文本）有上限，且只会成为单元格的值。工作簿只读或共享时，链接和连接才会被读取。参见 [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md#excel-data-connections-and-external-links)。 |
| `customLists`               | 由宿主的用户配置提供的自定义列表（“文件 > 选项 > 高级 > 编辑自定义列表”和“排序”对话框）：`{ lists, save?(lists) }`。`lists` 是用户当前的列表；列表变化时请传入新对象。用户的编辑会一直保留，直到 `lists` 与编辑前的内容不同，即使再次传入包含旧列表的对象也是如此。仅使用前 255 个列表，合计超过 8192 个字符的列表不会显示；`save` 仍会在原位置收到这些未改动的条目。每次更改后 `save` 会收到全部列表（可返回 Promise，被拒绝时会提示用户）。此时不会为它们读取或写入浏览器的 localStorage。未提供时，它们保存在 localStorage 中。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                              |
| `allowExternalContent`      | 默认关闭。设为 `true` 时，浏览器可以加载工作簿链接的网络图片，这会让相应服务器知道该工作簿已被打开；否则图片框会说明图片未下载。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| `contextMenu.extraCommands` | 宿主命令 `{ id, label, icon?, group?, when?, disabled?, onSelect }`，显示在单元格、行标题、列标题和工作表标签菜单中，位于内置条目之上（`top`，默认）或之下（`bottom`）。`onSelect` 在菜单关闭后运行，接收 `ExcelMenuContext`（`menu`：`cell`、`row`、`column` 或 `sheetTab`；`sheet`、`sheetName`、`ref`、`active`、`readOnly`）；使用 `when` 可限定命令只出现在某些菜单中。标签按原样显示。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                    |
| `activeContent`             | `{ fileOrigin?, linkedMacros?, activeX? }`：宿主允许文件中的哪些宏和控件。`fileOrigin: 'internet'` 会阻止其中的宏：消息栏为红色，且没有“启用内容”。它从不启用任何内容，并且 `disable-macros` 优先。参见[嵌入指南](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/embedding.md#macros-and-controls-in-files)。                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                     |

`edit: false` 是独立的只读锁，与宿主的 `readOnly` 以及协作的 `viewer` 角色并列：三者互不解除，离开房间也会保留它。`readonly-change` 会在 `readOnly` 中报告它，并设置 `locked: false`（只有 `viewer` 角色才会设置 `locked`），同时不改动 `hostReadOnly`，因此镜像 `hostReadOnly` 的绑定永远不会把该能力写回。能力属于界面策略，并非工作簿保护。Excel 目前尚未提供区域替换（选项对话框、窗格）。各产品的对照见[嵌入指南](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/embedding.md)。

## 方法 {#methods}

| 方法                             | 返回值                    | 说明                                                                                                                                                                             |
| -------------------------------- | ------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `load(bytes, fileName?)`         | `Promise<void>`           | `.xlsx`、`.xlsm`、`.xltx`、`.xls`、`.csv`；格式从字节中嗅探。失败时触发 `workbook-error` 并 reject。                                                                             |
| `newWorkbook()`                  | `void`                    | 一个名为 `Book1.xlsx` 的空白工作簿。                                                                                                                                             |
| `replaceContent(bytes)`          | `Promise<void>`           | 以原地编辑的方式，用 `bytes` 替换当前打开的工作簿。应用后完成；被拒绝时以 `AbortError` reject，并保持工作簿不变。参见[宿主功能](/zh/host-features#replacing-the-open-workbook)。 |
| `save()`                         | `Promise<Blob>`           | `.xlsx`。不会清除 `dirty`。                                                                                                                                                      |
| `saveBytes(format?)`             | `Promise<Uint8Array>`     | `'xlsx'`（默认）、`'csv'`（当前工作表，已格式化的值）或 `'ods'`（OpenDocument 电子表格）。                                                                                       |
| `download(name?)`                | `Promise<void>`           | 保存、下载，然后 `markClean()`。                                                                                                                                                 |
| `markClean()`                    | `void`                    |                                                                                                                                                                                  |
| `select(ref)`                    | `void`                    | 当前工作表上的 A1 单元格或区域（`'C3'`、`'A1:D20'`）。                                                                                                                           |
| `getSelection()`                 | `string`                  | 以 A1 引用表示的当前选区。                                                                                                                                                       |
| `setActiveSheet(index)`          | `void`                    |                                                                                                                                                                                  |
| `calculateNow()`                 | `void`                    | 重新计算整个工作簿，例如宿主图像提供程序加载完成之后。                                                                                                                           |
| `undo()`, `redo()`               | `void`                    | 共享期间，只撤销本窗口的编辑。                                                                                                                                                   |
| `canUndo()`, `canRedo()`         | `boolean`                 | `undo()` 或 `redo()` 此刻是否会生效（只读或加载期间为 false）。                                                                                                                  |
| `setLiveEnabled(isEnabled)`      | `void`                    | 为打开的工作簿打开或关闭实时更改，与“自动保存”开关相同。对没有 `live` 的存储不起作用。                                                                                           |
| `startCollaboration(options)`    | `Promise<void>`           | 加入房间；如果已在共享或没有打开的工作簿，则 reject。                                                                                                                            |
| `stopCollaboration()`            | `void`                    | 离开房间并清除 `collaboration`；工作簿保持原样。                                                                                                                                 |
| `reconnectCollaboration()`       | `void`                    | 重新启动连接，并保留离线时所做的更改。                                                                                                                                           |
| `share()`                        | `void`                    | 打开“共享”对话框。                                                                                                                                                               |
| `focusGrid()`                    | `void`                    | 将键盘焦点移到网格，使输入编辑当前单元格。                                                                                                                                       |
| `openCloudFile(file)`            | `Promise<void>`           | 打开宿主从 `CloudFileProvider` 获得的文件，类似“文件 > 打开 > OneDrive”：当 `file.canEdit` 为 false 时以只读方式打开，“保存”和“另存为”路由到 `file.storage`。加载失败时 reject。 |
| `commitEdit()`                   | `boolean`                 | 在宿主导航或持久化之前提交正在进行的单元格编辑。`false` 表示校验阻止了提交。                                                                                                     |
| `getToolbarProps()`              | `SpreadsheetToolbarProps` | 无界面的工具栏状态以及供自定义控件使用的 `enabled` 标志（[构建模块](/zh/building-blocks)）。                                                                                     |
| `subscribeEditorState(listener)` | `() => void`              | 每次编辑器状态变化时调用 `listener`；返回取消订阅函数。                                                                                                                          |

## 事件

所有事件都是会冒泡并穿越 shadow 边界（`composed`）的 `CustomEvent`。

| 事件                   | `detail`                                                                                                         | 说明                                                                                                              |
| ---------------------- | ---------------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------- |
| `workbook-change`      | `{ workbook }`                                                                                                   | 编辑、加载或新建工作簿之后。                                                                                      |
| `workbook-load`        | `{ workbook, fileName, sheetCount }`                                                                             | 文件无错误地打开完成（`load()`、`openCloudFile()`、“文件 > 打开”）。不适用于 `newWorkbook()` 或 `workbook` 模型。 |
| `workbook-error`       | `{ error, message }`                                                                                             | 加载或保存失败。                                                                                                  |
| `workbook-warning`     | `{ warnings }`                                                                                                   | 加载器读取到但无法建模的内容。                                                                                    |
| `readonly-change`      | `{ readOnly, locked, hostReadOnly }`                                                                             | 实际生效的只读状态。`locked` 由协作的 `viewer` 角色设置；`hostReadOnly` 是宿主自身的开关。                        |
| `mode-change`          | `{ mode, locked }`                                                                                               | 实际生效的模式在 `edit` 与 `view` 之间切换；当实际值变化时与 `readonly-change` 一同触发。                         |
| `zoom-change`          | `{ zoom, sheet }`                                                                                                | 当前显示工作表的缩放比例发生变化（“视图 > 缩放”、状态栏滑块、`zoom`、切换工作表或加载）。                         |
| `ribbon-action`        | `{ id }`                                                                                                         | 执行了一个功能区命令。                                                                                            |
| `ribbon-customize`     | `{ hiddenActions }`                                                                                              | 用户更改了显示哪些功能区命令（“文件 > 选项 > 自定义功能区”）。                                                    |
| `file-command`         | `{ command: 'new' \| 'open' \| 'save' \| 'saveAs' \| 'export' \| 'exportCsv' \| 'print' \| 'share' \| 'close' }` | **可取消**：调用 `preventDefault()` 以自行处理。                                                                  |
| `selection-change`     | `{ sheet, ref, active }`                                                                                         | `ref` 为所选区域，`active` 为活动单元格。                                                                         |
| `sheet-change`         | `{ index, name }`                                                                                                |                                                                                                                   |
| `dirty-change`         | `{ dirty }`                                                                                                      |                                                                                                                   |
| `office-ribbon-add-in` | `{ tab, command }`                                                                                               | 选择了宿主选项卡（`ribbonAddIns`）的一个命令。                                                                    |
| `collaboration-change` | `{ active, roomId, status, synced, people }`                                                                     | 共享开始或停止、连接变化，或有人加入或离开。                                                                      |
| `live-status`          | `{ state, connection, received }`                                                                                | 实时更改（自动保存）的状态发生变化，例如已保存、正在保存、等待被锁定的文件或存在冲突。                            |
| `validation-error`     | `{ message, title?, ref, style? }`                                                                               | 单元格编辑未通过校验，保持打开状态，直到更正或取消。                                                              |

框架绑定会转发除 `validation-error` 之外的每个事件（`mountEditorSurface` 会将其报告为 `onValidationError`），包括 `workbook-load`（`onLoad`）、`mode-change`（`onModeChange`）和 `zoom-change`（`onZoomChange`），以及 `file-command`、`workbook-warning`、`ribbon-action` 和 `sheet-change`（例如 `onFileCommand`、`fileCommand` 和 `onfilecommand`）；参见[框架绑定](/zh/bindings#callbacks-and-events)。

```ts
editor.addEventListener('file-command', (event) => {
	if (event.detail.command === 'save') {
		event.preventDefault();
		void editor
			.save()
			.then(uploadToMyStorage)
			.then(() => editor.markClean());
	}
});
```

## 宿主自有存储 {#host-owned-storage}

`storage`（元素的属性，也是每个绑定的 prop）接受来自 `ooxml-core/embedding` 的 `DocumentStorage`。设置后：

- “文件 > 保存”“另存为”和 Ctrl+S 会把保存的工作簿交给 `storage.save(bytes, meta)`，而不是下载它。`meta` 为 `{ fileName, mimeType, reason }`，其中 `reason` 为 `'save'` 或 `'saveAs'`；与下载一样，`.xls` 和 `.csv` 源文件会保存为 `.xlsx`。Promise 解决后，工作簿被标记为未修改；如果以 `{ fileName }` 解决，标题栏会采用该名称。拒绝会以 `workbook-error` 报告，工作簿保持已修改状态。
- 当存储提供 `open` 时，“文件 > 打开”会调用 `storage.open()`，并打开其解决得到的 `{ bytes, fileName }`（`undefined` 表示用户已取消）。没有 `open` 时使用文件选择器。
- 同一时间只运行一次保存：保存进行中时再次保存会被忽略，而不是排队。在宿主保存运行期间所做的编辑会使工作簿保持已修改状态，因为已保存的字节不包含该编辑。
- `file-command` 仍会先触发；调用 `preventDefault()` 的宿主自行处理该命令，此时不会调用 `storage`。

“导出”“另存为 CSV”和“打印”仍在浏览器中下载或打印。可在 **文件 > 选项 > 保存** 中为已命名的工作簿启用自动恢复。
提供 `readRecovery`、`writeRecovery` 和 `clearRecovery`，将恢复副本保存在宿主应用的存储中。
Excel 会跳过受密码保护的工作簿。

```ts
editor.storage = {
	save: (bytes, { fileName }) => myDrive.put(fileName, bytes),
	open: () => myDrive.pick(), // resolves { bytes, fileName } or undefined
};
```

## “文件 > 打开”中的云位置 {#cloud-places-in-file-open}

`fileProviders`（元素的属性，也是每个绑定的 prop）接受一个 `CloudFileProvider`（`ooxml-core/embedding`）数组，例如来自 `ooxml-core/embedding/onedrive` 的 `createOneDriveFileProvider`。为空或省略时，“文件 > 打开”保持不变。有提供程序时，“文件 > 打开”会列出“此设备”（浏览）以及每个提供程序对应的一个位置，该位置显示共享的 `<office-ui-cloud-files>` 浏览器，仅限 `.xlsx`。其文本跟随编辑器的 `locale`。

- 打开文件时会像“打开”一样询问是否放弃未保存的更改，然后通过常规加载路径加载字节，采用该文件的名称并关闭“文件”视图。
- 之后工作簿通过该文件自己的 `storage` 保存，而不是宿主的 `storage`：保存和 Ctrl+S 写入同一项，“另存为”写入副本，只有在提供程序解决后工作簿才被标记为未修改。被拒绝的保存会以 `workbook-error` 报告，工作簿保持已修改状态。打开、新建或加载另一个工作簿会让保存重新使用宿主的 `storage`。
- 提供程序报告为 `canEdit: false` 的文件以只读方式打开（`readOnly` 为 true，并触发 `readonly-change` 事件）。宿主的 `readOnly` 与文件两者中更严格的一方生效，宿主自身的值不会被更改。

```ts
import { createOneDriveFileProvider } from 'ooxml-core/embedding/onedrive';
import { mergeWorkbookSnapshots } from 'ooxml-core/xlsx/collab';

editor.fileProviders = [
	createOneDriveFileProvider({
		getAccessToken,
		signIn,
		mergers: {
			xlsx: ({ base, local, remote, choices }) =>
				mergeWorkbookSnapshots(base.bytes, local, remote.bytes, { choices }),
		},
	}),
];
```

## 宿主自有的菜单与工作流 {#host-menus-and-workflows}

由宿主掌控的表面（[构建模块](/zh/building-blocks)，或设置了 `surfaceOnly` 和 `surfaceActions` 的 `<xlsx-editor>`）没有自己的右键菜单，也没有设置单元格格式、查找和替换或插入函数对话框。宿主通过下面的回调，或通过 `toolbarProps` 上的操作来绘制它们。行为说明见 [上下文菜单和工作流操作](/zh/building-blocks#context-menus-and-workflow-operations)；本节列出类型和拒绝执行的条件。

回调可以在 `surfaceActions` 上设置，也可以作为选项传给 `useViewerBuildingBlocks`、`createViewerBuildingBlocks` 和 `mountEditorSurface`。

### 上下文菜单回调 {#context-menu-callbacks}

```ts
onContextMenu?: (request: ContextMenuRequest) => boolean | void;
onContextMenuItems?: (request: ContextMenuRequest) => ContextMenuCustomization | void;
```

在单元格、行标题、列标题或工作表标签上右键单击，或按 Shift+F10 时，会运行 `onContextMenu`。返回 `true` 可抑制原生菜单并绘制自己的菜单；返回其他值则显示原生菜单。只有当 `onContextMenu` 没有返回 `true` 时，才会运行 `onContextMenuItems`。它用于过滤和扩展原生菜单，原生菜单仍由表面绘制。

```ts
type ContextMenuKind = 'cell' | 'row' | 'column' | 'tab';

interface SurfaceActionContext {
	sheet: number;
	sheetName: string;
	selection: string; // A1 文本
	activeCell: string; // A1 文本
}

interface ContextMenuItem {
	id: string;
	label: string; // 本地化
	command?: string;
	enabled: boolean;
	checked?: boolean;
	shortcut?: string;
	separatorBefore?: boolean;
}

interface ContextMenuModel extends SurfaceActionContext {
	menu: ContextMenuKind;
	menuSheet: number; // 'tab' 时为被点击的标签，否则为活动工作表
	readOnly: boolean;
	items: ContextMenuItem[];
	execute(id: string): Promise<boolean>;
}

interface ContextMenuRequest extends ContextMenuModel {
	x: number; // 右键单击的客户端坐标
	y: number;
}

interface HostContextMenuItem {
	id: string; // 在同一菜单的宿主项中须唯一；空或重复的 id 会被忽略
	label: string;
	enabled?: boolean | (() => boolean); // 函数会在项目运行时重新求值
	requiresEdit?: boolean; // 只读工作簿中禁用，运行时也会被拒绝
	checked?: boolean;
	separatorBefore?: boolean;
	position?: 'top' | 'bottom'; // 默认 'top'
	onSelect(request: ContextMenuRequest): void | Promise<void>;
}

interface ContextMenuCustomization {
	hide?: readonly string[]; // request.items 中的原生项 id
	add?: readonly HostContextMenuItem[];
}
```

`request.execute(id)` 在项目已运行时解析为 `true`。以下情况解析为 `false`：正在进行的单元格编辑未通过验证（编辑保持打开）；`id` 不在 `items` 中；或该项此时无法运行（只读、工作表保护，或表面中不可用的命令）。工作表标签菜单会先激活其工作表。来自 `onContextMenuItems` 的宿主项在菜单关闭后运行 `onSelect(request)`，除非到那时已被禁用。

### toolbarProps.contextMenu {#toolbarprops-contextmenu}

```ts
contextMenu(menu: ContextMenuKind, sheet?: number): ContextMenuModel;
```

在不发生右键单击的情况下返回同一模型，适用于绘制自己工作表标签或工具栏的宿主。`sheet` 默认为活动工作表，也是 `'tab'` 菜单所对应的标签。表面中不可用的命令会以 `enabled: false` 列出。当安装了 `onOpenFormatCells` 且工作簿可编辑时，“设置单元格格式”为可用。运行内置工作表标签操作（例如重命名）的条目会以禁用状态列出。

### 工作流回调 {#workflow-callbacks}

```ts
onOpenFormatCells?: (request: FormatCellsRequest) => void;
onOpenFindReplace?: (request: FindReplaceRequest) => void;
onOpenInsertFunction?: (request: InsertFunctionRequest) => void;

interface FormatCellsRequest extends SurfaceActionContext, FormatCellsOperations {}
interface FindReplaceRequest extends SurfaceActionContext, FindOperations {}
interface InsertFunctionRequest extends SurfaceActionContext, InsertFunctionOperations {}
```

每个请求包含上述上下文，以及该工作流的操作（见下文）。只有工作流可用时才会运行回调：设置单元格格式和插入函数需要编辑权限，查找和替换则不需要。运行前会先提交正在进行的单元格编辑。`toolbarProps` 上的 `onOpen*` 函数返回 `Promise<boolean>`，当回调缺失、缺少编辑权限或正在进行的编辑未通过验证时为 `false`。

### toolbarProps.workflows {#toolbarprops-workflows}

`toolbarProps.workflows` 提供相同的操作但不需要回调，因此一直打开的面板无需 `onOpen*` 回调。每个操作在运行时都会重新读取只读状态、工作表保护和正在进行的单元格编辑。

#### 设置单元格格式 {#format-cells-operations}

```ts
interface FormatCellsOperations {
	getState(): FormatCellsState;
	canApply(): boolean;
	apply(patch: StylePatch): boolean;
}

interface FormatAspect<T> {
	value: T; // 所有被检查单元格一致的属性
	mixed: string[]; // 存在差异的属性名
}

interface FormatCellsState {
	font: FormatAspect<Font>;
	alignment: FormatAspect<Alignment>;
	border: FormatAspect<Border>;
	protection: FormatAspect<Protection>;
	numFmt: string | null; // 选区混合了多种格式时为 null
	fill: Fill | null; // 选区混合了多种填充时为 null
	complete: boolean; // 选区超过 4096 个单元格时为 false
}
```

- `getState()` 返回选区的格式。当 `complete` 为 `false` 时，混合属性列表是不完整的。
- `canApply()` 在工作簿可编辑且工作表保护允许设置格式时为 true。
- `apply(patch)` 将一个 `StylePatch` 作为单个撤销步骤应用到选区。当 `canApply()` 为 `false` 或正在进行的单元格编辑未通过验证时返回 `false`，且不做任何更改。

#### 查找和替换 {#find-and-replace-operations}

```ts
interface FindQuery {
	text: string;
	sheet?: number;
	range?: CellRange; // 仅与 sheet 一起使用
	matchCase?: boolean;
	wholeCell?: boolean;
	lookIn?: 'formulas' | 'values' | 'comments';
	wildcards?: boolean; // 默认 true
	order?: 'rows' | 'columns';
}

interface FindMatch {
	sheet: number;
	row: number;
	col: number;
	text: string;
}

interface FindOperations {
	canReplace(): boolean;
	findAll(query: FindQuery): FindMatch[];
	findNext(query: FindQuery, options?: { backwards?: boolean }): FindMatch | undefined;
	select(match: FindMatch): boolean;
	replace(query: FindQuery, replacement: string, options?: ReplaceOptions): boolean;
	replaceAll(query: FindQuery, replacement: string, options?: ReplaceOptions): number;
}
```

- `canReplace()` 在工作簿可编辑时为 true。查找从不需要编辑权限。
- `findAll(query)` 返回所有匹配项，在只读工作簿中也可用。当 `text` 为空，或编辑器未连接或正在加载时，返回 `[]`。
- `findNext(query, { backwards })` 选中活动单元格之后的下一个（或上一个）匹配项，并在必要时回绕。没有匹配项或正在进行的单元格编辑未通过验证时返回 `undefined`。
- `select(match)` 选中 `findAll` 返回的匹配项。编辑器未就绪或工作表不存在时返回 `false`。
- `replace(query, replacement)` 替换活动单元格中的匹配项（如果有），并选中下一个匹配项。只有在确实替换了一个单元格时才返回 `true`。工作簿为只读、正在进行的编辑未通过验证，或活动单元格是受保护工作表中的锁定单元格时，返回 `false`。与 Excel 自身的替换一样，它不应用数据验证。
- `replaceAll(query, replacement)` 返回被更改的单元格数量。工作簿为只读或正在进行的编辑未通过验证时返回 `0`。被工作表保护锁定的单元格会被跳过。不应用数据验证。

两者都接受可选的第三个参数 `{ validate?, onRefused? }`（`ReplaceOptions`）。设置 `validate: true` 或编辑器选项 `validateReplace` 后，单元格数据验证拒绝的值保持不变，并在每次调用时以 `{ sheet, row, col, ref, value, message, title? }` 的形式一次性报告给 `onRefused`；`validate: false` 可让单次调用不受编辑器选项影响。

#### 插入函数 {#insert-function-operations}

```ts
interface FunctionDoc {
	name: string;
	category: string;
	syntax: string; // 例如 SUM(number1, [number2], ...)
	description: string; // 本地化
}

interface InsertFunctionOperations {
	categories(): string[];
	search(options?: { text?: string; category?: 'all' | 'recent' | string }): FunctionDoc[];
	canInsert(): boolean;
	insert(name: string, args?: string): { text: string; caret: number } | undefined;
}
```

- `categories()` 返回去重并排序后的类别名称。
- `search(options)` 先将 `text` 与名称比对，再与说明中的词语比对。`category` 可以是 `'all'`（默认）、`'recent'`（最近使用的函数）或某个类别名称。
- `canInsert()` 在工作簿可编辑时为 true。
- `insert(name, args?)` 在已打开的公式草稿的插入点插入 `NAME(`；若给出 `args`，则插入 `NAME(args)`。若没有打开的草稿，则新建 `=NAME(`。插入位置永远不会在开头的 `=` 之前。它返回插入后草稿的 `text` 和 `caret`，便于输入从那里继续。工作簿为只读、`name` 不是已记录的函数，或打开的草稿是纯文本（不以 `=` 开头）时，返回 `undefined` 且不做任何更改。

### toolbarProps.enabled 标志 {#toolbarprops-enabled}

| 标志                 | 为 true 的条件                                                                         |
| -------------------- | -------------------------------------------------------------------------------------- |
| `contextMenu`        | 已安装 `onContextMenu` 且编辑器已连接。                                                |
| `find`               | 编辑器已连接、已加载并有会话。不需要编辑权限。                                         |
| `replace`            | 工作簿可编辑（`workflows.find.canReplace()`）。                                        |
| `applyFormatCells`   | 现在可以设置格式：工作簿可编辑且工作表保护允许（`workflows.formatCells.canApply()`）。 |
| `insertFunctionCall` | 工作簿可编辑（`workflows.insertFunction.canInsert()`）。                               |
| `formatCells`        | 已安装 `onOpenFormatCells` 且工作簿可编辑。                                            |
| `findReplace`        | 已安装 `onOpenFindReplace`。                                                           |
| `insertFunction`     | 已安装 `onOpenInsertFunction` 且工作簿可编辑。                                         |

每个 `toolbarProps` 快照都会计算这些标志。每个操作在运行时都会重新检查其状态。

### toolbarProps.availability {#toolbarprops-availability}

`availability` 的键与 `enabled` 相同（另外还有 `undo`、`redo` 以及格式设置控件），每项为 `{ available, reason? }`。`available` 始终等于 `enabled` 标志；当它为 false 时，`reason` 是一个代码而非文本，因此宿主应以自己的语言显示自己的消息：

| 代码              | 含义                                                                            |
| ----------------- | ------------------------------------------------------------------------------- |
| `not-ready`       | 未连接、没有打开的工作簿，或文件仍在加载。                                      |
| `read-only`       | 处于查看状态、`viewer` 角色、只读文件，或 `capabilities.edit` 已关闭。          |
| `protected`       | 工作表保护在活动工作表上禁止该操作。                                            |
| `hidden`          | 宿主隐藏了该命令（`hiddenActions` 或 `customization`）。                        |
| `nothing-to-undo` | 没有可撤销的历史记录（重做对应 `nothing-to-redo`）。                            |
| `no-host-action`  | 该工作流需要宿主回调（`onOpenFormatCells`、`onOpenShareDialog` 等），但未传入。 |
| `edit-invalid`    | 仅来自 `runBlockAction`：正在进行的单元格编辑拒绝提交。                         |
| `unavailable`     | 因其他原因在此不可用。                                                          |

每个框架包都导出 `runBlockAction(toolbarProps, id, run)`，它返回 `{ ok: true }` 或带有上述代码之一的 `{ ok: false, code }`。

### 示例 {#host-menus-and-workflows-example}

```tsx
import { useViewerBuildingBlocks } from '@christophervr/xlsx-react-viewer';

const { toolbarProps } = useViewerBuildingBlocks({
	workbook,
	canEdit: true,
	onContextMenu(request) {
		if (request.menu !== 'cell') return; // 标题和标签保留原生菜单
		showMyMenu(request.x, request.y, request.items, (id) => request.execute(id));
		return true; // 抑制原生菜单
	},
	onOpenFindReplace: ({ findAll, select }) => showFindPanel({ findAll, select }),
});

// 之后，从你自己的面板中调用（在画布挂载之前 toolbarProps 为 null）：
toolbarProps?.workflows.formatCells.apply({ font: { bold: true } });
```

## Shadow 部件 {#shadow-parts}

该元素将其各个区域公开为 CSS shadow part，可用 `xlsx-editor::part(grid)` 设置样式，也可用于测试：`ribbon`、`name-box`、`formula-bar`、`grid`、`sheet-tabs`、`status-bar`、`title-bar`、`backstage` 和 `page-layout`（页面布局视图）。
