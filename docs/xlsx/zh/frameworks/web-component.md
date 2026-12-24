# Web 组件

`<xlsx-editor>` 本身就是编辑器：每个框架绑定都包装了这一个元素。可以在纯 HTML 中直接使用它，也可以在任何能渲染自定义元素的框架中使用。

## 安装与注册 {#install-and-register}

```sh
npm install xlsx-vanilla-viewer
```

```ts
import { defineXlsxEditor } from 'xlsx-vanilla-viewer';

defineXlsxEditor(); // registers <xlsx-editor> once; a no-op without a DOM
```

该元素也随 `ooxml-ui/xlsx` 一同发布，而 `xlsx-vanilla-viewer` 会重新导出它。

## 使用元素 {#use-the-element}

```html
<xlsx-editor id="sheet" locale="de" theme="auto" style="display:block;height:600px"></xlsx-editor>
```

```ts
const sheet = document.querySelector('xlsx-editor')!;
sheet.addEventListener('workbook-load', (event) => console.log(event.detail.sheetCount));
sheet.addEventListener('zoom-change', (event) => (label.textContent = `${event.detail.zoom}%`));
sheet.addEventListener('mode-change', (event) => console.log(event.detail.mode));
await sheet.load(bytes, 'Budget.xlsx');
sheet.zoom = 125;
sheet.mode = 'view';
```

## 特性与属性 {#attributes-and-properties}

特性：`locale`、`read-only`、`file-name`、`author-name`、`theme`、`show-toolbar`、`show-formula-bar`。绑定中的每个选项都是同名的属性（`workbook`、`hiddenActions`、`themeColors`、`collaboration`、`storage`、`fileProviders`、`imageProvider`、`googleFonts`、`fonts`、`limits`、`customization` 等），另外还有 `zoom`、`mode`、`activeSheet`、`dirty`、`loading` 和 `collaborationState`。[元素 API](/zh/api#attributes-and-properties) 列出了全部内容。

## 事件 {#events}

所有事件都是会冒泡且可组合（composed）的 `CustomEvent`。

| 事件                   | `detail`                                        | 触发时机                                                                               |
| ---------------------- | ----------------------------------------------- | -------------------------------------------------------------------------------------- |
| `workbook-load`        | `{ workbook, fileName, sheetCount }`            | 文件打开完成（不包括 `newWorkbook()` 或模型）。                                        |
| `workbook-change`      | `Workbook`                                      | 编辑、加载或新建工作簿之后。                                                           |
| `workbook-error`       | `Error`                                         | 加载、获取、保存或命令失败。                                                           |
| `workbook-warning`     | `string[]`                                      | 加载器读取到但无法建模的内容。                                                         |
| `dirty-change`         | `boolean`                                       | 未保存更改状态发生切换。                                                               |
| `readonly-change`      | `boolean`，`{ readOnly, locked, hostReadOnly }` | 镜像 `hostReadOnly`，而不是 `readOnly`。                                               |
| `mode-change`          | `'edit' \| 'view'`，`{ mode, locked }`          | 实际生效的模式发生切换。                                                               |
| `zoom-change`          | 百分比，`{ zoom, sheet }`                       | 当前显示工作表的缩放比例发生变化。                                                     |
| `selection-change`     | `{ sheet, ref, active }`                        | 选区和活动单元格的 A1 文本。                                                           |
| `sheet-change`         | `{ index, name }`                               | 活动工作表发生变化。                                                                   |
| `file-command`         | `CustomEvent<FileCommandDetail>`                | 可取消：调用 `preventDefault()` 即可接管该命令。                                       |
| `ribbon-action`        | `{ id }`                                        | 某个命令已执行。                                                                       |
| `ribbon-customize`     | `string[]`                                      | “自定义功能区”更改了隐藏的命令。                                                       |
| `office-ribbon-add-in` | `{ tab, command }`                              | 选择了宿主选项卡的一个命令。                                                           |
| `collaboration-change` | `XlsxCollaborationState`                        | 共享、连接或人员发生变化。                                                             |
| `live-status`          | `LiveStatus`                                    | 实时更改（自动保存）的状态发生变化，例如已保存、正在保存、等待被锁定的文件或存在冲突。 |
| `validation-error`     | `{ message, title?, ref, style? }`              | 正在进行的单元格编辑未通过验证。                                                       |

## 方法 {#methods}

`load`、`newWorkbook`、`save`、`saveBytes`、`download`、`markClean`、`openCloudFile`、`select`、`getSelection`、`setActiveSheet`、`share`、`undo`、`redo`、`canUndo`、`canRedo`、`focusGrid`、`commitEdit`、`calculateNow`、`startCollaboration`、`stopCollaboration`、`reconnectCollaboration`、`getToolbarProps` 和 `subscribeEditorState`。绑定中的 `getZoom()` / `setZoom()` 与 `getMode()` / `setMode()` 在此即为 `zoom` 和 `mode` 属性，`getActiveSheet()` 则为 `activeSheet`。参见[元素 API](/zh/api#methods)。

## 响应式状态 {#reactive-state}

可以监听事件，也可以调用 `subscribeEditorState(listener)`：它会在每次状态变化（选区、格式、历史、加载）时触发，并返回取消订阅函数；在其中读取属性（`dirty`、`readOnly`、`mode`、`zoom`、`activeSheet`、`loading`、`fileName`）、`getSelection()`、`canUndo()`、`canRedo()` 和 `getToolbarProps()`。框架包正是将这些内容读取为同一份快照（即 `xlsx-vanilla-viewer` 中的 `createSpreadsheetEditorState`）。

## 构建模块 {#building-blocks}

在连接之前设置 `surfaceOnly = true`，即可仅挂载网格；通过 `surfaceActions` 提供对话框，并基于 `getToolbarProps()` 构建控件（其 `enabled` 与 `availability` 说明当前可以执行哪些操作）。参见[构建模块](/zh/building-blocks)。

## 清理 {#cleanup}

将元素从页面中移除会关闭其弹出层和“文件”页面，暂存宿主字体，并离开已共享的房间；若在同一任务中将其移到另一个父元素下，则房间会保持不变。你自己添加的事件监听器仍需照常移除。

## 协作 {#collaboration}

设置 `collaboration`（或调用 `startCollaboration(options)`）；`collaboration-change` 报告状态，`viewer` 角色会触发 `mode-change` 且 `locked: true`。参见[协作](/zh/collaboration)。

## 钩子、默认值与助手 {#hooks-defaults-and-the-assistant}

`<xlsx-editor>` 元素本身没有辅助函数。它的 `collaboration` 属性、`startCollaboration`、`stopCollaboration` 和 `reconnectCollaboration` 方法，以及 `share()` 方法负责共享。若宿主需要自己的“共享”按钮或助手，请使用 `xlsx-vanilla-viewer` 中的原生控制器 `createExcelCollaboration()` 和 `createExcelAssistant()`，并通过 `follow(element)` 将其指向该元素。框架包有各自的钩子，参见[协作、默认值与助手](/zh/host-features)。

## 主题 {#theming}

`theme` 特性和 `themeColors` 属性，以及继承的 `data-office-theme` 和 `--office-*` 令牌。参见[主题](/zh/theming)。
