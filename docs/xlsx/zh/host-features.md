# 协作、默认值与助手

每个框架包都会在编辑器旁边为你的应用提供三类辅助功能：

- **协作钩子**：报告房间中有哪些人，并让你自己的“共享”按钮加入或离开房间。
- **默认值提供者**：为其下方的每个编辑器设置主题、颜色和语言。
- **助手桥接**：将工作簿工具提供给你自带的模型，并让每次编辑都等待人工批准。

这些辅助功能通过编辑器元素工作。该包不附带聊天面板，不包含模型提供方，助手也不会发出任何网络请求。共享只与你提供的服务器通信，与[协作](/zh/collaboration)页面所述一致。

## 协作钩子

每个框架都有一个调用，用于你挂载的编辑器。它返回房间状态以及三个命令：`join(options)`、`leave()` 和 `reconnect()`。

| 框架    | 调用                                                                  |
| ------- | --------------------------------------------------------------------- |
| React   | `useExcelCollaboration(ref)`                                          |
| Vue     | `useExcelCollaboration(editor)`，其中 `editor` 为模板引用             |
| Solid   | `createExcelCollaboration(handle)`，其中 `handle` 为 `editorRef` 的值 |
| Angular | `injectExcelCollaboration(editor)`，其中 `editor` 为 `viewChild` 信号 |
| Svelte  | 来自 `/runtime` 的 `useExcelCollaboration(() => editor?.element)`     |
| 原生 JS | `createExcelCollaboration()`，然后调用 `follow(editor)`               |

状态包含以下字段：

- `active`、`roomId`、`status` 和 `synced`：房间信息，由编辑器报告。当编辑器未共享时，`active` 为 false。
- `people`：房间中的所有人，本窗口排在最前。`peers` 不包括本窗口。
- `owner`：房间的持有者：`prop`（`collaboration` 属性）、`join`（你的调用）、`editor`（用户，通过“共享”对话框）或 `none`。
- `mounted` 和 `joining`：编辑器是否已在页面上，以及是否有一个 `join` 正在等待。
- `error`：上一次加入失败的原因，或共享停止的原因。失败的 `join` 也会被 reject。

命令如下：

- `join(options)` 在一个房间中共享文档。其 promise 在房间打开后 resolve。它可以在编辑器挂载之前调用：它会等待编辑器。
- `leave()` 结束由 `join` 打开的房间，或人员在共享对话框中发起的房间（所有者为 `editor`）。如果没有这样的房间，或房间由 `collaboration` 属性持有，则返回 false。
- `reconnect()` 重新启动连接并保留文档。当编辑器未共享时，返回 false。

规则：

- **`collaboration` 属性优先。** 当该属性持有一个房间时，`join` 会被拒绝，且属性保持不变。在 `join` 之后设置的属性会接管该房间。清除属性不会恢复已加入的房间。
- **重新挂载的编辑器会再次加入。** 重新挂载不会结束加入。
- **构建块的句柄同样有效。** 传入句柄（`useViewerBuildingBlocks` 选项中的 `handle: ref`），钩子会跟随其画布，经历挂载、卸载和重新挂载。
- **卸载调用该钩子的组件不会离开房间。** 关闭侧边面板不会停止共享。卸载编辑器才会停止。
- **`join` 接受与 `collaboration` 属性相同的选项**，例如 `roomId`、`serverUrl` 和 `user`。没有 `serverUrl` 时，共享只在同一浏览器的窗口之间有效。

React：

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useExcelCollaboration,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	const sharing = useExcelCollaboration(editor);
	return (
		<>
			<button onClick={() => void sharing.join({ roomId: 'budget-2026' })}>
				{sharing.active ? '已共享' : '共享'}
			</button>
			<SpreadsheetEditor ref={editor} src="/files/budget.xlsx" />
		</>
	);
}
```

Vue：

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useExcelCollaboration, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const sharing = useExcelCollaboration(editor);
</script>

<template>
	<button @click="sharing.join({ roomId: 'budget-2026' })">
		{{ sharing.state.value.active ? '已共享' : '共享' }}
	</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Solid：

```tsx
import { createSignal } from 'solid-js';
import { createExcelCollaboration, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Budget() {
	const [handle, setHandle] = createSignal<EditorHandle>();
	const sharing = createExcelCollaboration(handle);
	return (
		<>
			<button onClick={() => void sharing.join({ roomId: 'budget-2026' })}>
				{sharing.state().active ? '已共享' : '共享'}
			</button>
			<SpreadsheetEditor editorRef={setHandle} src="/files/budget.xlsx" />
		</>
	);
}
```

Angular：

```ts
import { Component, viewChild } from '@angular/core';
import { injectExcelCollaboration, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<button (click)="sharing.join({ roomId: 'budget-2026' })">
			{{ sharing.state().active ? '已共享' : '共享' }}
		</button>
		<spreadsheet-editor src="/files/budget.xlsx" />
	`,
})
export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor);
}
```

Svelte：

```svelte
<script>
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { useExcelCollaboration } from 'xlsx-svelte-viewer/runtime';

	let editor = $state();
	const sharing = useExcelCollaboration(() => editor?.element);
</script>

<button onclick={() => sharing.join({ roomId: 'budget-2026' })}>
	{sharing.state.active ? '已共享' : '共享'}
</button>
<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

原生 JS：

```ts
import { createExcelCollaboration, mountEditor } from 'xlsx-vanilla-viewer';

const sharing = createExcelCollaboration();
const editor = mountEditor(document.querySelector('#editor')!, { src: '/files/budget.xlsx' });
sharing.follow(editor);
sharing.subscribe(() => render(sharing.getSnapshot()));
await sharing.join({ roomId: 'budget-2026' });
// 稍后：sharing.release() 停止跟随但保持房间打开；sharing.leave() 离开房间。
```

## 主题与语言默认值

默认值提供者会为其下方的每个编辑器提供 `theme`、`themeColors` 和 `locale`。当一个设置应该覆盖整个页面时，请使用它。

- **优先级。** 编辑器上的属性优先于提供者，提供者优先于编辑器自身的默认值（`auto` 主题、`en` 语言、无颜色覆盖）。
- **显式的 `themeColors` 会替换提供者的颜色。** 两者不会合并。嵌套的提供者会按颜色逐项合并：内层提供者设置它所命名的颜色，其余颜色则继承。
- **实时更改。** 提供者的更改会以属性更改的形式到达已挂载的编辑器。不会重新挂载，因此已打开的工作簿、选区和撤销历史都会保留。语言更改时，会在需要时加载该语言的字符串。
- **删除的值会重置。** 如果提供者不再提供某个值，编辑器会恢复该设置自身的默认值。
- **没有提供者时**，组件会原样传递其属性。
- **多个产品。** 该提供者并非只针对 Excel。在本版本中只有 Excel 包会读取它，因此其下方的 Word 或 Visio 编辑器暂不受影响。
- **原生 JavaScript 没有提供者。** 请在每次挂载的选项中设置 `theme` 和 `locale`。

各框架的提供者与读取器：

| 框架    | 提供者                                                            | 读取器                              |
| ------- | ----------------------------------------------------------------- | ----------------------------------- |
| React   | `OfficeDefaultsProvider`（属性 `theme`、`themeColors`、`locale`） | `useOfficeDefaults()`               |
| Vue     | `OfficeDefaultsProvider` 组件或 `provideOfficeDefaults(source)`   | `useOfficeDefaults()`，一个计算引用 |
| Solid   | `OfficeDefaultsProvider`（与 React 相同的属性）                   | `useOfficeDefaults()`，一个访问器   |
| Angular | `providers` 中的 `provideOfficeDefaults(source)`                  | `injectOfficeDefaults()`，一个信号  |
| Svelte  | 在组件脚本中调用 `setOfficeDefaults(source)`                      | `getOfficeDefaults()`，一个 getter  |

React：

```tsx
import { OfficeDefaultsProvider, SpreadsheetEditor } from '@christophervr/xlsx-react-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>;
```

Vue：

```vue
<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>
```

Solid：

```tsx
import { OfficeDefaultsProvider, SpreadsheetEditor } from 'xlsx-solid-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>;
```

Angular，放在应用的 providers 中。该来源是一个函数，因此其中读取的信号保持实时：

```ts
import { bootstrapApplication } from '@angular/platform-browser';
import { provideOfficeDefaults } from 'xlsx-angular-viewer';

bootstrapApplication(AppComponent, {
	providers: [provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' }))],
});
```

Svelte，放在布局组件中。getter 使这些值保持实时：

```svelte
<script>
	import { setOfficeDefaults } from 'xlsx-svelte-viewer';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

## 替换打开的工作簿 {#replacing-the-open-workbook}

`replaceContent(bytes)` 在 `<xlsx-editor>` 上将你传入的字节（`Uint8Array` 或 `ArrayBuffer`）作为一次编辑放入当前打开的工作簿。编辑应用后该调用完成。编辑被拒绝时，它以 `AbortError` reject，并保持工作簿不变：工作簿为只读、期间已被更改或已关闭，或工作簿在房间中被共享（请先离开房间）。

应用编辑不会打开新文件。文件名、存储位置（包括从云提供方打开的文件）、只读标记和恢复数据都会保留，因此保存会写回文件的来源位置。工作簿会被标记为已更改，更改事件会触发，但不会触发加载事件。活动工作表、选区和滚动位置保持不变；撤销历史将重新开始。

助手桥接对已批准的编辑使用此调用。宿主注册时未提供 `replaceContent` 的编辑器，会得到与文档加载相同的编辑结果，因此其选区和撤销历史会丢失。

## 助手桥接

助手让你运行的模型处理打开的工作簿。模型由你自己提供。桥接做三件事：

- `describe()` 以函数调用规范的形式返回工具，供你的模型使用。
- `call(name, { target, params })` 运行一次工具调用。`target` 是编辑器的 id，默认为 `xlsx`。
- 每次编辑都会在 `pending` 中等待，直到有人调用 `approve(id)` 或 `reject(id)`。读取类工具会立即运行。

待处理的编辑包含一个 `id`、`tool` 及其 `params`、工具的 `result` 报告，以及用于比较差异的文件的 `before` 和 `after` 字节。

模式通过 `mode` 选项设置：

- `review`（默认）：每次编辑都会在 `pending` 中等待。
- `auto`：编辑立即应用。
- `read-only`：拒绝编辑。读取仍然可用。

`policy` 只能收回权限。使用 `ooxml-core/ai` 中的 `normalizeAiPolicy` 构建它；不需要策略时传入 `null` 或省略。`enabled: false` 的策略会拒绝编辑。`tools` 选项提供一个较短的工具列表，它在第一次描述或调用工具时读取一次。

**选项。** 选项可以是一个你原地修改的响应式对象（Svelte `$state`、Solid store 或 Vue `reactive` 对象）：更改会立即生效。在纯 JavaScript 中，修改后的对象只有在你再次传给 `update()` 或 `configure()` 时才生效。

同一个编辑器的编辑会逐个运行。当一个编辑正在等待人工处理时，对该编辑器的下一次 `call` 也会等待，因此不要在聊天界面中阻塞地等待编辑类的 `call`。

将 `mode` 改为 `read-only` 会拒绝所有待处理的编辑。卸载编辑器或调用组件，或者替换编辑器，同样会拒绝待处理的编辑。此时调用会以 `changed: false` resolve。

React：

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useExcelAssistant,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

const assistantOptions = { mode: 'review' } as const;

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	const assistant = useExcelAssistant(editor, assistantOptions);
	return (
		<>
			{assistant.pending.map((edit) => (
				<button key={edit.id} onClick={() => assistant.approve(edit.id)}>
					应用 {edit.tool}
				</button>
			))}
			<SpreadsheetEditor ref={editor} src="/files/budget.xlsx" />
		</>
	);
}
// 你的模型：const tools = await assistant.describe(); 然后，对于它发出的每个工具调用：
// await assistant.call('xlsx_set_cells', { target: 'xlsx', params: { sheetIndex: 0, cells: [{ address: 'B2', input: '=SUM(A1:A9)' }] } });
```

Vue：

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useExcelAssistant, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const assistant = useExcelAssistant(editor, { mode: 'review' });
</script>

<template>
	<button
		v-for="edit in assistant.state.value.pending"
		:key="edit.id"
		@click="assistant.approve(edit.id)"
	>
		应用 {{ edit.tool }}
	</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Solid：

```tsx
import { createSignal, For } from 'solid-js';
import { createExcelAssistant, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Budget() {
	const [handle, setHandle] = createSignal<EditorHandle>();
	const assistant = createExcelAssistant(handle, () => ({ mode: 'review' }));
	return (
		<>
			<For each={assistant.state().pending}>
				{(edit) => <button onClick={() => assistant.approve(edit.id)}>应用 {edit.tool}</button>}
			</For>
			<SpreadsheetEditor editorRef={setHandle} src="/files/budget.xlsx" />
		</>
	);
}
```

Angular：

```ts
import { Component, viewChild } from '@angular/core';
import { injectExcelAssistant, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		@for (edit of assistant.state().pending; track edit.id) {
			<button (click)="assistant.approve(edit.id)">应用 {{ edit.tool }}</button>
		}
		<spreadsheet-editor src="/files/budget.xlsx" />
	`,
})
export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly assistant = injectExcelAssistant(this.editor, () => ({ mode: 'review' }));
}
```

Svelte：

```svelte
<script>
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { useExcelAssistant } from 'xlsx-svelte-viewer/runtime';

	let editor = $state();
	const assistant = useExcelAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

{#each assistant.state.pending as edit (edit.id)}
	<button onclick={() => assistant.approve(edit.id)}>应用 {edit.tool}</button>
{/each}
<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

原生 JS：

```ts
import { createExcelAssistant, mountEditor } from 'xlsx-vanilla-viewer';

const assistant = createExcelAssistant({ mode: 'review' });
const editor = mountEditor(document.querySelector('#editor')!, { src: '/files/budget.xlsx' });
assistant.follow(editor);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
```

### 一个聊天管理多个编辑器

使用 `createAssistantBridge` 创建一个共享的桥接，并将其作为 `bridge` 传给每个编辑器的助手。每个编辑器都应有自己的 `id`，因为同一格式的两个编辑器需要不同的 id。共享桥接时，应用的是桥接自身的 `mode`、`policy` 和 `tools`，而不是每个编辑器上的设置。

React：

```tsx
import {
	createAssistantBridge,
	useAssistantBridge,
	useExcelAssistant,
} from '@christophervr/xlsx-react-viewer';

const bridge = createAssistantBridge({ mode: 'review' });
// 在组件中：
useExcelAssistant(budgetRef, { bridge, id: 'budget' });
useExcelAssistant(forecastRef, { bridge, id: 'forecast' });
const chat = useAssistantBridge(bridge); // chat.pending 列出两个编辑器的编辑
```

### 限制

- **已批准的编辑会原地更改当前打开的工作簿**（参见[替换打开的工作簿](#replacing-the-open-workbook)）。撤销历史将重新开始，因此请在人员批准之前告知他们。
- **共享的文档会拒绝编辑。** 当编辑器在房间中共享时，助手编辑会被拒绝，因为该编辑会替换房间的文档。调用会被 reject，并附带一条提示先离开房间的消息。若工作簿为只读、期间已被更改或已关闭，编辑同样会被拒绝。读取仍然可用。
- **该包没有聊天面板，也没有模型。** 你需要自行构建聊天、选择模型并发送其请求。该桥接不会发出任何网络请求。
