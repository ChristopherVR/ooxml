# 协作、默认值与助手

Word 编辑器在每个框架包中旁边都有三项可选功能：用于你自己的“共享”按钮和成员列表的协作钩子，用于整个页面的主题与语言 provider，以及为你自带的模型提供文档工具的助手桥接。每项功能都是单独导入的，因此不使用它们的应用不会加载这些代码。[框架绑定](/zh/bindings)页面列出了属性和事件；本页介绍这三项功能。

本包既不提供聊天面板，也不提供模型提供方。助手桥接自身不发出任何网络请求。协作会连接到你指定的房间服务器，详见[协作](/zh/collaboration)。

## 协作钩子

这些钩子用于显示编辑器所在的房间。它们不会替代 `collaboration` 属性，而是代你设置该属性，或读取它。

状态包含以下字段：

| 字段      | 含义                                                                                                       |
| --------- | ---------------------------------------------------------------------------------------------------------- |
| `active`  | 文档已在房间中共享。                                                                                       |
| `roomId`  | 房间名称（如果有）。                                                                                       |
| `status`  | 未共享时为 `off`；否则为连接状态。                                                                         |
| `synced`  | 与房间的首次数据交换已完成。                                                                               |
| `role`    | 此窗口的角色（如果会话有角色）。`viewer` 表示只读。                                                        |
| `owner`   | 房间由谁持有：`none`、`prop`（`collaboration` 属性）、`join`（你调用的 `join`）或 `editor`（共享对话框）。 |
| `peers`   | 房间中除此窗口之外的所有成员。                                                                             |
| `mounted` | 编辑器已在页面上。                                                                                         |
| `joining` | 已调用 `join`，但房间尚未打开。                                                                            |
| `error`   | 上一次加入失败的原因，或共享停止的原因。由 `join` 和 `leave` 清除。                                        |

命令包括 `join(options)`、`leave()` 和 `reconnect()`。`join` 接受与 `collaboration` 属性相同的选项（`roomId`、`serverUrl`、`authToken`、`provider`、`webrtc` 或 `session`）。房间打开后它才会完成，同时也会将任何失败写入 `error`，因此可以忽略该 Promise。当没有该钩子打开的房间，或房间由 `collaboration` 属性持有时，`leave()` 会结束该钩子打开的房间，或人员在共享对话框中发起的房间（所有者为 `editor`）。当没有这样的房间，或房间由 `collaboration` 属性持有时，它返回 `false` 且不做任何改动。`reconnect()` 会重新启动连接并保留文档；当文档未被共享时它返回 `false`。

**`collaboration` 属性优先。** 当属性或共享对话框持有房间时，`join` 会被拒绝。在 `join` 之后设置的属性会接管该房间。清除属性不会让 `join` 重新生效。

**挂载与卸载。** 可以在编辑器挂载之前调用 `join`，它会等待编辑器。重新挂载的编辑器会再次加入其房间。卸载调用该钩子的组件不会离开房间，因此关闭侧边栏不会停止共享。卸载编辑器则会离开由属性、`join` 或“共享”对话框打开的房间。使用 `startYjsCollaboration` 启动的会话不会被离开。传入构建块的句柄（`useViewerBuildingBlocks` 选项中的 `handle: ref`），协作钩子和助手钩子同样接受它：它们会跟随其画布，经历挂载、卸载和重新挂载。

示例：

React，使用 `docx-react-viewer` 中的 `useWordCollaboration`：

```tsx
const editor = useRef<EditorHandle>(null);
const { status, owner, peers, error, join, leave } = useWordCollaboration(editor);
<WordEditor ref={editor} />;
<button onClick={() => join({ roomId: 'report-1' })}>Share</button>;
```

Vue，使用 `docx-vue-viewer` 中的 `useWordCollaboration`。`state` 是只读 ref：

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { useWordCollaboration, WordEditor, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const { state, join, leave } = useWordCollaboration(editor);
</script>
<template>
	<WordEditor ref="editor" />
	<button @click="join({ roomId: 'report-1' })">Share</button>
	<p>{{ state.status }}</p>
</template>
```

Solid，使用 `docx-solid-viewer` 中的 `createWordCollaboration`。句柄来自 `editorRef`，`state` 是访问器：

```tsx
const [editor, setEditor] = createSignal<EditorHandle>();
const sharing = createWordCollaboration(editor);
<WordEditor editorRef={setEditor} />;
<button onClick={() => sharing.join({ roomId: 'report-1' })}>Share</button>;
<p>{sharing.state().status}</p>;
```

Angular，使用 `docx-angular-viewer` 中的 `injectWordCollaboration`。在注入上下文中调用它，例如在字段初始化器中。`state` 是 signal：

```ts
export class ShareComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly sharing = injectWordCollaboration(this.editor);
	share() {
		void this.sharing.join({ roomId: 'report-1' });
	}
}
```

Svelte，使用 `docx-svelte-viewer/runes` 中的 `useWordCollaboration`。传入元素的 getter。`state` 是 getter：

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { useWordCollaboration } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor>;
	const sharing = useWordCollaboration(() => editor?.element);
</script>

<WordEditor bind:this={editor} />
<button onclick={() => sharing.join({ roomId: 'report-1' })}>Share</button>
<p>{sharing.state.status}</p>
```

原生 JavaScript，使用 `docx-vanilla-viewer` 中的 `createWordCollaboration`。跟随已挂载的编辑器，然后订阅其状态：

```js
const sharing = createWordCollaboration();
sharing.follow(editor); // mountEditor 返回的句柄，或 <docx-editor> 元素
sharing.subscribe(() => render(sharing.getSnapshot()));
await sharing.join({ roomId: 'report-1' });
// 当页面不再需要它时：
sharing.release();
```

## 主题与语言环境默认值

provider 会为其下方的每个组件设置 `theme`、`themeColors` 和 `locale`。没有 provider 时，每个组件使用自己的属性。原生 JavaScript 没有 provider：在每次挂载的选项中传入 `theme` 和 `locale`。

每个框架都有自己的形式：

| 框架    | 提供方式                                                       | 读取方式                 |
| ------- | -------------------------------------------------------------- | ------------------------ |
| React   | `<OfficeDefaultsProvider theme locale themeColors>`            | `useOfficeDefaults()`    |
| Vue     | `provideOfficeDefaults(source)`，或 `<OfficeDefaultsProvider>` | `useOfficeDefaults()`    |
| Solid   | `<OfficeDefaultsProvider theme locale themeColors>`            | `useOfficeDefaults()`    |
| Angular | 在 `providers` 中使用 `provideOfficeDefaults(source)`          | `injectOfficeDefaults()` |
| Svelte  | 组件初始化时调用 `setOfficeDefaults(source)`                   | `getOfficeDefaults()`    |

**优先级。** 组件上的显式属性整体优先：`themeColors` 属性不会与 provider 的值合并。嵌套的 provider 会逐个颜色合并，每一层都会继承它未提供的值。位于任何 provider 之外的组件则保持其属性不变。

**实时变更。** 变更会以属性变化的形式传到已挂载的编辑器，因此无需重新挂载。provider 去掉的值会将编辑器重置为该规则的默认值。Angular 和 Vue 接受函数或 ref，Svelte 接受 getter；每一种都会被跟踪，因此可以读取 signal 或 `$state`。

**多个产品。** 同一个 provider 可服务于每个选择加入的 Office 产品中的组件。Word 和 Excel 使用默认规则；Visio 会映射它自己的颜色名称。单独构建的产品共享同一个 provider，因为每个框架副本都通过 `globalThis` 查找该上下文。

示例：

React：

```tsx
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Vue，使用组件形式：

```vue
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Solid：

```tsx
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Angular，在 `bootstrapApplication` 或路由中：

```ts
providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))];
```

Svelte，在父组件中。在组件初始化时调用：

```svelte
<script lang="ts">
	import { setOfficeDefaults } from 'docx-svelte-viewer';
	let theme = $state<'light' | 'dark'>('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

原生 JavaScript，按每次挂载设置：

```js
mountEditor(container, { theme: 'dark', locale: 'de' });
```

## 替换打开的文档 {#replacing-the-open-document}

`replaceContent(bytes)` 在 `<docx-editor>` 上将你传入的字节（`Uint8Array` 或 `ArrayBuffer`）作为一次编辑放入当前打开的文档。编辑应用后该调用完成。编辑被拒绝时，它以 `AbortError` reject，并保持文档不变：文档为只读、期间已被更改或已关闭，或文档在房间中被共享（请先离开房间）。

应用编辑不会打开新文件。文件名、存储位置（包括从云提供方打开的文件）、只读标记和恢复数据都会保留，因此保存会写回文件的来源位置。文档会被标记为已更改，更改事件会触发，但不会触发加载事件。选区和滚动位置保持不变；撤销历史将重新开始。

助手桥接对已批准的编辑使用此调用。宿主注册时未提供 `replaceContent` 的编辑器，会得到与文档加载相同的编辑结果，因此其选区和撤销历史会丢失。

## 助手桥接

助手桥接面向你自带的助手。它为已挂载的编辑器提供自动化层的文档工具。你把工具描述发送给你的模型，执行模型发出的工具调用，并显示等待人工确认的编辑。

- `describe()` 以函数调用规范的形式返回工具。每个工具都需要 `target`。
- `call(name, { target, params })` 运行一个工具。对于编辑，该调用会在编辑被决定并应用后才完成。`changed` 表示文档是否已更改。
- `pending` 按从旧到新的顺序列出等待人工确认的编辑。`approve(id)` 应用一个编辑；`reject(id)` 丢弃它。当该编辑已不再待定时，两者都返回 `false`。
- `running` 统计尚未完成的调用，包括等待人工确认的调用。`error` 保存上一次调用失败的原因。

`target` 是编辑器的 id。它默认为格式，因此 Word 编辑器为 `docx`。向钩子传入 `id` 可以用其他方式命名它。

**模式。** `mode` 可以是 `review`（默认）、`auto` 或 `read-only`。

- `review` 会将每个编辑保留在 `pending` 中。
- `auto` 立即应用编辑。
- `read-only` 拒绝编辑。

`policy`（来自 `ooxml-core/ai` 的 `normalizeAiPolicy`）只能从模式中收回权限。`tools` 选项提供比默认集合更小的工具列表。该集合涵盖每个 Word、Excel 和 Visio 工具；它会在第一次调用 `describe()` 或 `call()` 时加载。

**选项。** 选项可以是一个你原地修改的响应式对象（Svelte `$state`、Solid store 或 Vue `reactive` 对象）：更改会立即生效。在纯 JavaScript 中，修改后的对象只有在你再次传给 `update()` 或 `configure()` 时才生效。

**限制。**

- 同一编辑器的调用一次只运行一个。当一个编辑等待人工确认时，该编辑器的下一个调用也会等待。
- 已批准的编辑会原地更改当前打开的文档（参见[替换打开的文档](#replacing-the-open-document)）。
- 在实时房间中共享的 Word 编辑器会拒绝助手编辑，因为该编辑会替换房间的文档。请先离开房间。
- 卸载编辑器或调用该钩子的组件会拒绝所有待定项。替换编辑器也会如此。将 `mode` 收紧为 `read-only` 同样会拒绝待定项。

**一个聊天覆盖多个编辑器。** 使用 `createAssistantBridge()` 创建一个桥接，并将其作为 `bridge` 传给每个钩子，每个编辑器使用不同的 `id`。传入桥接后，决定 `mode`、`policy` 和 `tools` 的是该桥接自己的 `configure`，而不是钩子的选项。在 React 或 Vue 中使用 `useAssistantBridge(bridge)`，在 Solid 中使用 `createAssistantBridgeState(bridge)`，读取桥接的状态。

示例：

React，使用 `docx-react-viewer` 中的 `useWordAssistant`：

```tsx
function Assistant() {
	const editor = useRef<EditorHandle>(null);
	// 将 describe() 发送给你的模型；使用 call(name, { target: 'docx', params }) 运行它的调用
	const { pending, approve } = useWordAssistant(editor, { mode: 'review' });
	return (
		<>
			<WordEditor ref={editor} />
			{pending.map((edit) => (
				<button key={edit.id} onClick={() => approve(edit.id)}>
					Accept {edit.tool}
				</button>
			))}
		</>
	);
}
```

Vue，使用 `docx-vue-viewer` 中的 `useWordAssistant`。`state` 是只读 ref：

```ts
const editor = ref<EditorHandle>();
const { state, describe, call, approve, reject } = useWordAssistant(editor, { mode: 'review' });
// state.value.pending 列出等待人工确认的编辑
```

Solid，使用 `docx-solid-viewer` 中的 `createWordAssistant`。`options` 是访问器，`state` 也是访问器：

```ts
const [editor, setEditor] = createSignal<EditorHandle>();
const assistant = createWordAssistant(editor, () => ({ mode: 'review' }));
// assistant.state().pending 列出等待人工确认的编辑
```

Angular，使用 `docx-angular-viewer` 中的 `injectWordAssistant`，在注入上下文中调用。`state` 是 signal：

```ts
export class AssistantComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly assistant = injectWordAssistant(this.editor, () => ({ mode: 'review' }));
	// this.assistant.state().pending 列出等待人工确认的编辑
}
```

Svelte，使用 `docx-svelte-viewer/runes` 中的 `useWordAssistant`。传入元素的 getter，并可选择传入选项的 getter：

```svelte
<script lang="ts">
	import { useWordAssistant } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor>;
	const assistant = useWordAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

{#each assistant.state.pending as edit (edit.id)}
	<button onclick={() => assistant.approve(edit.id)}>Accept {edit.tool}</button>
{/each}
```

原生 JavaScript，使用 `docx-vanilla-viewer` 中的 `createWordAssistant`。跟随已挂载的编辑器，然后读取其快照：

```js
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(editor); // mountEditor 返回的句柄，或 <docx-editor> 元素
assistant.subscribe(() => render(assistant.getSnapshot().pending));
// name 和 params 来自你的模型的工具调用；描述来自 describe()
const result = await assistant.call(name, { target: 'docx', params });
assistant.approve(assistant.getSnapshot().pending[0].id);
// 当页面不再需要它时：
assistant.release();
```

原生辅助函数也是用于普通 `<docx-editor>` 元素的方案，该元素没有框架钩子。
