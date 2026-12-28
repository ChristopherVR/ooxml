# 协作、默认设置与助手 {#collaboration-defaults-and-the-assistant}

每个绑定中都有三项功能与查看器并存：用于在房间中共享图纸的协作钩子、为页面提供主题、颜色和语言的提供者，以及用于你自己的助手的桥接器。每一项都是可选的，不使用它们时查看器的行为完全相同。

这些包不附带聊天面板，也不附带模型提供方。助手自身不发出任何网络请求：你的代码把它的工具交给你的模型，并决定如何处理每个结果。只有在调用 `join` 或设置 `collaboration` 选项时，共享才会建立连接。

示例使用 React、Vue、Solid、Angular、Svelte 和原生 JavaScript 包。每个框架页面都以其自己的风格展示相同的调用：[React](/zh/frameworks/react)、[Vue](/zh/frameworks/vue)、[Solid](/zh/frameworks/solid)、[Angular](/zh/frameworks/angular)、[Svelte](/zh/frameworks/svelte) 和[原生 JavaScript](/zh/frameworks/vanilla)。

## 协作钩子 {#collaboration-hooks}

协作钩子跟随一个查看器，并返回其共享状态以及三个命令：

- `join(options)` 在房间中共享当前打开的图纸。选项即查看器的协作选项（`roomId`、`serverUrl`、`authToken`、`provider`、`webrtc`、`session`、`user`）。房间打开后 Promise 解析。若 `collaboration` 属性已持有某个房间，或房间无法打开，则 Promise 拒绝。失败信息也会出现在 `error` 中，因此你可以忽略该 Promise。
- `leave()` 结束由 `join` 打开的房间，或人员在共享对话框中发起的房间（所有者为 `editor`），并忘记它。当没有这样的房间，或房间由 `collaboration` 属性持有时，它返回 `false` 且不做任何更改。在后一种情况下，请清除该属性以离开。
- `reconnect()` 重新启动连接，并保留文档以及尚未发送的更改。若图纸未共享，则返回 `false`。

状态包含以下字段：`status`（未共享时为 `off`，否则为连接状态）、`owner`（`none`、`prop`、`join` 或 `editor`）、`peers`（除本窗口外的所有人）、`people`（本窗口排在首位）、`role`（`owner`、`collaborator` 或 `viewer`）、`synced`、`roomId`、`active`、`error`、`mounted` 和 `joining`。

每个框架都遵循以下规则：

- `collaboration` 属性优先于 `join`。只要属性持有某个房间，`join` 就会被拒绝，且属性保持不变。在 `join` 之后设置的属性会接管该房间。
- 卸载调用该钩子的组件不会离开房间。查看器再次挂载时，钩子会重新加入同一房间。
- 把查看器的引用（ref）传给钩子，而不是它的当前值。在 React 中，首次渲染时 `ref.current` 为 `null`。

```tsx
// React
const ref = useRef<ViewerHandle>(null);
const sharing = useVisioCollaboration(ref);
void sharing.join({ roomId: 'plan', serverUrl: 'wss://example.com/collab' });
```

```vue
<!-- Vue -->
<script setup lang="ts">
const viewer = ref<ViewerHandle | null>(null);
const { state, join, leave, reconnect } = useVisioCollaboration(viewer);
</script>
```

```tsx
// Solid
const [handle, setHandle] = createSignal<ViewerHandle>();
const sharing = createVisioCollaboration(handle);
sharing.join({ roomId: 'plan' });
```

```ts
// Angular，在字段初始化器中（注入上下文）
readonly viewer = viewChild.required(VisioViewerComponent);
readonly sharing = injectVisioCollaboration(this.viewer);
// this.sharing.state().status，this.sharing.join({ roomId: 'plan' })
```

```svelte
<!-- Svelte，使用 runes 辅助函数 -->
<script lang="ts">
	import type { VisioViewer } from 'visio-svelte-viewer';
	import { useVisioCollaboration } from 'visio-svelte-viewer/runes';
	let viewer: VisioViewer | undefined = $state();
	const sharing = useVisioCollaboration(() => viewer);
</script>
```

```js
// 原生 JavaScript，或 <visio-viewer> 元素
const sharing = createVisioCollaboration();
sharing.follow(viewer); // createVisioViewer 的结果，或该元素
sharing.subscribe(() => render(sharing.getSnapshot()));
sharing.join({ roomId: 'plan' });
```

## 主题与语言提供者 {#theme-and-locale-provider}

一个提供者会为其下方的每个 Office 组件（无论是 Word、Excel 还是 Visio 组件）设置主题、颜色和语言。提供者接受三个值：

- `theme`：`'light'`、`'dark'` 或 `'auto'`，其中 `auto` 跟随页面。
- `themeColors`：按共享名称设置颜色（`background`、`card`、`primary`、`ring` 等）。嵌套的提供者会逐个颜色合并。
- `locale`：BCP 47 语言标签，例如 `de` 或 `zh-CN`。

优先级从高到低如下：

1. 组件自身设置的值（显式属性）始终优先。
2. 最近的提供者给出的值。
3. 当较近的提供者未设置某个值时，较远的提供者给出的值。嵌套的提供者会继承其未设置的内容。
4. 若没有任何值，查看器保留其自身的默认值。对于 Visio，默认值为 `theme` `auto`、无颜色覆盖，`locale` 为空。空的语言会依次跟随“文件”>“选项”、`lang`、页面和浏览器。提供者不会替你设置 `en`，因此德语页面只提供主题时，查看器仍保持德语。

已提供值的变化会立即到达查看器。查看器保留其元素和已打开的图纸，因此不会重新挂载。各框架以各自的方式传递这些值：getter、signal 或 ref。

共享颜色名称与 Visio 颜色的对应关系如下：

| 共享名称            | Visio 颜色   |
| ------------------- | ------------ |
| `background`        | `background` |
| `card`              | `surface`    |
| `secondary`         | `secondary`  |
| `foreground`        | `ink`        |
| `mutedForeground`   | `muted`      |
| `border`            | `border`     |
| `primary`           | `accent`     |
| `primaryForeground` | `accentInk`  |
| `primaryInk`        | `accentText` |
| `accent`            | `accentSoft` |
| `ring`              | `focus`      |
| `destructive`       | `danger`     |

不在此表中的名称会被 Visio 忽略。

```tsx
// React 与 Solid：包裹需要这些值的页面部分
<OfficeDefaultsProvider theme="dark" locale="de">
	<VisioViewer ref={ref} />
</OfficeDefaultsProvider>
```

```vue
<!-- Vue：提供者是组件；provideOfficeDefaults 是组合式函数 -->
<OfficeDefaultsProvider :theme="theme" :locale="locale">
	<VisioViewer ref="viewer" />
</OfficeDefaultsProvider>
```

```ts
// Angular：在应用、路由或组件的 providers 中
bootstrapApplication(AppComponent, {
	providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))],
});
```

```svelte
<!-- Svelte：在布局组件中，使用 getter 以便变化即时到达 -->
<script lang="ts">
	import { setOfficeDefaults } from 'visio-svelte-viewer';
	let { theme, locale, children } = $props();
	setOfficeDefaults(() => ({ theme, locale }));
</script>

{@render children()}
```

```js
// 原生 JavaScript 没有提供者树：在每个查看器上设置 theme、themeColors 和 locale
createVisioViewer(host, { theme: 'dark', locale: 'de' });
```

## 替换打开的图纸 {#replacing-the-open-drawing}

`replaceContent(bytes)` 在 `<visio-viewer>` 上将你传入的字节（`Uint8Array` 或 `ArrayBuffer`）作为一次编辑放入当前打开的图纸。编辑应用后该调用完成。编辑被拒绝时，它以 `AbortError` reject，并保持图纸不变：图纸为只读、期间已被更改或已关闭。共享的图纸不会拒绝它；该编辑会合并到房间中。

应用编辑不会打开新文件。文件名、存储位置（包括从云提供方打开的文件）、只读标记和恢复数据都会保留，因此保存会写回文件的来源位置。图纸会被标记为已更改，更改事件会触发，但不会触发加载事件。页面、缩放和图层可见性保持不变；除非图纸包含宏，否则该编辑是一个撤销步骤，包含宏的图纸则会重新开始撤销历史。

助手桥接对已批准的编辑使用此调用。宿主注册时未提供 `replaceContent` 的编辑器，会得到与文档加载相同的编辑结果。

## 助手桥接 {#assistant-bridge}

助手桥接为你自己的助手提供查看器的文档工具。模型由你提供。桥接器做三件事：

- `describe()` 以函数调用规范的形式返回这些工具。每个工具都需要 `target`。对于 Visio 查看器，除非你设置了其他 `id`，否则 target 为 `visio`。
- `call(name, { target, params })` 运行一次工具调用。读取操作会立即返回结果。编辑操作会在 `pending` 中等待，直到有人做出决定。
- `approve(id)` 应用待处理的编辑，`reject(id)` 则丢弃它。被拒绝的编辑会返回 `changed: false` 和 `result.discarded: true`。

同一查看器的调用会逐个运行。当某个编辑等待决定时，该查看器的下一次调用也会等待。不要让聊天界面阻塞在 `call` 上：应显示待处理的编辑，并由用户做出决定。

三种模式决定编辑如何处理：

- `review`（默认）会将每个编辑保留在 `pending` 中。
- `auto` 立即应用编辑。
- `read-only` 拒绝编辑。

`policy` 选项接受由 `ooxml-core/ai` 中的 `normalizeAiPolicy` 生成的策略。策略只能收回权限。当它关闭编辑或助手时，模式变为 `read-only`。没有策略时，你选择的模式生效。

**选项。** 选项可以是一个你原地修改的响应式对象（Svelte `$state`、Solid store 或 Vue `reactive` 对象）：更改会立即生效。在纯 JavaScript 中，修改后的对象只有在你再次传给 `update()` 或 `configure()` 时才生效。

卸载调用助手钩子的组件会拒绝该查看器待处理的编辑。

若希望一个聊天覆盖多个编辑器，请用 `createAssistantBridge(options?)` 创建一个桥接器，并把它作为 `bridge` 选项传给每个查看器的钩子。同一桥接器上两个相同格式的查看器需要不同的 `id`，否则第二个将无法打开。

```tsx
// React
const assistant = useVisioAssistant(ref, { mode: 'review' });
const tools = await assistant.describe(); // 把这些交给你的模型
// 对于模型做出的每次调用，指明它所选择的工具名称
const result = await assistant.call(toolName, { target: 'visio', params });
// assistant.pending 列出编辑；approve(id) 应用一项，reject(id) 丢弃它
```

```vue
<script setup lang="ts">
const { state, describe, call, approve, reject } = useVisioAssistant(viewer, { mode: 'review' });
// state.value.pending 列出等待决定的编辑
</script>
```

```tsx
// Solid
const assistant = createVisioAssistant(handle, () => ({ mode: 'review' }));
// assistant.state().pending 列出编辑；assistant.approve(id) 应用其中一项
```

```ts
// Angular，在注入上下文中
readonly assistant = injectVisioAssistant(this.viewer, () => ({ mode: 'review' }));
// this.assistant.state().pending 列出编辑
```

```svelte
<!-- Svelte，使用 runes 辅助函数 -->
<script lang="ts">
	import { useVisioAssistant } from 'visio-svelte-viewer/runes';
	const assistant = useVisioAssistant(
		() => viewer,
		() => ({ mode: 'review' }),
	);
</script>

<!-- assistant.state.pending 列出编辑 -->
```

```js
// 原生 JavaScript
const assistant = createVisioAssistant({ mode: 'review' });
assistant.follow(viewer);
const tools = await assistant.describe();
const { pending } = assistant.getSnapshot();
assistant.release(); // 拒绝待处理的编辑
```

### 限制 {#limits}

- 这些包不附带聊天面板，也不附带模型提供方，助手也不会发出网络请求。每个请求都由你的代码发出。
- 已批准的编辑会原地更改当前打开的图纸（参见[替换打开的图纸](#replacing-the-open-drawing)）。
- 在 `review` 模式下，编辑在有人批准之前不会应用。在 `auto` 模式下，编辑会立即应用。
- 工具是 `ooxml-core/automation` 中的 Visio 文档工具。

## 相关内容 {#related}

- [框架绑定](/zh/bindings)：共享约定和每个绑定的属性。
- [协作](/zh/collaboration)：房间、服务器和共享状态。
- [主题](/zh/theming)：查看器所遵循的 `--office-*` 令牌。
