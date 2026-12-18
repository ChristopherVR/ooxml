# Svelte

`openteams-svelte-viewer`（对等依赖：`svelte` 5）以源码形式提供 `Teams.svelte`（默认导出），旁边附带一个已打包的运行时 `openteams-svelte-viewer/runtime`，其中包含状态和构建块的辅助函数以及原始存储。

```bash
npm install openteams-svelte-viewer svelte
```

## 组件 {#the-component}

```svelte
<script>
	import Teams from 'openteams-svelte-viewer';

	const config = {
		mode: 'server',
		syncUrl: 'wss://teams.example.com/sync',
		signalingUrl: 'wss://teams.example.com/signal',
		iceServers: [{ urls: 'stun:stun.example.com:3478' }],
	};
</script>

<div style="height: 100vh">
	<Teams
		workspaceId="acme"
		userName="Ada"
		{config}
		onerror={({ kind, error }) => console.warn(kind, error.message)}
		onopenfile={(detail, event) => console.log(detail.url)}
	/>
</div>
```

属性：`workspaceId`、`userName`、`userId`、`locale`、`config`、`uploadFile`、`openers`、`embeds`（[属性表](/zh/bindings#props)）。`class`（或 `className`）会加在 `<teams-app>` 元素上；其宿主 `<div>` 为 `display: contents`。

回调既可以使用 Svelte 的写法，也可以使用共享的写法：`onready` 或 `onReady`、`onopenfile` 或 `onOpenFile`（`(detail, event)`）、`onconfigchange`、`onclientchange`、`onstatuschange`、`onerror`、`onsignedin`、`onsignedout` 和 `onsessionended`（[详情](/zh/bindings#events)）。

## 句柄 {#the-handle}

挂载后，`bind:handle` 会提供 `TeamsHandle`（卸载后为 `undefined`）：

```svelte
<script lang="ts">
	import Teams from 'openteams-svelte-viewer';
	import type { TeamsHandle } from 'openteams-svelte-viewer/runtime';

	let handle: TeamsHandle | undefined = $state();
</script>

<button onclick={() => handle?.startCall()}>Call</button>
<Teams bind:handle workspaceId="acme" userName="Ada" />
```

`bind:this` 同样可用：组件会导出 `getHandle()`、`getStateStore()`、`getClient()`、`getElement()`、`getState()`、`subscribe()`、`connect()`、`disconnect()`、`selectChannel()`、`send()`、`startCall()`、`leaveCall()`、`previewContent()` 和 `focus()`。

## 跟随界面的状态 {#state-that-follows-the-ui}

`bind:state` 会以一个普通值的形式提供屏幕上工作区的状态，Svelte 的 rune（响应式原语）可以追踪它的变化：它会跟随元素启动的每个客户端，挂载前、没有客户端运行时以及卸载后为 `null`。

```svelte
<script lang="ts">
	import Teams from 'openteams-svelte-viewer';
	import type { TeamsState } from 'openteams-svelte-viewer/runtime';

	let state: TeamsState | null = $state(null);
	const unread = $derived(state?.channels.reduce((n, c) => n + c.unread, 0) ?? 0);
</script>

<p>{unread} unread</p>
<Teams bind:state workspaceId="acme" userName="Ada" />
```

在组件之外，`teamsState(source)` 是一个 Svelte store，可基于句柄（其共享状态存储）、客户端或任何状态源创建。在标记中使用 `$store`，或在 rune 中配合 `fromStore` 使用：

```svelte
<script lang="ts">
	import { fromStore } from 'svelte/store';
	import { teamsState } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const state = $derived(handle ? fromStore(teamsState(handle)) : null);
</script>

{#each state?.current?.channels ?? [] as channel}
	<span>{channel.name} ({channel.unread})</span>
{/each}
```

使用 `bind:this` 时，`getStateStore()` 会返回该组件的同一个存储。

## 你自己的界面：原始存储 {#your-own-ui-the-raw-store}

```svelte
<script>
	import { teamsStore } from 'openteams-svelte-viewer/runtime';

	const teams = teamsStore({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
</script>

{#each $teams?.channels ?? [] as channel}
	<button onclick={() => teams.client()?.select(channel.id)}># {channel.name}</button>
{/each}
```

只要存储有订阅者，客户端就会保持存活；其动作位于 `teams.client()` 上。

## 构建块 {#building-blocks}

```svelte
<script lang="ts">
	import { onDestroy } from 'svelte';
	import { teamsBlock, teamsBuildingBlocks } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const blocks = teamsBuildingBlocks();
	$effect(() => blocks.setSource(handle ?? null));
	onDestroy(() => blocks.destroy());
</script>

<div use:teamsBlock={{ blocks, kind: 'channels' }}></div>
<Teams bind:handle workspaceId="acme" userName="Ada" />
```

参见[构建块](/zh/building-blocks)。

## 清理 {#cleanup}

销毁组件会移除元素，元素随之销毁其客户端、关闭连接并离开任何通话。`teamsStore` 的客户端会在其最后一个订阅者离开时被销毁；请在 `onDestroy` 中对构建块调用 `destroy()`。调用 `disconnect()` 可在不卸载的情况下离线。

## 协作 {#collaboration}

针对同一服务器打开相同 `workspaceId` 的每个人都共享同一个 Yjs 工作区：频道、消息、表情回应、置顶和文件实时同步，在线状态显示谁在线、正在输入，通话则通过你的服务器进行信令交换、以点对点 WebRTC 方式进行。没有 `config` 时，本地模式会在同一浏览器的标签页之间共享工作区。请参阅[协作](/zh/collaboration)和[自带服务器](/zh/server)。没有端到端加密。

[Svelte 演示](/demo-svelte/){target="_self"}的代码位于 `demos/teams/svelte`。

## 在线状态、默认值与助手 {#presence-defaults-and-the-assistant}

这些 hook 和默认值来自 `/runtime` 入口，即 `openteams-svelte-viewer/runtime`：它们与 runes 的 getter 配合使用。`setOfficeDefaults` 会为调用它的组件下方的每个 `Teams` 提供 `theme` 和 `locale`，而 `Teams` 上的属性优先。`setOfficeDefaults` 和 `getOfficeDefaults` 在每个 Svelte 产品中都是相同的名称。

```svelte
<script>
	import Teams from 'openteams-svelte-viewer';
	import { setOfficeDefaults, useTeamsCollaboration } from 'openteams-svelte-viewer/runtime';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));

	let handle = $state();
	const presence = useTeamsCollaboration(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
<p>{presence.state.status}</p>
```

规则和助手的说明参见[协作、默认值与助手](/zh/host-features)。
