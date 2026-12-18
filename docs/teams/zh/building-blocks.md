# 构建块

完整的工作区是一个元素 `<teams-app>`。当你只想在自己的布局中使用其中一部分时，可以将它的独立组件单独放置。每个块都是应用所用的同一个 `office-ui-*` 元素，并以应用连接它的方式连接到客户端，因此无需在你的框架中重新实现，外观、键盘操作和翻译都与应用保持一致。

| 块              | 元素                      | 显示内容                                        | 可执行的操作                                                                         |
| --------------- | ------------------------- | ----------------------------------------------- | ------------------------------------------------------------------------------------ |
| `channels`      | `office-ui-channel-list`  | 频道，包括未读计数和所选频道。                  | 选择频道；新建频道（默认会询问名称并创建）。                                         |
| `messages`      | `office-ui-chat-list`     | 所选频道中的帖子、回复计数、置顶和会议卡片。    | 表情回应、置顶、取消置顶、回复、编辑、打开线程、删除（需确认）、打开附件、加入会议。 |
| `composer`      | `office-ui-chat-composer` | 带有草稿、正在输入的人员和 @ 提及的消息输入框。 | 发送、保留草稿、取消回复或编辑。                                                     |
| `prejoin`       | `office-ui-prejoin`       | 打开通话时显示的加入前屏幕。                    | 开启或关闭摄像头和麦克风、加入、取消。                                               |
| `call-controls` | `office-ui-call-controls` | 通话期间的通话栏。                              | 麦克风、摄像头、屏幕共享、举手、离开；聊天和参与者会调用你的处理程序。               |
| `call`          | `office-ui-call-grid`     | 通话期间参与者的视频画面块。                    | （仅用于显示）                                                                       |

在其来源拥有客户端之前，每个块都不渲染任何内容；通话相关的块在通话之外不渲染任何内容（`prejoin` 仅在加入前显示，另外两个仅在加入后显示）。

## 来源 {#the-source}

这些块从一个**来源**读取数据：

- 核心客户端（`createTeams`，或你的绑定的原始 hook）：此时这些块就是你的全部 UI；
- 已挂载的 Teams 绑定的句柄（参见[绑定的工作方式](/zh/bindings#the-handle)）：这些块会跟随屏幕上的应用，覆盖它启动的每个客户端。在某个块中选择频道，也会在应用中打开该频道。

可以在来源存在之前就把宿主传入（框架的 ref 通常会先于同级的 `<Teams>` 挂载而运行）；来源设置后，块会自动填充。

## 选项 {#options}

| 选项              | 类型                                  | 默认值                                 |
| ----------------- | ------------------------------------- | -------------------------------------- |
| `locale`          | `string`                              | 英语。与 `locale` 属性使用相同的标签。 |
| `onOpenFile`      | `(detail: OpenFileDetail) => void`    | 在新标签页中打开附件的链接。           |
| `onCreateChannel` | `() => void`                          | 在对话框中询问名称并创建频道。         |
| `onCallPanel`     | `(panel: 'chat' \| 'people') => void` | 无：通话中的聊天和参与者面板由你负责。 |
| `onDeleteMessage` | `(messageId: string) => void`         | 在对话框中确认，然后删除。             |

## React {#react}

```tsx
import { useRef } from 'react';
import {
	Teams,
	TeamsBlock,
	useTeamsBuildingBlocks,
	type TeamsHandle,
} from 'openteams-react-viewer';

export function Layout() {
	const teams = useRef<TeamsHandle>(null);
	const blocks = useTeamsBuildingBlocks(teams, { locale: 'de' });
	return (
		<div className="layout">
			<TeamsBlock blocks={blocks} kind="channels" className="sidebar" />
			<Teams ref={teams} workspaceId="acme" userName="Ada" config={config} />
		</div>
	);
}
```

`useTeamsBuildingBlocks(source, options)` 接受客户端、句柄或 `ref`，并返回 `{ blocks, ref, client, state }`。使用 `<TeamsBlock blocks kind className />`，或在你自己的元素上使用 `ref={blocks.ref('composer')}`。请在渲染 `<Teams ref>` 的组件中调用它。

## Vue {#vue}

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { Teams, TeamsBlock, useTeamsBuildingBlocks, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
const blocks = useTeamsBuildingBlocks(teams, { locale: 'de' });
</script>

<template>
	<TeamsBlock :blocks="blocks" kind="channels" class="sidebar" />
	<Teams ref="teams" workspace-id="acme" user-name="Ada" :config="config" />
</template>
```

来源和选项可以是值、ref 或 getter。结果包含 `blocks`、`ref`、`state`（浅层 ref）和 `client()`。

## Solid {#solid}

```tsx
import { createSignal } from 'solid-js';
import {
	Teams,
	TeamsBlock,
	createTeamsBuildingBlocks,
	type TeamsHandle,
} from 'openteams-solid-viewer';

export function Layout() {
	const [teams, setTeams] = createSignal<TeamsHandle>();
	const blocks = createTeamsBuildingBlocks(teams);
	return (
		<>
			{TeamsBlock({ blocks, kind: 'channels', class: 'sidebar' })}
			<Teams ref={setTeams} workspaceId="acme" userName="Ada" config={config} />
		</>
	);
}
```

`createTeamsBuildingBlocks(source, options?)` 接受访问器（accessor），并返回 `{ blocks, ref, state, client }`；`ref={blocks.ref('composer')}` 也可用于你自己的元素。

## Svelte {#svelte}

```svelte
<script lang="ts">
	import { onDestroy } from 'svelte';
	import Teams from 'openteams-svelte-viewer';
	import {
		teamsBlock,
		teamsBuildingBlocks,
		type TeamsHandle,
	} from 'openteams-svelte-viewer/runtime';

	let handle: TeamsHandle | undefined = $state();
	const blocks = teamsBuildingBlocks();
	$effect(() => blocks.setSource(handle ?? null));
	onDestroy(() => blocks.destroy());
</script>

<div class="sidebar" use:teamsBlock={{ blocks, kind: 'channels' }}></div>
<Teams bind:handle workspaceId="acme" userName="Ada" {config} />
```

## Angular {#angular}

```ts
import { Component, ViewChild, type AfterViewInit, type OnDestroy } from '@angular/core';
import {
	TeamsBlockDirective,
	TeamsWorkspaceComponent,
	createTeamsBuildingBlocks,
} from 'openteams-angular-viewer';

@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent, TeamsBlockDirective],
	template: `
		<div class="sidebar" teamsBlock="channels" [teamsBlocks]="blocks"></div>
		<teams-workspace workspaceId="acme" userName="Ada" [config]="config" />
	`,
})
export class Layout implements AfterViewInit, OnDestroy {
	@ViewChild(TeamsWorkspaceComponent) teams!: TeamsWorkspaceComponent;
	readonly blocks = createTeamsBuildingBlocks();
	ngAfterViewInit() {
		this.blocks.setSource(this.teams);
	}
	ngOnDestroy() {
		this.blocks.destroy();
	}
}
```

## 原生 JavaScript {#vanilla-javascript}

```ts
import { createTeams, createTeamsBlocks } from 'openteams-vanilla-viewer';

const client = createTeams({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
const blocks = createTeamsBlocks(client, { locale: 'fr' });
const stopChannels = blocks.mount('channels', document.querySelector<HTMLElement>('#channels')!);
blocks.mount('messages', document.querySelector<HTMLElement>('#messages')!);
blocks.mount('composer', document.querySelector<HTMLElement>('#composer')!);

// 稍后
stopChannels(); // 单个块
blocks.destroy(); // 全部块
client.destroy();
```

`createTeamsBlocks(source, options)` 返回 `mount(kind, host)`、`ref(kind)`（接受宿主或 `null` 的稳定回调）、`setSource(source)`、`update(options)` 和 `destroy()`。`mountTeams` 的返回值同样是一个来源。

## 块未涵盖的内容 {#what-the-blocks-do-not-cover}

这些块是可以独立存在的组件。线程窗格、文件、频道标签页、聊天、日历、活动、设置、登录以及内容预览只存在于完整的 `<teams-app>` 中；需要它们时请挂载它（它可以与你的块并排放置）。通话中的聊天和参与者面板由你自行显示（`onCallPanel`）。删除消息时，除非你传入 `onDeleteMessage`，否则会在其自身的对话框中要求确认。
