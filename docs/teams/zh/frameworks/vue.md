# Vue 3

`openteams-vue-viewer`（对等依赖：`vue` 3.4 或更高版本）以 `<Teams>` 的形式提供完整界面，在模板 ref 上提供其命令式句柄，提供跟随已挂载工作区的状态组合式函数，以组合式函数的形式提供原始客户端，并提供[构建块](/zh/building-blocks)。

```bash
npm install openteams-vue-viewer vue
```

## 组件 {#the-component}

```vue
<script setup lang="ts">
import { Teams } from 'openteams-vue-viewer';

const config = {
	mode: 'server' as const,
	syncUrl: 'wss://teams.example.com/sync',
	signalingUrl: 'wss://teams.example.com/signal',
	iceServers: [{ urls: 'stun:stun.example.com:3478' }],
};
</script>

<template>
	<div style="height: 100vh">
		<Teams
			workspace-id="acme"
			user-name="Ada"
			:config="config"
			@error="({ kind, error }) => console.warn(kind, error.message)"
			@open-file="(detail, event) => console.log(detail.url)"
		/>
	</div>
</template>
```

### 属性 {#props}

`workspaceId`、`userName`、`userId`、`locale`、`config`（`null` 会清除服务器设置；省略则保留应用的选择）、`uploadFile`、`openers` 和 `embeds`；参见[属性表](/zh/bindings#props)。`class` 会透传，并同步到 `<teams-app>` 元素上（其宿主 `<div>` 为 `display: contents`）。

### 事件 {#events}

| 事件            | 参数                    | 触发时机                                                  |
| --------------- | ----------------------- | --------------------------------------------------------- |
| `ready`         | `{ user }`              | 客户端已启动并知道用户。                                  |
| `open-file`     | `(detail, event)`       | 附件已被打开；调用 `event.preventDefault()` 即可接管。    |
| `config-change` | `{ config }`            | 应用中保存了新的服务器设置。                              |
| `client-change` | `{ client }`            | 客户端已启动或已停止（`null`）。                          |
| `status-change` | `{ status, mode }`      | 连接状态已改变。                                          |
| `error`         | `{ kind, error }`       | 客户端无法启动（`start`），或其连接失败（`connection`）。 |
| `signed-in`     | `{ userId, expiresAt }` | 有人登录（服务器需要账户）。                              |
| `signed-out`    | `{ userId }`            | 该用户已登出。                                            |
| `session-ended` | `{ userId }`            | 服务器结束了会话。                                        |

## 句柄 {#the-handle}

模板 ref 即 `TeamsHandle`：

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { Teams, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
</script>

<template>
	<button @click="teams?.startCall()">Call</button>
	<button @click="teams?.send({ text: 'On my way' })">Post</button>
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

成员包括：`element`、`client`、`getState()`、`subscribe(listener)`、`connect()`、`disconnect()`、`selectChannel(id)`、`send(input)`、`startCall(channelId?)`、`leaveCall()`、`previewContent(detail)` 和 `focus()`。挂载前，`element` 读取为 `undefined`（模板会提前读取 ref），`client` 为 `null`，`send` 会拒绝，需要元素的调用则抛出 `Teams is not mounted`。此前 `element` 是唯一的成员；它仍然可用。

## 跟随界面的状态 {#state-that-follows-the-ui}

```ts
import { computed, ref } from 'vue';
import { useTeamsState, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
const state = useTeamsState(teams); // ShallowRef<TeamsState | null>
const unread = computed(() => state.value?.channels.reduce((n, c) => n + c.unread, 0) ?? 0);
```

`useTeamsState` 接受模板 ref、客户端或任何状态源（值、ref 或 getter）。传入模板 ref 时，它读取句柄携带的共享状态存储：会跟随元素启动的每个客户端，挂载前和卸载后为 `null`，并随作用域一同停止。

## 你自己的界面：原始组合式函数 {#your-own-ui-the-raw-composable}

```ts
import { useTeams } from 'openteams-vue-viewer';

const { client, state } = useTeams(() => ({ workspaceId: 'acme', user, config }));
// state.value?.channels, client.value?.send({ text: 'hi' })
```

`options` 可以是一个值、一个 ref 或一个 getter；当它变化时客户端会被重新创建，并随其作用域一同销毁。`client` 和 `state` 是浅层 ref。

## 构建块 {#building-blocks}

```vue
<script setup lang="ts">
const teams = ref<TeamsHandle>();
const blocks = useTeamsBuildingBlocks(teams);
</script>

<template>
	<TeamsBlock :blocks="blocks" kind="channels" />
	<div :ref="blocks.ref('composer')" />
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

参见[构建块](/zh/building-blocks)。

## 清理 {#cleanup}

卸载 `<Teams>` 会移除元素，元素随之销毁其客户端、关闭连接并离开任何通话。`useTeams`、`useTeamsState` 和 `useTeamsBuildingBlocks` 会随其 effect 作用域一同完成清理。调用 `disconnect()` 可在不卸载的情况下离线。

## 协作 {#collaboration}

针对同一服务器打开相同 `workspaceId` 的每个人都共享同一个 Yjs 工作区：频道、消息、表情回应、置顶和文件实时同步，在线状态显示谁在线、正在输入，通话则通过你的服务器进行信令交换、以点对点 WebRTC 方式进行。没有 `config` 时，本地模式会在同一浏览器的标签页之间共享工作区。请参阅[协作](/zh/collaboration)和[自带服务器](/zh/server)。没有端到端加密：你的服务器可以读取聊天内容和文件。

[Vue 演示](/demo-vue/){target="_self"}的代码位于 `demos/teams/vue`。

## 在线状态、默认值与助手 {#presence-defaults-and-the-assistant}

`openteams-vue-viewer` 导出 `useTeamsCollaboration`（一个 `ComputedRef`）、`useTeamsAssistant`、`OfficeDefaultsProvider`、`provideOfficeDefaults`、`useOfficeDefaults`、`createAssistantBridge` 和 `useAssistantBridge`。提供方会为其下方的每个 `<Teams>` 提供 `theme` 和 `locale`，而 `<Teams>` 上的属性优先：

```ts
import { ref } from 'vue';
import {
	provideOfficeDefaults,
	useTeamsCollaboration,
	type TeamsHandle,
} from 'openteams-vue-viewer';

const theme = ref<'light' | 'dark' | 'auto'>('dark');
provideOfficeDefaults(() => ({ theme: theme.value, locale: 'de' })); // 在父组件的 setup 中
const teams = ref<TeamsHandle | null>(null); // <Teams ref="teams" ... />
const presence = useTeamsCollaboration(teams); // presence.value.status
```

规则和助手的说明参见[协作、默认值与助手](/zh/host-features)。
