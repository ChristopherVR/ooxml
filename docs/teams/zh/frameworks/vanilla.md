# 原生 JavaScript

`openteams-vanilla-viewer` 不需要任何框架。它导出 `mountTeams`、`<teams-app>` 元素（`TeamsApp`，由 `defineTeamsApp()` 注册）、原始的 `createTeams`、用于[构建块](/zh/building-blocks)的 `createTeamsBlocks`，以及 `teamsStateSource`。

```bash
npm install openteams-vanilla-viewer
```

## 挂载 {#mount-it}

```ts
import { mountTeams } from 'openteams-vanilla-viewer';

const props = {
	workspaceId: 'acme',
	userName: 'Ada',
	className: 'workspace',
	config: {
		mode: 'server' as const,
		syncUrl: 'wss://teams.example.com/sync',
		signalingUrl: 'wss://teams.example.com/signal',
		iceServers: [{ urls: 'stun:stun.example.com:3478' }],
	},
	onError: ({ kind, error }) => console.warn(kind, error.message),
	onOpenFile: (detail, event) => console.log(detail.attachment.kind, detail.url),
};
const teams = mountTeams(document.getElementById('teams')!, props);

teams.update({ ...props, userName: 'Ada Lovelace' }); // only changed values are applied
teams.destroy();
```

`update` 会替换属性（包括处理程序），因此每个处理程序都需要再次传入。属性和事件列在[绑定的工作方式](/zh/bindings)中：`onReady`、`onOpenFile(detail, event)`、`onConfigChange`、`onClientChange`、`onStatusChange`、`onError`、`onSignedIn`、`onSignedOut` 和 `onSessionEnded`。`className` 会加在 `<teams-app>` 元素上。

## 句柄 {#the-handle}

`mountTeams` 的返回值是 `TeamsHandle`，外加 `state`、`update` 和 `destroy`：

```ts
teams.element; // <teams-app>
teams.client; // 正在运行的核心客户端，或 null
teams.getState(); // 屏幕上的状态
const stop = teams.subscribe(() => render(teams.getState())); // 跟随客户端的重启
// 每个框架 hook 读取的共享状态存储；destroy() 之后为 null：
const off = teams.state.subscribe(() => render(teams.state.getSnapshot()));
teams.selectChannel(channelId);
await teams.send({ text: 'On my way' });
teams.startCall();
teams.leaveCall();
teams.disconnect(); // 离线，直到调用 connect()
teams.connect();
teams.focus();
```

## 纯标记 {#plain-markup}

```ts
import { defineTeamsApp, teamsStateSource } from 'openteams-vanilla-viewer';

defineTeamsApp();
const app = document.querySelector('teams-app')!;
app.config = { mode: 'local', iceServers: [] };
app.addEventListener('teams-open-file', (event) => console.log(event.detail.url));
app.addEventListener('teams-error', (event) => console.warn(event.detail.error));
const state = teamsStateSource(app); // getState() and subscribe()
```

每个特性、属性、方法和事件请参阅[元素 API](/zh/api)；仅使用标记的页面请参阅 [Web 组件](/zh/frameworks/web-component)。

## 原始客户端 {#the-raw-client}

```ts
import { createTeams } from 'openteams-vanilla-viewer';

const teams = createTeams({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
const stop = teams.subscribe(() => render(teams.getState()));
teams.send({ text: 'hello' });
// 稍后：stop(); teams.destroy();
```

## 构建块 {#building-blocks}

```ts
import { createTeamsBlocks } from 'openteams-vanilla-viewer';

const blocks = createTeamsBlocks(teams); // 已挂载的句柄或原始客户端
blocks.mount('channels', document.querySelector<HTMLElement>('#channels')!);
blocks.mount('composer', document.querySelector<HTMLElement>('#composer')!);
// 稍后：blocks.destroy();
```

## 清理 {#cleanup}

`destroy()` 会停止监听、释放 `state` 并移除元素，元素随之销毁其客户端、关闭连接并离开任何通话。原始客户端需要自行调用其 `destroy()`；构建块则需要调用 `blocks.destroy()`。

## 协作 {#collaboration}

针对同一服务器打开相同 `workspaceId` 的每个人都共享同一个 Yjs 工作区：频道、消息、表情回应、置顶和文件实时同步，在线状态显示谁在线、正在输入，通话则通过你的服务器进行信令交换、以点对点 WebRTC 方式进行。没有 `config` 时，本地模式会在同一浏览器的标签页之间共享工作区。请参阅[协作](/zh/collaboration)和[自带服务器](/zh/server)。没有端到端加密。

[原生 JavaScript 演示](/demo/){target="_self"}即 `demos/teams/vanilla`（位于仓库根目录）：一个由 `mountTeams` 挂载的 `<teams-app>`，只需几行设置代码。

## 在线状态、默认值与助手 {#presence-defaults-and-the-assistant}

`openteams-vanilla-viewer` 导出 `createTeamsCollaboration`、`createTeamsAssistant`、`OfficeDefaults` 类型以及 `createAssistantBridge`。两个 `createTeams...` 函数都接受 `mountTeams` 的返回值，即 `<teams-app>` 元素或客户端。没有提供方：请将一个默认值对象展开到每次挂载中。

```ts
import {
	createTeamsCollaboration,
	mountTeams,
	type OfficeDefaults,
} from 'openteams-vanilla-viewer';

const shared: OfficeDefaults = { theme: 'dark', locale: 'de' };
const mounted = mountTeams(container, { ...shared, workspaceId: 'acme', userName: 'Ada' });
const presence = createTeamsCollaboration(mounted);
presence.subscribe(() => render(presence.getSnapshot()));
```

规则和助手的说明参见[协作、默认值与助手](/zh/host-features)。
