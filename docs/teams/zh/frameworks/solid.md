# Solid

`openteams-solid-viewer`（对等依赖：`solid-js` 1.9）以 `Teams` 的形式提供完整界面，通过 `ref` 回调提供其句柄，提供跟随已挂载工作区的状态信号，以信号的形式提供原始客户端，并提供[构建块](/zh/building-blocks)。

```bash
npm install openteams-solid-viewer solid-js
```

## 组件 {#the-component}

`Teams(props)` 是一个普通函数，因此该包无需 JSX 转换；可以写作 `<Teams />` 或 `{Teams(props)}`：

```tsx
import type { TeamsServerConfig } from 'ooxml-core/teams';
import { Teams } from 'openteams-solid-viewer';

export function Workspace(props: { config: TeamsServerConfig }) {
	return (
		<div style={{ height: '100%' }}>
			<Teams
				workspaceId="acme"
				userName="Ada"
				config={props.config}
				onError={({ kind, error }) => console.warn(kind, error.message)}
				onOpenFile={(detail) => console.log(detail.url)}
			/>
		</div>
	);
}
```

属性会以响应式方式重新应用（使用 `{Teams(...)}` 时，对于响应式的值请使用 getter），事件处理函数则在事件触发时读取。`class`（或 `className`）会加在 `<teams-app>` 元素上；其宿主 `<div>` 为 `display: contents`。

属性：`workspaceId`、`userName`、`userId`、`locale`、`config`、`uploadFile`、`openers`、`embeds`（[属性表](/zh/bindings#props)）。事件：`onReady`、`onOpenFile(detail, event)`、`onConfigChange`、`onClientChange`、`onStatusChange`、`onError`、`onSignedIn`、`onSignedOut` 和 `onSessionEnded`（[详情](/zh/bindings#events)）。

## 句柄 {#the-handle}

挂载后，`ref` 回调会收到一个 `TeamsHandle`：

```tsx
import { createSignal } from 'solid-js';
import { Teams, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();

<>
	<button onClick={() => teams()?.startCall()}>Call</button>
	<Teams ref={setTeams} workspaceId="acme" userName="Ada" />
</>;
```

成员包括：`element`、`client`、`getState()`、`subscribe(listener)`、`connect()`、`disconnect()`、`selectChannel(id)`、`send(input)`、`startCall(channelId?)`、`leaveCall()`、`previewContent(detail)` 和 `focus()`。较早的版本会从 `Teams()` 返回 `<teams-app>` 元素；现在返回的是宿主 `<div>`，而元素则为 `handle.element`。

## 跟随界面的状态 {#state-that-follows-the-ui}

```tsx
import { createTeamsState } from 'openteams-solid-viewer';

const state = createTeamsState(teams); // Accessor<TeamsState | null>
// state()?.channels
```

`createTeamsState(source)` 接受句柄、客户端或任何状态源的访问器（accessor）。句柄会通过它携带的共享状态存储读取：它会跟随元素启动的每个客户端，挂载前和卸载后为 `null`。当访问器变化时，它会重新订阅。

## 你自己的界面：原语 {#your-own-ui-the-raw-primitive}

```tsx
import { createTeamsClient } from 'openteams-solid-viewer';

const { client, state } = createTeamsClient(() => ({ workspaceId: 'acme', user, config }));
// state()?.channels, client()?.send({ text: 'hi' })
```

当 `options()` 变化时客户端会被重新创建，并随其所属的拥有者（owner）一同销毁。

## 构建块 {#building-blocks}

```tsx
const blocks = createTeamsBuildingBlocks(teams);

{
	TeamsBlock({ blocks, kind: 'channels' });
}
<div ref={blocks.ref('composer')} />;
```

参见[构建块](/zh/building-blocks)。

## 清理与服务端渲染 {#cleanup-and-server-rendering}

销毁拥有者会移除元素，元素随之销毁其客户端、关闭连接并离开任何通话；原语随其拥有者一同完成清理。在服务端，`Teams` 只渲染空的宿主元素，浏览器会在水合（hydration）时接管它。

## 协作 {#collaboration}

针对同一服务器打开相同 `workspaceId` 的每个人都共享同一个 Yjs 工作区：频道、消息、表情回应、置顶和文件实时同步，在线状态显示谁在线、正在输入，通话则通过你的服务器进行信令交换、以点对点 WebRTC 方式进行。没有 `config` 时，本地模式会在同一浏览器的标签页之间共享工作区。请参阅[协作](/zh/collaboration)和[自带服务器](/zh/server)。没有端到端加密。

[Solid 演示](/demo-solid/){target="_self"}的代码位于 `demos/teams/solid`。

## 在线状态、默认值与助手 {#presence-defaults-and-the-assistant}

`openteams-solid-viewer` 导出 `createTeamsCollaboration`、`createTeamsAssistant`、`OfficeDefaultsProvider`、`useOfficeDefaults`、`createAssistantBridge` 和 `createAssistantBridgeState`。提供方会为其下方的每个 `Teams` 提供 `theme` 和 `locale`，而 `Teams` 上的属性优先：

```tsx
import { createSignal } from 'solid-js';
import {
	createTeamsCollaboration,
	OfficeDefaultsProvider,
	Teams,
	type TeamsHandle,
} from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const presence = createTeamsCollaboration(teams); // presence().status

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams ref={setTeams} workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

规则和助手的说明参见[协作、默认值与助手](/zh/host-features)。
