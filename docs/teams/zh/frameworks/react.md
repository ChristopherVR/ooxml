# React

`openteams-react-viewer`（对等依赖：`react` 18 或更高版本）以 `<Teams />` 的形式提供完整界面，在 `ref` 上提供其命令式句柄，提供跟随已挂载工作区的状态 hook，以 hook 的形式提供原始客户端，并提供[构建块](/zh/building-blocks)。

```bash
npm install openteams-react-viewer react
```

## 组件 {#the-component}

```tsx
import { Teams } from 'openteams-react-viewer';

export function Workspace({ config }) {
	return (
		<div style={{ height: '100vh' }}>
			<Teams
				workspaceId="acme"
				userName="Ada"
				userId="u-ada"
				config={config}
				onError={({ kind, error }) => console.warn(kind, error.message)}
				onOpenFile={(detail, event) => {
					if (detail.attachment.kind === 'docx') {
						event.preventDefault();
						openInWord(detail.url);
					}
				}}
			/>
		</div>
	);
}
```

属性会在每次渲染后应用，且只有发生变化的值才会传递给元素。`<teams-app>` 会填满其容器，因此请为容器设置高度。

### 属性 {#props}

| 属性          | 类型                                                  | 说明                                                                |
| ------------- | ----------------------------------------------------- | ------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | 共享房间。默认为 `demo`。                                           |
| `userName`    | `string`                                              | 显示名称。                                                          |
| `userId`      | `string`                                              | 稳定的 id；默认使用此浏览器中记住的 id。                            |
| `locale`      | `string`                                              | `de`、`es`、`fr`、`zh-CN`；为空或未知时使用英语。                   |
| `config`      | `TeamsServerConfig \| null`                           | 服务器设置；`null` 会清除设置，省略该属性则保留应用中的选择。       |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | 附件的去向。                                                        |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | 由你自行打开某种文件类型。                                          |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | 预览窗格所用的查看器页面 URL。                                      |
| `className`   | `string`                                              | `<teams-app>` 元素的类名（其宿主 `<div>` 为 `display: contents`）。 |

### 事件 {#events}

| 属性             | 调用参数                  | 触发时机                                                  |
| ---------------- | ------------------------- | --------------------------------------------------------- |
| `onReady`        | `({ user })`              | 客户端已启动并知道用户。                                  |
| `onOpenFile`     | `(detail, event)`         | 附件已被打开；调用 `event.preventDefault()` 即可接管。    |
| `onConfigChange` | `({ config })`            | 应用中保存了新的服务器设置。                              |
| `onClientChange` | `({ client })`            | 客户端已启动或已停止（`null`）。                          |
| `onStatusChange` | `({ status, mode })`      | 连接状态已改变。                                          |
| `onError`        | `({ kind, error })`       | 客户端无法启动（`start`），或其连接失败（`connection`）。 |
| `onSignedIn`     | `({ userId, expiresAt })` | 有人登录（服务器需要账户）。                              |
| `onSignedOut`    | `({ userId })`            | 该用户已登出。                                            |
| `onSessionEnded` | `({ userId })`            | 服务器结束了会话。                                        |

完整的契约请参阅[绑定的工作方式](/zh/bindings)。

## 句柄 {#the-handle}

`ref` 即 `TeamsHandle`：

```tsx
import { useRef } from 'react';
import { Teams, type TeamsHandle } from 'openteams-react-viewer';

function Workspace() {
	const teams = useRef<TeamsHandle>(null);
	return (
		<>
			<button onClick={() => teams.current?.startCall()}>Call</button>
			<button onClick={() => void teams.current?.send({ text: 'On my way' })}>Post</button>
			<button onClick={() => teams.current?.focus()}>Write</button>
			<Teams ref={teams} workspaceId="acme" userName="Ada" />
		</>
	);
}
```

成员包括：`element`、`client`、`getState()`、`subscribe(listener)`、`connect()`、`disconnect()`、`selectChannel(id)`、`send(input)`、`startCall(channelId?)`、`leaveCall()`、`previewContent(detail)` 和 `focus()`。挂载前，`client` 为 `null`，`getState()` 返回 `undefined`，`disconnect`、`leaveCall` 和 `focus` 不做任何事，`send` 会拒绝，其余成员则抛出 `Teams is not mounted`。

较早的版本会把 `<teams-app>` 元素本身放在 `ref` 上；现在它是 `ref.current.element`，而 `client` 和 `previewContent` 仍在句柄上，与之前一致。

## 跟随界面的状态 {#state-that-follows-the-ui}

`useTeamsState(ref)` 会以屏幕上工作区的状态重新渲染，包括元素启动新客户端之后（例如切换服务器或登录）。它读取句柄携带的共享状态存储（`useSyncExternalStore`），因此挂载前和卸载后它都为 `null`：

```tsx
const teams = useRef<TeamsHandle>(null);
const state = useTeamsState(teams);
const unread = state?.channels.reduce((sum, c) => sum + c.unread, 0) ?? 0;

return (
	<>
		<title>{unread ? `(${unread}) Team` : 'Team'}</title>
		<Teams ref={teams} workspaceId="acme" userName="Ada" />
	</>
);
```

请在渲染 `<Teams ref>` 的组件中调用它。它也接受客户端或任何状态源（`getState` 和 `subscribe`）。

## 你自己的界面：原始 hook {#your-own-ui-the-raw-hooks}

```tsx
import { useMemo } from 'react';
import { useTeams } from 'openteams-react-viewer';

function Panel({ config }) {
	const options = useMemo(
		() => ({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config }),
		[config],
	);
	const { client, state } = useTeams(options);
	if (!client || !state) return <p>Connecting...</p>;
	return state.channels.map((c) => (
		<button key={c.id} onClick={() => client.select(c.id)}>
			# {c.name}
		</button>
	));
}
```

`useTeams` 等同于 `useTeamsClient` 加上 `useTeamsState`（`useSyncExternalStore`）。当工作区、用户或服务器发生变化时，客户端会被重新创建，并在卸载时销毁；传入 `null` 可暂缓连接。各动作列在[原始客户端](/zh/api#the-raw-client)下。

## 构建块 {#building-blocks}

```tsx
const teams = useRef<TeamsHandle>(null);
const blocks = useTeamsBuildingBlocks(teams);

<TeamsBlock blocks={blocks} kind="channels" />
<div ref={blocks.ref('composer')} />
```

`useTeamsBuildingBlocks(source, options)` 接受 `ref`、句柄或客户端，并返回 `{ blocks, ref, client, state }`。参见[构建块](/zh/building-blocks)。

## 清理 {#cleanup}

卸载 `<Teams>` 会移除元素，元素随之销毁其客户端、关闭连接并离开任何通话。`useTeamsClient` 会在卸载时销毁其客户端，构建块也会停止跟随其来源。在 StrictMode 下，开发模式中挂载会运行两次，这是预期行为。调用 `disconnect()` 可在不卸载的情况下离线。

## 服务端渲染 {#server-rendering}

在服务端，`<Teams>` 只渲染一个空的宿主 `<div>`；元素在水合（hydration）之后才在浏览器中创建。hook 在服务端返回 `null`。

## 协作 {#collaboration}

针对同一服务器打开相同 `workspaceId` 的每个人都共享同一个 Yjs 工作区：频道、消息、表情回应、置顶和文件实时同步，在线状态显示谁在线、正在输入，通话则通过你的服务器进行信令交换、以点对点 WebRTC 方式进行。没有 `config` 时，本地模式会在同一浏览器的标签页之间共享工作区。请参阅[协作](/zh/collaboration)和[自带服务器](/zh/server)。OpenTeams 不是 Microsoft Teams，并且没有端到端加密：你的服务器可以读取聊天内容和文件。

[React 演示](/demo-react/){target="_self"}的代码位于 `demos/teams/react/src/App.tsx`。

## 在线状态、默认值与助手 {#presence-defaults-and-the-assistant}

`openteams-react-viewer` 导出 `useTeamsCollaboration`、`useTeamsAssistant`、`OfficeDefaultsProvider`、`useOfficeDefaults`、`createAssistantBridge` 和 `useAssistantBridge`。提供方会为其下方的每个 `<Teams>` 提供 `theme` 和 `locale`，而 `<Teams>` 上的属性优先：

```tsx
import {
	OfficeDefaultsProvider,
	Teams,
	useTeamsCollaboration,
	type TeamsHandle,
} from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const presence = useTeamsCollaboration(teams); // presence.status, presence.peers

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams ref={teams} workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

规则和助手的说明参见[协作、默认值与助手](/zh/host-features)。
