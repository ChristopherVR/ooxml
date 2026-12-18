# Web 组件

`<teams-app>` 是一个标准的自定义元素，因此不使用任何框架（或使用本项目没有绑定的框架）的页面也可以直接使用它。它随 `openteams-vanilla-viewer`（以及 `ooxml-ui/teams`）一同提供；每个框架绑定都封装的是同一个元素。

```bash
npm install openteams-vanilla-viewer
```

## 标记 {#markup}

```html
<script type="module">
	import { defineTeamsApp } from 'openteams-vanilla-viewer';
	defineTeamsApp();
</script>

<teams-app
	workspace-id="acme"
	user-name="Ada"
	server-config='{"mode":"local","iceServers":[]}'
	style="display: block; height: 100vh"
></teams-app>
```

特性：`workspace-id`、`user-name`、`user-id`、`locale` 和 `server-config`（JSON）。属性：`config`（一个对象，优先于特性）、`uploadFile`、`openers`、`embeds`。若省略服务器设置，元素会提供其设置对话框，或以本地模式运行。

## 事件 {#events}

```ts
const app = document.querySelector('teams-app')!;
app.addEventListener('teams-ready', (e) => console.log('ready as', e.detail.user.name));
app.addEventListener('teams-status-change', (e) => console.log(e.detail.status));
app.addEventListener('teams-error', (e) => console.warn(e.detail.kind, e.detail.error));
app.addEventListener('teams-open-file', (e) => {
	e.preventDefault(); // open it yourself
	window.open(e.detail.url);
});
```

所有事件都会冒泡并且是组合的（composed）：`teams-ready`、`teams-open-file`（可取消）、`teams-config-change`、`teams-client-change`、`teams-status-change`、`teams-error`、`teams-signed-in`、`teams-signed-out` 和 `teams-session-ended`。详情请参阅[绑定的工作方式](/zh/bindings#events)。

## 方法与状态 {#methods-and-state}

```ts
app.client; // 正在运行的核心客户端，或 null
app.getState(); // 屏幕上的状态，或 null
const stop = app.subscribeState(() => render(app.getState())); // 跟随客户端的重启
app.openChannel(channelId);
app.startCall();
app.disconnect(); // 离线，直到调用 app.connect()
app.focusWorkspace();
app.previewContent({ attachment: { name: 'Site', kind: 'other', mime: 'text/html' }, url });
```

## 生命周期 {#lifecycle}

元素在知道用户身份（`user-name`、记住的身份，或要求账户的服务器上的登录）之后，会启动一次客户端。更改工作区、用户或服务器会替换客户端。将元素从页面移除会销毁其客户端、关闭同步和信令连接，并离开任何通话。

## 协作 {#collaboration}

针对同一服务器打开相同工作区的每个人都共享同一个 Yjs 工作区，并具有在线状态和点对点通话；本地模式则在同一浏览器的标签页之间共享。请参阅[协作](/zh/collaboration)和[自带服务器](/zh/server)。没有端到端加密。

若需要带属性差异比较的挂载函数，请使用 [`mountTeams`](/zh/frameworks/vanilla)；构建块请参阅[构建块](/zh/building-blocks)。

## 主题 {#theme}

`<teams-app>` 有一个方法 `setHostTheme(theme)`，框架绑定会将其用于各自的 `theme` 属性。它接受 `'light'`、`'dark'`、`'auto'`（跟随页面）或 `undefined`。你设置的值优先于人员保存的主题，而 `undefined` 会恢复保存的主题。该方法与 `defineTeamsApp` 位于同一个包中，即 `openteams-vanilla-viewer`：

```js
import { defineTeamsApp } from 'openteams-vanilla-viewer';

defineTeamsApp();
const el = document.querySelector('teams-app');
el.setHostTheme('dark'); // 优先于已保存的主题
el.setHostTheme(undefined); // 重新应用已保存的主题
```

该元素本身没有在线状态或助手。请与该元素一起使用同一包中的 `createTeamsCollaboration` 和 `createTeamsAssistant`。参见[协作、默认值与助手](/zh/host-features)。
