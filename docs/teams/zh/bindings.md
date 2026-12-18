# 绑定的工作方式

每个 OpenTeams 绑定（React、Vue、Angular、Svelte、Solid 和原生 JavaScript）都是一个轻量的生命周期适配器，封装在同一个自定义元素 `<teams-app>` 之上。它们都实现同一份契约 `TEAMS_CONTRACT`（位于 `ooxml-ui/teams` 中），因此下面的属性、事件和命令式句柄在每个框架中都相同；只有写法遵循各框架的惯用方式。行为修复只需在元素中完成一次，即可惠及每个绑定。

```text
your component --props--> binding --changed props--> <teams-app> --> core TeamsClient
your component <--callbacks, emits, outputs-- binding <--events-- <teams-app>
your component <--handle (ref, template ref, component, bind:handle)-- binding
```

## 属性 {#props}

| 属性          | 类型                                                  | 说明                                                                                                 |
| ------------- | ----------------------------------------------------- | ---------------------------------------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | 共享房间：1 到 128 个字符，由字母、`-` 或 `_` 组成。默认为 `demo`。                                  |
| `userName`    | `string`                                              | 显示名称。                                                                                           |
| `userId`      | `string`                                              | 用于标识发言者的稳定 id；默认使用此浏览器中记住的 id。                                               |
| `locale`      | `string`                                              | BCP 47 标签，例如 `de` 或 `zh-CN`；为空或未知时使用英语。                                            |
| `config`      | `TeamsServerConfig \| null`                           | 服务器设置。`null` 会清除设置；省略该属性则保留设置对话框中的选择，或使用本地模式。                  |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | 附件的去向；默认为服务器的 `/files` 端点。                                                           |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | 每种文件类型一个函数，使用打开文件的详情调用，而不是内置预览。                                       |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | 每种文件类型一个函数，返回用于预览窗格的查看器页面 URL。                                             |
| `className`   | `string`                                              | `<teams-app>` 元素的类名（参见[宿主元素](#the-host-element)）。Vue、Svelte 和 Solid 也接受 `class`。 |

只有自上次渲染以来发生变化的值才会传给元素，因此框架可以在每次渲染时都传递属性。修改 `workspaceId`、`userName`、`userId` 或 `config` 会启动一个新的客户端。

## 事件 {#events}

| 事件（元素）          | 处理程序         | 详情                                       | 触发时机                                                                     |
| --------------------- | ---------------- | ------------------------------------------ | ---------------------------------------------------------------------------- |
| `teams-ready`         | `onReady`        | `{ user: { id, name } }`                   | 客户端已启动并知道用户是谁（每次重启后都会再次触发）。                       |
| `teams-open-file`     | `onOpenFile`     | `(detail, event)`                          | 有人打开了附件。调用 `event.preventDefault()` 即可自行打开。                 |
| `teams-config-change` | `onConfigChange` | `{ config }`                               | 用户在应用中保存了新的服务器设置。                                           |
| `teams-client-change` | `onClientChange` | `{ client }`                               | 客户端已启动（工作区、用户或服务器发生变化）或已停止（`client` 为 `null`）。 |
| `teams-status-change` | `onStatusChange` | `{ status, mode }`                         | 连接状态已改变：`disconnected`、`connecting`、`connected` 或 `error`。       |
| `teams-error`         | `onError`        | `{ kind: 'start' \| 'connection', error }` | 客户端无法根据设置启动，或其连接失败（它会继续重试）。                       |
| `teams-signed-in`     | `onSignedIn`     | `{ userId, expiresAt? }`                   | 有人在要求账户的服务器上登录。                                               |
| `teams-signed-out`    | `onSignedOut`    | `{ userId }`                               | 该用户已登出。                                                               |
| `teams-session-ended` | `onSessionEnded` | `{ userId }`                               | 服务器结束了会话（已过期或被撤销）；登录界面重新出现。                       |

处理程序在事件触发时才读取，因此最新的处理程序总会运行，无需重新绑定。`onReady` 和 `onError` 也是契约中的标准生命周期回调（与每个 OOXML 绑定使用的名称相同）；每个事件只投递一次。

`onReady` 的参数在各产品之间有所不同。在这里，它是 `teams-ready` 的详情 `{ user: { id, name } }`，并且每次客户端重启后都会再次传入。Word 和 Visio 在每次挂载时传入绑定的句柄，Excel 则传入编辑器元素。若要获取 Teams 句柄，请使用 `ref`（或 Angular 组件本身），而不要使用 `onReady` 的参数。

## 句柄 {#the-handle}

每个绑定都暴露同一个命令式句柄 `TeamsHandle`。它在调用时读取当前挂载的元素，因此一个句柄可以服务于组件的整个生命周期。

| 成员                                | 挂载前                       | 作用                                                                     |
| ----------------------------------- | ---------------------------- | ------------------------------------------------------------------------ |
| `element`                           | 抛出错误（Vue：`undefined`） | `<teams-app>` 元素。                                                     |
| `client`                            | `null`                       | 正在运行的核心客户端；在登出或断开连接时为 `null`。                      |
| `getState()`                        | `undefined`                  | 屏幕上的状态；没有客户端运行时为 `null`。                                |
| `subscribe(listener)`               | 抛出错误                     | 每次状态变化及每次客户端重启后调用 `listener`；返回取消订阅函数。        |
| `connect()`                         | 抛出错误                     | 重新启动客户端（在 `disconnect()` 之后，或要立即重新连接时）。           |
| `disconnect()`                      | 无操作                       | 停止客户端，直到调用 `connect()`；工作区保留在屏幕上。                   |
| `selectChannel(id)`                 | 抛出错误                     | 像被点击一样打开频道或聊天；若未保存的预览使其保持打开，则返回 `false`。 |
| `send({ text, files?, mentions? })` | 拒绝（reject）               | 发送到所选频道或聊天；不会改动编辑器中的草稿。                           |
| `startCall(channelId?)`             | 抛出错误                     | 打开某个频道或聊天的通话（默认为所选的频道或聊天），停留在其加入前屏幕。 |
| `leaveCall()`                       | 无操作                       | 离开通话。                                                               |
| `previewContent(detail)`            | 抛出错误                     | 在预览窗格中显示网站或文件，但不发送。                                   |
| `focus()`                           | 无操作                       | 将键盘焦点移到消息输入框；若没有输入框，则移到应用栏。                   |

挂载前抛出的错误为 `Teams is not mounted`。获取句柄的方式如下：

| 框架    | 句柄                                                                                |
| ------- | ----------------------------------------------------------------------------------- |
| React   | `<Teams>` 上的 `ref`（`useRef<TeamsHandle>(null)`）                                 |
| Vue     | `<Teams>` 的模板 ref                                                                |
| Angular | 组件本身（`viewChild(TeamsWorkspaceComponent)`），或其 `handle` 属性                |
| Svelte  | `bind:handle`，或 `bind:this` 及其导出的函数（`getClient()`、`getStateStore()` 等） |
| Solid   | `ref` 回调属性：`<Teams ref={setTeams} />`                                          |
| 原生 JS | `mountTeams` 的返回值（另外还有 `state`、`update` 和 `destroy`）                    |

## 状态：客户端、句柄还是元素 {#state-client-handle-or-element}

契约声明了元素的状态（`TEAMS_STATE`）：即 `<teams-app>` 所显示的快照，它会跟随元素启动的每个客户端。每个绑定都会基于它构建一个共享的**状态存储**（来自 `ooxml-ui/bindings` 工具包的 `subscribe(listener)` 和 `getSnapshot()`），并将其挂在句柄上，因此只拿到 ref 或句柄的状态 hook 也能找到它。挂载前、没有客户端运行时以及卸载后，快照为 `null`；用户更换服务器或重新登录后，它仍能继续工作。

**状态源**是任何具有 `getState()` 和 `subscribe(listener)` 的对象。以下三者都属于此类：

- 已挂载绑定的句柄（通过其共享存储读取）；
- 由 `createTeams` 创建的核心 `TeamsClient`（原始 hook 会创建它；由你持有它，其中没有内置 UI）；
- `<teams-app>` 元素本身，通过 `teamsStateSource(element)` 获取。

`teamsStateStore(source)`（位于 `ooxml-ui/teams`）返回句柄的共享存储，或将客户端或其他源包装成相同的存储结构。每个绑定的状态 hook 都会读取它：

| 框架    | 屏幕上工作区的状态                                                                       |
| ------- | ---------------------------------------------------------------------------------------- |
| React   | `useTeamsState(ref)`（`useSyncExternalStore`）                                           |
| Vue     | `useTeamsState(templateRef)`（浅层 ref）                                                 |
| Solid   | `createTeamsState(handle)`（信号）                                                       |
| Svelte  | `<Teams bind:state />`（对 rune 友好的快照），或 `fromStore(teamsState(handle)).current` |
| Angular | 组件的 `state` 信号，或 `TeamsService.follow(component)`                                 |
| 原生 JS | `mountTeams(...).state`（`subscribe`、`getSnapshot`）                                    |

每个 hook 也接受原始客户端。当你想读取屏幕上的工作区时，请使用句柄；只有在构建你自己的 UI 时，才使用原始客户端。

## 宿主元素 {#the-host-element}

宿主类在每个绑定中都直接加在 `<teams-app>` 元素本身上：React 使用 `className`，Vue 使用透传的 `class`（同步到元素上），Svelte 和 Solid 使用 `class` 或 `className`，Angular 使用 `className`，原生 JS 使用 `mountTeams({ className })`。React、Vue、Svelte、Solid 和 Angular 会将元素挂载在一个宿主 `<div style="display: contents">` 之中，该 `div` 不生成任何盒模型，因此元素的布局与直接放置时完全相同。在 Angular 中，普通的 `class` 属性会为 `<teams-workspace>` 宿主添加样式。`<teams-app>` 的样式为 `display: block; height: 100%`，因此请为其容器设置高度。

## 各框架的处理程序名称 {#handler-names-per-framework}

| 契约处理程序     | React、Solid、原生 JS | Vue 发出的事件   | Svelte                               | Angular 输出                      |
| ---------------- | --------------------- | ---------------- | ------------------------------------ | --------------------------------- |
| `onReady`        | `onReady`             | `@ready`         | `onready` 或 `onReady`               | `(ready)`                         |
| `onOpenFile`     | `onOpenFile`          | `@open-file`     | `onopenfile` 或 `onOpenFile`         | `(openFile)`：`{ detail, event }` |
| `onConfigChange` | `onConfigChange`      | `@config-change` | `onconfigchange` 或 `onConfigChange` | `(configChange)`                  |
| `onClientChange` | `onClientChange`      | `@client-change` | `onclientchange` 或 `onClientChange` | `(clientChange)`                  |
| `onStatusChange` | `onStatusChange`      | `@status-change` | `onstatuschange` 或 `onStatusChange` | `(statusChange)`                  |
| `onError`        | `onError`             | `@error`         | `onerror` 或 `onError`               | `(error)`                         |
| `onSignedIn`     | `onSignedIn`          | `@signed-in`     | `onsignedin` 或 `onSignedIn`         | `(signedIn)`                      |
| `onSignedOut`    | `onSignedOut`         | `@signed-out`    | `onsignedout` 或 `onSignedOut`       | `(signedOut)`                     |
| `onSessionEnded` | `onSessionEnded`      | `@session-ended` | `onsessionended` 或 `onSessionEnded` | `(sessionEnded)`                  |

Vue 的 `@open-file` 接收 `(detail, event)`。Angular 使用信号式的输入和输出（`input()`、`output()`）；输出只携带一个值，因此 `(openFile)` 发出的是 `{ detail, event }`。

## 生命周期与清理 {#lifecycle-and-cleanup}

- **挂载：** 绑定创建 `<teams-app>`，应用属性，然后元素启动客户端，并依次触发 `teams-client-change`、`teams-ready` 和 `teams-status-change`。
- **更新：** 发生变化的属性会写入元素；新的工作区、用户或服务器会替换客户端（旧客户端被销毁，其离线快照保留在 localStorage 中）。
- **卸载：** 绑定停止监听并移除元素，元素随之销毁其客户端，关闭同步和信令连接，并离开任何通话。此后共享状态存储读取到 `null`，跟随句柄的状态 hook 会随组件一起停止；通过原始 hook 创建的客户端会随其作用域一起销毁（React effect、Vue scope、Solid owner、Svelte store 的最后一个订阅者，Angular 的 `ngOnDestroy`）。
- 调用 `disconnect()` 可在不卸载的情况下离线，调用 `connect()` 可恢复连接。

## 协作 {#collaboration}

同一服务器上具有相同 `workspaceId` 的每个客户端共享一个 Yjs 文档：频道、消息、表情回应、置顶、标签页和文件实时同步，在线状态显示谁在线，通话则通过你的服务器进行信令交换、以点对点 WebRTC 方式进行。没有服务器时，本地模式会在同一浏览器的标签页之间共享工作区。请参阅[协作](/zh/collaboration)和[自带服务器](/zh/server)。没有端到端加密：你的服务器可以读取聊天内容和文件。

## 构建块 {#building-blocks}

应用中的独立组成部分（频道列表、消息、编辑器、加入前屏幕、通话控制和通话舞台）可以单独放置，并建立在某个客户端或已挂载的句柄之上：参见[构建块](/zh/building-blocks)。

## 在线状态、默认值与助手 {#presence-defaults-and-the-assistant}

三项功能位于组件旁边，并在每个框架中读取同一个句柄或客户端：在线状态（`useTeamsCollaboration` 及其对应版本）、主题与语言的提供方，以及助手桥梁（`useTeamsAssistant`）。它们从各框架包中以各自的名称导出，并且 `createAssistantBridge` 由所有这些框架共用。Teams 没有加入或离开的操作。`theme` 属性通过 `setHostTheme` 应用到元素上。参见[协作、默认值与助手](/zh/host-features)。
