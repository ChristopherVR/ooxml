# 协作、默认值与助手

有三个功能位于 `<Teams>` 组件（或 `mountTeams`、`<teams-app>`）旁边。它们与[绑定的工作方式](/zh/bindings)中的句柄相同，或直接作用于原始客户端：

- **在线状态**：谁在工作区中、连接是否已建立，只读。
- **默认值**：由提供方（provider）交给其下方每个 Teams 组件的主题和语言。
- **助手**：一座桥梁，让你自己的模型列出频道、读取消息并起草消息。每份草稿都必须由本人批准后才会发布。

每项功能都位于框架包中，使用该框架自己的名称。该包不提供聊天面板，不包含模型提供方，并且这些功能不会发出任何网络请求。你的模型和服务器调用都由你自己的代码负责。

## 在线状态 {#presence}

`useTeamsCollaboration`（及其对应版本）返回以下状态。它是只读的，并会跟随屏幕上的工作区，包括元素启动新客户端之后：

| 字段       | 含义                                                                                              |
| ---------- | ------------------------------------------------------------------------------------------------- |
| `active`   | 有客户端运行时为 `true`，否则为 `false`。                                                         |
| `status`   | 连接状态：`disconnected`、`connecting`、`connected` 或 `error`。没有客户端运行时为 `off`。       |
| `mode`     | `local`（同一浏览器的标签页）或 `server`。没有客户端运行时为 `undefined`。                       |
| `people`   | 工作区中的所有人，包括此窗口。                                                                    |
| `peers`    | 除此窗口以外的所有人。                                                                            |
| `role`     | `moderator` 或 `member`。没有客户端运行时为 `undefined`。                                         |
| `readOnly` | 此窗口只能读取工作区时为 `true`。                                                                 |

Teams 没有可加入或离开的房间：工作区本质上就是共享的。因此没有 `join`、`leave` 或 `reconnect` 命令，也没有任何可以覆盖它们的协作属性。若要上线或下线，请使用句柄上的 `connect()` 和 `disconnect()`。卸载组件会移除其显示的在线状态；对同一 `workspaceId` 重新挂载后，在线状态会再次显示。

::: code-group

```tsx [React]
import { useRef } from 'react';
import { Teams, useTeamsCollaboration, type TeamsHandle } from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const presence = useTeamsCollaboration(teams);
// <p>{presence.status}, {presence.peers.length} others</p>
// <Teams ref={teams} workspaceId="acme" userName="Ada" />
```

```ts [Vue]
import { ref } from 'vue';
import { useTeamsCollaboration, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle | null>(null); // the template ref of <Teams ref="teams">
const presence = useTeamsCollaboration(teams); // ComputedRef: presence.value.status
```

```ts [Angular]
import { viewChild } from '@angular/core';
import { injectTeamsCollaboration, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

// In a component's field initialiser (an injection context)
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
```

```svelte [Svelte]
<script>
	import Teams from 'openteams-svelte-viewer';
	import { useTeamsCollaboration } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const presence = useTeamsCollaboration(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
<p>{presence.state.status}</p>
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { Teams, createTeamsCollaboration, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const presence = createTeamsCollaboration(teams); // presence().status
// <Teams ref={setTeams} workspaceId="acme" userName="Ada" />
```

```ts [原生 JS]
import { createTeamsCollaboration, mountTeams } from 'openteams-vanilla-viewer';

const mounted = mountTeams(container, { workspaceId: 'acme', userName: 'Ada' });
const presence = createTeamsCollaboration(mounted);
const stop = presence.subscribe(() => render(presence.getSnapshot()));
// Call stop() when you no longer show it.
```

:::

## 主题与语言默认值 {#theme-and-locale-defaults}

提供方会把 `theme` 和 `locale` 交给其下方的每个 Teams 组件。同一个提供方也服务于 Word、Excel 和 Visio 组件，它们读取相同的两个值（以及颜色，Teams 会忽略颜色）。

每个值的来源如下，首个匹配者生效：

1. 组件上的属性（`theme`、`locale`）。它优先于其他所有来源。
2. 最近的、设置了该值的提供方。
3. 对于 `theme`，为人员在设置对话框中保存的主题。对于 `locale`，为英语。

`theme` 的取值如下：

- `light` 或 `dark`：元素显示该主题。
- `auto`：元素跟随页面。令牌随后跟随系统配色方案，或页面的 `data-office-theme` 属性（参见[主题定制](/zh/theming)）。
- `undefined`（或提供方未设置该项）：重新应用人员保存的主题。

宿主设置 `theme` 期间，设置对话框中的选择仍会显示并保存。当宿主设置了不同的值时，宿主的值会再次生效。以相同值重新渲染时会保留人员的选择。更改该值会就地更新已挂载的元素：它不会被重新挂载，其连接也会保持不变。

提供方可以嵌套。嵌套的提供方会继承其未设置的项，而组件上的显式属性始终优先。Teams 没有颜色选项，因此提供方的 `themeColors` 在此处会被忽略。

::: code-group

```tsx [React]
import { OfficeDefaultsProvider, Teams } from 'openteams-react-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

```vue [Vue]
<script setup lang="ts">
import { computed, ref } from 'vue';
import { provideOfficeDefaults } from 'openteams-vue-viewer';

const theme = ref<'light' | 'dark' | 'auto'>('dark');
// Anything below this component gets the current value; a change reaches it in place.
provideOfficeDefaults(() => ({ theme: theme.value, locale: 'de' }));
</script>
```

```ts [Angular]
import { signal } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { provideOfficeDefaults } from 'openteams-angular-viewer';

export const theme = signal<'light' | 'dark' | 'auto'>('dark');

bootstrapApplication(App, {
	providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))],
});
```

```svelte [Svelte]
<script>
	import { setOfficeDefaults } from 'openteams-svelte-viewer/runtime';

	let theme = $state('dark');
	// Call it while the component initialises. The getter follows the $state.
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { OfficeDefaultsProvider, Teams } from 'openteams-solid-viewer';

const [theme] = createSignal<'light' | 'dark' | 'auto'>('dark');

<OfficeDefaultsProvider theme={theme()} locale="de">
	<Teams workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

```ts [原生 JS]
import { mountTeams, type OfficeDefaults } from 'openteams-vanilla-viewer';

// Vanilla has no tree: spread one object into each mount.
const shared: OfficeDefaults = { theme: 'dark', locale: 'de' };
const mounted = mountTeams(container, { ...shared, workspaceId: 'acme' });
mounted.update({ ...shared, workspaceId: 'acme', theme: 'light' }); // applied in place
```

:::

## 助手 {#the-assistant}

助手让你选择的模型与工作区协同工作。它有三个工具：

| 工具                  | 参数                                          | 作用                                                                             |
| --------------------- | --------------------------------------------- | -------------------------------------------------------------------------------- |
| `teams_list_channels` | 无                                            | 列出人员可见的频道和聊天：`id`、`name`、`kind`、`unread`。                       |
| `teams_read_messages` | `channelId`、`limit`（1 到 100，默认 30）     | 读取某个频道或聊天的最新消息。                                                   |
| `teams_draft_message` | `channelId`、`text`（最多 20,000 个字符）     | 提议一条消息。在人员批准之前，不会发布任何内容。                                 |

助手是一座桥梁。`describe()` 为你的模型返回函数调用规范。模型请求某个工具，然后你的代码调用 `call(name, { target, params })`。Teams 工作区的 target 默认为 `teams`；若要使用其他工作区，请在选项中传入 `id`。

```ts
const tools = await describe(); // give these to your model
const listed = await call('teams_list_channels', { target: 'teams', params: {} });
```

状态与命令如下：

- `pending`：等待决定的草稿，最早的在前。每项包含 `id`、`target`、`tool`、`params`、`format` 和 `result`。对于草稿，`result` 为 `{ channelId, channelName, text }`。Teams 没有 `before` 或 `after` 字段。
- `approve(id)`：以该人员的身份将草稿发布到其频道或聊天。提出该草稿的调用随后会以 `changed: true` 和新的 `messageId` 完成。
- `reject(id)`：丢弃草稿。该调用以 `discarded: true` 和 `changed: false` 完成。
- `mode`、`running`、`error` 和 `targets`（已打开的工作区）。

模式：

- `review`（默认）：草稿在 `pending` 中等待。
- `auto`：立即应用文档编辑，但 Teams 草稿仍需等待批准。人员必须批准每一份草稿。
- `read-only`：拒绝草稿，但读取仍然可用。收紧为 `read-only` 时，会拒绝所有待处理的内容。

`policy` 只能收回权限。请使用 `ooxml-core/ai` 中的 `normalizeAiPolicy` 构建它。Teams 工具需要启用策略功能 `teamsContext`。若未启用，该工作区不会提供给助手，调用会失败，并显示 `Teams content is not available to the assistant in this workspace.`。

卸载工作区，或卸载调用该 hook 的组件，都会拒绝所有待处理的内容。不会发布任何东西，待处理的调用会以 `discarded: true` 完成。

::: code-group

```tsx [React]
import { useRef } from 'react';
import { Teams, useTeamsAssistant, type TeamsHandle } from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const { pending, describe, call, approve, reject } = useTeamsAssistant(teams, { mode: 'review' });
// pending.map((draft) => <button onClick={() => approve(draft.id)}>Post</button>)
// <Teams ref={teams} workspaceId="acme" userName="Ada" />
```

```ts [Vue]
import { ref } from 'vue';
import { useTeamsAssistant, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle | null>(null);
const { state, describe, call, approve, reject } = useTeamsAssistant(teams);
// state.value.pending: the drafts waiting for a decision
```

```ts [Angular]
import { viewChild } from '@angular/core';
import { injectTeamsAssistant, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly assistant = injectTeamsAssistant(this.workspace, () => ({ mode: 'review' }));
// assistant.state().pending, assistant.approve(id)
```

```svelte [Svelte]
<script>
	import Teams from 'openteams-svelte-viewer';
	import { useTeamsAssistant } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const assistant = useTeamsAssistant(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
{#each assistant.state.pending as draft (draft.id)}
	<button onclick={() => assistant.approve(draft.id)}>Post</button>
{/each}
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { createTeamsAssistant, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const { state, describe, call, approve, reject } = createTeamsAssistant(teams);
// state().pending: the drafts waiting for a decision
```

```ts [原生 JS]
import { createTeamsAssistant, mountTeams } from 'openteams-vanilla-viewer';

const mounted = mountTeams(container, { workspaceId: 'acme', userName: 'Ada' });
const assistant = createTeamsAssistant({ mode: 'review' });
assistant.follow(mounted);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
// Call release() before the workspace is removed: it rejects what is pending.
```

:::

### 多个编辑器共用一个会话 {#one-chat-over-several-editors}

当页面同时有 Teams 工作区和 Word 或 Excel 编辑器时，请创建一座桥梁，并将其传给每个 hook。该桥梁随后会保存所有这些编辑器的待处理项。在每个框架中，桥梁都是同一个值：`createAssistantBridge(options?)`。使用框架自己的 hook 或状态函数读取它：

| 框架    | 创建桥梁                        | 读取方式                                        |
| ------- | ------------------------------- | ----------------------------------------------- |
| React   | `createAssistantBridge`（React） | `useAssistantBridge(bridge)`                    |
| Vue     | `createAssistantBridge`（Vue）   | `useAssistantBridge(bridge)`                    |
| Angular | `createAssistantBridge`         | 由 `injectTeamsAssistant` 返回的 `bridge`       |
| Svelte  | `createAssistantBridge`         | 由 `useTeamsAssistant` 返回的 `bridge`          |
| Solid   | `createAssistantBridge`         | `createAssistantBridgeState(bridge)`            |
| 原生 JS | `createAssistantBridge`         | `assistant.bridge`                              |

请在每个编辑器的选项中为其设置独立的 `id`。

## 这些功能不做什么 {#what-the-features-do-not-do}

- 没有聊天面板、没有模型，也没有提供方。助手只提供工具并保存草稿。
- 在线状态、默认值或助手都不发出网络请求。只有在人员批准后，消息才会通过工作区自身的连接发布。
- 已批准的草稿会发布一条消息。它不会重新打开文档，因此不会丢失撤销历史或选区。（对于 Word 和 Excel，已批准的编辑会重新打开文档；处于实时房间中的 Word 或 Excel 编辑器会拒绝助手编辑。Teams 两者都不涉及。）
- 在线状态不是加入或离开工作区的方式。它只显示屏幕上的工作区所拥有的内容。

另请参阅[框架指南](/zh/frameworks/react)、[元素 API](/zh/api)和[主题定制](/zh/theming)。
