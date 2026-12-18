# Angular

`openteams-angular-viewer`（对等依赖：`@angular/core` 17.3 或更高版本）提供一个独立的 `<teams-workspace>` 组件，它同时也是命令式句柄，并带有 `state` 信号；另有可注入的 `TeamsService`，以及用于[构建块](/zh/building-blocks)的 `teamsBlock` 指令。

```bash
npm install openteams-angular-viewer
```

该包是一个已打包的 ES 模块，其装饰器在运行时应用，因此使用它的应用需要 Angular 的 JIT 编译器。

## 组件 {#the-component}

```ts
import { Component } from '@angular/core';
import { TeamsWorkspaceComponent, type TeamsErrorDetail } from 'openteams-angular-viewer';

@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent],
	template: `<teams-workspace
		workspaceId="acme"
		userName="Ada"
		[config]="config"
		(error)="onError($event)"
		(openFile)="onOpen($event.detail, $event.event)"
	/>`,
})
export class WorkspaceComponent {
	config = {
		mode: 'server' as const,
		syncUrl: 'wss://teams.example.com/sync',
		signalingUrl: 'wss://teams.example.com/signal',
		iceServers: [{ urls: 'stun:stun.example.com:3478' }],
	};
	onError({ kind, error }: TeamsErrorDetail) {
		console.warn(kind, error.message);
	}
	onOpen(detail: { url: string | undefined }, event: Event) {
		console.log(detail.url);
	}
}
```

输入和输出都是 Angular 的信号输入与输出（`input()`、`output()`），因此模板可以照常绑定它们（`[workspaceId]`、`(openFile)`），但代码不能把输入当作属性直接赋值：请通过模板传值（或在 `ComponentRef` 上使用 `setInput`）。

输入包括：`workspaceId`、`userName`、`userId`、`locale`、`config`、`uploadFile`、`openers`、`embeds`（[属性表](/zh/bindings#props)）以及 `className`（`<teams-app>` 元素的类名，该元素位于 `display: contents` 的 `<div>` 中；普通的 `class` 属性则为 `<teams-workspace>` 宿主设置样式）。

| 输出           | 发出的值                | 触发时机                                                  |
| -------------- | ----------------------- | --------------------------------------------------------- |
| `ready`        | `{ user }`              | 客户端已启动并知道用户。                                  |
| `openFile`     | `{ detail, event }`     | 附件已被打开；调用 `event.preventDefault()` 即可接管。    |
| `configChange` | `{ config }`            | 应用中保存了新的服务器设置。                              |
| `clientChange` | `{ client }`            | 客户端已启动或已停止（`null`）。                          |
| `statusChange` | `{ status, mode }`      | 连接状态已改变。                                          |
| `error`        | `{ kind, error }`       | 客户端无法启动（`start`），或其连接失败（`connection`）。 |
| `signedIn`     | `{ userId, expiresAt }` | 有人登录（服务器需要账户）。                              |
| `signedOut`    | `{ userId }`            | 该用户已登出。                                            |
| `sessionEnded` | `{ userId }`            | 服务器结束了会话。                                        |

Angular 的输出只携带一个值，因此 `openFile` 发出的是 `{ detail, event }`，而其他绑定调用的是 `onOpenFile(detail, event)`。

## 句柄与状态信号 {#the-handle-and-the-state-signal}

该组件即 `TeamsHandle`；可通过 `viewChild`（或 `@ViewChild`）获取它。其 `handle` 属性以一个普通对象的形式保存相同的成员，便于传递：

```ts
@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent],
	template: `
		<button (click)="teams().startCall()">Call</button>
		<span>{{ teams().state()?.channels?.length }} channels</span>
		<teams-workspace workspaceId="acme" userName="Ada" />
	`,
})
export class Shell {
	readonly teams = viewChild.required(TeamsWorkspaceComponent);
}
```

成员包括：`element`、`client`、`getState()`、`subscribe(listener)`、`connect()`、`disconnect()`、`selectChannel(id)`、`send(input)`、`startCall(channelId?)`、`leaveCall()`、`previewContent(detail)` 和 `focus()`。在 `ngAfterViewInit` 之前，`client` 为 `null`，需要元素的调用则抛出 `Teams is not mounted`。

`state` 是只读的 Angular 信号，反映屏幕上工作区的状态，由绑定的共享状态存储镜像而来：它会跟随元素启动的每个客户端，在挂载前、没有客户端运行时以及销毁后为 `null`。可像任何信号一样在 `computed()` 和 `effect()` 中使用它。

## 服务 {#the-service}

```ts
import { TeamsService } from 'openteams-angular-viewer';

@Component({ providers: [TeamsService], template: `...` })
export class Panel {
	constructor(readonly teams: TeamsService) {
		teams.connect({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
	}
}
// template: teams.state()?.channels, teams.client()?.send({ text: 'hi' })
```

`client` 和 `state` 是只读信号。`connect(options)` 会创建并持有一个客户端；`follow(source)` 则改为跟随一个它并不持有的客户端或 `<teams-workspace>`（其状态和客户端会跟随屏幕上的工作区，通过组件携带的存储实现，因此可以在组件挂载之前调用，并在组件重新挂载后继续跟随）。`disconnect()`（销毁时也会调用）会释放它持有的客户端，或停止跟随。

## 构建块 {#building-blocks}

```ts
@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent, TeamsBlockDirective],
	template: `
		<div teamsBlock="channels" [teamsBlocks]="blocks"></div>
		<teams-workspace workspaceId="acme" userName="Ada" />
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

参见[构建块](/zh/building-blocks)。

## 清理 {#cleanup}

销毁组件会停止其监听器；元素随视图一同离开 DOM，并销毁其客户端、关闭连接并离开任何通话。`TeamsService` 在销毁时断开连接；请在 `ngOnDestroy` 中销毁构建块。调用 `disconnect()` 可在不销毁组件的情况下离线。

## 协作 {#collaboration}

针对同一服务器打开相同 `workspaceId` 的每个人都共享同一个 Yjs 工作区：频道、消息、表情回应、置顶和文件实时同步，在线状态显示谁在线、正在输入，通话则通过你的服务器进行信令交换、以点对点 WebRTC 方式进行。没有 `config` 时，本地模式会在同一浏览器的标签页之间共享工作区。请参阅[协作](/zh/collaboration)和[自带服务器](/zh/server)。没有端到端加密。

[Angular 演示](/demo-angular/){target="_self"}的代码位于 `demos/teams/angular`。

## 在线状态、默认值与助手 {#presence-defaults-and-the-assistant}

`openteams-angular-viewer` 导出 `injectTeamsCollaboration`、`injectTeamsAssistant`、`provideOfficeDefaults`、`injectOfficeDefaults`、`createAssistantBridge` 以及相关类型。将 `TeamsWorkspaceComponent` 的 `viewChild` 传给注入函数。提供方会为其下方的每个工作区提供 `theme` 和 `locale`，而组件上的 `theme` 输入优先：

```ts
import { viewChild } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { injectTeamsCollaboration, provideOfficeDefaults, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

bootstrapApplication(App, { providers: [provideOfficeDefaults({ theme: 'dark', locale: 'de' })] });

// 在组件的字段初始化器中
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
```

规则和助手的说明参见[协作、默认值与助手](/zh/host-features)。
