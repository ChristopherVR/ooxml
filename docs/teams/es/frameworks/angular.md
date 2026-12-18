# Angular

`openteams-angular-viewer` (peer: `@angular/core` 17.3 o posterior) te ofrece un componente standalone `<teams-workspace>` que además es el handle imperativo y lleva una señal `state`, un `TeamsService` inyectable y la directiva `teamsBlock` para los [bloques de construcción](/es/building-blocks).

```bash
npm install openteams-angular-viewer
```

El paquete es un módulo ES empaquetado con sus decoradores aplicados en tiempo de ejecución, así que la aplicación que lo consume necesita el compilador JIT de Angular.

## El componente {#the-component}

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

Las entradas y salidas son señales de Angular (`input()`, `output()`), así que las plantillas las enlazan como siempre (`[workspaceId]`, `(openFile)`), pero el código no puede asignar una entrada como propiedad: pasa los valores desde la plantilla (o con `setInput` sobre un `ComponentRef`).

Entradas: `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers`, `embeds`
([tabla](/es/bindings#props)) y `className` (clases del elemento `<teams-app>`, que va dentro de un
`<div>` con `display: contents`; un atributo `class` normal da estilo al host `<teams-workspace>`).

| Salida         | Emite                   | Cuándo                                                                     |
| -------------- | ----------------------- | -------------------------------------------------------------------------- |
| `ready`        | `{ user }`              | Un cliente se inició y conoce al usuario.                                  |
| `openFile`     | `{ detail, event }`     | Se abrió un adjunto; `event.preventDefault()` toma el control.             |
| `configChange` | `{ config }`            | Se guardaron nuevos ajustes del servidor en la aplicación.                 |
| `clientChange` | `{ client }`            | Un cliente se inició o se detuvo (`null`).                                 |
| `statusChange` | `{ status, mode }`      | Cambió el estado de la conexión.                                           |
| `error`        | `{ kind, error }`       | Un cliente no pudo iniciarse (`start`) o falló su conexión (`connection`). |
| `signedIn`     | `{ userId, expiresAt }` | Alguien inició sesión (servidores con cuentas).                            |
| `signedOut`    | `{ userId }`            | La persona cerró sesión.                                                   |
| `sessionEnded` | `{ userId }`            | El servidor terminó la sesión.                                             |

Las salidas de Angular transportan un solo valor, así que `openFile` emite `{ detail, event }` donde
los demás bindings llaman a `onOpenFile(detail, event)`.

## El handle y la señal de estado {#the-handle-and-the-state-signal}

El componente es un `TeamsHandle`; llega a él con `viewChild` (o `@ViewChild`). Su propiedad `handle`
contiene los mismos miembros en un único objeto plano, práctico para pasarlo:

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

Miembros: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` y `focus()`. Antes de `ngAfterViewInit`, `client` es `null` y las llamadas
que necesitan el elemento lanzan `Teams is not mounted`.

`state` es una señal de Angular de solo lectura con el espacio de trabajo en pantalla, reflejada desde
la store de estado compartida del binding: sigue a cada cliente que inicia el elemento y es `null`
antes del montaje, mientras no hay cliente en marcha y tras destruirlo. Úsala en `computed()` y
`effect()` como cualquier otra señal.

## El servicio {#the-service}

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

`client` y `state` son señales de solo lectura. `connect(options)` crea y posee un cliente;
`follow(source)` sigue en su lugar a un cliente o a un `<teams-workspace>` que no posee (su estado y su
cliente siguen al espacio de trabajo en pantalla, a través de la store que lleva el componente; por eso
puede llamarse antes de que el componente se monte, y sigue activo cuando el componente se vuelve a
montar). `disconnect()` (también se llama al destruir) libera el cliente que posee o deja de seguir.

## Bloques de construcción {#building-blocks}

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

Consulta [Bloques de construcción](/es/building-blocks).

## Limpieza {#cleanup}

Destruir el componente detiene sus escuchas; el elemento sale del DOM junto con la vista, lo que destruye
su cliente, cierra las conexiones y sale de cualquier llamada. `TeamsService` se desconecta al
destruirse; destruye los bloques de construcción en `ngOnDestroy`. Llama a `disconnect()` para
desconectarte sin destruir el componente.

## Colaboración {#collaboration}

Todos los que abren el mismo `workspaceId` contra el mismo servidor comparten un único espacio de
trabajo de Yjs: canales, mensajes, reacciones, mensajes fijados y archivos se sincronizan en directo,
la presencia muestra quién está en línea y escribiendo, y las llamadas son WebRTC entre pares con
señalización a través de tu servidor. Sin `config`, el modo local comparte el espacio de trabajo entre
pestañas de un mismo navegador. Consulta [Colaboración](/es/collaboration) y
[Aporta tu propio servidor](/es/server). No hay cifrado de extremo a extremo.

La [demo de Angular](/demo-angular/){target="_self"} es `demos/teams/angular`.

## Presencia, valores predeterminados y asistente

`openteams-angular-viewer` exporta `injectTeamsCollaboration`, `injectTeamsAssistant`, `provideOfficeDefaults`, `injectOfficeDefaults`, `createAssistantBridge` y los tipos. Pasa el `viewChild` de `TeamsWorkspaceComponent` a los inyectores. Un proveedor da `theme` y `locale` a cada espacio de trabajo que haya debajo, y la entrada `theme` del componente prevalece:

```ts
import { viewChild } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { injectTeamsCollaboration, provideOfficeDefaults, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

bootstrapApplication(App, { providers: [provideOfficeDefaults({ theme: 'dark', locale: 'de' })] });

// En el inicializador de campos de un componente
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
```

Consulta [Colaboración, valores predeterminados y asistente](/es/host-features) para las reglas y el asistente.
