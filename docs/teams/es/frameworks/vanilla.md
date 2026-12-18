# JavaScript puro

`openteams-vanilla-viewer` no necesita ningún framework. Exporta `mountTeams`, el elemento `<teams-app>` (`TeamsApp`, registrado por `defineTeamsApp()`), `createTeams` en su versión sin procesar, `createTeamsBlocks` para los [bloques de construcción](/es/building-blocks) y `teamsStateSource`.

```bash
npm install openteams-vanilla-viewer
```

## Móntalo {#mount-it}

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

`update` reemplaza las props, incluidos los manejadores, así que pasa de nuevo todos los manejadores.
Las props y los eventos están listados en [Cómo funcionan los bindings](/es/bindings):
`onReady`, `onOpenFile(detail, event)`, `onConfigChange`, `onClientChange`, `onStatusChange`,
`onError`, `onSignedIn`, `onSignedOut` y `onSessionEnded`. `className` va en el elemento `<teams-app>`.

## El handle {#the-handle}

Lo que devuelve `mountTeams` es el `TeamsHandle` más `state`, `update` y `destroy`:

```ts
teams.element; // <teams-app>
teams.client; // el cliente del núcleo en marcha, o null
teams.getState(); // el estado en pantalla
const stop = teams.subscribe(() => render(teams.getState())); // sigue los reinicios del cliente
// La store de estado compartida que lee cada hook de framework; null tras destroy():
const off = teams.state.subscribe(() => render(teams.state.getSnapshot()));
teams.selectChannel(channelId);
await teams.send({ text: 'On my way' });
teams.startCall();
teams.leaveCall();
teams.disconnect(); // sin conexión hasta connect()
teams.connect();
teams.focus();
```

## Marcado simple {#plain-markup}

```ts
import { defineTeamsApp, teamsStateSource } from 'openteams-vanilla-viewer';

defineTeamsApp();
const app = document.querySelector('teams-app')!;
app.config = { mode: 'local', iceServers: [] };
app.addEventListener('teams-open-file', (event) => console.log(event.detail.url));
app.addEventListener('teams-error', (event) => console.warn(event.detail.error));
const state = teamsStateSource(app); // getState() y subscribe()
```

Consulta la [API del elemento](/es/api) para cada atributo, propiedad, método y evento, y
[Componente web](/es/frameworks/web-component) para páginas solo con marcado.

## El cliente sin procesar {#the-raw-client}

```ts
import { createTeams } from 'openteams-vanilla-viewer';

const teams = createTeams({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
const stop = teams.subscribe(() => render(teams.getState()));
teams.send({ text: 'hello' });
// más tarde: stop(); teams.destroy();
```

## Bloques de construcción {#building-blocks}

```ts
import { createTeamsBlocks } from 'openteams-vanilla-viewer';

const blocks = createTeamsBlocks(teams); // un handle montado o un cliente sin procesar
blocks.mount('channels', document.querySelector<HTMLElement>('#channels')!);
blocks.mount('composer', document.querySelector<HTMLElement>('#composer')!);
// más tarde: blocks.destroy();
```

## Limpieza {#cleanup}

`destroy()` deja de escuchar, libera `state` y elimina el elemento, que destruye su cliente, cierra las
conexiones y sale de cualquier llamada. Un cliente sin procesar necesita su propio `destroy()`; los
bloques de construcción necesitan `blocks.destroy()`.

## Colaboración {#collaboration}

Todos los que abren el mismo `workspaceId` contra el mismo servidor comparten un único espacio de
trabajo de Yjs: canales, mensajes, reacciones, mensajes fijados y archivos se sincronizan en directo,
la presencia muestra quién está en línea y escribiendo, y las llamadas son WebRTC entre pares con
señalización a través de tu servidor. Sin `config`, el modo local comparte el espacio de trabajo entre
pestañas de un mismo navegador. Consulta [Colaboración](/es/collaboration) y
[Aporta tu propio servidor](/es/server). No hay cifrado de extremo a extremo.

La [demo vanilla](/demo/){target="_self"} es `demos/teams/vanilla` en la raíz del repositorio: un
`<teams-app>` montado con `mountTeams` y unas pocas líneas de configuración.

## Presencia, valores predeterminados y asistente

`openteams-vanilla-viewer` exporta `createTeamsCollaboration`, `createTeamsAssistant`, el tipo `OfficeDefaults` y `createAssistantBridge`. Ambas funciones `createTeams...` reciben lo que devuelve `mountTeams`, un elemento `<teams-app>` o un cliente. No hay proveedor: reparte un único objeto de valores predeterminados en cada montaje.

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

Consulta [Colaboración, valores predeterminados y asistente](/es/host-features) para las reglas y el asistente.
