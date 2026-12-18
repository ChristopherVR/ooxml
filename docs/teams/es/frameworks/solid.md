# Solid

`openteams-solid-viewer` (peer: `solid-js` 1.9) te ofrece la interfaz completa como `Teams`, su handle mediante un callback `ref`, una señal de estado que sigue al espacio de trabajo montado, el cliente sin procesar como señales y los [bloques de construcción](/es/building-blocks).

```bash
npm install openteams-solid-viewer solid-js
```

## El componente {#the-component}

`Teams(props)` es una función simple, así que el paquete no necesita transformación de JSX; úsalo como `<Teams />` o como `{Teams(props)}`:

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

Las props se vuelven a aplicar de forma reactiva (con `{Teams(...)}` usa getters para los valores
reactivos), y los manejadores se leen cuando se dispara el evento. `class` (o `className`) va en el
elemento `<teams-app>`; su `<div>` anfitrión es `display: contents`.

Props: `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers`, `embeds`
([tabla](/es/bindings#props)). Eventos: `onReady`, `onOpenFile(detail, event)`, `onConfigChange`,
`onClientChange`, `onStatusChange`, `onError`, `onSignedIn`, `onSignedOut`, `onSessionEnded`
([detalles](/es/bindings#events)).

## El handle {#the-handle}

El callback `ref` recibe un `TeamsHandle` una vez montado:

```tsx
import { createSignal } from 'solid-js';
import { Teams, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();

<>
	<button onClick={() => teams()?.startCall()}>Call</button>
	<Teams ref={setTeams} workspaceId="acme" userName="Ada" />
</>;
```

Miembros: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` y `focus()`. Las versiones anteriores devolvían el elemento `<teams-app>` desde
`Teams()`; ahora es el `<div>` anfitrión, y el elemento es `handle.element`.

## Estado que sigue a la interfaz {#state-that-follows-the-ui}

```tsx
import { createTeamsState } from 'openteams-solid-viewer';

const state = createTeamsState(teams); // Accessor<TeamsState | null>
// state()?.channels
```

`createTeamsState(source)` acepta un accesor de un handle, un cliente o cualquier fuente de estado. Un
handle se lee a través de la store de estado compartida que lleva: sigue a cada cliente que inicia el
elemento, y es `null` antes del montaje y tras el desmontaje. Se vuelve a suscribir cuando cambia el
accesor.

## Tu propia interfaz: la primitiva sin procesar {#your-own-ui-the-raw-primitive}

```tsx
import { createTeamsClient } from 'openteams-solid-viewer';

const { client, state } = createTeamsClient(() => ({ workspaceId: 'acme', user, config }));
// state()?.channels, client()?.send({ text: 'hi' })
```

El cliente se recrea cuando cambia `options()` y se destruye con su propietario.

## Bloques de construcción {#building-blocks}

```tsx
const blocks = createTeamsBuildingBlocks(teams);

{
	TeamsBlock({ blocks, kind: 'channels' });
}
<div ref={blocks.ref('composer')} />;
```

Consulta [Bloques de construcción](/es/building-blocks).

## Limpieza y renderizado en el servidor {#cleanup-and-server-rendering}

Al eliminar el propietario se quita el elemento, que destruye su cliente, cierra las conexiones y sale
de cualquier llamada; las primitivas se limpian con su propietario. En el servidor, `Teams` renderiza el
anfitrión vacío, que el navegador reclama durante la hidratación.

## Colaboración {#collaboration}

Todos los que abren el mismo `workspaceId` contra el mismo servidor comparten un único espacio de
trabajo de Yjs: canales, mensajes, reacciones, mensajes fijados y archivos se sincronizan en directo,
la presencia muestra quién está en línea y escribiendo, y las llamadas son WebRTC entre pares con
señalización a través de tu servidor. Sin `config`, el modo local comparte el espacio de trabajo entre
pestañas de un mismo navegador. Consulta [Colaboración](/es/collaboration) y
[Aporta tu propio servidor](/es/server). No hay cifrado de extremo a extremo.

La [demo de Solid](/demo-solid/){target="_self"} es `demos/teams/solid`.

## Presencia, valores predeterminados y asistente

`openteams-solid-viewer` exporta `createTeamsCollaboration`, `createTeamsAssistant`, `OfficeDefaultsProvider`, `useOfficeDefaults`, `createAssistantBridge` y `createAssistantBridgeState`. Un proveedor da `theme` y `locale` a cada `Teams` que haya debajo, y una prop en `Teams` prevalece:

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

Consulta [Colaboración, valores predeterminados y asistente](/es/host-features) para las reglas y el asistente.
