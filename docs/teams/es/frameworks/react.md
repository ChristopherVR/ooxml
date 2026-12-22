# React

`openteams-react-viewer` (peer: `react` 18 o posterior) te ofrece la interfaz completa como `<Teams />`, su handle imperativo en un `ref`, hooks de estado que siguen al espacio de trabajo montado, el cliente sin procesar como hooks y los [bloques de construcción](/es/building-blocks).

```bash
npm install openteams-react-viewer react
```

## El componente {#the-component}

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

Las props se aplican después de cada render y solo llegan al elemento los valores que cambian.
`<teams-app>` ocupa todo su contenedor, así que da una altura al contenedor.

### Props {#props}

| Prop          | Tipo                                                  | Notas                                                                                     |
| ------------- | ----------------------------------------------------- | ----------------------------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | La sala compartida. Por defecto `demo`.                                                   |
| `userName`    | `string`                                              | Nombre para mostrar.                                                                      |
| `userId`      | `string`                                              | Id estable; por defecto, uno recordado en este navegador.                                 |
| `locale`      | `string`                                              | `de`, `es`, `fr`, `zh-CN`, `ja`, `ko`; vacío o desconocido equivale al inglés.            |
| `config`      | `TeamsServerConfig \| null`                           | Ajustes del servidor; `null` los borra, y omitirlo mantiene la elección de la aplicación. |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | Adónde van los adjuntos.                                                                  |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Abre tú un tipo de archivo.                                                               |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | URL de páginas de visor para el panel de vista previa.                                    |
| `className`   | `string`                                              | Clases del elemento `<teams-app>` (su `<div>` anfitrión es `display: contents`).          |

### Eventos {#events}

| Prop             | Se llama con              | Cuándo                                                                     |
| ---------------- | ------------------------- | -------------------------------------------------------------------------- |
| `onReady`        | `({ user })`              | Un cliente se inició y conoce al usuario.                                  |
| `onOpenFile`     | `(detail, event)`         | Se abrió un adjunto; `event.preventDefault()` toma el control.             |
| `onConfigChange` | `({ config })`            | Se guardaron nuevos ajustes del servidor en la aplicación.                 |
| `onClientChange` | `({ client })`            | Un cliente se inició o se detuvo (`null`).                                 |
| `onStatusChange` | `({ status, mode })`      | Cambió el estado de la conexión.                                           |
| `onError`        | `({ kind, error })`       | Un cliente no pudo iniciarse (`start`) o falló su conexión (`connection`). |
| `onSignedIn`     | `({ userId, expiresAt })` | Alguien inició sesión (servidores con cuentas).                            |
| `onSignedOut`    | `({ userId })`            | La persona cerró sesión.                                                   |
| `onSessionEnded` | `({ userId })`            | El servidor terminó la sesión.                                             |

El contrato completo está en [Cómo funcionan los bindings](/es/bindings).

## El handle {#the-handle}

El `ref` es un `TeamsHandle`:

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

Miembros: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` y `focus()`. Antes del montaje, `client` es `null`, `getState()` devuelve
`undefined`, `disconnect`, `leaveCall` y `focus` no hacen nada, `send` rechaza y el resto lanza
`Teams is not mounted`.

Las versiones anteriores ponían el propio elemento `<teams-app>` en el `ref`; ahora es
`ref.current.element`, y `client` y `previewContent` siguen estando en el handle como antes.

## Estado que sigue a la interfaz {#state-that-follows-the-ui}

`useTeamsState(ref)` vuelve a renderizar con el estado del espacio de trabajo en pantalla, incluso
después de que el elemento inicie un cliente nuevo (otro servidor, un inicio de sesión). Lee la store
de estado compartida que lleva el handle (`useSyncExternalStore`), así que es `null` antes del
montaje y tras el desmontaje:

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

Llámalo en el componente que renderiza `<Teams ref>`. También acepta un cliente o cualquier fuente de
estado (`getState` y `subscribe`).

## Tus propios componentes: los hooks sin procesar {#your-own-ui-the-raw-hooks}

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

`useTeams` es `useTeamsClient` más `useTeamsState` (`useSyncExternalStore`). El cliente se recrea
cuando cambian el espacio de trabajo, el usuario o el servidor, y se destruye al desmontar; pasa
`null` para no conectar todavía. Las acciones se listan en [el cliente sin procesar](/es/api#the-raw-client).

## Bloques de construcción {#building-blocks}

```tsx
const teams = useRef<TeamsHandle>(null);
const blocks = useTeamsBuildingBlocks(teams);

<TeamsBlock blocks={blocks} kind="channels" />
<div ref={blocks.ref('composer')} />
```

`useTeamsBuildingBlocks(source, options)` recibe la `ref`, un handle o un cliente, y devuelve
`{ blocks, ref, client, state }`. Consulta [Bloques de construcción](/es/building-blocks).

## Limpieza {#cleanup}

Desmontar `<Teams>` elimina el elemento, que destruye su cliente, cierra las conexiones y sale de
cualquier llamada. `useTeamsClient` destruye su cliente al desmontarse, y los bloques de construcción
dejan de seguir a su fuente. Con StrictMode el montaje se ejecuta dos veces en desarrollo; es lo
esperado. Llama a `disconnect()` para desconectarte sin desmontar.

## Renderizado en el servidor {#server-rendering}

En el servidor `<Teams>` renderiza un `<div>` anfitrión vacío; el elemento se crea en el navegador
tras la hidratación. Los hooks devuelven `null` en el servidor.

## Colaboración {#collaboration}

Todos los que abren el mismo `workspaceId` contra el mismo servidor comparten un único espacio de
trabajo de Yjs: canales, mensajes, reacciones, mensajes fijados y archivos se sincronizan en directo,
la presencia muestra quién está en línea y escribiendo, y las llamadas son WebRTC entre pares con
señalización a través de tu servidor. Sin `config`, el modo local comparte el espacio de trabajo entre
pestañas de un mismo navegador. Consulta [Colaboración](/es/collaboration) y
[Aporta tu propio servidor](/es/server). OpenTeams no es Microsoft Teams, y no hay cifrado de extremo
a extremo: tu servidor puede leer el chat y los archivos.

La [demo de React](/demo-react/){target="_self"} es `demos/teams/react/src/App.tsx`.

## Presencia, valores predeterminados y asistente

`openteams-react-viewer` exporta `useTeamsCollaboration`, `useTeamsAssistant`, `OfficeDefaultsProvider`, `useOfficeDefaults`, `createAssistantBridge` y `useAssistantBridge`. Un proveedor da `theme` y `locale` a cada `<Teams>` que haya debajo, y una prop en `<Teams>` prevalece:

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

Consulta [Colaboración, valores predeterminados y asistente](/es/host-features) para las reglas y el asistente.
