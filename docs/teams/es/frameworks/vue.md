# Vue 3

`openteams-vue-viewer` (peer: `vue` 3.4 o posterior) te ofrece la interfaz completa como `<Teams>`, su handle imperativo en la ref de plantilla, un composable de estado que sigue al espacio de trabajo montado, el cliente sin procesar como composable y los [bloques de construcción](/es/building-blocks).

```bash
npm install openteams-vue-viewer vue
```

## El componente {#the-component}

```vue
<script setup lang="ts">
import { Teams } from 'openteams-vue-viewer';

const config = {
	mode: 'server' as const,
	syncUrl: 'wss://teams.example.com/sync',
	signalingUrl: 'wss://teams.example.com/signal',
	iceServers: [{ urls: 'stun:stun.example.com:3478' }],
};
</script>

<template>
	<div style="height: 100vh">
		<Teams
			workspace-id="acme"
			user-name="Ada"
			:config="config"
			@error="({ kind, error }) => console.warn(kind, error.message)"
			@open-file="(detail, event) => console.log(detail.url)"
		/>
	</div>
</template>
```

### Props {#props}

`workspaceId`, `userName`, `userId`, `locale`, `config` (`null` borra los ajustes del servidor; omítelo
para mantener la elección de la aplicación), `uploadFile`, `openers` y `embeds`; consulta
[la tabla de props](/es/bindings#props). Un `class` se propaga y se refleja en el elemento
`<teams-app>` (su `<div>` anfitrión es `display: contents`).

### Eventos {#events}

| Emit            | Argumentos              | Cuándo                                                                     |
| --------------- | ----------------------- | -------------------------------------------------------------------------- |
| `ready`         | `{ user }`              | Un cliente se inició y conoce al usuario.                                  |
| `open-file`     | `(detail, event)`       | Se abrió un adjunto; `event.preventDefault()` toma el control.             |
| `config-change` | `{ config }`            | Se guardaron nuevos ajustes del servidor en la aplicación.                 |
| `client-change` | `{ client }`            | Un cliente se inició o se detuvo (`null`).                                 |
| `status-change` | `{ status, mode }`      | Cambió el estado de la conexión.                                           |
| `error`         | `{ kind, error }`       | Un cliente no pudo iniciarse (`start`) o falló su conexión (`connection`). |
| `signed-in`     | `{ userId, expiresAt }` | Alguien inició sesión (servidores con cuentas).                            |
| `signed-out`    | `{ userId }`            | La persona cerró sesión.                                                   |
| `session-ended` | `{ userId }`            | El servidor terminó la sesión.                                             |

## El handle {#the-handle}

La ref de plantilla es un `TeamsHandle`:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { Teams, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
</script>

<template>
	<button @click="teams?.startCall()">Call</button>
	<button @click="teams?.send({ text: 'On my way' })">Post</button>
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

Miembros: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` y `focus()`. Antes del montaje `element` vale `undefined` (las plantillas
leen las refs pronto), `client` es `null`, `send` rechaza y los métodos que necesitan el elemento
lanzan `Teams is not mounted`. `element` era el único miembro antes; sigue funcionando.

## Estado que sigue a la interfaz {#state-that-follows-the-ui}

```ts
import { computed, ref } from 'vue';
import { useTeamsState, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
const state = useTeamsState(teams); // ShallowRef<TeamsState | null>
const unread = computed(() => state.value?.channels.reduce((n, c) => n + c.unread, 0) ?? 0);
```

`useTeamsState` acepta la ref de plantilla, un cliente o cualquier fuente de estado (un valor, una ref
o un getter). Con la ref de plantilla lee la store de estado compartida que lleva el handle: sigue a
cada cliente que inicia el elemento, es `null` antes del montaje y tras el desmontaje, y se detiene
con su ámbito.

## Tu propia interfaz: el composable sin procesar {#your-own-ui-the-raw-composable}

```ts
import { useTeams } from 'openteams-vue-viewer';

const { client, state } = useTeams(() => ({ workspaceId: 'acme', user, config }));
// state.value?.channels, client.value?.send({ text: 'hi' })
```

`options` puede ser un valor, una ref o un getter; el cliente se recrea cuando cambia y se destruye
con su ámbito. `client` y `state` son refs superficiales.

## Bloques de construcción {#building-blocks}

```vue
<script setup lang="ts">
const teams = ref<TeamsHandle>();
const blocks = useTeamsBuildingBlocks(teams);
</script>

<template>
	<TeamsBlock :blocks="blocks" kind="channels" />
	<div :ref="blocks.ref('composer')" />
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

Consulta [Bloques de construcción](/es/building-blocks).

## Limpieza {#cleanup}

Desmontar `<Teams>` elimina el elemento, que destruye su cliente, cierra las conexiones y sale de
cualquier llamada. `useTeams`, `useTeamsState` y `useTeamsBuildingBlocks` se limpian con su ámbito de
efectos. Llama a `disconnect()` para desconectarte sin desmontar.

## Colaboración {#collaboration}

Todos los que abren el mismo `workspaceId` contra el mismo servidor comparten un único espacio de
trabajo de Yjs: canales, mensajes, reacciones, mensajes fijados y archivos se sincronizan en directo,
la presencia muestra quién está en línea y escribiendo, y las llamadas son WebRTC entre pares con
señalización a través de tu servidor. Sin `config`, el modo local comparte el espacio de trabajo entre
pestañas de un mismo navegador. Consulta [Colaboración](/es/collaboration) y
[Aporta tu propio servidor](/es/server). No hay cifrado de extremo a extremo: tu servidor puede leer
el chat y los archivos.

La [demo de Vue](/demo-vue/){target="_self"} es `demos/teams/vue`.

## Presencia, valores predeterminados y asistente

`openteams-vue-viewer` exporta `useTeamsCollaboration` (un `ComputedRef`), `useTeamsAssistant`, `OfficeDefaultsProvider`, `provideOfficeDefaults`, `useOfficeDefaults`, `createAssistantBridge` y `useAssistantBridge`. Un proveedor da `theme` y `locale` a cada `<Teams>` que haya debajo, y una prop en `<Teams>` prevalece:

```ts
import { ref } from 'vue';
import {
	provideOfficeDefaults,
	useTeamsCollaboration,
	type TeamsHandle,
} from 'openteams-vue-viewer';

const theme = ref<'light' | 'dark' | 'auto'>('dark');
provideOfficeDefaults(() => ({ theme: theme.value, locale: 'de' })); // en el setup del padre
const teams = ref<TeamsHandle | null>(null); // <Teams ref="teams" ... />
const presence = useTeamsCollaboration(teams); // presence.value.status
```

Consulta [Colaboración, valores predeterminados y asistente](/es/host-features) para las reglas y el asistente.
