# Svelte

`openteams-svelte-viewer` (peer: `svelte` 5) incluye `Teams.svelte` como código fuente (la exportación por defecto), junto a un runtime empaquetado, `openteams-svelte-viewer/runtime`, que contiene los helpers de estado y de bloques de construcción, y el store sin procesar.

```bash
npm install openteams-svelte-viewer svelte
```

## El componente {#the-component}

```svelte
<script>
	import Teams from 'openteams-svelte-viewer';

	const config = {
		mode: 'server',
		syncUrl: 'wss://teams.example.com/sync',
		signalingUrl: 'wss://teams.example.com/signal',
		iceServers: [{ urls: 'stun:stun.example.com:3478' }],
	};
</script>

<div style="height: 100vh">
	<Teams
		workspaceId="acme"
		userName="Ada"
		{config}
		onerror={({ kind, error }) => console.warn(kind, error.message)}
		onopenfile={(detail, event) => console.log(detail.url)}
	/>
</div>
```

Props: `workspaceId`, `userName`, `userId`, `locale`, `config`, `uploadFile`, `openers`, `embeds`
([tabla](/es/bindings#props)). `class` (o `className`) va en el elemento `<teams-app>`; su `<div>`
anfitrión es `display: contents`.

Los callbacks aceptan la grafía de Svelte o la compartida: `onready` u `onReady`, `onopenfile` u
`onOpenFile` (`(detail, event)`), `onconfigchange`, `onclientchange`, `onstatuschange`, `onerror`,
`onsignedin`, `onsignedout` y `onsessionended` ([detalles](/es/bindings#events)).

## El handle {#the-handle}

`bind:handle` entrega el `TeamsHandle` una vez montado (y `undefined` tras el desmontaje):

```svelte
<script lang="ts">
	import Teams from 'openteams-svelte-viewer';
	import type { TeamsHandle } from 'openteams-svelte-viewer/runtime';

	let handle: TeamsHandle | undefined = $state();
</script>

<button onclick={() => handle?.startCall()}>Call</button>
<Teams bind:handle workspaceId="acme" userName="Ada" />
```

`bind:this` también funciona: el componente exporta `getHandle()`, `getStateStore()`, `getClient()`,
`getElement()`, `getState()`, `subscribe()`, `connect()`, `disconnect()`, `selectChannel()`, `send()`,
`startCall()`, `leaveCall()`, `previewContent()` y `focus()`.

## Estado que sigue a la interfaz {#state-that-follows-the-ui}

`bind:state` entrega el estado del espacio de trabajo en pantalla como un valor simple que las runes
siguen: sigue a cada cliente que inicia el elemento y es `null` antes del montaje, mientras no hay
cliente en marcha y tras el desmontaje.

```svelte
<script lang="ts">
	import Teams from 'openteams-svelte-viewer';
	import type { TeamsState } from 'openteams-svelte-viewer/runtime';

	let state: TeamsState | null = $state(null);
	const unread = $derived(state?.channels.reduce((n, c) => n + c.unread, 0) ?? 0);
</script>

<p>{unread} unread</p>
<Teams bind:state workspaceId="acme" userName="Ada" />
```

Fuera del componente, `teamsState(source)` es un store de Svelte sobre un handle (su store de estado
compartida), un cliente o cualquier fuente de estado. Usa `$store` en el marcado, o `fromStore` con runes:

```svelte
<script lang="ts">
	import { fromStore } from 'svelte/store';
	import { teamsState } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const state = $derived(handle ? fromStore(teamsState(handle)) : null);
</script>

{#each state?.current?.channels ?? [] as channel}
	<span>{channel.name} ({channel.unread})</span>
{/each}
```

Con `bind:this`, `getStateStore()` devuelve la misma store para ese componente.

## Tu propia interfaz: el store sin procesar {#your-own-ui-the-raw-store}

```svelte
<script>
	import { teamsStore } from 'openteams-svelte-viewer/runtime';

	const teams = teamsStore({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
</script>

{#each $teams?.channels ?? [] as channel}
	<button onclick={() => teams.client()?.select(channel.id)}># {channel.name}</button>
{/each}
```

El cliente vive mientras el store tenga suscriptores; sus acciones están en `teams.client()`.

## Bloques de construcción {#building-blocks}

```svelte
<script lang="ts">
	import { onDestroy } from 'svelte';
	import { teamsBlock, teamsBuildingBlocks } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const blocks = teamsBuildingBlocks();
	$effect(() => blocks.setSource(handle ?? null));
	onDestroy(() => blocks.destroy());
</script>

<div use:teamsBlock={{ blocks, kind: 'channels' }}></div>
<Teams bind:handle workspaceId="acme" userName="Ada" />
```

Consulta [Bloques de construcción](/es/building-blocks).

## Limpieza {#cleanup}

Destruir el componente elimina el elemento, que destruye su cliente, cierra las conexiones y sale de
cualquier llamada. Un cliente de `teamsStore` se destruye cuando se va su último suscriptor; llama a
`destroy()` de los bloques de construcción en `onDestroy`. Llama a `disconnect()` para desconectarte
sin desmontar.

## Colaboración {#collaboration}

Todos los que abren el mismo `workspaceId` contra el mismo servidor comparten un único espacio de
trabajo de Yjs: canales, mensajes, reacciones, mensajes fijados y archivos se sincronizan en directo,
la presencia muestra quién está en línea y escribiendo, y las llamadas son WebRTC entre pares con
señalización a través de tu servidor. Sin `config`, el modo local comparte el espacio de trabajo entre
pestañas de un mismo navegador. Consulta [Colaboración](/es/collaboration) y
[Aporta tu propio servidor](/es/server). No hay cifrado de extremo a extremo.

La [demo de Svelte](/demo-svelte/){target="_self"} es `demos/teams/svelte`.

## Presencia, valores predeterminados y asistente

Los hooks y los valores predeterminados vienen de la entrada `/runtime`, `openteams-svelte-viewer/runtime`: funcionan con los getters de runes. `setOfficeDefaults` da `theme` y `locale` a cada `Teams` que haya debajo del componente que lo llama, y una prop en `Teams` prevalece. `setOfficeDefaults` y `getOfficeDefaults` tienen los mismos nombres en todos los productos Svelte.

```svelte
<script>
	import Teams from 'openteams-svelte-viewer';
	import { setOfficeDefaults, useTeamsCollaboration } from 'openteams-svelte-viewer/runtime';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));

	let handle = $state();
	const presence = useTeamsCollaboration(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
<p>{presence.state.status}</p>
```

Consulta [Colaboración, valores predeterminados y asistente](/es/host-features) para las reglas y el asistente.
