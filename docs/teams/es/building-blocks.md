# Bloques de construcción

La aplicación completa es un único elemento, `<teams-app>`. Cuando quieras solo algunas de sus partes dentro de tu propio diseño, coloca sus piezas independientes por separado. Cada bloque es el mismo elemento `office-ui-*` que usa la aplicación, conectado al cliente exactamente como lo conecta la aplicación; así nada se reimplementa en tu framework, y el aspecto, el manejo del teclado y las traducciones coinciden con los de la aplicación.

| Bloque          | Elemento                  | Muestra                                                                                                | Actúa                                                                                                                             |
| --------------- | ------------------------- | ------------------------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------------------------------------------------- |
| `channels`      | `office-ui-channel-list`  | Canales con contadores de no leídos y el seleccionado.                                                 | Selecciona un canal; Nuevo canal (por defecto pide un nombre y lo crea).                                                          |
| `messages`      | `office-ui-chat-list`     | Publicaciones del canal seleccionado, contadores de respuestas, mensajes fijados, tarjetas de reunión. | Reaccionar, fijar, desfijar, responder, editar, abrir un hilo, eliminar (con confirmación), abrir adjuntos, unirse a una reunión. |
| `composer`      | `office-ui-chat-composer` | El cuadro de mensaje con el borrador, quién está escribiendo y las menciones @.                        | Enviar, conservar el borrador, cancelar una respuesta o una edición.                                                              |
| `prejoin`       | `office-ui-prejoin`       | La pantalla previa a la unión mientras se abre una llamada.                                            | Activar o desactivar cámara y micrófono, unirse, cancelar.                                                                        |
| `call-controls` | `office-ui-call-controls` | La barra de la llamada durante una llamada.                                                            | Micrófono, cámara, compartir pantalla, levantar la mano, salir; Chat y Personas llaman a tu handler.                              |
| `call`          | `office-ui-call-grid`     | Las miniaturas de vídeo de los participantes durante una llamada.                                      | (solo visualización)                                                                                                              |

Un bloque no muestra nada hasta que su fuente tiene un cliente, y los bloques de llamada no muestran nada fuera de una llamada (`prejoin` solo antes de unirse, los otros dos solo después).

## La fuente {#the-source}

Los bloques leen de una **fuente**:

- un cliente del núcleo (`createTeams`, o el hook sin procesar de tu binding): los bloques son toda tu interfaz;
- el handle de un binding de Teams montado (consulta [Cómo funcionan los bindings](/es/bindings#the-handle)): los bloques siguen la aplicación que está en pantalla, a través de cada cliente que inicie. Seleccionar un canal en un bloque lo abre también en la aplicación.

Los contenedores (hosts) pueden pasarse antes de que exista la fuente (una ref de framework a menudo se ejecuta antes de que se monte un `<Teams>` hermano); se completan en cuanto la fuente está definida.

## Opciones {#options}

| Opción            | Tipo                                  | Por defecto                                                             |
| ----------------- | ------------------------------------- | ----------------------------------------------------------------------- |
| `locale`          | `string`                              | Inglés. Las mismas etiquetas que la prop `locale`.                      |
| `onOpenFile`      | `(detail: OpenFileDetail) => void`    | Abre el enlace del adjunto en una pestaña nueva.                        |
| `onCreateChannel` | `() => void`                          | Pide un nombre en un cuadro de diálogo y crea el canal.                 |
| `onCallPanel`     | `(panel: 'chat' \| 'people') => void` | Nada: los paneles Chat y Personas de una llamada son tuyos.             |
| `onDeleteMessage` | `(messageId: string) => void`         | Pide confirmación en un cuadro de diálogo y después elimina el mensaje. |

## React

```tsx
import { useRef } from 'react';
import {
	Teams,
	TeamsBlock,
	useTeamsBuildingBlocks,
	type TeamsHandle,
} from 'openteams-react-viewer';

export function Layout() {
	const teams = useRef<TeamsHandle>(null);
	const blocks = useTeamsBuildingBlocks(teams, { locale: 'de' });
	return (
		<div className="layout">
			<TeamsBlock blocks={blocks} kind="channels" className="sidebar" />
			<Teams ref={teams} workspaceId="acme" userName="Ada" config={config} />
		</div>
	);
}
```

`useTeamsBuildingBlocks(source, options)` recibe un cliente, un handle o una `ref`, y devuelve
`{ blocks, ref, client, state }`. Usa `<TeamsBlock blocks kind className />`, o
`ref={blocks.ref('composer')}` en un elemento propio. Llámalo en el componente que renderiza
`<Teams ref>`.

## Vue

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { Teams, TeamsBlock, useTeamsBuildingBlocks, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
const blocks = useTeamsBuildingBlocks(teams, { locale: 'de' });
</script>

<template>
	<TeamsBlock :blocks="blocks" kind="channels" class="sidebar" />
	<Teams ref="teams" workspace-id="acme" user-name="Ada" :config="config" />
</template>
```

La fuente y las opciones pueden ser valores, refs o getters. El resultado tiene `blocks`, `ref`,
`state` (una ref superficial) y `client()`.

## Solid

```tsx
import { createSignal } from 'solid-js';
import {
	Teams,
	TeamsBlock,
	createTeamsBuildingBlocks,
	type TeamsHandle,
} from 'openteams-solid-viewer';

export function Layout() {
	const [teams, setTeams] = createSignal<TeamsHandle>();
	const blocks = createTeamsBuildingBlocks(teams);
	return (
		<>
			{TeamsBlock({ blocks, kind: 'channels', class: 'sidebar' })}
			<Teams ref={setTeams} workspaceId="acme" userName="Ada" config={config} />
		</>
	);
}
```

`createTeamsBuildingBlocks(source, options?)` recibe accesores y devuelve
`{ blocks, ref, state, client }`; `ref={blocks.ref('composer')}` funciona en tus propios elementos.

## Svelte

```svelte
<script lang="ts">
	import { onDestroy } from 'svelte';
	import Teams from 'openteams-svelte-viewer';
	import {
		teamsBlock,
		teamsBuildingBlocks,
		type TeamsHandle,
	} from 'openteams-svelte-viewer/runtime';

	let handle: TeamsHandle | undefined = $state();
	const blocks = teamsBuildingBlocks();
	$effect(() => blocks.setSource(handle ?? null));
	onDestroy(() => blocks.destroy());
</script>

<div class="sidebar" use:teamsBlock={{ blocks, kind: 'channels' }}></div>
<Teams bind:handle workspaceId="acme" userName="Ada" {config} />
```

## Angular

```ts
import { Component, ViewChild, type AfterViewInit, type OnDestroy } from '@angular/core';
import {
	TeamsBlockDirective,
	TeamsWorkspaceComponent,
	createTeamsBuildingBlocks,
} from 'openteams-angular-viewer';

@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent, TeamsBlockDirective],
	template: `
		<div class="sidebar" teamsBlock="channels" [teamsBlocks]="blocks"></div>
		<teams-workspace workspaceId="acme" userName="Ada" [config]="config" />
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

## JavaScript puro

```ts
import { createTeams, createTeamsBlocks } from 'openteams-vanilla-viewer';

const client = createTeams({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
const blocks = createTeamsBlocks(client, { locale: 'fr' });
const stopChannels = blocks.mount('channels', document.querySelector<HTMLElement>('#channels')!);
blocks.mount('messages', document.querySelector<HTMLElement>('#messages')!);
blocks.mount('composer', document.querySelector<HTMLElement>('#composer')!);

// más tarde
stopChannels(); // un bloque
blocks.destroy(); // todos ellos
client.destroy();
```

`createTeamsBlocks(source, options)` devuelve `mount(kind, host)`, `ref(kind)` (un callback estable
que recibe un contenedor o `null`), `setSource(source)`, `update(options)` y `destroy()`. Lo que
devuelve `mountTeams` también es una fuente.

## Lo que los bloques no cubren {#what-the-blocks-do-not-cover}

Los bloques son las piezas que funcionan por sí solas. El panel de hilo, los archivos, las pestañas de canal, los chats, el calendario, la actividad, los ajustes, el inicio de sesión y la vista previa de contenido solo existen en el `<teams-app>` completo; móntalo (puede estar junto a tus bloques) cuando los necesites. Los paneles Chat y Personas de una llamada los muestras tú (`onCallPanel`). Eliminar un mensaje pide confirmación en un cuadro de diálogo propio, salvo que pases `onDeleteMessage`.
