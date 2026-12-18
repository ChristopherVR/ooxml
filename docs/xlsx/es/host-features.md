# Colaboración, valores por defecto y asistente

Cada paquete de framework ofrece a su aplicación tres utilidades junto al editor:

- **Hooks de colaboración** informan de quién está en la sala y permiten que su propio botón Compartir se una a ella o salga de ella.
- **Un proveedor de valores por defecto** define el tema, los colores y el idioma de todos los editores que tiene debajo.
- **Un puente del asistente** sirve las herramientas del libro a un modelo propio y retiene cada edición hasta que una persona la aprueba.

Las utilidades funcionan a través del elemento del editor. El paquete no incluye ningún panel de chat, no incluye ningún proveedor de modelos y no hace ninguna petición de red para el asistente. Compartir solo se comunica con el servidor que usted indique, como en la página de [colaboración](/es/collaboration).

## Hooks de colaboración

Cada framework tiene una única llamada para el editor que monta. Devuelve el estado de la sala y tres comandos: `join(options)`, `leave()` y `reconnect()`.

| Framework | Llamada                                                                    |
| --------- | -------------------------------------------------------------------------- |
| React     | `useExcelCollaboration(ref)`                                               |
| Vue       | `useExcelCollaboration(editor)`, con `editor` una ref de plantilla         |
| Solid     | `createExcelCollaboration(handle)`, con `handle` el valor de `editorRef`   |
| Angular   | `injectExcelCollaboration(editor)`, con `editor` una signal de `viewChild` |
| Svelte    | `useExcelCollaboration(() => editor?.element)` desde `/runtime`            |
| Vanilla   | `createExcelCollaboration()`, y después `follow(editor)`                   |

El estado tiene estos campos:

- `active`, `roomId`, `status` y `synced`: la sala, tal como la informa el editor. `active` es false cuando el editor no está compartido.
- `people`: todas las personas de la sala, primero esta ventana. `peers` excluye esta ventana.
- `owner`: quién tiene la sala: `prop` (la prop `collaboration`), `join` (su llamada), `editor` (la persona, desde el cuadro Compartir) o `none`.
- `mounted` y `joining`: si el editor está en la página, y si hay un `join` en espera.
- `error`: por qué falló el último `join`, o por qué dejó de compartirse. Un `join` fallido además rechaza su promesa.

Los comandos:

- `join(options)` comparte el documento en una sala. Su promesa se resuelve cuando la sala está abierta. Puede llamarse antes de que se monte el editor: espera a que el editor exista.
- `leave()` termina una sala que abrió `join`, o una que la persona inició desde el diálogo Compartir (propietario `editor`). Devuelve false cuando no hay tal sala o cuando la prop `collaboration` la contiene.
- `reconnect()` reinicia la conexión y conserva el documento. Devuelve false cuando el editor no está compartido.

Las reglas:

- **La prop `collaboration` tiene prioridad.** Mientras la prop tiene una sala, `join` se rechaza y la prop no se modifica. Una prop establecida después de un `join` toma el control de la sala. Borrar la prop no devuelve la sala unida.
- **Un editor remontado vuelve a unirse.** Remontar no termina el join.
- **El manejador de los bloques de construcción también funciona.** Pase el manejador (`handle: ref` en las opciones de `useViewerBuildingBlocks`) y los ganchos siguen su lienzo a través del montaje, el desmontaje y el nuevo montaje.
- **Desmontar el componente que llama al hook no abandona la sala.** Cerrar un panel lateral no detiene la compartición. Desmontar el editor sí la detiene.
- **`join` acepta las mismas opciones que la prop `collaboration`**, como `roomId`, `serverUrl` y `user`. Sin `serverUrl`, la compartición solo funciona entre ventanas del mismo navegador.

React:

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useExcelCollaboration,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	const sharing = useExcelCollaboration(editor);
	return (
		<>
			<button onClick={() => void sharing.join({ roomId: 'budget-2026' })}>
				{sharing.active ? 'Compartido' : 'Compartir'}
			</button>
			<SpreadsheetEditor ref={editor} src="/files/budget.xlsx" />
		</>
	);
}
```

Vue:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useExcelCollaboration, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const sharing = useExcelCollaboration(editor);
</script>

<template>
	<button @click="sharing.join({ roomId: 'budget-2026' })">
		{{ sharing.state.value.active ? 'Compartido' : 'Compartir' }}
	</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Solid:

```tsx
import { createSignal } from 'solid-js';
import { createExcelCollaboration, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Budget() {
	const [handle, setHandle] = createSignal<EditorHandle>();
	const sharing = createExcelCollaboration(handle);
	return (
		<>
			<button onClick={() => void sharing.join({ roomId: 'budget-2026' })}>
				{sharing.state().active ? 'Compartido' : 'Compartir'}
			</button>
			<SpreadsheetEditor editorRef={setHandle} src="/files/budget.xlsx" />
		</>
	);
}
```

Angular:

```ts
import { Component, viewChild } from '@angular/core';
import { injectExcelCollaboration, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<button (click)="sharing.join({ roomId: 'budget-2026' })">
			{{ sharing.state().active ? 'Compartido' : 'Compartir' }}
		</button>
		<spreadsheet-editor src="/files/budget.xlsx" />
	`,
})
export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor);
}
```

Svelte:

```svelte
<script>
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { useExcelCollaboration } from 'xlsx-svelte-viewer/runtime';

	let editor = $state();
	const sharing = useExcelCollaboration(() => editor?.element);
</script>

<button onclick={() => sharing.join({ roomId: 'budget-2026' })}>
	{sharing.state.active ? 'Compartido' : 'Compartir'}
</button>
<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

JavaScript puro:

```ts
import { createExcelCollaboration, mountEditor } from 'xlsx-vanilla-viewer';

const sharing = createExcelCollaboration();
const editor = mountEditor(document.querySelector('#editor')!, { src: '/files/budget.xlsx' });
sharing.follow(editor);
sharing.subscribe(() => render(sharing.getSnapshot()));
await sharing.join({ roomId: 'budget-2026' });
// después: sharing.release() deja de seguir al editor y mantiene la sala abierta; sharing.leave() sale de ella.
```

## Valores por defecto de tema e idioma

Un proveedor de valores por defecto da `theme`, `themeColors` y `locale` a cada editor que tiene debajo. Úselo cuando una misma configuración deba cubrir una página entera.

- **Precedencia.** Una prop en el editor tiene prioridad sobre el proveedor, y el proveedor tiene prioridad sobre el valor por defecto propio del editor (tema `auto`, idioma `en`, sin sustitución de colores).
- **Un `themeColors` explícito sustituye los colores del proveedor.** Los dos no se combinan. Los proveedores anidados sí se combinan color a color: un proveedor interno define lo que nombra y hereda el resto.
- **Cambios en vivo.** Un cambio en el proveedor llega a un editor montado como un cambio de prop. No se vuelve a montar nada, así que el libro abierto, la selección y el historial de deshacer se conservan. Un cambio de idioma carga las cadenas de ese idioma cuando hacen falta.
- **Un valor eliminado se restablece.** Si el proveedor deja de dar un valor, el editor vuelve a su valor por defecto para ese ajuste.
- **Sin proveedor**, un componente pasa sus props sin cambios.
- **Varios productos.** El proveedor no está ligado a Excel. En esta versión solo los paquetes de Excel lo leen, así que un editor de Word o de Visio que esté debajo no se ve afectado todavía.
- **JavaScript puro no tiene proveedor.** Defina `theme` y `locale` en las opciones de cada montaje.

Proveedores y lectores, por framework:

| Framework | Proveedor                                                             | Lector                                   |
| --------- | --------------------------------------------------------------------- | ---------------------------------------- |
| React     | `OfficeDefaultsProvider` (props `theme`, `themeColors`, `locale`)     | `useOfficeDefaults()`                    |
| Vue       | componente `OfficeDefaultsProvider` o `provideOfficeDefaults(source)` | `useOfficeDefaults()`, una ref computada |
| Solid     | `OfficeDefaultsProvider` (las mismas props que React)                 | `useOfficeDefaults()`, un accesor        |
| Angular   | `provideOfficeDefaults(source)` en `providers`                        | `injectOfficeDefaults()`, una signal     |
| Svelte    | `setOfficeDefaults(source)` en el script de un componente             | `getOfficeDefaults()`, un getter         |

React:

```tsx
import { OfficeDefaultsProvider, SpreadsheetEditor } from '@christophervr/xlsx-react-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>;
```

Vue:

```vue
<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>
```

Solid:

```tsx
import { OfficeDefaultsProvider, SpreadsheetEditor } from 'xlsx-solid-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<SpreadsheetEditor src="/files/budget.xlsx" />
</OfficeDefaultsProvider>;
```

Angular, en los `providers` de la aplicación. El origen es una función, así que una signal leída dentro de ella sigue activa:

```ts
import { bootstrapApplication } from '@angular/platform-browser';
import { provideOfficeDefaults } from 'xlsx-angular-viewer';

bootstrapApplication(AppComponent, {
	providers: [provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' }))],
});
```

Svelte, en un componente de diseño. El getter mantiene los valores activos:

```svelte
<script>
	import { setOfficeDefaults } from 'xlsx-svelte-viewer';

	let theme = $state('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

## Reemplazar el libro abierto

`replaceContent(bytes)` en `<xlsx-editor>` introduce los bytes que pase (un `Uint8Array` o un `ArrayBuffer`) en el libro abierto como una edición. Se resuelve cuando la edición se aplica. Se rechaza con un `AbortError`, y deja el libro como estaba, cuando la edición se rechaza: el libro es de solo lectura, cambió entretanto o se cerró, o se comparte en una sala (abandone primero la sala).

Una edición aplicada no abre un archivo nuevo. El nombre del archivo, el almacenamiento (incluido un archivo abierto desde un proveedor en la nube), la marca de solo lectura y los datos de recuperación se conservan, de modo que Guardar escribe de vuelta en el lugar de donde vino el archivo. El libro se marca como modificado, se disparan los eventos de cambio y no se dispara ningún evento de carga. La hoja activa, la selección y la posición de desplazamiento se mantienen; el historial de deshacer empieza de nuevo.

El puente del asistente usa esta llamada para las ediciones aprobadas. Un editor que un host registra sin `replaceContent` recibe la misma edición que una carga de documento, así que se pierden su selección y su historial de deshacer.

## Puente del asistente

El asistente permite que un modelo que usted ejecuta trabaje sobre el libro abierto. El modelo lo pone usted. El puente hace tres cosas:

- `describe()` devuelve las herramientas como especificaciones de llamada a funciones para su modelo.
- `call(name, { target, params })` ejecuta una llamada de herramienta. `target` es el id del editor, que por defecto es `xlsx`.
- Cada edición espera en `pending` hasta que una persona llama a `approve(id)` o a `reject(id)`. Las herramientas de lectura se ejecutan de inmediato.

Una edición pendiente tiene un `id`, la `tool` y sus `params`, el informe `result` de la herramienta, y el archivo como bytes `before` y `after` para comparar.

Los modos, definidos con la opción `mode`:

- `review` (el valor por defecto): cada edición espera en `pending`.
- `auto`: las ediciones se aplican de inmediato.
- `read-only`: las ediciones se rechazan. Las lecturas siguen funcionando.

Una `policy` solo puede quitar derechos. Constrúyala con `normalizeAiPolicy` de `ooxml-core/ai`, y pase `null` o no la indique para no tener política. Una política con `enabled: false` rechaza las ediciones. La opción `tools` sirve una lista más corta de herramientas. Se lee una sola vez, cuando se describe o se llama a la primera herramienta.

**Opciones.** Las opciones pueden ser un solo objeto reactivo que usted cambia en su sitio (`$state` de Svelte, un store de Solid o un objeto `reactive` de Vue): el cambio surte efecto al instante. En JavaScript plano, un objeto cambiado surte efecto solo cuando lo pasa de nuevo a `update()` o `configure()`.

Las ediciones de un mismo editor se ejecutan una a una. Mientras una espera a una persona, la siguiente llamada a ese editor también espera, así que no bloquee su interfaz de chat esperando a `call` por una edición.

Cambiar `mode` a `read-only` rechaza lo que esté pendiente. Desmontar el editor o el componente que hace la llamada, o reemplazar el editor, también rechaza lo pendiente. La llamada se resuelve entonces con `changed: false`.

React:

```tsx
import { useRef } from 'react';
import {
	SpreadsheetEditor,
	useExcelAssistant,
	type EditorHandle,
} from '@christophervr/xlsx-react-viewer';

const assistantOptions = { mode: 'review' } as const;

export function Budget() {
	const editor = useRef<EditorHandle>(null);
	const assistant = useExcelAssistant(editor, assistantOptions);
	return (
		<>
			{assistant.pending.map((edit) => (
				<button key={edit.id} onClick={() => assistant.approve(edit.id)}>
					Aplicar {edit.tool}
				</button>
			))}
			<SpreadsheetEditor ref={editor} src="/files/budget.xlsx" />
		</>
	);
}
// Su modelo: const tools = await assistant.describe(); luego, por cada llamada de herramienta que haga:
// await assistant.call('xlsx_set_cells', { target: 'xlsx', params: { sheetIndex: 0, cells: [{ address: 'B2', input: '=SUM(A1:A9)' }] } });
```

Vue:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useExcelAssistant, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const assistant = useExcelAssistant(editor, { mode: 'review' });
</script>

<template>
	<button
		v-for="edit in assistant.state.value.pending"
		:key="edit.id"
		@click="assistant.approve(edit.id)"
	>
		Aplicar {{ edit.tool }}
	</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Solid:

```tsx
import { createSignal, For } from 'solid-js';
import { createExcelAssistant, SpreadsheetEditor, type EditorHandle } from 'xlsx-solid-viewer';

export function Budget() {
	const [handle, setHandle] = createSignal<EditorHandle>();
	const assistant = createExcelAssistant(handle, () => ({ mode: 'review' }));
	return (
		<>
			<For each={assistant.state().pending}>
				{(edit) => <button onClick={() => assistant.approve(edit.id)}>Aplicar {edit.tool}</button>}
			</For>
			<SpreadsheetEditor editorRef={setHandle} src="/files/budget.xlsx" />
		</>
	);
}
```

Angular:

```ts
import { Component, viewChild } from '@angular/core';
import { injectExcelAssistant, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-budget',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		@for (edit of assistant.state().pending; track edit.id) {
			<button (click)="assistant.approve(edit.id)">Aplicar {{ edit.tool }}</button>
		}
		<spreadsheet-editor src="/files/budget.xlsx" />
	`,
})
export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly assistant = injectExcelAssistant(this.editor, () => ({ mode: 'review' }));
}
```

Svelte:

```svelte
<script>
	import XlsxEditor from 'xlsx-svelte-viewer';
	import { useExcelAssistant } from 'xlsx-svelte-viewer/runtime';

	let editor = $state();
	const assistant = useExcelAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

{#each assistant.state.pending as edit (edit.id)}
	<button onclick={() => assistant.approve(edit.id)}>Aplicar {edit.tool}</button>
{/each}
<XlsxEditor bind:this={editor} src="/files/budget.xlsx" />
```

JavaScript puro:

```ts
import { createExcelAssistant, mountEditor } from 'xlsx-vanilla-viewer';

const assistant = createExcelAssistant({ mode: 'review' });
const editor = mountEditor(document.querySelector('#editor')!, { src: '/files/budget.xlsx' });
assistant.follow(editor);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
```

### Un chat sobre varios editores

Cree un puente compartido con `createAssistantBridge` y páselo al asistente de cada editor como `bridge`. Dé a cada editor su propio `id`, porque dos editores de un mismo formato necesitan ids distintos. Cuando el puente es compartido, se aplican su propio `mode`, `policy` y `tools`, no los de cada editor.

React:

```tsx
import {
	createAssistantBridge,
	useAssistantBridge,
	useExcelAssistant,
} from '@christophervr/xlsx-react-viewer';

const bridge = createAssistantBridge({ mode: 'review' });
// en el componente:
useExcelAssistant(budgetRef, { bridge, id: 'budget' });
useExcelAssistant(forecastRef, { bridge, id: 'forecast' });
const chat = useAssistantBridge(bridge); // chat.pending lista las ediciones de ambos editores
```

### Límites

- **Una edición aprobada cambia el libro abierto en su sitio** (consulte [reemplazar el libro abierto](#reemplazar-el-libro-abierto)). El historial de deshacer empieza de nuevo, así que avise a las personas de esto antes de que aprueben.
- **Los documentos compartidos rechazan las ediciones.** Mientras el editor está compartido en una sala, una edición del asistente se rechaza, porque la edición reemplazaría el documento de la sala. La llamada se rechaza con un mensaje que indica salir primero de la sala. La edición también se rechaza cuando el libro es de solo lectura, cambió entretanto o está cerrado. Las lecturas siguen funcionando.
- **El paquete no tiene panel de chat ni modelo.** Usted construye el chat, elige el modelo y envía sus peticiones. El puente no hace ninguna petición de red.
