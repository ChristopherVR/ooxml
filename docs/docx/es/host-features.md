# Colaboración, valores predeterminados y asistente

Tres funciones opcionales funcionan junto al editor de Word en todos los paquetes de framework: ganchos de colaboración para su propio botón Compartir y su lista de personas, un proveedor de tema e idioma para una página entera, y un puente de asistente que sirve las herramientas de documento a un modelo que usted aporta. Cada una es una importación separada, así que una aplicación que no use ninguna no las carga. La página de [adaptadores de framework](/es/bindings) enumera las props y los eventos; esta página cubre las tres funciones.

El paquete no incluye panel de chat ni proveedor de modelos. El puente del asistente no hace ninguna petición de red por su cuenta. La colaboración se conecta al servidor de salas que usted indique, como se describe en [Colaboración](/es/collaboration).

## Ganchos de colaboración {#ganchos-de-colaboracion}

Los ganchos muestran la sala en la que está el editor. No sustituyen la prop `collaboration`; la establecen por usted o la leen.

El estado tiene estos campos:

| Campo     | Significado                                                                                                                    |
| --------- | ------------------------------------------------------------------------------------------------------------------------------ |
| `active`  | El documento se comparte en una sala.                                                                                          |
| `roomId`  | El nombre de la sala, cuando la hay.                                                                                           |
| `status`  | `off` cuando no se comparte; si no, el estado de la conexión.                                                                  |
| `synced`  | Ha terminado el primer intercambio con la sala.                                                                                |
| `role`    | El rol de esta ventana, cuando la sesión lo tiene. `viewer` es de solo lectura.                                                |
| `owner`   | Quién tiene la sala: `none`, `prop` (la prop `collaboration`), `join` (su llamada a `join`) o `editor` (el diálogo Compartir). |
| `peers`   | Todas las personas de la sala, excepto esta ventana.                                                                           |
| `mounted` | El editor está en la página.                                                                                                   |
| `joining` | Se llamó a `join` y la sala todavía no está abierta.                                                                           |
| `error`   | Por qué falló la última unión o por qué se dejó de compartir. Lo borran `join` y `leave`.                                      |

Los comandos son `join(options)`, `leave()` y `reconnect()`. `join` acepta las mismas opciones que la prop `collaboration` (`roomId`, `serverUrl`, `authToken`, `provider`, `webrtc` o `session`). Se resuelve cuando la sala está abierta, y además escribe cualquier fallo en `error`, así que la promesa puede ignorarse. `leave()` termina una sala que abrió el gancho, o una que la persona inició en el diálogo Compartir (propietario `editor`). Devuelve `false` y no cambia nada cuando no hay ninguna sala así o cuando la prop `collaboration` la tiene. `reconnect()` reinicia la conexión y conserva el documento; devuelve `false` cuando el documento no se comparte.

**Gana la prop `collaboration`.** `join` se rechaza mientras la prop o el diálogo Compartir tengan una sala. Una prop establecida después de un `join` toma la sala. Borrar la prop no restaura la unión.

**Montaje y desmontaje.** `join` puede llamarse antes de montar el editor; espera al editor. Un editor montado de nuevo vuelve a unirse a su sala. Desmontar el componente que llama al gancho no abandona la sala, así que cerrar un panel lateral no detiene la compartición. Desmontar el editor sí abandona una sala que abrieron la prop, `join` o el cuadro de diálogo Compartir. Una sesión iniciada con `startYjsCollaboration` no se abandona. Pase el manejador de los bloques de construcción (`handle: ref` en las opciones de `useViewerBuildingBlocks`) y los ganchos de colaboración y del asistente también lo aceptan: siguen su lienzo a través del montaje, el desmontaje y el nuevo montaje.

Ejemplos:

React, con `useWordCollaboration` de `docx-react-viewer`:

```tsx
const editor = useRef<EditorHandle>(null);
const { status, owner, peers, error, join, leave } = useWordCollaboration(editor);
<WordEditor ref={editor} />;
<button onClick={() => join({ roomId: 'report-1' })}>Compartir</button>;
```

Vue, con `useWordCollaboration` de `docx-vue-viewer`. `state` es una ref de solo lectura:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { useWordCollaboration, WordEditor, type EditorHandle } from 'docx-vue-viewer';
const editor = ref<EditorHandle>();
const { state, join, leave } = useWordCollaboration(editor);
</script>
<template>
	<WordEditor ref="editor" />
	<button @click="join({ roomId: 'report-1' })">Compartir</button>
	<p>{{ state.status }}</p>
</template>
```

Solid, con `createWordCollaboration` de `docx-solid-viewer`. El manejador llega desde `editorRef`, y `state` es un accesor:

```tsx
const [editor, setEditor] = createSignal<EditorHandle>();
const sharing = createWordCollaboration(editor);
<WordEditor editorRef={setEditor} />;
<button onClick={() => sharing.join({ roomId: 'report-1' })}>Compartir</button>;
<p>{sharing.state().status}</p>;
```

Angular, con `injectWordCollaboration` de `docx-angular-viewer`. Llámelo en un contexto de inyección, como un inicializador de campo. `state` es una señal:

```ts
export class ShareComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly sharing = injectWordCollaboration(this.editor);
	share() {
		void this.sharing.join({ roomId: 'report-1' });
	}
}
```

Svelte, con `useWordCollaboration` de `docx-svelte-viewer/runes`. Pase un getter para el elemento. `state` es un getter:

```svelte
<script lang="ts">
	import WordEditor from 'docx-svelte-viewer';
	import { useWordCollaboration } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor>;
	const sharing = useWordCollaboration(() => editor?.element);
</script>

<WordEditor bind:this={editor} />
<button onclick={() => sharing.join({ roomId: 'report-1' })}>Compartir</button>
<p>{sharing.state.status}</p>
```

JavaScript vanilla, con `createWordCollaboration` de `docx-vanilla-viewer`. Siga el editor montado y luego suscríbase a su estado:

```js
const sharing = createWordCollaboration();
sharing.follow(editor); // el manejador de mountEditor, o el elemento <docx-editor>
sharing.subscribe(() => render(sharing.getSnapshot()));
await sharing.join({ roomId: 'report-1' });
// cuando la página ya no lo necesite:
sharing.release();
```

## Valores predeterminados de tema e idioma {#valores-predeterminados-de-tema-e-idioma}

Un proveedor establece `theme`, `themeColors` y `locale` para cada componente que tenga debajo. Sin proveedor, cada componente usa sus propias props. El JavaScript vanilla no tiene proveedor: pase `theme` y `locale` en las opciones de cada montaje.

Cada framework tiene su propia forma:

| Framework | Proveer                                                          | Leer                     |
| --------- | ---------------------------------------------------------------- | ------------------------ |
| React     | `<OfficeDefaultsProvider theme locale themeColors>`              | `useOfficeDefaults()`    |
| Vue       | `provideOfficeDefaults(source)`, o `<OfficeDefaultsProvider>`    | `useOfficeDefaults()`    |
| Solid     | `<OfficeDefaultsProvider theme locale themeColors>`              | `useOfficeDefaults()`    |
| Angular   | `provideOfficeDefaults(source)` en `providers`                   | `injectOfficeDefaults()` |
| Svelte    | `setOfficeDefaults(source)` mientras un componente se inicializa | `getOfficeDefaults()`    |

**Precedencia.** Una prop explícita de un componente gana en conjunto: una prop `themeColors` no se combina con la del proveedor. Los proveedores anidados se combinan color a color, y cada uno hereda los valores que omite. Un componente fuera de cualquier proveedor recibe sus props sin cambios.

**Cambios en vivo.** Un cambio llega a los editores montados como cambio de prop, así que nada se vuelve a montar. Un valor que el proveedor deja de incluir devuelve el editor al valor predeterminado de la regla. Angular y Vue aceptan una función o una ref, y Svelte acepta un getter; cada uno se sigue, así que puede leer señales o `$state`.

**Varios productos.** El mismo proveedor sirve a los componentes de cada producto de Office que lo active. Word y Excel usan las reglas predeterminadas; Visio asigna sus propios nombres de color. Los productos compilados por separado comparten un proveedor, porque el contexto se encuentra mediante `globalThis` en cada copia del framework.

Ejemplos:

React:

```tsx
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Vue, con la forma de componente:

```vue
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Solid:

```tsx
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor />
</OfficeDefaultsProvider>
```

Angular, en `bootstrapApplication` o en una ruta:

```ts
providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))];
```

Svelte, en el componente padre. Llámelo mientras el componente se inicializa:

```svelte
<script lang="ts">
	import { setOfficeDefaults } from 'docx-svelte-viewer';
	let theme = $state<'light' | 'dark'>('dark');
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

JavaScript vanilla, por montaje:

```js
mountEditor(container, { theme: 'dark', locale: 'de' });
```

## Reemplazar el documento abierto {#reemplazar-el-documento-abierto}

`replaceContent(bytes)` en `<docx-editor>` introduce los bytes que pase (un `Uint8Array` o un `ArrayBuffer`) en el documento abierto como una edición. Se resuelve cuando la edición se aplica. Se rechaza con un `AbortError`, y deja el documento como estaba, cuando la edición se rechaza: el documento es de solo lectura, cambió entretanto o se cerró, o se comparte en una sala (abandone primero la sala).

Una edición aplicada no abre un archivo nuevo. El nombre del archivo, el almacenamiento (incluido un archivo abierto desde un proveedor en la nube), la marca de solo lectura y los datos de recuperación se conservan, de modo que Guardar escribe de vuelta en el lugar de donde vino el archivo. El documento se marca como modificado, se disparan los eventos de cambio y no se dispara ningún evento de carga. La selección y la posición de desplazamiento se mantienen; el historial de deshacer empieza de nuevo.

El puente del asistente usa esta llamada para las ediciones aprobadas. Un editor que un host registra sin `replaceContent` recibe la misma edición que una carga de documento, así que se pierden su selección y su historial de deshacer.

## Puente del asistente {#puente-del-asistente}

El puente del asistente es para un asistente que usted aporta. Sirve las herramientas de documento de la capa de automatización a los editores montados. Usted envía las descripciones de las herramientas a su modelo, ejecuta las llamadas que hace y muestra las ediciones que esperan a una persona.

- `describe()` devuelve las herramientas como especificaciones de llamada de funciones. Cada una requiere un `target`.
- `call(name, { target, params })` ejecuta una herramienta. En el caso de una edición, la llamada se resuelve cuando la edición se decide y se aplica. `changed` indica si el documento cambió.
- `pending` enumera las ediciones que esperan a una persona, de la más antigua a la más reciente. `approve(id)` aplica una; `reject(id)` la descarta. Ambas devuelven `false` cuando la edición ya no está pendiente.
- `running` cuenta las llamadas que no han terminado, incluidas las que esperan a una persona. `error` guarda por qué falló la última llamada.

El `target` es el id del editor. Por defecto es el formato, así que un editor de Word es `docx`. Pase `id` al gancho para darle otro nombre.

**Modos.** `mode` es `review` (el predeterminado), `auto` o `read-only`.

- `review` retiene cada edición en `pending`.
- `auto` aplica las ediciones de inmediato.
- `read-only` rechaza las ediciones.

Una `policy` (de `normalizeAiPolicy` en `ooxml-core/ai`) solo puede quitar derechos al modo. La opción `tools` sirve una lista más corta que el paquete predeterminado. El paquete cubre todas las herramientas de Word, Excel y Visio; lo carga la primera llamada a `describe()` o `call()`.

**Opciones.** Las opciones pueden ser un solo objeto reactivo que usted cambia en su sitio (`$state` de Svelte, un store de Solid o un objeto `reactive` de Vue): el cambio surte efecto al instante. En JavaScript plano, un objeto cambiado surte efecto solo cuando lo pasa de nuevo a `update()` o `configure()`.

**Límites.**

- Las llamadas a un mismo editor se ejecutan una a una. Mientras una edición espera a una persona, la siguiente llamada a ese editor también espera.
- Una edición aprobada cambia el documento abierto en su sitio (consulte [reemplazar el documento abierto](#reemplazar-el-documento-abierto)).
- Un editor de Word que se comparte en una sala rechaza las ediciones del asistente, porque la edición reemplazaría el documento de la sala. Abandone primero la sala.
- Desmontar el editor o el componente que llama al gancho rechaza lo que está pendiente. Reemplazar el editor hace lo mismo. Endurecer `mode` a `read-only` también rechaza lo pendiente.

**Un solo chat sobre varios editores.** Cree un puente con `createAssistantBridge()` y páselo a cada gancho como `bridge`, con un `id` distinto para cada editor. Cuando se pasa un puente, su propio `configure` decide `mode`, `policy` y `tools`, no las opciones del gancho. Lea el estado del puente con `useAssistantBridge(bridge)` en React o Vue, o con `createAssistantBridgeState(bridge)` en Solid.

Ejemplos:

React, con `useWordAssistant` de `docx-react-viewer`:

```tsx
function Assistant() {
	const editor = useRef<EditorHandle>(null);
	// envíe describe() a su modelo; ejecute sus llamadas con call(name, { target: 'docx', params })
	const { pending, approve } = useWordAssistant(editor, { mode: 'review' });
	return (
		<>
			<WordEditor ref={editor} />
			{pending.map((edit) => (
				<button key={edit.id} onClick={() => approve(edit.id)}>
					Aceptar {edit.tool}
				</button>
			))}
		</>
	);
}
```

Vue, con `useWordAssistant` de `docx-vue-viewer`. `state` es una ref de solo lectura:

```ts
const editor = ref<EditorHandle>();
const { state, describe, call, approve, reject } = useWordAssistant(editor, { mode: 'review' });
// state.value.pending enumera las ediciones que esperan a una persona
```

Solid, con `createWordAssistant` de `docx-solid-viewer`. `options` es un accesor, y `state` también:

```ts
const [editor, setEditor] = createSignal<EditorHandle>();
const assistant = createWordAssistant(editor, () => ({ mode: 'review' }));
// assistant.state().pending enumera las ediciones que esperan a una persona
```

Angular, con `injectWordAssistant` de `docx-angular-viewer`, en un contexto de inyección. `state` es una señal:

```ts
export class AssistantComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly assistant = injectWordAssistant(this.editor, () => ({ mode: 'review' }));
	// this.assistant.state().pending enumera las ediciones que esperan a una persona
}
```

Svelte, con `useWordAssistant` de `docx-svelte-viewer/runes`. Pase un getter para el elemento y, opcionalmente, un getter para las opciones:

```svelte
<script lang="ts">
	import { useWordAssistant } from 'docx-svelte-viewer/runes';
	let editor: ReturnType<typeof WordEditor>;
	const assistant = useWordAssistant(
		() => editor?.element,
		() => ({ mode: 'review' }),
	);
</script>

{#each assistant.state.pending as edit (edit.id)}
	<button onclick={() => assistant.approve(edit.id)}>Aceptar {edit.tool}</button>
{/each}
```

JavaScript vanilla, con `createWordAssistant` de `docx-vanilla-viewer`. Siga el editor montado y luego lea su instantánea:

```js
const assistant = createWordAssistant({ mode: 'review' });
assistant.follow(editor); // el manejador de mountEditor, o el elemento <docx-editor>
assistant.subscribe(() => render(assistant.getSnapshot().pending));
// name y params vienen de la llamada a herramienta de su modelo; las descripciones vienen de describe()
const result = await assistant.call(name, { target: 'docx', params });
assistant.approve(assistant.getSnapshot().pending[0].id);
// cuando la página ya no lo necesite:
assistant.release();
```

El asistente vanilla es también el que debe usar con un elemento `<docx-editor>` simple, que no tiene gancho de framework.
