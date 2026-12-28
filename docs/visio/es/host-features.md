# Colaboración, valores predeterminados y asistente

Tres funciones acompañan al visor en cada enlace: hooks para compartir un dibujo en una sala, un proveedor para el tema, los colores y el idioma de la página, y un puente para su propio asistente. Cada una es opcional. El visor funciona igual sin ellas.

Los paquetes no incluyen panel de chat ni proveedor de modelos. El asistente no hace ninguna petición de red propia: su código envía sus herramientas a su modelo y decide qué hacer con cada resultado. La colaboración solo se conecta cuando llama a `join` o define la opción `collaboration`.

Los ejemplos usan los paquetes de React, Vue, Solid, Angular, Svelte y JavaScript vanilla. Cada página de framework muestra las mismas llamadas con su propio estilo: [React](/es/frameworks/react), [Vue](/es/frameworks/vue), [Solid](/es/frameworks/solid), [Angular](/es/frameworks/angular), [Svelte](/es/frameworks/svelte) y [JavaScript vanilla](/es/frameworks/vanilla).

## Hooks de colaboración

El hook de colaboración sigue a un visor y devuelve su estado de uso compartido con tres comandos:

- `join(options)` comparte el dibujo abierto en una sala. Las opciones son las opciones de colaboración del visor (`roomId`, `serverUrl`, `authToken`, `provider`, `webrtc`, `session`, `user`). La promesa se resuelve cuando se abre la sala. Se rechaza cuando la prop `collaboration` ya contiene una sala, o cuando la sala no puede abrirse. El fallo también aparece en `error`, así que puede ignorar la promesa.
- `leave()` termina la sala que abrió `join`, o una que la persona inició en el diálogo Compartir (propietario `editor`), y la olvida. Devuelve `false` y no cambia nada cuando no hay tal sala, o cuando la sala la contiene la prop `collaboration`. En ese caso, quite la prop para salir.
- `reconnect()` reinicia la conexión y conserva el documento y los cambios aún no enviados. Devuelve `false` cuando el dibujo no se comparte.

El estado tiene estos campos: `status` (`off` cuando no se comparte; si no, el estado de la conexión), `owner` (`none`, `prop`, `join` o `editor`), `peers` (todos menos esta ventana), `people` (esta ventana primero), `role` (`owner`, `collaborator` o `viewer`), `synced`, `roomId`, `active`, `error`, `mounted` y `joining`.

Reglas válidas en todos los frameworks:

- La prop `collaboration` tiene prioridad sobre `join`. Mientras la prop contenga una sala, `join` se rechaza y la prop no se toca. Una prop definida después de un `join` toma el control de la sala.
- Desmontar el componente que llama al hook no abandona la sala. Cuando el visor se vuelve a montar, el hook se une de nuevo a la misma sala.
- Pase al hook la referencia del visor, no su valor actual. En React, `ref.current` es `null` en el primer render.

```tsx
// React
const ref = useRef<ViewerHandle>(null);
const sharing = useVisioCollaboration(ref);
void sharing.join({ roomId: 'plan', serverUrl: 'wss://example.com/collab' });
```

```vue
<!-- Vue -->
<script setup lang="ts">
const viewer = ref<ViewerHandle | null>(null);
const { state, join, leave, reconnect } = useVisioCollaboration(viewer);
</script>
```

```tsx
// Solid
const [handle, setHandle] = createSignal<ViewerHandle>();
const sharing = createVisioCollaboration(handle);
sharing.join({ roomId: 'plan' });
```

```ts
// Angular, en un inicializador de campo (un contexto de inyección)
readonly viewer = viewChild.required(VisioViewerComponent);
readonly sharing = injectVisioCollaboration(this.viewer);
// this.sharing.state().status, this.sharing.join({ roomId: 'plan' })
```

```svelte
<!-- Svelte, con los helpers de runes -->
<script lang="ts">
	import type { VisioViewer } from 'visio-svelte-viewer';
	import { useVisioCollaboration } from 'visio-svelte-viewer/runes';
	let viewer: VisioViewer | undefined = $state();
	const sharing = useVisioCollaboration(() => viewer);
</script>
```

```js
// JavaScript vanilla, o un elemento <visio-viewer>
const sharing = createVisioCollaboration();
sharing.follow(viewer); // un resultado de createVisioViewer, o el elemento
sharing.subscribe(() => render(sharing.getSnapshot()));
sharing.join({ roomId: 'plan' });
```

## Proveedor de tema e idioma

Un único proveedor define el tema, los colores y el idioma de todos los componentes de Office que tiene debajo, ya sean de Word, Excel o Visio. El proveedor acepta tres valores:

- `theme`: `'light'`, `'dark'` o `'auto'`, que sigue a la página.
- `themeColors`: colores por sus nombres compartidos (`background`, `card`, `primary`, `ring` y así sucesivamente). Un proveedor anidado los combina un color a la vez.
- `locale`: una etiqueta BCP 47 como `de` o `zh-CN`.

Precedencia, de mayor a menor:

1. Un valor definido en el propio componente (una prop explícita) siempre gana.
2. El proveedor más cercano da el valor.
3. Un proveedor más alejado da el valor cuando el más cercano no lo define. Un proveedor anidado hereda lo que no define.
4. Sin ningún valor, el visor mantiene su propio predeterminado. En Visio ese predeterminado es `theme` `auto`, sin sobrescrituras de color y `locale` vacío. Un idioma vacío sigue a Archivo > Opciones, luego `lang`, la página y el navegador. El proveedor no establece `en` por usted, así que una página en alemán mantiene un visor en alemán cuando el proveedor solo da un tema.

Un cambio en los valores proporcionados llega al visor de inmediato. El visor conserva su elemento y su dibujo abierto, así que no se vuelve a montar. Cada framework recibe los valores a su manera: un getter, una señal o una ref.

Los nombres compartidos de color se asignan a los colores de Visio así:

| Nombre compartido   | Color de Visio |
| ------------------- | -------------- |
| `background`        | `background`   |
| `card`              | `surface`      |
| `secondary`         | `secondary`    |
| `foreground`        | `ink`          |
| `mutedForeground`   | `muted`        |
| `border`            | `border`       |
| `primary`           | `accent`       |
| `primaryForeground` | `accentInk`    |
| `primaryInk`        | `accentText`   |
| `accent`            | `accentSoft`   |
| `ring`              | `focus`        |
| `destructive`       | `danger`       |

Visio ignora los nombres que no figuran en esta tabla.

```tsx
// React y Solid: envuelva la parte de la página que necesita los valores
<OfficeDefaultsProvider theme="dark" locale="de">
	<VisioViewer ref={ref} />
</OfficeDefaultsProvider>
```

```vue
<!-- Vue: el proveedor es un componente; provideOfficeDefaults es el composable -->
<OfficeDefaultsProvider :theme="theme" :locale="locale">
	<VisioViewer ref="viewer" />
</OfficeDefaultsProvider>
```

```ts
// Angular: en los providers de la aplicación, de una ruta o de un componente
bootstrapApplication(AppComponent, {
	providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))],
});
```

```svelte
<!-- Svelte: en un componente de layout, con un getter para que los cambios lleguen en vivo -->
<script lang="ts">
	import { setOfficeDefaults } from 'visio-svelte-viewer';
	let { theme, locale, children } = $props();
	setOfficeDefaults(() => ({ theme, locale }));
</script>

{@render children()}
```

```js
// JavaScript vanilla no tiene árbol de proveedores: defina theme, themeColors y locale en cada visor
createVisioViewer(host, { theme: 'dark', locale: 'de' });
```

## Reemplazar el dibujo abierto

`replaceContent(bytes)` en `<visio-viewer>` introduce los bytes que pase (un `Uint8Array` o un `ArrayBuffer`) en el dibujo abierto como una edición. Se resuelve cuando la edición se aplica. Se rechaza con un `AbortError`, y deja el dibujo como estaba, cuando la edición se rechaza: el dibujo es de solo lectura, cambió entretanto o se cerró. Un dibujo compartido no rechaza la edición; la edición se fusiona en la sala.

Una edición aplicada no abre un archivo nuevo. El nombre del archivo, el almacenamiento (incluido un archivo abierto desde un proveedor en la nube), la marca de solo lectura y los datos de recuperación se conservan, de modo que Guardar escribe de vuelta en el lugar de donde vino el archivo. El dibujo se marca como modificado, se disparan los eventos de cambio y no se dispara ningún evento de carga. La página, el zoom y la visibilidad de las capas se mantienen, y la edición es un solo paso de deshacer, salvo en un dibujo con macros, donde el historial de deshacer empieza de nuevo.

El puente del asistente usa esta llamada para las ediciones aprobadas. Un editor que un host registra sin `replaceContent` recibe la misma edición que una carga de documento.

## Puente del asistente

El puente del asistente da a su propio asistente las herramientas de documento del visor. Usted aporta el modelo. El puente hace tres cosas:

- `describe()` devuelve las herramientas como especificaciones de llamada de funciones. Cada una necesita un `target`. Para un visor de Visio el target es `visio`, salvo que defina otro `id`.
- `call(name, { target, params })` ejecuta una llamada de herramienta. Una lectura devuelve su resultado al instante. Una edición espera en `pending` hasta que una persona decide.
- `approve(id)` aplica una edición pendiente, y `reject(id)` la descarta. Una edición rechazada vuelve con `changed: false` y `result.discarded: true`.

Las llamadas a un mismo visor se ejecutan una a una. Mientras una edición espera una decisión, la siguiente llamada a ese visor también espera. No bloquee su interfaz de chat con `call`: muestre la edición pendiente y deje que la persona decida.

Tres modos deciden qué pasa con una edición:

- `review` (el predeterminado) retiene cada edición en `pending`.
- `auto` aplica las ediciones de inmediato.
- `read-only` rechaza las ediciones.

La opción `policy` acepta una política creada con `normalizeAiPolicy` de `ooxml-core/ai`. Una política solo puede quitar derechos. Cuando desactiva la edición o el asistente, el modo pasa a `read-only`. Sin política, prevalece el modo que usted elija.

**Opciones.** Las opciones pueden ser un solo objeto reactivo que usted cambia en su sitio (`$state` de Svelte, un store de Solid o un objeto `reactive` de Vue): el cambio surte efecto al instante. En JavaScript plano, un objeto cambiado surte efecto solo cuando lo pasa de nuevo a `update()` o `configure()`.

Desmontar el componente que llama al hook del asistente rechaza lo pendiente de ese visor.

Cuando un chat debe cubrir varios editores, cree un único puente con `createAssistantBridge(options?)` y páselo al hook de cada visor como opción `bridge`. Dos visores del mismo formato en un mismo puente necesitan valores `id` distintos, o el segundo no puede abrirse.

```tsx
// React
const assistant = useVisioAssistant(ref, { mode: 'review' });
const tools = await assistant.describe(); // entregue estas herramientas a su modelo
// Por cada llamada que haga su modelo, indique la herramienta que eligió:
const result = await assistant.call(toolName, { target: 'visio', params });
// assistant.pending lista las ediciones; approve(id) aplica una, reject(id) descarta una
```

```vue
<script setup lang="ts">
const { state, describe, call, approve, reject } = useVisioAssistant(viewer, { mode: 'review' });
// state.value.pending lista las ediciones que esperan una decisión
</script>
```

```tsx
// Solid
const assistant = createVisioAssistant(handle, () => ({ mode: 'review' }));
// assistant.state().pending lista las ediciones; assistant.approve(id) aplica una
```

```ts
// Angular, en un contexto de inyección
readonly assistant = injectVisioAssistant(this.viewer, () => ({ mode: 'review' }));
// this.assistant.state().pending lista las ediciones
```

```svelte
<!-- Svelte, con los helpers de runes -->
<script lang="ts">
	import { useVisioAssistant } from 'visio-svelte-viewer/runes';
	const assistant = useVisioAssistant(
		() => viewer,
		() => ({ mode: 'review' }),
	);
</script>

<!-- assistant.state.pending lista las ediciones -->
```

```js
// JavaScript vanilla
const assistant = createVisioAssistant({ mode: 'review' });
assistant.follow(viewer);
const tools = await assistant.describe();
const { pending } = assistant.getSnapshot();
assistant.release(); // rechaza lo pendiente
```

### Límites

- Los paquetes no incluyen panel de chat ni proveedor de modelos, y el asistente no hace ninguna petición de red. Su código hace cada petición.
- Una edición aprobada cambia el dibujo abierto en su sitio (consulte [reemplazar el dibujo abierto](#reemplazar-el-dibujo-abierto)).
- En modo `review`, una edición no se aplica hasta que alguien la aprueba. En `auto` se aplica de inmediato.
- Las herramientas son las herramientas de documento de Visio de `ooxml-core/automation`.

## Relacionados

- [Enlaces de framework](/es/bindings): el contrato compartido y las props de cada enlace.
- [Colaboración](/es/collaboration): la sala, el servidor y el estado de uso compartido.
- [Temas](/es/theming): los tokens `--office-*` que sigue el visor.
