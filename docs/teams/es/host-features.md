# Colaboración, valores predeterminados y asistente

Tres funciones se sitúan junto a un componente `<Teams>` (o `mountTeams`, o `<teams-app>`). Funcionan sobre el mismo handle que [Cómo funcionan los bindings](/es/bindings), o sobre un cliente sin procesar:

- **Presencia**: quién está en el espacio de trabajo y si la conexión está activa, de solo lectura.
- **Valores predeterminados**: un tema y un idioma que un proveedor da a cada componente Teams que haya debajo.
- **Asistente**: un puente que permite a tu propio modelo listar canales, leer mensajes y redactar un mensaje. Una persona aprueba cada borrador antes de que se publique.

Cada función está en el paquete de cada framework, con los nombres propios de ese framework. El paquete no incluye ningún panel de chat, no incluye ningún proveedor de modelos y no hace ninguna petición de red para estas funciones. Tu modelo y tus llamadas al servidor son código tuyo.

## Presencia

`useTeamsCollaboration` (y sus equivalentes) devuelve este estado. Es de solo lectura y sigue al espacio de trabajo que está en pantalla, también después de que el elemento inicie un cliente nuevo:

| Campo      | Qué contiene                                                                                                                   |
| ---------- | ------------------------------------------------------------------------------------------------------------------------------ |
| `active`   | `true` mientras hay un cliente en marcha, `false` en caso contrario.                                                           |
| `status`   | El estado de la conexión: `disconnected`, `connecting`, `connected` o `error`. `off` mientras no hay ningún cliente en marcha. |
| `mode`     | `local` (pestañas de un mismo navegador) o `server`. `undefined` mientras no hay ningún cliente en marcha.                     |
| `people`   | Todas las personas del espacio de trabajo, incluida esta ventana.                                                              |
| `peers`    | Todas las personas excepto esta ventana.                                                                                       |
| `role`     | `moderator` o `member`. `undefined` mientras no hay ningún cliente en marcha.                                                  |
| `readOnly` | `true` cuando esta ventana solo puede leer el espacio de trabajo.                                                              |

Teams no tiene sala a la que unirse ni de la que salir: un espacio de trabajo se comparte por naturaleza. Por eso no hay comandos `join`, `leave` ni `reconnect`, y no hay ninguna prop de colaboración que pudiera prevalecer sobre ellos. Usa `connect()` y `disconnect()` en el handle para conectarte o desconectarte. Desmontar el componente elimina la presencia que mostraba, y volver a montarlo para el mismo `workspaceId` vuelve a mostrar la presencia.

::: code-group

```tsx [React]
import { useRef } from 'react';
import { Teams, useTeamsCollaboration, type TeamsHandle } from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const presence = useTeamsCollaboration(teams);
// <p>{presence.status}, {presence.peers.length} otras</p>
// <Teams ref={teams} workspaceId="acme" userName="Ada" />
```

```ts [Vue]
import { ref } from 'vue';
import { useTeamsCollaboration, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle | null>(null); // la referencia de plantilla de <Teams ref="teams">
const presence = useTeamsCollaboration(teams); // ComputedRef: presence.value.status
```

```ts [Angular]
import { viewChild } from '@angular/core';
import { injectTeamsCollaboration, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

// En el inicializador de campos de un componente (un contexto de inyección)
readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly presence = injectTeamsCollaboration(this.workspace); // presence().status
```

```svelte [Svelte]
<script>
	import Teams from 'openteams-svelte-viewer';
	import { useTeamsCollaboration } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const presence = useTeamsCollaboration(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
<p>{presence.state.status}</p>
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { Teams, createTeamsCollaboration, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const presence = createTeamsCollaboration(teams); // presence().status
// <Teams ref={setTeams} workspaceId="acme" userName="Ada" />
```

```ts [Vanilla]
import { createTeamsCollaboration, mountTeams } from 'openteams-vanilla-viewer';

const mounted = mountTeams(container, { workspaceId: 'acme', userName: 'Ada' });
const presence = createTeamsCollaboration(mounted);
const stop = presence.subscribe(() => render(presence.getSnapshot()));
// Llama a stop() cuando ya no lo muestres.
```

:::

## Valores predeterminados de tema e idioma

Un proveedor da `theme` y `locale` a cada componente Teams que haya debajo. El mismo proveedor también sirve a los componentes de Word, Excel y Visio, que leen esos mismos dos valores (y los colores, que Teams ignora).

Así se decide de dónde sale cada valor; gana la primera coincidencia:

1. Una prop del componente (`theme`, `locale`). Tiene prioridad sobre todo lo demás.
2. El proveedor más cercano que fije el valor.
3. En el caso de `theme`, el tema que la persona guardó en el cuadro de diálogo de ajustes. En el caso de `locale`, inglés.

Los valores de `theme` son:

- `light` o `dark`: el elemento muestra ese tema.
- `auto`: el elemento sigue a la página. Los tokens siguen entonces al esquema de color del sistema, o al atributo `data-office-theme` de la página (consulta [Temas](/es/theming)).
- `undefined` (o un proveedor que lo omite): vuelve a aplicarse el tema que guardó la persona.

Mientras el anfitrión fija `theme`, una elección en el cuadro de diálogo de ajustes sigue apareciendo y se guarda. El valor del anfitrión vuelve a prevalecer cuando fija otro distinto. Un nuevo render con el mismo valor conserva la elección de la persona. Cambiar el valor actualiza el elemento montado en su sitio: no se vuelve a montar y su conexión se mantiene.

Los proveedores se anidan. Un proveedor anidado hereda lo que omite, y una prop explícita en un componente siempre prevalece. Teams no tiene opción de color, así que los `themeColors` de un proveedor se ignoran aquí.

::: code-group

```tsx [React]
import { OfficeDefaultsProvider, Teams } from 'openteams-react-viewer';

<OfficeDefaultsProvider theme="dark" locale="de">
	<Teams workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

```vue [Vue]
<script setup lang="ts">
import { computed, ref } from 'vue';
import { provideOfficeDefaults } from 'openteams-vue-viewer';

const theme = ref<'light' | 'dark' | 'auto'>('dark');
// Todo lo que hay debajo de este componente recibe el valor actual; un cambio llega en el sitio.
provideOfficeDefaults(() => ({ theme: theme.value, locale: 'de' }));
</script>
```

```ts [Angular]
import { signal } from '@angular/core';
import { bootstrapApplication } from '@angular/platform-browser';
import { provideOfficeDefaults } from 'openteams-angular-viewer';

export const theme = signal<'light' | 'dark' | 'auto'>('dark');

bootstrapApplication(App, {
	providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))],
});
```

```svelte [Svelte]
<script>
	import { setOfficeDefaults } from 'openteams-svelte-viewer/runtime';

	let theme = $state('dark');
	// Llámalo mientras el componente se inicializa. El getter sigue al $state.
	setOfficeDefaults(() => ({ theme, locale: 'de' }));
</script>
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { OfficeDefaultsProvider, Teams } from 'openteams-solid-viewer';

const [theme] = createSignal<'light' | 'dark' | 'auto'>('dark');

<OfficeDefaultsProvider theme={theme()} locale="de">
	<Teams workspaceId="acme" userName="Ada" />
</OfficeDefaultsProvider>;
```

```ts [Vanilla]
import { mountTeams, type OfficeDefaults } from 'openteams-vanilla-viewer';

// JS puro no tiene árbol: reparte un mismo objeto en cada montaje.
const shared: OfficeDefaults = { theme: 'dark', locale: 'de' };
const mounted = mountTeams(container, { ...shared, workspaceId: 'acme' });
mounted.update({ ...shared, workspaceId: 'acme', theme: 'light' }); // se aplica en el sitio
```

:::

## El asistente

El asistente permite que un modelo de tu elección trabaje con un espacio de trabajo. Tiene tres herramientas:

| Herramienta           | Parámetros                                        | Qué hace                                                                            |
| --------------------- | ------------------------------------------------- | ----------------------------------------------------------------------------------- |
| `teams_list_channels` | ninguno                                           | Lista los canales y chats que la persona puede ver: `id`, `name`, `kind`, `unread`. |
| `teams_read_messages` | `channelId`, `limit` (de 1 a 100, por defecto 30) | Lee los últimos mensajes de un canal o chat.                                        |
| `teams_draft_message` | `channelId`, `text` (hasta 20.000 caracteres)     | Propone un mensaje. No se publica nada hasta que una persona lo aprueba.            |

El asistente es un puente. `describe()` devuelve las especificaciones de llamada a funciones para tu modelo. Tu modelo pide una herramienta y tu código llama a `call(name, { target, params })`. El destino de un espacio de trabajo de Teams es `teams` por defecto; pasa `id` en las opciones para usar otro.

```ts
const tools = await describe(); // dáselas a tu modelo
const listed = await call('teams_list_channels', { target: 'teams', params: {} });
```

El estado y los comandos son:

- `pending`: los borradores que esperan una decisión, del más antiguo al más reciente. Cada uno tiene `id`, `target`, `tool`, `params`, `format` y `result`. En un borrador, `result` es `{ channelId, channelName, text }`. En Teams no hay campos `before` ni `after`.
- `approve(id)`: publica el borrador en su canal o chat como la persona. La llamada que propuso el borrador se resuelve entonces con `changed: true` y el nuevo `messageId`.
- `reject(id)`: descarta el borrador. Esa llamada se resuelve con `discarded: true` y `changed: false`.
- `mode`, `running`, `error` y `targets` (los espacios de trabajo abiertos).

Modos:

- `review` (por defecto): los borradores esperan en `pending`.
- `auto`: aplica las ediciones de documentos de inmediato, pero un borrador de Teams sigue esperando aprobación. Una persona debe aprobar cada borrador.
- `read-only`: los borradores se rechazan, y la lectura sigue funcionando. Pasar a `read-only` rechaza lo que esté pendiente.

**Opciones.** Las opciones pueden ser un solo objeto reactivo que usted cambia en su sitio (`$state` de Svelte, un store de Solid o un objeto `reactive` de Vue): el cambio surte efecto al instante. En JavaScript plano, un objeto cambiado surte efecto solo cuando lo pasa de nuevo a `update()` o `configure()`.

Una `policy` solo puede quitar derechos. Constrúyela con `normalizeAiPolicy` de `ooxml-core/ai`. Las herramientas de Teams necesitan que la función `teamsContext` de la política esté activada. Sin ella, el espacio de trabajo no se ofrece al asistente, y las llamadas fallan con `Teams content is not available to the assistant in this workspace.`

Desmontar el espacio de trabajo, o el componente que llama al hook, rechaza lo que esté pendiente. No se publica nada, y la llamada pendiente se resuelve con `discarded: true`.

::: code-group

```tsx [React]
import { useRef } from 'react';
import { Teams, useTeamsAssistant, type TeamsHandle } from 'openteams-react-viewer';

const teams = useRef<TeamsHandle>(null);
const { pending, describe, call, approve, reject } = useTeamsAssistant(teams, { mode: 'review' });
// pending.map((draft) => <button onClick={() => approve(draft.id)}>Publicar</button>)
// <Teams ref={teams} workspaceId="acme" userName="Ada" />
```

```ts [Vue]
import { ref } from 'vue';
import { useTeamsAssistant, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle | null>(null);
const { state, describe, call, approve, reject } = useTeamsAssistant(teams);
// state.value.pending: los borradores pendientes de decisión
```

```ts [Angular]
import { viewChild } from '@angular/core';
import { injectTeamsAssistant, TeamsWorkspaceComponent } from 'openteams-angular-viewer';

readonly workspace = viewChild(TeamsWorkspaceComponent);
readonly assistant = injectTeamsAssistant(this.workspace, () => ({ mode: 'review' }));
// assistant.state().pending, assistant.approve(id)
```

```svelte [Svelte]
<script>
	import Teams from 'openteams-svelte-viewer';
	import { useTeamsAssistant } from 'openteams-svelte-viewer/runtime';

	let handle = $state();
	const assistant = useTeamsAssistant(() => handle);
</script>

<Teams bind:handle workspaceId="acme" userName="Ada" />
{#each assistant.state.pending as draft (draft.id)}
	<button onclick={() => assistant.approve(draft.id)}>Publicar</button>
{/each}
```

```tsx [Solid]
import { createSignal } from 'solid-js';
import { createTeamsAssistant, type TeamsHandle } from 'openteams-solid-viewer';

const [teams, setTeams] = createSignal<TeamsHandle>();
const { state, describe, call, approve, reject } = createTeamsAssistant(teams);
// state().pending: los borradores pendientes de decisión
```

```ts [Vanilla]
import { createTeamsAssistant, mountTeams } from 'openteams-vanilla-viewer';

const mounted = mountTeams(container, { workspaceId: 'acme', userName: 'Ada' });
const assistant = createTeamsAssistant({ mode: 'review' });
assistant.follow(mounted);
assistant.subscribe(() => render(assistant.getSnapshot().pending));
// Llama a release() antes de quitar el espacio de trabajo: rechaza lo que esté pendiente.
```

:::

### Un solo chat sobre varios editores

Cuando una página tiene un espacio de trabajo de Teams y un editor de Word o Excel, crea un único puente y pásalo a cada hook. El puente contiene entonces los elementos pendientes de todos ellos. El puente es el mismo valor en todos los frameworks: `createAssistantBridge(options?)`. Léelo con el hook o la función de estado propios del framework:

| Framework | Crear el puente                 | Leerlo                                          |
| --------- | ------------------------------- | ----------------------------------------------- |
| React     | `createAssistantBridge` (React) | `useAssistantBridge(bridge)`                    |
| Vue       | `createAssistantBridge` (Vue)   | `useAssistantBridge(bridge)`                    |
| Angular   | `createAssistantBridge`         | el `bridge` que devuelve `injectTeamsAssistant` |
| Svelte    | `createAssistantBridge`         | el `bridge` que devuelve `useTeamsAssistant`    |
| Solid     | `createAssistantBridge`         | `createAssistantBridgeState(bridge)`            |
| JS puro   | `createAssistantBridge`         | `assistant.bridge`                              |

Dale a cada editor su propio `id` en sus opciones.

## Lo que estas funciones no hacen

- No hay panel de chat, ni modelo, ni proveedor. El asistente solo ofrece herramientas y guarda borradores.
- No hay ninguna petición de red para la presencia, los valores predeterminados ni el asistente. Un mensaje se publica solo cuando una persona lo aprueba, a través de la propia conexión del espacio de trabajo.
- Un borrador aprobado publica un mensaje. No se cambia ningún documento, así que nada de un documento de Word, Excel o Visio abierto se reinicia. (Esos editores aplican una edición aprobada al documento abierto en su sitio; Word y Excel la rechazan mientras el documento se comparte en una sala.)
- El estado de presencia no sirve para unirse a un espacio de trabajo ni para salir de él. Solo muestra lo que tiene el espacio de trabajo en pantalla.

Véanse también [las guías de cada framework](/es/frameworks/react), [la API del elemento](/es/api) y [Temas](/es/theming).
