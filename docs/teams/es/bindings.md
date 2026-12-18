# Cómo funcionan los bindings

Cada binding de OpenTeams (React, Vue, Angular, Svelte, Solid y JavaScript puro) es un adaptador de ciclo de vida ligero sobre un único elemento personalizado, `<teams-app>`. Todos implementan el mismo contrato, `TEAMS_CONTRACT` (en `ooxml-ui/teams`), así que las props, los eventos y el handle imperativo que se describen aquí son los mismos en cada framework; solo cambia la grafía, que sigue la forma de cada framework. Una corrección de comportamiento se aplica una sola vez, en el elemento, y llega a todos los bindings.

```text
tu componente --props--> binding --props cambiadas--> <teams-app> --> TeamsClient del núcleo
tu componente <--callbacks, emits, outputs-- binding <--eventos-- <teams-app>
tu componente <--handle (ref, ref de plantilla, componente, bind:handle)-- binding
```

## Props {#props}

| Prop          | Tipo                                                  | Notas                                                                                                                                 |
| ------------- | ----------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | La sala compartida: de 1 a 128 letras, dígitos, `-` o `_`. Por defecto `demo`.                                                        |
| `userName`    | `string`                                              | Nombre para mostrar.                                                                                                                  |
| `userId`      | `string`                                              | Id estable para la autoría; por defecto, uno recordado en este navegador.                                                             |
| `locale`      | `string`                                              | Etiqueta BCP 47 como `de` o `zh-CN`; vacío o desconocido equivale al inglés.                                                          |
| `config`      | `TeamsServerConfig \| null`                           | Ajustes del servidor. `null` los borra; omitir la prop mantiene la elección del cuadro de diálogo de ajustes, o el modo local.        |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | Adónde van los adjuntos; por defecto, el endpoint `/files` del servidor.                                                              |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Una función por tipo de archivo, llamada con el detalle de apertura en lugar de la vista previa integrada.                            |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Una función por tipo de archivo que devuelve la URL de una página de visor para el panel de vista previa.                             |
| `className`   | `string`                                              | Clases del elemento `<teams-app>` (consulta [el elemento anfitrión](#the-host-element)). Vue, Svelte y Solid también aceptan `class`. |

Solo llegan al elemento los valores que han cambiado desde el último render, así que un framework puede pasar las props en cada render. Cambiar `workspaceId`, `userName`, `userId` o `config` inicia un cliente nuevo.

## Eventos {#events}

| Evento (elemento)     | Handler          | Detalle                                    | Cuándo                                                                                                          |
| --------------------- | ---------------- | ------------------------------------------ | --------------------------------------------------------------------------------------------------------------- |
| `teams-ready`         | `onReady`        | `{ user: { id, name } }`                   | Un cliente se inició y sabe quién es el usuario (de nuevo tras cada reinicio).                                  |
| `teams-open-file`     | `onOpenFile`     | `(detail, event)`                          | Alguien abrió un adjunto. Llama a `event.preventDefault()` para abrirlo tú.                                     |
| `teams-config-change` | `onConfigChange` | `{ config }`                               | La persona guardó nuevos ajustes del servidor en la aplicación.                                                 |
| `teams-client-change` | `onClientChange` | `{ client }`                               | Un cliente se inició (cambió el espacio de trabajo, el usuario o el servidor) o se detuvo (`client` es `null`). |
| `teams-status-change` | `onStatusChange` | `{ status, mode }`                         | Cambió el estado de la conexión: `disconnected`, `connecting`, `connected` o `error`.                           |
| `teams-error`         | `onError`        | `{ kind: 'start' \| 'connection', error }` | Un cliente no pudo iniciarse con los ajustes, o su conexión falló (sigue reintentando).                         |
| `teams-signed-in`     | `onSignedIn`     | `{ userId, expiresAt? }`                   | Alguien inició sesión en un servidor que exige cuentas.                                                         |
| `teams-signed-out`    | `onSignedOut`    | `{ userId }`                               | La persona cerró sesión.                                                                                        |
| `teams-session-ended` | `onSessionEnded` | `{ userId }`                               | El servidor terminó la sesión (caducada o revocada); vuelve la pantalla de inicio de sesión.                    |

Los handlers se leen en el momento en que se dispara el evento, así que siempre se ejecuta el más reciente sin volver a enlazarlo.
`onReady` y `onError` son también los callbacks de ciclo de vida estándar del contrato (los mismos nombres que usa todo binding de OOXML); cada uno se entrega una vez por evento.

El argumento de `onReady` difiere entre productos. Aquí es el detalle de `teams-ready`, `{ user: { id, name } }`, y vuelve tras cada reinicio del cliente. Word y Visio pasan el handle del binding una vez por montaje, y Excel pasa el elemento del editor. Para llegar al handle de Teams, usa la `ref` (o el propio componente de Angular) en lugar del argumento de `onReady`.

## El handle {#the-handle}

Todos los bindings exponen el mismo handle imperativo, `TeamsHandle`. Lee el elemento que esté montado en el momento de la llamada, así que un único handle sirve durante toda la vida del componente.

| Miembro                             | Antes del montaje              | Hace                                                                                                                  |
| ----------------------------------- | ------------------------------ | --------------------------------------------------------------------------------------------------------------------- |
| `element`                           | lanza error (Vue: `undefined`) | El elemento `<teams-app>`.                                                                                            |
| `client`                            | `null`                         | El cliente del núcleo en marcha; `null` mientras no hay sesión iniciada o está desconectado.                          |
| `getState()`                        | `undefined`                    | El estado en pantalla, o `null` mientras no hay ningún cliente en marcha.                                             |
| `subscribe(listener)`               | lanza error                    | Llama a `listener` tras cada cambio y en cada reinicio del cliente; devuelve la función para cancelar la suscripción. |
| `connect()`                         | lanza error                    | Vuelve a iniciar el cliente (tras `disconnect()`, o para reconectar ahora).                                           |
| `disconnect()`                      | no hace nada                   | Detiene el cliente hasta `connect()`; el espacio de trabajo sigue en pantalla.                                        |
| `selectChannel(id)`                 | lanza error                    | Abre un canal o chat como si se hubiera pulsado; `false` cuando una vista previa sin guardar lo mantuvo abierto.      |
| `send({ text, files?, mentions? })` | rechaza                        | Publica en el canal o chat seleccionado; el borrador del redactor no se toca.                                         |
| `startCall(channelId?)`             | lanza error                    | Abre la llamada de un canal o chat (por defecto, el seleccionado) en su pantalla previa a la unión.                   |
| `leaveCall()`                       | no hace nada                   | Sale de la llamada.                                                                                                   |
| `previewContent(detail)`            | lanza error                    | Muestra un sitio web o un archivo en el panel de vista previa sin publicarlo.                                         |
| `focus()`                           | no hace nada                   | Mueve el teclado al cuadro de mensajes, o a la barra de aplicaciones si no hay ninguno.                               |

El error que se lanza antes del montaje es `Teams is not mounted`. Así se obtiene el handle:

| Framework | Handle                                                                                          |
| --------- | ----------------------------------------------------------------------------------------------- |
| React     | `ref` en `<Teams>` (`useRef<TeamsHandle>(null)`)                                                |
| Vue       | la ref de plantilla de `<Teams>`                                                                |
| Angular   | el propio componente (`viewChild(TeamsWorkspaceComponent)`), o su propiedad `handle`            |
| Svelte    | `bind:handle`, o `bind:this` y sus funciones exportadas (`getClient()`, `getStateStore()`, ...) |
| Solid     | el callback `ref` como prop: `<Teams ref={setTeams} />`                                         |
| Vanilla   | lo que devuelve `mountTeams` (más `state`, `update` y `destroy`)                                |

## Estado: cliente, handle o elemento {#state-client-handle-or-element}

El contrato declara el estado del elemento (`TEAMS_STATE`): la instantánea que muestra `<teams-app>`, que sigue a cada cliente que el elemento inicia. Cada binding crea a partir de ella una **store de estado** compartida (`subscribe(listener)` y `getSnapshot()`, del kit `ooxml-ui/bindings`) y la pone en su handle, de modo que un hook de estado que solo recibe una ref o un handle la encuentra. La instantánea es `null` antes del montaje, mientras no hay cliente en marcha y tras el desmontaje, y sigue funcionando después de que el usuario cambie de servidor o vuelva a iniciar sesión.

Una **fuente de estado** es cualquier cosa con `getState()` y `subscribe(listener)`. Tres cosas lo son:

- el handle de un binding montado (se lee a través de su store compartida);
- un `TeamsClient` del núcleo creado con `createTeams` (los hooks sin procesar lo crean; tú lo posees, no hay interfaz incluida);
- el propio elemento `<teams-app>`, mediante `teamsStateSource(element)`.

`teamsStateStore(source)` (en `ooxml-ui/teams`) devuelve la store compartida de un handle, o envuelve un cliente u otra fuente en la misma forma de store. El hook de estado de cada binding la lee:

| Framework | Estado del espacio de trabajo en pantalla                                                                |
| --------- | -------------------------------------------------------------------------------------------------------- |
| React     | `useTeamsState(ref)` (`useSyncExternalStore`)                                                            |
| Vue       | `useTeamsState(templateRef)` (una ref superficial)                                                       |
| Solid     | `createTeamsState(handle)` (una señal)                                                                   |
| Svelte    | `<Teams bind:state />` (una instantánea compatible con runes), o `fromStore(teamsState(handle)).current` |
| Angular   | la señal `state` del componente, o `TeamsService.follow(component)`                                      |
| Vanilla   | `mountTeams(...).state` (`subscribe`, `getSnapshot`)                                                     |

Todos los hooks también aceptan un cliente sin procesar. Usa el handle cuando quieras leer el espacio de trabajo que está en pantalla; usa el cliente sin procesar solo para una interfaz propia.

## El elemento anfitrión {#the-host-element}

La clase del anfitrión siempre va en el propio `<teams-app>`, en todos los bindings: `className` en React, la `class` de Vue que se reenvía (reflejada en el elemento), `class` o `className` en Svelte y Solid, `className` en Angular y `mountTeams({ className })` en vanilla. React, Vue, Svelte, Solid y Angular montan el elemento dentro de un `<div>` anfitrión con `style="display: contents"`, que no genera caja, de modo que el elemento se distribuye exactamente como si estuviera colocado directamente. En Angular, un atributo `class` normal da estilo al host `<teams-workspace>`. `<teams-app>` es `display: block; height: 100%`, así que da una altura a su contenedor.

## Nombres de los handlers por framework {#handler-names-per-framework}

| Handler del contrato | React, Solid, vanilla | Emisión de Vue   | Svelte                              | Salida de Angular                 |
| -------------------- | --------------------- | ---------------- | ----------------------------------- | --------------------------------- |
| `onReady`            | `onReady`             | `@ready`         | `onready` u `onReady`               | `(ready)`                         |
| `onOpenFile`         | `onOpenFile`          | `@open-file`     | `onopenfile` u `onOpenFile`         | `(openFile)`: `{ detail, event }` |
| `onConfigChange`     | `onConfigChange`      | `@config-change` | `onconfigchange` u `onConfigChange` | `(configChange)`                  |
| `onClientChange`     | `onClientChange`      | `@client-change` | `onclientchange` u `onClientChange` | `(clientChange)`                  |
| `onStatusChange`     | `onStatusChange`      | `@status-change` | `onstatuschange` u `onStatusChange` | `(statusChange)`                  |
| `onError`            | `onError`             | `@error`         | `onerror` u `onError`               | `(error)`                         |
| `onSignedIn`         | `onSignedIn`          | `@signed-in`     | `onsignedin` u `onSignedIn`         | `(signedIn)`                      |
| `onSignedOut`        | `onSignedOut`         | `@signed-out`    | `onsignedout` u `onSignedOut`       | `(signedOut)`                     |
| `onSessionEnded`     | `onSessionEnded`      | `@session-ended` | `onsessionended` u `onSessionEnded` | `(sessionEnded)`                  |

El `@open-file` de Vue recibe `(detail, event)`. Angular usa señales de entrada y salida (`input()`,
`output()`); las salidas transportan un solo valor, así que `(openFile)` emite `{ detail, event }`.

## Ciclo de vida y limpieza {#lifecycle-and-cleanup}

- **Montaje:** el binding crea `<teams-app>` y aplica las props; después, el elemento inicia un cliente y dispara `teams-client-change`, `teams-ready` y `teams-status-change`.
- **Actualizaciones:** las props cambiadas se escriben en el elemento; un nuevo espacio de trabajo, usuario o servidor sustituye al cliente (el anterior se destruye y su instantánea sin conexión se conserva en localStorage).
- **Desmontaje:** el binding deja de escuchar y elimina el elemento, que destruye su cliente, cierra las conexiones de sincronización y señalización, y sale de cualquier llamada. La store de estado compartida devuelve `null` a partir de entonces, y los hooks de estado que siguen al handle se detienen con el componente; un cliente creado con un hook sin procesar se destruye con su ámbito (efecto de React, ámbito de Vue, propietario de Solid, último suscriptor del store de Svelte, `ngOnDestroy` de Angular).
- Llama a `disconnect()` para desconectarte sin desmontar, y a `connect()` para volver.

## Colaboración {#collaboration}

Todos los clientes del mismo `workspaceId` en el mismo servidor comparten un único documento Yjs: canales, mensajes, reacciones, mensajes fijados, pestañas y archivos se sincronizan en directo, la presencia muestra quién está en línea, y las llamadas son WebRTC entre pares con señalización a través de tu servidor. Sin servidor, el modo local comparte el espacio de trabajo entre pestañas de un mismo navegador. Consulta [Colaboración](/es/collaboration) y [Aporta tu propio servidor](/es/server). No hay cifrado de extremo a extremo: tu servidor puede leer el chat y los archivos.

## Bloques de construcción {#building-blocks}

Las piezas independientes de la aplicación (lista de canales, mensajes, redactor, pantalla previa a la unión, controles de llamada y escenario de llamada) pueden colocarse por separado sobre un cliente o un handle montado: consulta [Bloques de construcción](/es/building-blocks).

## Presencia, valores predeterminados y asistente {#presence-defaults-and-the-assistant}

Tres funciones se sitúan junto al componente y leen el mismo handle o cliente en cada framework: la presencia (`useTeamsCollaboration` y sus equivalentes), el proveedor de tema e idioma y el puente del asistente (`useTeamsAssistant`). Se exportan desde el paquete de cada framework con sus propios nombres, y `createAssistantBridge` lo comparten todas. Teams no tiene acciones de unirse ni de salir. La prop `theme` se aplica al elemento con `setHostTheme`. Consulta [Colaboración, valores predeterminados y asistente](/es/host-features).
