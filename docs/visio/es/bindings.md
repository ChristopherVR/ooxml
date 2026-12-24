# Enlaces de framework

Seis integraciones nativas y ligeras usan un único elemento del navegador y una sola implementación de `mountViewer`. Cada una se publica como paquete independiente; ninguna analiza documentos, dibuja diagramas ni mantiene otro renderizador.

Cada handle nativo expone `createBlankDrawing(options?: CreateVsdxOptions)`.
El controlador compartido crea el nuevo origen y lo acepta a través de su ciclo de carga existente; los hooks de estado y los eventos de documento se actualizan con normalidad. El movimiento del puntero y la selección por rectángulo se ejecutan dentro del mismo componente web compartido para todos los enlaces.

| Framework | Paquete                | Exportación                                                                                                                |
| --------- | ---------------------- | -------------------------------------------------------------------------------------------------------------------------- |
| Vanilla   | `visio-vanilla-viewer` | `createVisioViewer`, `mountViewer`                                                                                         |
| React     | `visio-react-viewer`   | `VisioViewer`                                                                                                              |
| Vue 3     | `visio-vue-viewer`     | `VisioViewer`                                                                                                              |
| Angular   | `visio-angular-viewer` | `VisioViewerComponent` (`visio-viewer-host`, decoradores), `VisioViewerSignalsComponent` (`visio-viewer-signals`, signals) |
| Svelte 5  | `visio-svelte-viewer`  | `VisioViewer` por defecto                                                                                                  |
| Solid     | `visio-solid-viewer`   | `VisioViewer`                                                                                                              |

Importe un paquete de framework específico para evitar cargar entornos de ejecución de otros frameworks. El código fuente de los adaptadores está en `packages/bindings` del repositorio, y su README enumera las comprobaciones que los protegen.

La conexión es compartida. El contrato (`VIEWER_CONTRACT`, las claves de propiedades y eventos y los miembros del handle) está en `packages/bindings/src/contract.ts`, y el reenvío de parches con reconocimiento de revisiones de `mountFrameworkViewer` en `packages/bindings/src/common.ts`. La maquinaria genérica de enlace (el handle diferido, la selección de propiedades y las factorías de componentes de React y Vue) es el kit `ooxml-ui/bindings`. `VIEWER_CONTRACT` declara además el `state` reactivo (la instantánea del controlador y su `subscribe`) y los slots de ciclo de vida estándar (`onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onZoomChange`, `onSelectionChange`). React, Vue y Solid se construyen a partir de las factorías del kit (`createReactBinding`, `defineVueBinding`, `createSolidBinding`); Angular y Svelte se ejecutan sobre su `createBindingController`, y Angular instala los miembros del handle desde `VIEWER_CONTRACT`. `packages/bindings/tests/contract-parity.test.ts` comprueba cada adaptador frente al contrato: las mismas propiedades, cada evento mediante el mapa de callbacks y la salida nativa, y cada miembro del handle.

## Contrato compartido {#shared-contract}

Todos los adaptadores aceptan las mismas propiedades:

- `document`: un `VisioDocument` o `null` para limpiarlo
- `limits`: `Partial<VisioPackageLimits>` para los dibujos que se abran a continuación. Por ejemplo, `{ maxInputBytes: 64 * 1024 * 1024 }` sube el límite de entrada comprimida de 32 MiB a 64 MiB. Los campos omitidos conservan los valores predeterminados del analizador. La edición y el renderizado siguen teniendo límites propios. Use `<visio-viewer>.limits` si emplea el elemento directamente.
- `pageIndex`: índice de página con base cero
- `zoom`: escala, donde `1` equivale al 100 %
- `showToolbar`: visibilidad de la barra de herramientas
- `canEdit`: permiso de edición. El visor completo es editable por defecto; `false` lo deja en solo lectura (la selección, la búsqueda, el zoom y la exportación siguen funcionando). Los bloques de construcción son de solo lectura por defecto, consulte [bloques de construcción](/es/building-blocks)
- `readOnly`: una restricción propia. `true` hace el dibujo de solo lectura y prevalece sobre `canEdit`; `false` u omitido levanta únicamente esa restricción
- `locale`: idioma de la interfaz, como `fr` o `zh-CN`. Si se omite, el visor usa el idioma elegido en Archivo > Opciones, luego `lang`, el idioma de la página y el del navegador
- `ribbonAddIns`: pestañas que el anfitrión añade después de Ayuda (consulte [Pestañas de complementos de la cinta](/es/api#ribbon-add-in-tabs))
- `collaboration`: comparte el dibujo abierto en una sala mientras esté definido; `null` lo deja (consulte [colaboración](/es/collaboration))
- `storage` y `customization`: guardado y apertura gestionados por el anfitrión, y el objeto de personalización compartido (consulte [Personalización](/es/api#customization) y [Almacenamiento gestionado por el anfitrión](/es/api#host-owned-storage-and-file-commands))
- `fileProviders`: ubicaciones en la nube para Archivo > Abrir, como OneDrive (consulte [OneDrive](/es/onedrive))
- `fonts`: archivos de fuentes que proporciona el anfitrión, dibujados, impresos e incrustados en PDF; una matriz nueva con los mismos archivos no se vuelve a reenviar (consulte [API del visor](/es/api#properties-and-events))
- `theme`: `'light'`, `'dark'` o `'auto'` (predeterminado). Aplica el tema Office compartido solo a este visor; quitar la prop vuelve a `auto` (consulte [temas](/es/theming#the-theme-and-themecolors-properties))
- `themeColors`: sobrescrituras de color `--vv-*` como objeto (`{ accent: '#0f6cbd' }`); quitar la prop las borra
- `events`: mapa de callbacks tipado con nombres de eventos literales

El mapa de eventos contiene actualmente `document-load`, `document-change`, `document-error`, `dirty-change`, `mode-change`, `page-change`, `zoom-change`, `shape-select`, `selection-change`, `office-ribbon-add-in`, `collaboration-change`, `live-status` y `file-command`. Se deriva del contrato canónico. Todos los adaptadores transmiten todos los eventos; ninguno analiza documentos ni mantiene otro renderizador.

Las actualizaciones de propiedades son parciales. Las instantáneas de los frameworks nativos se comparan para que los renderizados no relacionados no deshagan una carga imperativa ni un zoom cambiado por el usuario. Las propiedades omitidas o `undefined` conservan el estado actual del visor. Quitar la prop `limits` en un adaptador de framework (o asignarle `undefined` en una actualización vanilla) restaura los límites de paquete predeterminados. `null` borra explícitamente el documento. Quitar la prop `events` elimina los manejadores del mapa de callbacks. Proporcione un nuevo objeto de documento para una sustitución externa; la mutación en el mismo objeto no es un mecanismo de reactividad admitido. Las interacciones de página y zoom pueden actualizar el estado interno del visor; las props solicitan cambios cuando el framework las actualiza.

`document-change` transporta `{ document, dirty, kind }`, donde kind es `edit`, `undo`, `redo`, `remote` (un cambio de un colaborador) o `save` (tras `markClean()`). `dirty-change` (un booleano) se emite solo cuando el dibujo pasa a modificado o a limpio de nuevo (una edición tras un guardado, `markClean()`, un deshacer hasta el punto guardado), no en cada edición. `mode-change` (`'edit'` o `'view'`) se emite cuando el dibujo pasa a ser editable o de solo lectura: `canEdit`, `readOnly`, `customization.capabilities.edit`, el rol `viewer` de una colaboración, un archivo de la nube de solo lectura, o la apertura de un dibujo sin origen editable (`.vsd` heredado). El `ViewerHandle` imperativo expone `element`, `controller`, `load(bytesOrBlob)` y `fit()`. Los métodos de edición son `applyEdits(edits)`, `replacePlainText(pageId, shapeId, text)`, `duplicateSelection()`, `copySelection()`, `cutSelection()`, `pasteSelection()`, `undo()`, `redo()`, `cancelEdit()` y `exportVsdx()`. Cuando el anfitrión ha guardado los bytes exportados, llama a `controller.markClean()`. La colaboración se controla mediante la propiedad; `element.collaborationState`, `element.reconnectCollaboration()` y `element.stopCollaboration()` están en el `element` del handle. El estado de preparación del portapapeles está disponible en `controller.state.clipboard` a través de cada suscripción reactiva nativa; los métodos del portapapeles requieren un gesto del usuario en el navegador y admiten el formato de forma de visor acotado. Se transfieren a la misma implementación de origen aislada en un worker. `ViewerEditState` y `VsdxExportResult` son tipos exportados compartidos; el estado está disponible en `controller.state.edit`. Angular expone la salida nativa `documentChange`; todos los adaptadores admiten el evento `document-change` del mapa de callbacks. El acceso de lectura y las operaciones a través de un handle de framework fallan de forma explícita antes del montaje o después del desmontaje. Un controlador o elemento retenido también se destruye cuando su propietario se desmonta. Vanilla devuelve el enlace compartido completo con `update()` y `destroy()` idempotente.

El editor se monta en el cliente. Las pruebas de Node por separado verifican que los seis puntos de entrada se importan sin globales del navegador; React, Vue, Svelte y Solid también renderizan hosts nativos vacíos en el servidor. React y Vue tienen pruebas que hidratan su marcado real del servidor antes de montar el elemento compartido. El renderizado en el servidor de Angular y la hidratación de Solid y Svelte siguen sin verificarse, como el montaje entre documentos. Estas comprobaciones usan las versiones instaladas y no implican una cobertura completa de integración con frameworks de renderizado en el servidor.

## Uso nativo {#native-usage}

React usa una ref reenviada y props habituales:

```tsx
const ref = useRef<ViewerHandle>(null);
<VisioViewer ref={ref} document={diagram} events={{ 'document-error': reportError }} />;
```

Vue expone el mismo handle en la ref de su componente y además emite los eventos nativos en kebab-case:

```vue
<VisioViewer ref="viewer" :document="diagram" @document-error="reportError" />
```

Angular expone entradas y salidas nativas. Añada el componente independiente a los imports de la aplicación:

```html
<visio-viewer-host [document]="diagram" (documentError)="reportError($event)" />
```

Las salidas de Angular son `documentLoad`, `documentChange`, `documentError`, `dirtyChange`, `modeChange`, `pageChange`, `zoomChange`, `shapeSelect`, `selectionChange`, `ribbonAddIn`, `collaborationChange`, `liveStatus` y `fileCommand`. `fileCommand` solo informa del comando; para cancelarlo, un anfitrión de Angular devuelve `false` desde el callback `events['file-command']`. El mapa completo de callbacks `events` también se acepta como entrada. Vue y Angular invocan el manejador del mapa de callbacks y después emiten su salida nativa; use una de las dos APIs, salvo que quiera ambas notificaciones.

Para modelos de documento grandes e inmutables, use `shallowRef`/`markRaw` en Vue y `$state.raw` en Svelte en lugar de crear un proxy profundo de un objeto de opciones nuevo en cada actualización. Envolver un documento en un nuevo proxy reactivo cambia su identidad y solicita una sustitución externa. La mutación en el mismo objeto no es compatible.

Svelte usa props de callback nativas a través de `events`. Su componente exporta `load`, `fit` y `getHandle`, de modo que el handle tipado completo sea accesible sin exponer el DOM privado:

```svelte
<VisioViewer bind:this={viewer} document={diagram}
  events={{ 'document-error': reportError }} />
```

Solid proporciona un callback de ref con el handle al montarse y `undefined` al desmontarse o al reemplazar la ref:

```tsx
<VisioViewer
	document={diagram()}
	viewerRef={setViewer}
	events={{ 'document-error': reportError }}
/>
```

Vanilla ofrece un objeto controlador. `createVisioViewer` devuelve todos los miembros del handle más `getState()`, `subscribe(listener)`, `on(event, listener)` (cada uno devuelve su función de cancelación), `update(patch)`, `setTheme`, `setLocale`, `setEditable`, `setReadOnly`, `destroyed` y un `destroy()` idempotente, y acepta junto a las propiedades los slots de callback con nombre `onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onPageChange`, `onZoomChange` y `onSelectionChange`:

```ts
const viewer = createVisioViewer(host, {
	document: diagram,
	theme: 'dark',
	onDirtyChange: (dirty) => setSaveEnabled(dirty),
	onError: reportError,
});
const off = viewer.on('page-change', (index) => console.log(index));
viewer.setReadOnly(true);
// Later:
off();
viewer.destroy();
```

`mountViewer` (el enlace compartido de nivel inferior con `update()` y `destroy()`) sigue exportado.

## Estado reactivo del visor {#reactive-viewer-state}

Cada enlace expone el estado del controlador (página, zoom, selección, búsqueda, estado de edición y deshacer, `canEdit`, carga y error) a través de su propia reactividad, construida sobre el `state` del contrato (el `subscribe` del controlador) mediante el almacén de estado de `ooxml-ui/bindings` que lleva cada handle. Es `null` antes de que el visor se monte y después de desmontarse, y sigue a un nuevo montaje.

| Framework | Acceso                                                                                                                    |
| --------- | ------------------------------------------------------------------------------------------------------------------------- |
| React     | `useVisioViewerState(ref)`, mediante `useSyncExternalStore`                                                               |
| Vue       | `useVisioViewerState(templateRef)`, un `shallowRef` de solo lectura                                                       |
| Angular   | `viewer.state`, una signal de solo lectura en el componente (`viewer.state()?.zoom`)                                      |
| Svelte    | `useVisioViewerState(() => viewer)` desde `/runes` (runes, `.current`), o `viewer.getState()`, un store legible           |
| Solid     | `createVisioViewerState(handle)`, un accessor para un accessor de handle (por ejemplo, una signal fijada por `viewerRef`) |
| Vanilla   | `viewer.getState()` y `viewer.subscribe(listener)`                                                                        |

## Callbacks del ciclo de vida {#lifecycle-callbacks}

Cada enlace ofrece los callbacks estándar del ciclo de vida con los nombres que usan los enlaces de Word, Excel y PowerPoint. Cada uno se llama una vez por evento, después del callback `events` correspondiente, y nunca se reenvía al elemento.

| Slot                | Evento             | React, Svelte, Solid, vanilla | Vue                 | Angular             |
| ------------------- | ------------------ | ----------------------------- | ------------------- | ------------------- |
| `onReady`           | montado (handle)   | prop `onReady`                | `@ready`            | `(ready)`           |
| `onLoad`            | `document-load`    | prop `onLoad`                 | `@document-load`    | `(documentLoad)`    |
| `onError`           | `document-error`   | prop `onError`                | `@document-error`   | `(documentError)`   |
| `onDirtyChange`     | `dirty-change`     | prop `onDirtyChange`          | `@dirty-change`     | `(dirtyChange)`     |
| `onModeChange`      | `mode-change`      | prop `onModeChange`           | `@mode-change`      | `(modeChange)`      |
| `onZoomChange`      | `zoom-change`      | prop `onZoomChange`           | `@zoom-change`      | `(zoomChange)`      |
| `onSelectionChange` | `selection-change` | prop `onSelectionChange`      | `@selection-change` | `(selectionChange)` |

Vue ya asocia `onDirtyChange` a `@dirty-change` y las salidas de Angular son los propios eventos, así que esos dos solo añaden `ready`. Angular incluye dos componentes con la misma API de plantilla: `VisioViewerComponent` conserva los campos `@Input()`, las salidas `EventEmitter` y `ngOnChanges`, y `VisioViewerSignalsComponent` usa `input()` y `output()` basados en signals.

Aquí `onReady` recibe el handle del enlace, una vez por montaje, como en Word. El argumento no es el mismo en todos los productos: el `onReady` de Excel pasa el elemento del editor, y el de Teams pasa el detalle de `teams-ready`, `{ user }`. El código compartido entre productos no debe suponer una única forma.

Las funciones de estilo son nativas de cada framework: `className`/`style` en React, atributos heredados en Vue, atributos del host en Angular, `class`/`style` en Svelte y `class`/`style` en Solid. La aplicación debe dar al host una altura utilizable. El estilo compartido del visor y la accesibilidad residen en el elemento personalizado.

## Colaboración, valores predeterminados y asistente

Cada paquete de framework exporta las mismas funciones junto a su visor. Los nombres cambian según el framework. La guía completa está en [colaboración, valores predeterminados y asistente](/es/host-features).

| Framework | Colaboración                                   | Asistente                                           | Valores predeterminados                                   |
| --------- | ---------------------------------------------- | --------------------------------------------------- | --------------------------------------------------------- |
| React     | `useVisioCollaboration(ref)`                   | `useVisioAssistant(ref, options)`                   | `OfficeDefaultsProvider`, `useOfficeDefaults()`           |
| Vue       | `useVisioCollaboration(viewer)`                | `useVisioAssistant(viewer, options)`                | `OfficeDefaultsProvider`, `provideOfficeDefaults()`       |
| Solid     | `createVisioCollaboration(handle)`             | `createVisioAssistant(handle, options)`             | `OfficeDefaultsProvider`, `useOfficeDefaults()`           |
| Angular   | `injectVisioCollaboration(viewer)`             | `injectVisioAssistant(viewer, options)`             | `provideOfficeDefaults(source)`, `injectOfficeDefaults()` |
| Svelte    | `useVisioCollaboration(viewer)` desde `/runes` | `useVisioAssistant(viewer, options)` desde `/runes` | `setOfficeDefaults(source)`, `getOfficeDefaults()`        |
| Vanilla   | `createVisioCollaboration()`                   | `createVisioAssistant(options)`                     | ninguno: defina las opciones del visor en cada visor      |

Cada paquete exporta también `createAssistantBridge(options?)`, que comparte un asistente entre varios editores, y los tipos `EditorCollaborationState`, `CollaborationOwner`, `EditorAssistantOptions`, `AssistantState`, `PendingEdit`, `AssistantBridge` y `OfficeDefaults`.
