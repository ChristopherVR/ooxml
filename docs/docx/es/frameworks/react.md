# React

`WordEditor` es un componente `forwardRef` que monta `<docx-editor>` en un efecto y reenvía a él las props de cada renderizado.

[Pruebe la demo](/demo/) · [Contrato de los adaptadores](/es/bindings) · [API del elemento](/es/api)

## Instalación

```bash
npm install docx-react-viewer
```

Dependencia de pares: `react` y `react-dom` 18 o posterior. El paquete incorpora `docx-core`, `ooxml-core` y `ooxml-ui`, y reexporta la API del modelo de Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` y los tipos), así que basta una instalación. Use un solo paquete de editor de Word por aplicación: cada uno registra el mismo elemento `<docx-editor>`. El editor se da estilo en su propio shadow root; dé a su host una altura.

## Uso

```tsx
import { useRef, useState } from 'react';
import { createDocument, WordEditor, type EditorHandle } from 'docx-react-viewer';

export function Editor() {
	const editor = useRef<EditorHandle>(null);
	const [model, setModel] = useState(createDocument);
	const [dirty, setDirty] = useState(false);
	return (
		<>
			<button disabled={!dirty} onClick={() => editor.current?.download()}>
				Guardar
			</button>
			<WordEditor
				ref={editor}
				className="editor"
				documentModel={model}
				onDocumentChange={setModel}
				onDirtyChange={setDirty}
				onDocumentLoad={() => editor.current?.setZoom(100)}
			/>
		</>
	);
}
```

Dé al host una altura mediante `className`. `WordEditor` también acepta `className`.

## Propiedades

Todas las propiedades son opcionales.

| Propiedad                     | Tipo                                         | Predeterminado                | Qué hace                                                                                                                                                                                                |
| ----------------------------- | -------------------------------------------- | ----------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `documentModel`               | `DocumentModel`                              | ninguno (documento en blanco) | El documento que se muestra. Un objeto distinto reemplaza el documento; el modelo que emitió el editor nunca se vuelve a asignar.                                                                       |
| `readOnly`                    | `boolean`                                    | `false`                       | El interruptor de solo lectura del host. Un rol `viewer`, `capabilities.edit` desactivado, un documento firmado o un archivo en la nube que no se puede editar también hacen el editor de solo lectura. |
| `fileName`                    | `string`                                     | `Document1.docx`              | Nombre en la barra de título, usado por Guardar y Descargar. Se reenvía al establecerse o cambiar.                                                                                                      |
| `reviewAuthor`                | `string`                                     | `Author`                      | Autor de los cambios con seguimiento y de los comentarios.                                                                                                                                              |
| `reviewDisplay`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                       | Cómo se muestran los cambios con seguimiento.                                                                                                                                                           |
| `locale`                      | `string`                                     | `'en'`                        | Idioma de la interfaz: `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` o una etiqueta que se asigna a uno de ellos.                                                                                         |
| `theme`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`                      | Esquema de color del marco; consulte [Temas](/es/theming).                                                                                                                                              |
| `themeColors`                 | `Partial<EditorTheme>`                       | ninguno                       | Sustituciones que se aplican como propiedades personalizadas `--dve-*`.                                                                                                                                 |
| `showToolbar`                 | `boolean`                                    | `true`                        | Muestra la cinta.                                                                                                                                                                                       |
| `showThumbnails`              | `boolean`                                    | `false`                       | Panel de miniaturas de página (Diseño de impresión).                                                                                                                                                    |
| `hiddenActions`               | `RibbonActionInput[]`                        | `[]`                          | Controles de la cinta que se ocultan por id (`RIBBON_ACTION_IDS`).                                                                                                                                      |
| `ribbonAddIns`                | `RibbonAddInTab[]`                           | ninguno                       | Pestañas de la cinta del host, después de las de Word.                                                                                                                                                  |
| `customization`               | `WordCustomization \| null`                  | `null`                        | Capacidades, pestañas ocultas, páginas de backstage y comandos del menú contextual. Mantenga estable el objeto.                                                                                         |
| `atomicFields`                | `boolean`                                    | `false`                       | Cada campo del cuerpo es una unidad.                                                                                                                                                                    |
| `highlightEditableControls`   | `boolean`                                    | `false`                       | Sombrea los controles de contenido editables en el Diseño de impresión.                                                                                                                                 |
| `contentLockAllowsFormatting` | `boolean`                                    | `false`                       | Formato de carácter dentro de los controles de contenido bloqueados.                                                                                                                                    |
| `fieldShading`                | `'never' \| 'always' \| 'selected'`          | `'never'`                     | Sombreado de campos de Word (solo visualización).                                                                                                                                                       |
| `decorations`                 | `DocxDecoration[]`                           | `[]`                          | Recuadros del host sobre los destinos en el Diseño de impresión (solo visualización).                                                                                                                   |
| `readAloud`                   | `ReadAloudOptions \| null`                   | `null`                        | Opciones de Leer en voz alta (`stopOnEdit`).                                                                                                                                                            |
| `collaboration`               | `DocxCollaborationOptions \| null`           | `null`                        | Comparte el documento en una sala mientras está definido; `null` sale. Mantenga estable el objeto.                                                                                                      |
| `storage`                     | `DocumentStorage \| null`                    | `null`                        | Almacenamiento del host para Archivo > Guardar y Abrir.                                                                                                                                                 |
| `fileProviders`               | `CloudFileProvider[] \| null`                | `null`                        | Ubicaciones en la nube en Archivo > Abrir.                                                                                                                                                              |
| `onlineVideoHosts`            | `string[] \| null`                           | `null`                        | Sitios que puede incrustar Insertar > Vídeo en línea.                                                                                                                                                   |
| `onlineVideoSearch`           | `OnlineVideoSearchProvider \| null`          | `null`                        | Búsqueda de vídeos del host.                                                                                                                                                                            |
| `buildingBlocksStore`         | `WordBuildingBlocksStore \| null`            | `null`                        | Bloques de construcción compartidos por todos los documentos.                                                                                                                                           |
| `fieldFileSource`             | `WordFieldFileSource \| null`                | `null`                        | Abre los archivos que nombran INCLUDETEXT e INCLUDEPICTURE al actualizar campos.                                                                                                                        |
| `documentSigner`              | `PackageSigner \| null`                      | `null`                        | Clave de firma para Firmar.                                                                                                                                                                             |
| `fonts`                       | `HostFontsOption`                            | ninguno                       | Archivos de fuente registrados antes del diseño e incrustados en la exportación a PDF.                                                                                                                  |
| `limits`                      | `DocxLoadLimits`                             | predeterminados del núcleo    | Límites del paquete para las cargas posteriores.                                                                                                                                                        |

`collaboration`, `customization`, `storage`, `fileProviders` y los demás objetos se reenvían cuando cambia el objeto, así que manténgalos estables en lugar de crear un literal nuevo en cada actualización. Un `documentModel` distinto reemplaza el documento; nunca cambie un modelo in situ.

## Eventos

| Prop de callback        | Carga                                            | Cuándo                                                                      |
| ----------------------- | ------------------------------------------------ | --------------------------------------------------------------------------- |
| `onDocumentChange`      | `DocumentModel`                                  | Se editó el documento.                                                      |
| `onDocumentError`       | `Error`                                          | Falló una carga, un guardado, una impresión o una edición.                  |
| `onDocumentWarning`     | `string`                                         | Un aviso no fatal.                                                          |
| `onDocumentLoad`        | `{ model, fileName, source }`                    | Se muestra un documento y está listo (`source`: `file`, `cloud` o `model`). |
| `onLiveStatus`          | `{ state, connection, received }`                | Han empezado los cambios en vivo, o ha cambiado su estado.                  |
| `onDirtyChange`         | `boolean`                                        | Aparecieron o se borraron los cambios sin guardar.                          |
| `onPageChange`          | `{ page, pageCount }`                            | Cambió la página o el número de páginas del Diseño de impresión.            |
| `onZoomChange`          | `number`                                         | Cambió el zoom, en porcentaje.                                              |
| `onModeChange`          | `{ mode, view }`                                 | Cambió el modo de edición o la vista del documento.                         |
| `onReadOnlyChange`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Cambió Edición / Visualización; refleje `hostReadOnly`.                     |
| `onSelectionChange`     | `DocxSelectionRange \| null`                     | La selección del cuerpo se movió.                                           |
| `onFieldSelect`         | `FieldSelection`                                 | La selección llegó a otro campo del cuerpo.                                 |
| `onFileCommand`         | `CustomEvent<FileCommandDetail>`                 | Cancelable: `preventDefault()` asume un comando de Archivo.                 |
| `onRibbonAction`        | `RibbonAction`                                   | Se usó un control de la cinta.                                              |
| `onRibbonCustomize`     | `string[]`                                       | Cambiaron los comandos de la cinta mostrados; guarde los ids.               |
| `onRibbonAddIn`         | `{ tab, command }`                               | Se eligió un comando de una pestaña del host.                               |
| `onCollaborationChange` | `DocxCollaborationState`                         | Empezó o se detuvo la compartición, se reconectó o cambiaron las personas.  |
| `onReady`               | `EditorHandle`                                   | Una vez, justo después de montar el editor (antes de cargar un documento).  |
| `onLoad`                | `{ model, fileName, source }`                    | El nombre compartido de `onDocumentLoad`.                                   |
| `onError`               | `Error`                                          | El nombre compartido de `onDocumentError`.                                  |

El gestor de `file-command` recibe el propio evento cancelable; los demás reciben el detalle. Cuando refleje `readOnly`, guarde `hostReadOnly`, para que un rol `viewer` en una sala compartida nunca se convierta en su propia configuración.

Las últimas filas son los callbacks de ciclo de vida estándar que comparten los adaptadores de todos los productos; cada uno se dispara una vez por evento, junto a su nombre de Word.

## El manejador imperativo

La `ref` es el manejador (`EditorHandle`). Es estable durante la vida del componente; cada miembro lee el editor montado cuando se llama.

```tsx
const editor = useRef<EditorHandle>(null);
editor.current?.goToPage(3);
const canUndo = editor.current?.canUndo() ?? false;
```

| Miembro                                                  | Devuelve                     | Qué hace                                                                          |
| -------------------------------------------------------- | ---------------------------- | --------------------------------------------------------------------------------- |
| `element`                                                | `DocxEditorElement`          | El `<docx-editor>`, para la [API del elemento](/es/api).                          |
| `load(bytes)`                                            | `Promise<void>`              | Abre bytes de `.docx`, `.doc` o PDF.                                              |
| `save()`                                                 | `Promise<Blob>`              | El `.docx` guardado; `dirty` se mantiene hasta `markClean()`.                     |
| `download(fileName?)`                                    | `Promise<void>`              | Guarda, descarga y marca como limpio.                                             |
| `markClean()`                                            | `void`                       | Declara guardado el contenido.                                                    |
| `openCloudFile(file)`                                    | `Promise<void>`              | Abre un archivo de un `CloudFileProvider`.                                        |
| `setLiveEnabled(isEnabled)`                              | `void`                       | Activa o desactiva el autoguardado y los cambios en vivo.                         |
| `dirty`                                                  | `boolean`                    | Cambios sin guardar (vuelva a leerlo en `dirty-change`).                          |
| `getPage()`, `getPageCount()`                            | `number`                     | Página y número de páginas del Diseño de impresión; `1` sin páginas.              |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | Navegación por páginas; `false` cuando no hay adónde ir.                          |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | Zoom en porcentaje (de 25 a 200, en pasos de 10).                                 |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | Historial; `false` mientras es de solo lectura, se carga o no hay nada que hacer. |
| `getSelection()`                                         | `DocxSelectionRange \| null` | La selección del cuerpo en posiciones de automatización.                          |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | Modo de edición efectivo; `setMode` fija el interruptor del host.                 |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | `print`, `draft`, `web`, `read`, `outline` o `focus`.                             |

Antes del montaje y después del desmontaje, los métodos lanzan `Editor is not mounted` (los asíncronos rechazan la promesa), `markClean()` no hace nada y `dirty` vale `false`. Ejecute el código que necesite un documento desde el evento de carga del documento: el número de páginas, el zoom y la selección entonces lo describen.

## Estado reactivo

`useWordEditorState(ref)` sigue al editor a través de la misma ref que usa el manejador. Devuelve una instantánea `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` y `fileName`), que vale `null` antes del montaje y después del desmontaje, y conserva el mismo objeto mientras nada cambie, de modo que el componente solo vuelve a renderizar ante un cambio real. Es seguro en StrictMode.

```tsx
import { WordEditor, useWordEditorState, type EditorHandle } from 'docx-react-viewer';

const editor = useRef<EditorHandle>(null);
const state = useWordEditorState(editor);
<WordEditor ref={editor} onReady={(handle) => handle.setZoom(120)} />;
<span>
	{state?.dirty ? 'Sin guardar' : 'Guardado'}, página {state?.page} de {state?.pageCount}
</span>;
```

Los callbacks (`onDirtyChange`, `onZoomChange`, `onModeChange`...) siguen funcionando cuando solo necesita un valor.

## Bloques de construcción

`useViewerBuildingBlocks(options)` devuelve `canvasProps` (para `DocumentCanvas`), `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` y `actions` como estado de React; pase `handle: ref` en las opciones para recibir el manejador. `Toolbar`, `PageNavigation` y `StatusBar` son componentes opcionales sobre las mismas props.

```tsx
const { canvasProps, actions, dirty } = useViewerBuildingBlocks({ documentModel, canEdit: true });
<button disabled={!actions.availability.undo} onClick={actions.undo}>Deshacer</button>
<DocumentCanvas {...canvasProps} className="page" />
```

Consulte [Bloques de construcción](/es/building-blocks) para cada campo y el modelo de `actions`.

## Limpieza

Desmontar el componente destruye el editor: se eliminan los escuchadores, se abandona la sala a la que se unió el adaptador y se elimina el elemento. React StrictMode monta, desmonta y vuelve a montar; la ref sigue al editor activo.

## Colaboración

Defina `collaboration` para compartir el documento cargado en una sala, y `null` para salir; `collaboration-change` informa del estado (`{ active, roomId, status, synced, people }`) y los bloques de construcción lo conservan como `collaboration`. Un rol `viewer` bloquea la edición (`getMode()` devuelve `view`). Consulte [Colaboración](/es/collaboration).

## Temas

`theme` es `light`, `dark` o `auto` (sigue el ámbito `data-office-theme` más cercano y, después, el sistema). El marco lee los tokens compartidos `--office-*`, así que un ancestro `data-office-theme` da al editor el mismo tema que al resto de la página; `themeColors` aplica encima las sustituciones `--dve-*` de Word. El tema nunca cambia el documento. Consulte [Temas](/es/theming).

## Colaboración, valores predeterminados y asistente

Importe desde `docx-react-viewer`: `useWordCollaboration`, `useWordAssistant`, `useAssistantBridge`, `OfficeDefaultsProvider` y `useOfficeDefaults`. Los ganchos reciben la misma `ref` que `WordEditor`.

```tsx
const editor = useRef<EditorHandle>(null);
const { status, owner, join, leave } = useWordCollaboration(editor);
const { pending, approve, reject } = useWordAssistant(editor, { mode: 'review' });
<OfficeDefaultsProvider theme="dark" locale="de">
	<WordEditor ref={editor} />
</OfficeDefaultsProvider>;
```

Las reglas, los modos y los límites están en [Colaboración, valores predeterminados y asistente](/es/host-features).
