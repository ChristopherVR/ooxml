# Almacenamiento gestionado por el host

Para un proveedor de archivos existentes de Microsoft Graph con una demostración sin registro de aplicación, consulte [Integración con OneDrive](/es/guide/onedrive) y [pruebas de OneDrive](/es/guide/onedrive-testing).

Cada enlace acepta una prop `storage` (en Angular: entrada; en Vanilla: opción) que entrega la E/S de archivos del visualizador al host. Es el contrato `DocumentStorage` de `ooxml-core/embedding`, el mismo que aceptan los editores de Word, Excel y Visio, y `ooxml-ui/pptx` lo reexporta como tipo.

```ts
import type { DocumentStorage } from 'ooxml-ui/pptx';

const storage: DocumentStorage = {
	// Required: File > Save and Save As.
	async save(bytes, { fileName, mimeType, reason }) {
		await uploadToMyServer(fileName, bytes, mimeType);
		// Optional: report the name the document now has.
		return { fileName };
	},
	// Optional, all three together: AutoRecover copies.
	readRecovery: (id) => myRecovery.get(id),
	writeRecovery: (entry) => myRecovery.put(entry),
	clearRecovery: (id) => myRecovery.delete(id),
	// Optional: lets Version History list the kept copies.
	listRecovery: () => myRecovery.list(),
};
```

## Guardar y Guardar como {#save-and-save-as}

Sin `storage`, el visualizador descarga el archivo guardado. Con él, Guardar y cada formato de Guardar como (`.pptx`, `.ppsx`, `.pptm`, `.ppt`) llaman a `storage.save(bytes, meta)` en su lugar:

- `meta.fileName` es el nombre base del origen más la extensión del formato escrito (`savedPresentationFileName`), así que `report.ppt` se guarda como `report.pptx`.
- `meta.mimeType` sigue al formato (`.ppt` es el tipo OLE2, `.ppsx` y `.pptm` tienen los suyos propios).
- `meta.reason` es el comando que se ejecutó: `'save'` para Archivo > Guardar (la barra de título, el elemento Guardar del backstage, la barra de herramientas móvil y `downloadPptx()` en Vanilla/Svelte), y `'saveAs'` para cada entrada de Guardar como, incluida Guardar como > Presentación de PowerPoint (.pptx).
- Lo que responde `save` decide adónde va el siguiente Guardar. Rechace cuando el usuario cancele. Resuelva con `{ keepOriginal: true }` si guardó una copia aparte: la presentación abierta sigue siendo lo que era. Cualquier otro éxito significa que la presentación es ahora el archivo que guardó, con el `fileName` devuelto o, si no, con el nombre que recibió, y un `'save'` posterior se refiere a ese archivo.

Una presentación iniciada con Archivo > Nuevo no pertenece a ningún archivo. Sus guardados llegan como `'saveAs'` con el nombre `presentation.pptx`, sea cual sea el comando ejecutado, así que no los escriba sobre el archivo que abrió. Deshacer no vuelve desde ella a la presentación de un archivo. Su copia de recuperación tiene una clave propia. Una instantánea de ella (`getSaveSnapshot()`) lleva `keepOriginal: true` por el mismo motivo.

- Un guardado correcto le da un archivo: el visualizador muestra el nombre y los guardados posteriores llegan como `'save'` con él. Si pasa usted mismo ese nombre como `fileName`, su `fileName` y su `filePath` vuelven a aplicarse.
- Tras una copia aparte o un guardado rechazado sigue sin tener archivo. Otro `fileName` o `filePath` por sí solo no le da uno, ya que puede que solo esté cambiando el nombre del archivo al que sustituyó.
- Si guarda usted una instantánea, `acknowledgeSave(revision)` indica que ya está guardada: la presentación es entonces un archivo llamado `presentation.pptx`, y las instantáneas posteriores no llevan `keepOriginal`.
- Cuando el contenido es una prop, devolver los bytes que recibió del visualizador (`onContentChange={setContent}`) no es otro documento. En Vanilla, `loadFile(bytes)` siempre abre otro documento.
- `getContent()`, el evento de cambio de contenido y el evento de autoguardado entregan las diapositivas en pantalla, tras Nuevo las de la nueva presentación, y sus datos no lo indican. No las escriba sobre el archivo que abrió; use `storage` o `getSaveSnapshot()`, que distinguen ambos casos.
- Un host que abre Nuevo por sí mismo (`onNewFile`) no se encuentra con nada de esto.
- En una sesión de colaboración, Nuevo solo muestra un aviso, porque las diapositivas nuevas sustituirían las de todos.

Un guardado fallido (la función `save()` del host rechazó la promesa, o la serialización falló) se informa de la misma forma en los cinco enlaces: el evento `error` del enlace (`onError`, `@error`, `(error)`, `onerror`) recibe `Save failed: <reason>`, el usuario ve el aviso "Save failed" en la pila de avisos del visualizador, y la copia de AutoRecover se conserva (solo se descarta tras un guardado correcto y si Opciones > Guardar lo pide). Los métodos de guardado resuelven la promesa en lugar de rechazarla.

Los bytes son los mismos que devuelve `getContent()`, así que una presentación protegida con contraseña se entrega cifrada.

## Copias de recuperación {#recovery-copies}

El autoguardado de recuperación (las props `autosave` y `autosaveIntervalMs`, indexadas por `filePath`) escribe normalmente en la base de datos IndexedDB propia de la biblioteca. Cuando `storage` proporciona `readRecovery`, `writeRecovery` y `clearRecovery`, cada ruta de recuperación las usa en su lugar: el escritor de autoguardado, el aviso de recuperación que aparece al cargar (y su botón Descartar), la limpieza tras un guardado correcto, el Historial de versiones, Archivo > Abrir > Reciente, Cuenta > Almacenamiento y privacidad y `restoreSessionDeck(storage)`. El ID de la entrada es la clave `filePath`; `savedAt` es una marca de tiempo en milisegundos. Un almacenamiento que solo proporcione algunos de los tres métodos se ignora para la recuperación, y IndexedDB sigue en uso.

Las listas (Recientes, uso de la cuenta, Historial de versiones) necesitan `listRecovery`; sin él, esas listas están vacías. La limpieza de Opciones > Guardar ("Eliminar archivos en caché", "borrar caché al cerrar" y la purga por "retención de caché") borra las copias del host solo si proporciona `listRecovery`. Sin él, el visualizador no toca las copias del host, y la retención es responsabilidad del host.

## Cambios en vivo {#live-changes}

Un almacenamiento con `live` avisa al visualizador cuando otra persona ha guardado el archivo abierto. El proveedor de OneDrive lo tiene con `createOneDriveFileProvider({ live: true })`; su propio almacenamiento puede implementar `DocumentStorage.live`. Sin él no cambia nada de lo descrito en esta página.

- Lo que otros guardan aparece en las diapositivas como cambios: la selección, la diapositiva en pantalla, el zoom y los pasos de deshacer se mantienen, y deshacer nunca revierte lo que otros escribieron. Nada cambia mientras se edita un cuadro de texto, se recorta una imagen, se arrastra algo o hay un menú o cuadro de diálogo abierto.
- Una presentación con diapositivas continúa mientras las diapositivas cambian. **Keep Slides Updated** (pestaña Slide Show, Set Up Slide Show y Vista del moderador) es el ajuste: activado, un cambio aparece en cuanto no se ejecuta ningún efecto ni transición. Desactivado, y para un cambio que quitaría la diapositiva en pantalla, cambiaría sus efectos o detendría sus medios, la barra de herramientas y la Vista del moderador ofrecen Update Slides. La ventana del público sigue al presentador. El ajuste es `advanced.slideShowKeepUpdated`, activado de forma predeterminada; un valor en `customization.options.defaults` o `customization.options.locked` decide por sus usuarios.
- Las ediciones hechas en el visualizador se guardan solas mediante `storage.save()`, con `meta.isAutomatic: true`. Ese guardado nunca pregunta. Cuando usted y otra persona cambiaron lo mismo, una barra bajo la cinta lo indica y Archivo > Guardar permite al usuario elegir. Cuando el archivo está bloqueado, las ediciones permanecen en el visualizador, sin guardar, y se guardan más tarde.
- Una presentación de solo lectura, una firmada y una que se guardaría en otro formato (`.ppt`) muestran los cambios de los demás, pero no se guardan solas. Una presentación protegida con contraseña o compartida (una sesión de colaboración) no tiene cambios en vivo.
- Su `storage` contiene la presentación que usted pasó. Una nueva, y una que el usuario elige con Archivo > Abrir desde el dispositivo o desde Reciente, es otra presentación: no tiene cambios en vivo y nunca se guarda sola hasta que el propio Archivo > Guardar del usuario la haya puesto en su almacenamiento. Una copia de recuperación tampoco los tiene; Archivo > Guardar la almacena como copia aparte.
- Establezca el almacenamiento del siguiente archivo junto con su contenido. Un almacenamiento que sustituye a otro mientras hay una presentación abierta no se sigue, y nada se guarda en él de forma automática, hasta que se cargue su contenido o Archivo > Guardar haya guardado allí la presentación. Volver a establecer el almacenamiento anterior reanuda sus cambios en vivo.
- El interruptor AutoSave de la barra de título los activa y desactiva junto con las copias de recuperación. Es una preferencia única del usuario, activada de forma predeterminada. `autosave: false` solo prohíbe las copias de recuperación: los cambios en vivo siguen funcionando y el interruptor también. `setLiveEnabled(isEnabled)` en el visualizador hace lo mismo que el interruptor.
- El evento de estado en vivo (`onLiveStatus`, `@live-status`, `(liveStatus)`, `onlivestatus`) recibe un `LiveStatus` cada vez que cambia el estado. Todos los paquetes exportan el tipo.

## Sin evento `file-command` {#no-file-command-event}

Los elementos de Word, Excel y Visio anuncian un evento `file-command` cancelable antes de Guardar, Abrir y Nuevo. Los enlaces de PowerPoint no tienen ese evento: para tomar el control del guardado, pase `storage`; para tomar el control de Archivo > Abrir y Archivo > Nuevo, use `onOpenFile` y `onNewFile` (en Vue y Angular: las entradas con esos nombres; en Svelte: `onopenfile` y `onnewfile`). `onNewFile` recibe el ID de la plantilla elegida, y `backstagePresentationBytes(id)` de `ooxml-ui/pptx` crea su presentación para que usted la abra como un documento propio. La presentación abierta no se toca.
