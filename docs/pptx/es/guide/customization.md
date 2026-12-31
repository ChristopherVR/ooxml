---
title: Personalización de la interfaz
description: Oculte, bloquee, reasigne o sustituya desde código cualquier parte de la interfaz del visualizador (pestañas y botones de la cinta, páginas, secciones y ajustes de Archivo > Opciones, la pestaña Archivo, menús contextuales, métodos abreviados de teclado, paneles, funciones, cuadros de diálogo y capacidades), o cambie el cuadro de diálogo de Configuración, el inspector, los paneles y las páginas de Archivo por su propia interfaz, con un único objeto independiente del framework que funciona igual en React, Vue, Angular, Svelte y Vanilla JS.
---

# Personalización de la interfaz {#ui-customization}

Establezca la opción `inspectorInitiallyOpen` del visualizador en `false` para empezar con el inspector de propiedades cerrado. El botón del panel y los iniciadores de grupo de la cinta aún pueden abrirlo. Omita la opción para conservar el valor predeterminado del enlace para escritorio o móvil; los cambios posteriores en esta opción inicial no restablecen el estado del panel del usuario.

Oculte tarjetas individuales del inspector sin selección con la personalización compartida:

```ts
const customization: ViewerCustomization = {
	inspector: { hiddenCards: ['presentation', 'theme', 'themeOverride', 'slideSize'] },
};
```

Los ids de tarjeta son `presentation`, `theme`, `themeOverride`, `slideSize`, `slideTransition`, `notesHandout`, `document`, `tags`, `slide`, `slideBackground` y `templateBackground`. Cada id oculta esa tarjeta allí donde el enlace la ofrece. `updateCustomization({ inspector: { hiddenCards: [] } })` restaura las tarjetas en caliente. La visibilidad de las tarjetas se limita a cada visualizador, con independencia de la apertura y el cierre del inspector.

La pestaña Propiedades es un panel Formato de secciones plegables elegidas según la selección (Fuente y Párrafo para un cuadro de texto, Relleno y Contorno para una forma, Imagen, Tabla, Gráfico, Organizar, Tamaño y posición, ...). Oculte secciones con `inspector.hiddenSections` y mueva secciones al principio con `inspector.sectionOrder`; la tecla Tab sigue ese mismo orden:

```ts
const customization: ViewerCustomization = {
	inspector: { hiddenSections: ['effects'], sectionOrder: ['sizePosition'] },
};
```

Los ids de sección son `slide`, `font`, `paragraph`, `picture`, `table`, `chart`, `smartArt`, `media`, `object`, `fill`, `outline`, `effects`, `arrange`, `sizePosition`, `altText` y `action`. Las secciones abiertas se recuerdan por tipo de selección solo durante la sesión; no se almacena nada.

Todos los enlaces muestran la misma interfaz al estilo de PowerPoint: una cinta, una pestaña Archivo, un cuadro de diálogo Archivo > Opciones (Configuración), menús contextuales, un mapa de teclado, un riel de diapositivas, un inspector, una barra de estado y un puñado de cuadros de diálogo. La mayoría de las integraciones no necesitan todo eso. Un quiosco no quiere ninguna interfaz de edición; un portal corporativo quiere eliminar el asistente de IA y fijar el nombre del autor al del usuario autenticado; una herramienta didáctica quiere una cinta de tres pestañas.

Todo ello es un solo objeto, `ViewerCustomization`, que se pasa al visualizador y se puede cambiar en tiempo de ejecución:

```ts
import type { ViewerCustomization } from 'pptx-react-viewer'; // or vue / angular / svelte / vanilla

const customization: ViewerCustomization = {
	ribbon: {
		hiddenTabs: ['draw', 'record'],
		hiddenGroups: ['insert.media'],
		hiddenButtons: ['broadcast', 'home.font.changeCase'],
	},
	options: {
		hiddenPages: ['trust', 'addIns'],
		locked: { 'general.userName': 'Ada Lovelace' },
		defaults: { 'advanced.showGrid': true },
	},
	contextMenu: { hiddenElementCommands: ['save-as-picture'] },
	keyboard: { disabled: ['newSlide'], remap: { duplicate: 'Mod+Shift+D' } },
	hiddenPanels: ['notes'],
	disabledFeatures: ['ai'],
	hiddenDialogs: ['broadcast'],
	hiddenExportFormats: ['video', 'gif'],
	capabilities: { print: false },
	regions: { 'dialog.options': 'acme-settings' }, // your own Settings view
};
```

El objeto, sus tipos, sus catálogos de ids y los métodos auxiliares son idénticos en los cinco enlaces. La lógica reside una sola vez en `ooxml-ui/pptx` (`src/ui/src/pptx/render/customization/`), de modo que una personalización que funciona en React funciona igual en Svelte.

[[toc]]

## Qué se puede configurar {#what-you-can-configure}

Todo lo que sigue es un campo de `customization` (esta guía) o una prop del componente del visualizador (la guía propia del enlace). Los campos de personalización:

| Desea                                                                                                                                    | Campo                                                                                                           |
| ---------------------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------- |
| Ocultar pestañas, grupos, controles y botones de barra de herramientas de la cinta                                                       | `ribbon.hiddenTabs`, `ribbon.hiddenGroups`, `ribbon.hiddenButtons`                                              |
| Añadir sus propias pestañas de cinta                                                                                                     | la prop `ribbonAddIns` ([más abajo](#host-ribbon-tabs-ribbonaddins))                                            |
| Ocultar, bloquear o establecer valores predeterminados de páginas, secciones y ajustes de Archivo > Opciones                             | `options.hiddenPages`, `options.hiddenSections`, `options.hiddenSettings`, `options.locked`, `options.defaults` |
| Eliminar por completo Archivo > Opciones                                                                                                 | `hiddenDialogs: ['options']`                                                                                    |
| Sustituir Archivo > Opciones por su propia vista de Configuración                                                                        | `regions['dialog.options']`                                                                                     |
| Ocultar páginas y tarjetas de la pestaña Archivo                                                                                         | `backstage.hiddenPages`, `backstage.hiddenCards`                                                                |
| Añadir sus propias páginas a la pestaña Archivo                                                                                          | `backstage.extraPages`                                                                                          |
| Sustituir una página de la pestaña Archivo                                                                                               | `regions['backstage.<page>']`                                                                                   |
| Ocultar o añadir comandos del menú contextual                                                                                            | `contextMenu.*`                                                                                                 |
| Desactivar o reasignar métodos abreviados                                                                                                | `keyboard.*`                                                                                                    |
| Ocultar paneles (inspector, riel de diapositivas, notas, barra de estado, barra de título, Panel de selección, Buscar y reemplazar, ...) | `hiddenPanels`                                                                                                  |
| Sustituir el inspector, el riel de diapositivas, las notas o la barra de estado                                                          | `regions.inspector`, `regions.slidesPane`, `regions.notes`, `regions.statusBar`                                 |
| Ocultar tarjetas del inspector                                                                                                           | `inspector.hiddenCards`                                                                                         |
| Desactivar IA, colaboración, comentarios, modo de presentación, Editar puntos                                                            | `disabledFeatures`                                                                                              |
| Eliminar cuadros de diálogo y todos los puntos de entrada que los abren                                                                  | `hiddenDialogs`                                                                                                 |
| Sustituir el cuerpo del cuadro de diálogo Compartir, Difundir o Imprimir                                                                 | `regions['dialog.share']`, `regions['dialog.broadcast']`, `regions['dialog.print']`                             |
| Eliminar formatos de exportación                                                                                                         | `hiddenExportFormats`                                                                                           |
| Eliminar herramientas de dibujo                                                                                                          | `hiddenDrawingTools`                                                                                            |
| Hacer la presentación de solo lectura, o prohibir exportar, imprimir, compartir, copiar, presentar o comentar                            | `capabilities`                                                                                                  |

## Conceptos {#concepts}

### Ocultar, bloquear, valor predeterminado {#hide-lock-default}

Hay tres cosas distintas que puede hacer con un ajuste de Archivo > Opciones, y se combinan:

| Desea                                                             | Use                                                                          |
| ----------------------------------------------------------------- | ---------------------------------------------------------------------------- |
| Que el usuario nunca vea el ajuste                                | `options.hiddenSettings: ['general.userInitials']`                           |
| Que el ajuste tenga un valor fijo que el usuario no pueda cambiar | `options.locked: { 'general.userName': 'Ada' }` (se muestra de solo lectura) |
| Ambas cosas: un valor fijo y ningún control                       | ponga el id en `locked` **y** en `hiddenSettings`                            |
| Un valor inicial distinto que el usuario aún puede cambiar        | `options.defaults: { 'advanced.showGrid': true }`                            |

- Un valor **bloqueado** se fuerza de inmediato en el almacén de opciones y se ignora toda escritura posterior sobre él, venga de donde venga (el cuadro de diálogo, un conmutador de la cinta que escribe la misma opción, Restablecer). El control se muestra desactivado con la información en pantalla "Su organización administra este ajuste". Los valores bloqueados nunca se escriben en las preferencias guardadas del usuario, de modo que al quitar el bloqueo el usuario recupera su propio valor.
- Un valor **predeterminado** sustituye al valor predeterminado integrado para los usuarios que no han guardado una elección propia, y pasa a ser aquello a lo que vuelve Restablecer. Los valores predeterminados del host tampoco se persisten: si cambia el valor predeterminado en una versión posterior, todo usuario que nunca tocó ese ajuste lo sigue, mientras que quienes sí lo hicieron conservan su elección.

### Reglas derivadas {#derived-rules}

Algunos ids desactivan más de un punto de entrada, de modo que no tiene que enumerar cada botón que abre un cuadro de diálogo. Estas reglas se aplican una sola vez, en el resolvedor compartido:

- `hiddenDialogs: ['share']` elimina el botón Compartir, la página Archivo > Compartir y la tarjeta Compartir. `['print']` elimina Archivo > Imprimir y la tarjeta Imprimir; `['export']` elimina el botón Exportar y Archivo > Exportar; `['options']` elimina Archivo > Opciones.
- `disabledFeatures: ['collaboration']` oculta los cuadros de diálogo Compartir y Difundir (y, por tanto, todo lo anterior para ellos).
- `disabledFeatures: ['ai']` elimina el conmutador y el panel de IA, las entradas "Preguntar a la IA" / "Corregir con IA" del menú contextual y la página IA de Archivo > Opciones, incluso cuando el host pasa una configuración `ai`.
- `disabledFeatures: ['comments']` elimina la entrada Agregar comentario del menú contextual y los grupos Comentarios de las pestañas Insertar y Revisar.
- `disabledFeatures: ['presentMode']` elimina la pestaña Presentación con diapositivas de la cinta y los métodos abreviados F5 / Mayús+F5 para iniciar la presentación.
- `hiddenExportFormats` elimina tarjetas individuales de Archivo > Exportar; ocultar los seis elimina también el botón Exportar y la página.
- Ocultar un panel elimina los controles de la cinta y los métodos abreviados que lo abren: `findReplace` se lleva consigo Inicio > Buscar / Reemplazar y Ctrl+F / Ctrl+H, `selectionPane` Vista > Panel de selección, `accessibilityPane` Revisar > Comprobar accesibilidad y Ayuda > Comprobador de accesibilidad, `comparePane` Revisar > Comparar, y `notes` los botones de Notas.
- Ocultar un cuadro de diálogo hace lo mismo con sus puntos de entrada: `hyperlink` elimina Insertar > Vínculo, la entrada Vínculo del menú y Ctrl+K; `equation` Insertar > Ecuación; `pasteSpecial` su método abreviado; `slideTemplates` la entrada Plantillas de diapositiva de Inicio > Nueva diapositiva; `passwordProtection` y `signatures` sus tarjetas de Archivo > Información.
- `capabilities` se expande en las listas anteriores (consulte [Capacidades](#capabilities)).
- Una sección de Opciones que pierde todos sus controles se elimina; una página de Opciones que pierde todas sus secciones se elimina. Los menús reparan sus separadores cuando se oculta la primera entrada de un grupo.

### Props y la API imperativa {#props-and-the-imperative-api}

Pase el objeto como la prop `customization` (entrada, opción) para configurarlo desde el principio, y use los métodos auxiliares imperativos del manejador del componente para cambiarlo mientras el visualizador se ejecuta. Cada cambio vuelve a renderizar de inmediato la interfaz afectada; no hace falta volver a montar nada.

- La **prop sustituye**: cuando entrega al visualizador un nuevo objeto `customization`, este pasa a ser la personalización completa y descarta las ediciones hechas con métodos auxiliares desde entonces. Mantenga el objeto estable (memorícelo o guárdelo en el estado) salvo que quiera sustituirlo.
- Los **métodos auxiliares combinan**: `hideRibbonTab('draw')` añade un id a lo que ya hay. `updateCustomization(patch)` combina un nivel de profundidad (cada sección se combina campo a campo; una lista que usted pasa sustituye a esa lista).

### Compatibilidad: `hiddenActions` y Personalizar cinta {#back-compat-hiddenactions-and-customize-ribbon}

La prop `hiddenActions`, más antigua, sigue funcionando. Se une con `ribbon.hiddenTabs` y `ribbon.hiddenButtons`, de modo que puede migrar a su propio ritmo. Las elecciones propias del usuario en Archivo > Opciones > Personalizar cinta se unen además: una pestaña se muestra solo si ni el host ni el usuario la ocultaron.

### Grupos y controles de la cinta {#ribbon-groups-and-controls}

Por debajo del nivel de pestaña, cada grupo de la cinta y cada control dentro de un grupo tiene un id estable de un catálogo compartido: `<tab>.<group>` para un grupo y `<tab>.<group>.<control>` para un control, nombrados según los rótulos del propio PowerPoint (`home.font`, `home.font.bold`, `insert.media.media`, `view.show.ruler`). Las pestañas contextuales que aparecen para una selección (`shapeFormat`, `pictureFormat`, `tableDesign`, `tableLayout`, `chartDesign`, `chartFormat`, `smartArtDesign`) se direccionan del mismo modo, y sus ids de pestaña los acepta `ribbon.hiddenTabs`.

```ts
const customization: ViewerCustomization = {
	ribbon: {
		hiddenGroups: ['home.editing', 'insert.media'],
		hiddenButtons: ['home.font.changeCase', 'home.paragraph.columns', 'mergeShapes'],
		hiddenTabs: ['chartDesign'],
	},
};
```

`ribbon.hiddenButtons` acepta ambos tipos de id: los botones de barra de herramientas de nivel superior más antiguos (`share`, `zoom`, ...) y los controles de cinta catalogados. `mergeShapes` / `home.arrange.mergeShapes` y `crop` / `home.arrange.crop` nombran el mismo control, así que cualquiera de las dos grafías lo oculta. Cualquiera de las dos grafías de recortar oculta también el segundo punto de entrada de recorte, `pictureFormat.size.crop` (Formato de imagen > Tamaño); nombrar `pictureFormat.size` o `pictureFormat.size.crop` oculta solo ese. Las listas completas están en la [referencia](#ribbon-groups-ribbon-hiddengroups) más abajo.

Una pestaña a la que no le queda ningún comando se oculta y vuelve con su primer comando. Presentación con diapositivas siempre permanece, porque sus opciones no tienen id. En una pestaña contextual, oculte el grupo Organizar por su propio id: sus comandos llevan los ids de Inicio. Una pestaña Grabar vacía deja el botón Grabar junto a las pestañas.

El menú Presentar sigue la misma configuración de grupos y botones que la pestaña Presentación con diapositivas. Ocultar `slideShow.setUp` quita de ese menú Ensayar intervalos y Configurar presentación con diapositivas. Ocultar `slideShow.captions`, o solo `slideShow.captions.subtitles`, quita también el conmutador de subtítulos de la Vista del presentador. Puede cambiar estos ajustes durante una presentación.

Los subtítulos en directo usan el reconocimiento de voz del navegador, que en algunos navegadores envía el sonido del micrófono a un servidor del fabricante. Ocultar el botón deja activas la tecla `J` y la casilla de Configurar presentación con diapositivas. Para desactivar los subtítulos en todas partes:

```ts
const customization = { captions: { enabled: false } };
```

Ensayar con Coach mide el sonido del micrófono en el dispositivo. Solo reconoce palabras cuando el navegador lo hace en el dispositivo; con `speech` lo hace su propio servicio. El cuadro de diálogo previo al ensayo nombra el servicio, que recibe el sonido solo cuando la persona lo ha marcado:

```ts
const customization: ViewerCustomization = {
	coach: {
		speech: { name: 'Contoso Speech', languages: ['en', 'de'], listen: listenWithContoso },
		pace: { min: 110, max: 150 },
	},
};
```

`coach: { enabled: false }` quita el comando. `allowsDeviceSpeech: false` deja solo el sonido y `speech`. `allowsOnlineSpeech: true` ofrece también el reconocimiento en línea del navegador, que envía la voz a su fabricante; se pregunta antes de cada ensayo. `fillers` y `wording` amplían las listas de palabras integradas. Los tipos proceden de `ooxml-core/speech`.

Las ideas de diseño se crean en el dispositivo. Su propio servicio puede añadir más: es una función que recibe el texto y las posiciones de los objetos de la diapositiva y responde con posiciones. Cada respuesta se comprueba; se descarta la que cortaría, taparía o perdería contenido. El panel nombra el servicio y, mientras está abierto, el texto de la diapositiva se envía allí:

```ts
const customization: ViewerCustomization = {
	designer: { provider: { name: 'Contoso Design', suggest: askContoso } },
};
```

`hasOnlyProviderIdeas: true` omite las ideas integradas y `designer: { enabled: false }` quita el comando y el panel. Los tipos proceden de `ooxml-core/pptx/designer`.

Cada enlace etiqueta el marcado de su cinta con `data-ribbon-group` y `data-ribbon-control` y renderiza una hoja de estilos que genera el modelo compartido a partir de la personalización resuelta, limitada a ese visualizador (`data-pptx-ribbon-scope`), de modo que un grupo o control oculto se elimina del diseño y del árbol de accesibilidad de la misma manera en los cinco enlaces. Los atributos son además un gancho estable para su propio estilo o sus pruebas.

### Pestañas de cinta del host (`ribbonAddIns`) {#host-ribbon-tabs-ribbonaddins}

La personalización quita cosas; `ribbonAddIns` añade una pestaña propia después de Ayuda, como hace un complemento de Office. Es una prop independiente en cada enlace (`ribbonAddIns` en React, Svelte y las opciones de vanilla, `:ribbon-add-ins` en Vue, `[ribbonAddIns]` en Angular; la instancia de vanilla también tiene `setRibbonAddIns(tabs)`), y acepta el mismo descriptor simple que usan los editores de Word, Excel y Visio:

```tsx
const tabs = [
	{
		id: 'reports',
		label: 'Reports',
		groups: [
			{
				label: 'Export',
				commands: [
					{ id: 'export', label: 'Export', icon: 'save', run: () => exportReport() },
					{ id: 'options', label: 'Options', size: 'small' },
				],
			},
		],
	},
];

<PowerPointViewer content={bytes} ribbonAddIns={tabs} />;
```

Un comando elegido ejecuta su callback `run` y después despacha desde dentro del visualizador un evento DOM `office-ribbon-add-in` con propagación (`detail: { tab, command }`), de modo que un solo listener en el contenedor del visualizador oye todos los comandos del host. No existe una prop de callback por enlace para ello.

- Una pestaña no puede tomar el id de una pestaña integrada ni contextual; esa pestaña se deja fuera. `label` es su propio texto y no se traduce.
- Los comandos con `size: 'small'` llenan columnas de tres. La cinta de PowerPoint no tiene lista desplegable para los comandos del host, así que un comando con `items` se dibuja como sus elementos, como comandos pequeños titulados con el rótulo del padre.
- Pasar de nuevo un descriptor igual, como hace un framework en cada renderizado, conserva los controles de la pestaña y solo sustituye los callbacks. Quitar la pestaña que se está mostrando devuelve la cinta a Inicio.
- Las pestañas del host se muestran solo en la cinta de escritorio; la barra de herramientas del teléfono y su hoja de menú no las enumeran.
- `hiddenActions` y `ribbon.hiddenTabs` no se aplican a las pestañas del host: omita una pestaña de la lista para ocultarla.

## La API imperativa {#the-imperative-api}

Cada enlace expone estos métodos en el manejador de su componente (`ref` de React, ref de plantilla de Vue, instancia del componente de Angular, `bind:this` de Svelte, instancia de Vanilla):

| Método                                                                  | Efecto                                                                                        |
| ----------------------------------------------------------------------- | --------------------------------------------------------------------------------------------- |
| `getCustomization()`                                                    | La `ViewerCustomization` actual (una instantánea; no la mute).                                |
| `setCustomization(c)`                                                   | Sustituye la personalización completa.                                                        |
| `updateCustomization(patch)`                                            | Combina una personalización parcial.                                                          |
| `resetCustomization()`                                                  | Vuelve a la interfaz estándar.                                                                |
| `hideRibbonTab(id)` / `showRibbonTab(id)`                               | Alterna una pestaña de la cinta (el id de una pestaña contextual impide que aparezca).        |
| `hideRibbonGroup(id)` / `showRibbonGroup(id)`                           | Alterna un grupo dentro de una pestaña (`home.font`).                                         |
| `hideToolbarButton(id)` / `showToolbarButton(id)`                       | Alterna un botón de la barra de herramientas, un grupo de controles o un control de la cinta. |
| `hideRibbonControl(id)` / `showRibbonControl(id)`                       | Alterna un control de la cinta (`home.font.bold`).                                            |
| `hideOptionsPage(id)` / `showOptionsPage(id)`                           | Alterna una página de Archivo > Opciones.                                                     |
| `hideOptionsSection(id)` / `showOptionsSection(id)`                     | Alterna una sección de una página de Opciones.                                                |
| `hideSetting(id)` / `showSetting(id)`                                   | Alterna un ajuste.                                                                            |
| `lockSetting(id, value, hidden?)`                                       | Fija un ajuste en `value`; `hidden: true` también elimina su control.                         |
| `unlockSetting(id)`                                                     | Quita un bloqueo.                                                                             |
| `setSettingDefault(id, value)`                                          | Establece un valor predeterminado del host (`undefined` lo borra).                            |
| `hideBackstagePage(id)` / `showBackstagePage(id)`                       | Alterna una página de la pestaña Archivo.                                                     |
| `hideBackstageCard(id)` / `showBackstageCard(id)`                       | Alterna una tarjeta de acción de la pestaña Archivo.                                          |
| `hideContextMenuCommand(id)` / `showContextMenuCommand(id)`             | Alterna una entrada del menú contextual de elementos.                                         |
| `hideCanvasContextMenuCommand(id)` / `showCanvasContextMenuCommand(id)` | Alterna una entrada del menú contextual del lienzo vacío.                                     |
| `disableShortcut(id)` / `enableShortcut(id)`                            | Alterna un método abreviado del editor.                                                       |
| `remapShortcut(id, chords)`                                             | Mueve un comando a nuevas combinaciones; `undefined` restaura la combinación integrada.       |
| `setPanelVisible(id, visible)`                                          | Muestra u oculta una región de la interfaz.                                                   |
| `setFeatureEnabled(id, enabled)`                                        | Activa o desactiva un área de funciones.                                                      |
| `setDialogAvailable(id, available)`                                     | Permite o elimina un cuadro de diálogo y sus puntos de entrada.                               |
| `setCapability(id, allowed)`                                            | Cambia una capacidad; `undefined` la devuelve al valor predeterminado.                        |
| `setRegion(id, renderer)`                                               | Sustituye una región por su interfaz; `undefined` restaura la integrada.                      |
| `addBackstagePage(page)` / `removeBackstagePage(id)`                    | Añade (o sustituye por id) y elimina una página de host de la pestaña Archivo.                |

### Combinaciones de teclas {#shortcut-chords}

Una combinación es `Modificador+Modificador+Tecla`: los modificadores son `Mod` (Ctrl en Windows y Linux, Cmd en macOS), `Ctrl`, `Meta`, `Alt` y `Shift`; la tecla es un valor de `KeyboardEvent.key` como `D`, `Delete`, `ArrowLeft` o `F2` (escriba `Plus` para `+`). Las letras no distinguen mayúsculas de minúsculas. Un comando reasignado deja de responder a su combinación integrada. Las combinaciones reasignadas conservan todas las protecciones integradas: nunca se disparan en un visualizador de solo lectura, durante una presentación con diapositivas, mientras el usuario escribe en un cuadro de texto o (para los comandos de selección) sin nada seleccionado. `nudge` y `escape` se pueden desactivar, pero no reasignar.

## Uso por enlace {#per-binding-usage}

::: code-group

```tsx [React]
import { PowerPointViewer } from 'pptx-react-viewer';
import type { PowerPointViewerHandle, ViewerCustomization } from 'pptx-react-viewer';
import { useMemo, useRef } from 'react';

export function Deck({ bytes }: { bytes: Uint8Array }) {
	const viewer = useRef<PowerPointViewerHandle>(null);
	// Memoise: a new object each render would replace helper edits.
	const customization = useMemo<ViewerCustomization>(
		() => ({ ribbon: { hiddenTabs: ['draw'] }, disabledFeatures: ['ai'] }),
		[],
	);
	return (
		<>
			<button onClick={() => viewer.current?.hideRibbonTab('insert')}>Hide Insert</button>
			<PowerPointViewer ref={viewer} content={bytes} canEdit customization={customization} />
		</>
	);
}
```

```vue [Vue]
<script setup lang="ts">
import { PowerPointViewer } from 'pptx-vue-viewer';
import type { PowerPointViewerExpose, ViewerCustomization } from 'pptx-vue-viewer';
import { ref } from 'vue';

defineProps<{ bytes: Uint8Array }>();
const viewer = ref<PowerPointViewerExpose | null>(null);
const customization: ViewerCustomization = {
	ribbon: { hiddenTabs: ['draw'] },
	disabledFeatures: ['ai'],
};
</script>

<template>
	<button @click="viewer?.hideRibbonTab('insert')">Hide Insert</button>
	<PowerPointViewer ref="viewer" :content="bytes" can-edit :customization="customization" />
</template>
```

```ts [Angular]
import { Component, viewChild } from '@angular/core';
import { PowerPointViewerComponent } from 'pptx-angular-viewer';
import type { ViewerCustomization } from 'pptx-angular-viewer';

@Component({
	selector: 'app-deck',
	imports: [PowerPointViewerComponent],
	template: `
		<button (click)="viewer()?.hideRibbonTab('insert')">Hide Insert</button>
		<pptx-viewer #viewer [content]="bytes" [canEdit]="true" [customization]="customization" />
	`,
})
export class DeckComponent {
	bytes: Uint8Array | null = null;
	readonly viewer = viewChild<PowerPointViewerComponent>('viewer');
	readonly customization: ViewerCustomization = {
		ribbon: { hiddenTabs: ['draw'] },
		disabledFeatures: ['ai'],
	};
}
```

```svelte [Svelte]
<script lang="ts">
	import { PowerPointViewer } from 'pptx-svelte-viewer';
	import type { ViewerCustomization } from 'pptx-svelte-viewer';

	let { bytes }: { bytes: Uint8Array } = $props();
	let viewer: ReturnType<typeof PowerPointViewer> | undefined = $state();
	const customization: ViewerCustomization = {
		ribbon: { hiddenTabs: ['draw'] },
		disabledFeatures: ['ai'],
	};
</script>

<button onclick={() => viewer?.hideRibbonTab('insert')}>Hide Insert</button>
<PowerPointViewer bind:this={viewer} source={bytes} editable {customization} />
```

```ts [Vanilla]
import { createPptxViewer } from 'pptx-vanilla-viewer';
import type { ViewerCustomization } from 'pptx-vanilla-viewer';

const customization: ViewerCustomization = {
	ribbon: { hiddenTabs: ['draw'] },
	disabledFeatures: ['ai'],
};
const viewer = createPptxViewer(document.getElementById('deck')!, {
	source: bytes,
	editable: true,
	customization,
});

document.getElementById('hide-insert')!.addEventListener('click', () => {
	viewer.hideRibbonTab('insert');
});
```

:::

## Sustituir una región por su propia interfaz {#replace-a-region-with-your-own-ui}

Ocultar elimina una región; sustituir conserva su lugar en el diseño y se lo cede a usted. El visualizador renderiza un contenedor vacío donde estaría la interfaz integrada (la columna del inspector, el cuerpo del cuadro de diálogo Opciones, una página de la pestaña Archivo) y usted lo rellena, en cualquier framework o en ninguno. Ponga el renderizador bajo `regions`:

```ts
const customization: ViewerCustomization = {
	regions: {
		'dialog.options': 'acme-settings', // a custom element you registered
		inspector: (container, context) => {
			const view = new AcmeInspector(container, context.viewer);
			view.show(context.selectedElementIds);
			return {
				update: (next) => view.show(next.selectedElementIds),
				destroy: () => view.dispose(),
			};
		},
	},
};
```

### Regiones {#regions}

| Región                                             | Qué se sustituye                                                                          | Qué conserva el visualizador                                                          |
| -------------------------------------------------- | ----------------------------------------------------------------------------------------- | ------------------------------------------------------------------------------------- |
| `inspector`                                        | El panel del inspector                                                                    | Su columna, ancho, controlador de redimensionado, estado abierto/cerrado y hoja móvil |
| `slidesPane`                                       | El riel de miniaturas de diapositivas                                                     | Su ancho y su estado de contracción                                                   |
| `notes`                                            | El panel de notas del orador                                                              | Su alto, controlador de redimensionado y estado de contracción                        |
| `statusBar`                                        | La barra de estado                                                                        | Su fila bajo el lienzo                                                                |
| `dialog.options`                                   | El cuerpo de Archivo > Opciones (el cuadro de diálogo de Configuración)                   | El marco del cuadro de diálogo: fondo, título, botón de cierre, Escape                |
| `dialog.share`, `dialog.broadcast`, `dialog.print` | El cuerpo de ese cuadro de diálogo                                                        | El marco del cuadro de diálogo                                                        |
| `backstage.<page>`                                 | El cuerpo de una página de la pestaña Archivo (`backstage.info`, `backstage.export`, ...) | La navegación, el título y el botón de retroceso de la pestaña Archivo                |

La lista completa está en la [referencia](#replaceable-regions-regions). Ocultar prevalece sobre sustituir: una región que además está oculta (mediante `hiddenPanels`, `hiddenDialogs`, `backstage.hiddenPages` o una capacidad) no se renderiza en absoluto.

### Formas de renderizador {#renderer-forms}

Una región acepta cualquiera de tres formas. Use la que mejor encaje con su pila:

- **Una función de montaje** `(container, context) => cleanup | handle | void`. Se ejecuta una vez cuando aparece la región. Devuelva una función de limpieza, o un manejador `{ update?(context), destroy?() }` para recibir también los cambios de contexto.
- **Una etiqueta de elemento personalizado**, como cadena (`'acme-settings'`). El visualizador crea el elemento, lo añade al contenedor y le asigna su propiedad `context`; después vuelve a asignar `context` cada vez que el contexto cambia. Registre el elemento usted mismo antes de que la región aparezca por primera vez.
- **Una especificación de elemento personalizado** `{ element: 'acme-settings', properties: { tenant } }`. Lo mismo, con `properties` asignadas una vez antes de adjuntar el elemento. Una especificación igual que se pasa de nuevo (misma etiqueta, mismos valores de propiedades) conserva el elemento.

El visualizador vuelve a montar una región solo cuando cambia su renderizador: una función distinta, una etiqueta distinta o `properties` distintas. Defina las funciones de montaje una sola vez (fuera de una función de renderizado, o memorizadas), como hace con el resto del objeto `customization`.

Un renderizador que lanza una excepción se captura y se registra; nunca derriba el visualizador.

### Cuándo se monta una región {#when-a-region-is-mounted}

Una región sustituida aparece exactamente donde y cuando lo haría la integrada, y el visualizador conserva el comportamiento propio del hueco:

- **Las reglas de visibilidad se mantienen.** Una presentación de solo lectura no tiene inspector, así que tampoco tiene inspector del host; una región que la integrada muestra solo en escritorio, o solo durante la edición, sigue la misma regla.
- **Contraer oculta, no desmonta.** Unas notas contraídas o un inspector cerrado mantienen su renderizador montado y oculto, de modo que su estado sobrevive; se destruye cuando la región deja de estar sustituida, cambia su renderizador o se destruye el visualizador.
- **El tamaño sigue siendo del visualizador.** El inspector conserva su ancho y su controlador de redimensionado; el panel de notas, su alto, su controlador de redimensionado y su conmutador de contracción. Su contenido llena el contenedor (`width` y `height` son 100 %).
- **Los diseños de teléfono** sustituyen el mismo contenido dentro de las hojas inferiores que contienen el inspector, las notas y el riel de diapositivas.
- **`close()` en un cuadro de diálogo** se comporta como el botón de cierre (X) del cuadro de diálogo: lo cierra y conserva todos los cambios hechos mediante `setOption`.

Cada contenedor lleva un atributo `data-pptx-region="<id>"`, un gancho estable para su propio CSS y sus pruebas.

### El contexto {#the-context}

Cada renderizador recibe un `ViewerRegionContext`:

| Campo                            | Significado                                                                                                                                                                                                   |
| -------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `region`                         | El id de la región (`inspector`, `dialog.options`, `backstage.host.<id>`, ...)                                                                                                                                |
| `viewer`                         | La API imperativa del visualizador, el mismo objeto que el manejador del componente: `getSlides()`, `getElementById()`, `updateElement()`, `goTo()`, `undo()`, los métodos auxiliares de personalización, ... |
| `mode`                           | `'edit'`, `'preview'`, `'present'` o `'master'`                                                                                                                                                               |
| `canEdit`                        | `false` cuando la presentación es de solo lectura (prop de edición, `capabilities.edit` o protección)                                                                                                         |
| `activeSlideIndex`, `slideCount` | La diapositiva activa (base cero) y el número de diapositivas                                                                                                                                                 |
| `selectedElementIds`             | Los elementos seleccionados en la diapositiva activa (vacío: nada seleccionado)                                                                                                                               |
| `locale`                         | La configuración regional activa de la interfaz                                                                                                                                                               |
| `close()`                        | Cierra el cuadro de diálogo, sale de la pestaña Archivo o cierra el inspector; no hace nada para la barra de estado, las notas y el panel de diapositivas                                                     |

`dialog.options` añade el modelo de Archivo > Opciones, de modo que una vista de Configuración del host puede leer y escribir los mismos ajustes que el cuadro de diálogo integrado:

| Campo                  | Significado                                                                                         |
| ---------------------- | --------------------------------------------------------------------------------------------------- |
| `options`              | Las `ViewerOptions` actuales (con los bloqueos del host aplicados)                                  |
| `setOption(id, value)` | Cambia un ajuste por su id `<group>.<key>` (`advanced.showGrid`); los ajustes bloqueados lo ignoran |
| `resetOptions()`       | Vuelve a los valores predeterminados del host, o a los integrados                                   |

`close`, `setOption` y `resetOptions` son estables: es seguro conservar un contexto anterior y llamarlos más tarde.

Todos los enlaces muestran Archivo > Opciones en el elemento compartido `<pptx-ui-options-dialog>`. Un cuerpo sustituido se inserta en él (`slot="body"`), en el DOM propio de la página y no en el árbol shadow del elemento, de modo que los estilos de su página lo alcanzan. Su vista se dimensiona por sí misma; el cuadro de diálogo la desplaza cuando es más alta que la ventana. El botón de cierre y Escape conservan sus ediciones de `setOption`, como en el cuadro de diálogo integrado.

### Montar un componente de framework {#mounting-a-framework-component}

La función de montaje es independiente del framework, de modo que una región puede contener un componente de cualquier framework, incluido uno distinto del enlace del visualizador:

::: code-group

```tsx [React]
import type { ViewerRegionMount } from 'ooxml-ui/pptx';
import { createRoot } from 'react-dom/client';

const settings: ViewerRegionMount = (container, context) => {
	const root = createRoot(container);
	root.render(<AcmeSettings context={context} />);
	return {
		update: (next) => root.render(<AcmeSettings context={next} />),
		destroy: () => root.unmount(),
	};
};

<PowerPointViewer content={bytes} customization={{ regions: { 'dialog.options': settings } }} />;
```

```ts [Vue]
import type { ViewerRegionContext, ViewerRegionMount } from 'ooxml-ui/pptx';
import { createApp, shallowRef } from 'vue';

const settings: ViewerRegionMount = (container, context) => {
	const current = shallowRef<ViewerRegionContext>(context);
	const app = createApp(AcmeSettings, { context: current });
	app.mount(container);
	return { update: (next) => (current.value = next), destroy: () => app.unmount() };
};
```

```ts [Angular]
import { createComponent, type ApplicationRef, type EnvironmentInjector } from '@angular/core';
import type { ViewerRegionMount } from 'pptx-angular-viewer';

function settingsRegion(app: ApplicationRef, injector: EnvironmentInjector): ViewerRegionMount {
	return (container, context) => {
		const ref = createComponent(AcmeSettingsComponent, {
			environmentInjector: injector,
			hostElement: container.appendChild(document.createElement('acme-settings-host')),
		});
		ref.setInput('context', context);
		app.attachView(ref.hostView);
		return {
			update: (next) => ref.setInput('context', next),
			destroy: () => {
				app.detachView(ref.hostView);
				ref.destroy();
			},
		};
	};
}
```

```ts [Svelte]
import type { ViewerRegionMount } from 'ooxml-ui/pptx';
// settings-region.svelte.ts (runes need a .svelte.ts module)
import { mount, unmount } from 'svelte';

const settings: ViewerRegionMount = (container, context) => {
	const props = $state({ context });
	const component = mount(AcmeSettings, { target: container, props });
	return { update: (next) => (props.context = next), destroy: () => unmount(component) };
};
```

```ts [Vanilla]
import type { ViewerRegionMount, ViewerSettingsRegionContext } from 'ooxml-ui/pptx';

const settings: ViewerRegionMount = (container, context) => {
	// `dialog.options` receives the settings model on top of the base context.
	const { options, setOption } = context as ViewerSettingsRegionContext;
	const grid = document.createElement('label');
	const box = document.createElement('input');
	box.type = 'checkbox';
	box.checked = options.advanced.showGrid;
	box.addEventListener('change', () => setOption('advanced.showGrid', box.checked));
	grid.append(box, ' Show gridlines');
	container.append(grid);
};
```

:::

### Sus propias páginas de la pestaña Archivo {#your-own-file-tab-pages}

`backstage.extraPages` añade páginas a la pestaña Archivo, después de las páginas integradas de su grupo. El cuerpo de cada página es una región (`backstage.host.<id>`) y acepta las mismas formas de renderizador:

```ts
const customization: ViewerCustomization = {
	backstage: {
		extraPages: [
			{ id: 'policies', label: 'Policies', render: 'acme-policies' },
			{ id: 'about', label: 'About Acme', group: 'footer', render: mountAbout },
		],
	},
};
```

`label` es su propio texto y no se traduce. Los ids de página deben ser únicos entre sus páginas; un id repetido se ignora. `addBackstagePage(page)` y `removeBackstagePage(id)` los cambian en tiempo de ejecución.

## Capacidades {#capabilities}

`capabilities` indica lo que el usuario puede hacer, con un conmutador por capacidad, y elimina todos los caminos hacia lo que está desactivado: botones, entradas de menú, métodos abreviados, páginas y tarjetas de Archivo. Una clave omitida (o `true`) deja a cargo las reglas propias del visualizador.

```ts
const portal: ViewerCustomization = {
	capabilities: { edit: false, export: false, print: false, copy: false },
};
```

| Capacidad | `false` significa                                                                                      |
| --------- | ------------------------------------------------------------------------------------------------------ |
| `edit`    | La presentación se abre de solo lectura, diga lo que diga la prop de edición (`canEdit`, `editable`).  |
| `export`  | Sin página Archivo > Exportar, sin botón Exportar y sin tarjetas de exportación.                       |
| `print`   | Sin cuadro de diálogo Imprimir, sin página Archivo > Imprimir y sin tarjeta Imprimir.                  |
| `share`   | Sin cuadros de diálogo, botones, páginas ni tarjetas de Compartir o Difundir.                          |
| `copy`    | Sin Copiar, Cortar ni Guardar como imagen (menús, cinta, métodos abreviados) y sin Copiar como imagen. |
| `present` | Sin pestaña Presentación con diapositivas ni F5 / Mayús+F5 (la función `presentMode`).                 |
| `comment` | Sin entrada Agregar comentario y sin grupos Comentarios en Insertar y Revisar (la función `comments`). |

Las capacidades son política de interfaz, no protección del documento. Un usuario con las herramientas de desarrollo del navegador sigue teniendo los bytes que usted entregó al visualizador; si una presentación no debe copiarse ni exportarse, no la envíe al navegador.

`setCapability(id, allowed)` cambia una en tiempo de ejecución. Pase `undefined` para devolverla al valor predeterminado. Por ejemplo, `setCapability('edit', false)` cierra un menú abierto de miniaturas de diapositiva y oculta el pie Agregar diapositiva. Aún puede usar las miniaturas para desplazarse por la presentación.

## Recetas {#recipes}

### Quiosco: un visualizador sin interfaz de edición {#kiosk-a-viewer-with-no-editing-chrome}

El modo de solo lectura ya oculta los comandos de edición; esto elimina además todo aquello en lo que un visitante del quiosco podría perderse.

```ts
const kiosk: ViewerCustomization = {
	ribbon: {
		hiddenTabs: [
			'file',
			'home',
			'insert',
			'draw',
			'design',
			'transitions',
			'animations',
			'record',
			'review',
			'view',
			'help',
		],
		hiddenButtons: ['share', 'broadcast', 'export', 'undo', 'redo', 'record'],
	},
	hiddenPanels: ['inspector', 'notes', 'quickAccessToolbar'],
	disabledFeatures: ['ai', 'collaboration', 'comments'],
	hiddenDialogs: ['options', 'print', 'export'],
	contextMenu: { disableElementMenu: true, disableCanvasMenu: true },
	keyboard: { disableAll: true },
};
```

Deje visibles `slideShow` (y los botones `navigation` y `fullscreen`) para que los visitantes aún puedan presentar.

### Ocultar las páginas de Configuración que los usuarios no necesitan {#hide-the-settings-pages-users-do-not-need}

```ts
const settings: ViewerCustomization = {
	options: {
		hiddenPages: ['proofing', 'addIns', 'trust', 'quickAccess', 'ribbon'],
		hiddenSections: ['general.startup', 'save.cache', 'advanced.print'],
		hiddenSettings: ['advanced.disableHardwareAcceleration'],
	},
};
```

Para eliminar por completo Archivo > Opciones, use `hiddenDialogs: ['options']`.

### Fijar la identidad del usuario, la configuración regional y el tema {#pin-the-user-identity-locale-and-theme}

El nombre del autor procede del usuario autenticado y no debe editarse:

```ts
viewer.lockSetting('general.userName', currentUser.displayName);
viewer.lockSetting('general.userInitials', currentUser.initials, true); // locked and hidden
```

La configuración regional y el tema son props del host y no ajustes de Opciones. Fíjelos con las props de configuración regional y de tema de su enlace (`defaultLocale` / `locale`, `theme` / `defaultThemeKey`; consulte las guías de [Localización](/es/guide/localization) y [Temas](/es/guide/theming)) y después elimine los selectores:

```ts
const pinned: ViewerCustomization = {
	options: {
		hiddenPages: ['language'], // the display-language picker
		hiddenSections: ['general.appearance'], // the viewer theme picker
	},
};
```

### Eliminar la IA y la colaboración {#remove-ai-and-collaboration}

```ts
const noCloud: ViewerCustomization = { disabledFeatures: ['ai', 'collaboration'] };
```

Con `ai` desactivada, el asistente permanece apagado aunque se pase una configuración `ai`, lo que permite distribuir una misma compilación a inquilinos con y sin el complemento:

```ts
viewer.setFeatureEnabled('ai', tenant.hasAiAddOn);
```

### Reducir la cinta a un conjunto mínimo {#trim-the-ribbon-to-a-minimal-set}

```ts
import { RIBBON_TAB_IDS } from 'pptx-react-viewer';

const keep = new Set(['file', 'home', 'insert']);
const minimal: ViewerCustomization = {
	ribbon: {
		hiddenTabs: RIBBON_TAB_IDS.filter((id) => !keep.has(id)),
		hiddenButtons: ['broadcast', 'record'],
	},
};
```

### Métodos abreviados de la empresa {#company-shortcuts}

```ts
const keys: ViewerCustomization = {
	keyboard: {
		disabled: ['newSlide', 'toggleShortcuts'],
		remap: { duplicate: 'Mod+Shift+D', group: ['Mod+G', 'Alt+G'] },
	},
};
```

### Su propia vista de Configuración {#your-own-settings-view}

Conserve el marco del cuadro de diálogo Opciones del visualizador, pero muestre sus propios ajustes, leyendo y escribiendo el mismo modelo:

```ts
customElements.define(
	'acme-settings',
	class extends HTMLElement {
		set context(context: ViewerSettingsRegionContext) {
			this.textContent = '';
			const grid = document.createElement('input');
			grid.type = 'checkbox';
			grid.checked = context.options.advanced.showGrid;
			grid.onchange = () => context.setOption('advanced.showGrid', grid.checked);
			const done = document.createElement('button');
			done.textContent = 'Done';
			done.onclick = () => context.close();
			this.append(grid, done);
		}
	},
);

const customization: ViewerCustomization = { regions: { 'dialog.options': 'acme-settings' } };
```

Para enviar a los usuarios a la página de configuración de su propia aplicación, oculte el cuadro de diálogo (`hiddenDialogs: ['options']`) y añada una página de la pestaña Archivo o un comando de complemento de cinta que navegue hasta allí.

### Un portal de solo lectura {#a-read-only-portal}

```ts
const portal: ViewerCustomization = {
	capabilities: { edit: false, export: false, print: false, share: false, copy: false },
	disabledFeatures: ['ai'],
	hiddenPanels: ['inspector'],
};
```

### Cree su propia pantalla de administración {#build-your-own-admin-screen}

Cada lista de ids se exporta como una matriz en tiempo de ejecución, junto a los tipos: `RIBBON_TAB_IDS`, `TOOLBAR_BUTTON_IDS`, `OPTIONS_PAGE_IDS`, `OPTIONS_SECTION_IDS`, `OPTIONS_SETTING_IDS`, `BACKSTAGE_PAGE_IDS`, `BACKSTAGE_CARD_IDS`, `ELEMENT_CONTEXT_MENU_COMMAND_IDS`, `CANVAS_CONTEXT_MENU_COMMAND_IDS`, `EDITOR_SHORTCUT_ACTION_IDS`, `VIEWER_PANEL_IDS`, `VIEWER_FEATURE_IDS`, `VIEWER_DIALOG_IDS`, `VIEWER_EXPORT_FORMAT_IDS`. `VIEWER_CAPABILITY_IDS` y `VIEWER_REGION_IDS` se exportan desde `ooxml-ui/pptx`. Renderice casillas de verificación a partir de ellas, guarde el objeto resultante por inquilino y devuélvalo mediante `setCustomization`.

## Lo que aún no es personalizable {#what-is-not-customisable-yet}

- **Los controles dentro de un menú desplegable o una galería** (una sola entrada de la biblioteca de Viñetas, un mosaico de Estilos de forma) no se pueden direccionar; oculte en su lugar el control que abre el menú.
- **Los mapas de teclado de la presentación con diapositivas, del clasificador de diapositivas y del moderador.** `keyboard` cubre el mapa de teclado del editor. La única tecla de presentación a la que afecta es F5 / Mayús+F5, a través de la función `presentMode`.
- **La referencia de métodos abreviados de teclado** (la superposición `?` y Opciones > Personalizar cinta > Métodos abreviados de teclado) enumera las combinaciones integradas, no sus reasignaciones. Ocúltela con `keyboard.disabled: ['toggleShortcuts']` y `options.hiddenSections: ['ribbon.shortcutReference']` si le importa.
- **Las secciones del inspector** y el menú contextual propio del riel de diapositivas no se pueden direccionar individualmente; oculte toda la región con `hiddenPanels`, o sustituya todo el inspector con `regions.inspector`.
- **Las regiones sustituibles** son las enumeradas en [Regiones](#regions). La cinta, la barra de título, la franja de Acceso rápido y los demás cuadros de diálogo se pueden ocultar pero no sustituir; en su lugar, añada su propia pestaña de cinta con `ribbonAddIns`.
- **Los slots nativos del framework** (render props de React, slots de Vue, plantillas de Angular, snippets de Svelte) no se ofrecen; todos los enlaces aceptan la misma función de montaje o elemento personalizado, que puede renderizar un componente de cualquier framework (consulte [Montar un componente de framework](#mounting-a-framework-component)).
- **Los diseños móviles** respetan la personalización de cinta, menú, cuadros de diálogo y funciones, pero las hojas inferiores móviles no tienen ids de panel propios, y algunos botones de la barra inferior móvil (Diapositivas, Notas, Formato) permanecen visibles cuando se oculta su panel (tocarlos no hace nada).
- **Los comandos de Acceso rápido que un usuario añadió** (por ejemplo Imprimir) permanecen en la franja cuando se elimina su cuadro de diálogo; quedan inertes en lugar de ocultos.
- **`presentMode`** elimina la pestaña Presentación con diapositivas y F5 / Mayús+F5, pero no todas las demás posibilidades secundarias de "presentar" (por ejemplo la opción Presentar de un selector de vista en algunos enlaces).
- **Vanilla** no tiene `update(options)`, de modo que su opción `customization` es solo el valor inicial; cámbiela en tiempo de ejecución con `setCustomization` y los demás métodos auxiliares. Un cambio reconstruye la interfaz (como hace `setLocale`), lo que devuelve la cinta a su primera pestaña.
- **La composición sin interfaz `useViewerBuildingBlocks` de React** no acepta una `customization`; use el componente `PowerPointViewer`.

## Referencia {#reference}

Generada a partir de los catálogos de ids compartidos (`bun run docs:customization`); una prueba unitaria falla si aquí falta un id.

El menú Organizar de Inicio pasó a Dibujo. Los ajustes existentes `hiddenGroups: ['home.arrange']` siguen ocultando el menú y sus comandos. Use `home.drawing.arrange` para ocultar solo el activador del menú. Use `home.arrange.align-left` y los demás ids de fila de alineación y distribución que figuran más abajo para ocultar filas individuales. El id más antiguo `home.arrange.align` oculta las ocho filas de Dibujo y el control de alineación de las pestañas contextuales. Use `shapeFormat.arrange` o `pictureFormat.arrange` para ocultar un grupo contextual. Duplicar y Eliminar están disponibles desde el menú contextual y sus métodos abreviados de teclado. Copiar formato usa `home.clipboard.formatPainter`. Formato de SmartArt conserva `smartArtFormat.arrange.align` para su menú Alinear y sus ids de control de Organizar existentes.

<!-- customization-reference:start -->

### Pestañas de la cinta (`ribbon.hiddenTabs`) {#ribbon-tabs-ribbon-hiddentabs}

| Id               | Pestaña                       |
| ---------------- | ----------------------------- |
| `file`           | Archivo                       |
| `home`           | Inicio                        |
| `insert`         | Insertar                      |
| `draw`           | Dibujar                       |
| `design`         | Diseño                        |
| `transitions`    | Transiciones                  |
| `animations`     | Animaciones                   |
| `slideShow`      | Presentación con diapositivas |
| `record`         | Grabar                        |
| `review`         | Revisar                       |
| `view`           | Vista                         |
| `help`           | Ayuda                         |
| `shapeFormat`    | Formato de forma              |
| `pictureFormat`  | Formato de imagen             |
| `tableDesign`    | Diseño de tabla               |
| `tableLayout`    | Disposición de tabla          |
| `chartDesign`    | Diseño de gráfico             |
| `chartFormat`    | Formato de gráfico            |
| `smartArtDesign` | Diseño de SmartArt            |
| `videoFormat`    | Formato de vídeo              |
| `audioFormat`    | Formato de audio              |
| `playback`       | Reproducción                  |
| `smartArtFormat` | Formato de SmartArt           |

### Grupos de la cinta (`ribbon.hiddenGroups`) {#ribbon-groups-ribbon-hiddengroups}

| Id                                  | Grupo                                 |
| ----------------------------------- | ------------------------------------- |
| `home.clipboard`                    | Portapapeles                          |
| `home.slides`                       | Diapositivas                          |
| `home.font`                         | Fuente                                |
| `home.paragraph`                    | Párrafo                               |
| `home.drawing`                      | Dibujo                                |
| `home.arrange`                      | Organizar (alias de grupo heredado)   |
| `home.editing`                      | Edición                               |
| `home.addIns`                       | Complementos                          |
| `insert.slides`                     | Diapositivas                          |
| `insert.tables`                     | Tablas                                |
| `insert.images`                     | Imágenes                              |
| `insert.camera`                     | Cámara                                |
| `insert.illustrations`              | Ilustraciones                         |
| `insert.forms`                      | Formularios                           |
| `insert.addIns`                     | Complementos                          |
| `insert.links`                      | Vínculos                              |
| `insert.comments`                   | Comentarios                           |
| `insert.text`                       | Texto                                 |
| `insert.symbols`                    | Símbolos                              |
| `insert.media`                      | Multimedia                            |
| `draw.tools`                        | Herramientas de dibujo                |
| `draw.selection`                    | Seleccionar                           |
| `draw.pens`                         | Ajustes preestablecidos de lápiz      |
| `draw.convert`                      | Convertir                             |
| `draw.guides`                       | Guías                                 |
| `draw.replay`                       | Reproducción de entrada de lápiz      |
| `design.themes`                     | Temas                                 |
| `design.variants`                   | Variantes                             |
| `design.customize`                  | Personalizar                          |
| `design.designer`                   | Diseñador                             |
| `transitions.preview`               | Vista previa                          |
| `transitions.transitionToThisSlide` | Transición a esta diapositiva         |
| `transitions.timing`                | Intervalos                            |
| `animations.preview`                | Vista previa                          |
| `animations.animation`              | Animación                             |
| `animations.motionPath`             | Trayectorias de movimiento            |
| `animations.advancedAnimation`      | Animación avanzada                    |
| `animations.timing`                 | Intervalos                            |
| `slideShow.startSlideShow`          | Iniciar presentación con diapositivas |
| `slideShow.present`                 | Presentar                             |
| `slideShow.setUp`                   | Configurar                            |
| `slideShow.captions`                | Subtítulos                            |
| `record.camera`                     | Cámara                                |
| `record.record`                     | Grabar                                |
| `record.manage`                     | Administrar                           |
| `record.help`                       | Ayuda                                 |
| `review.proofing`                   | Revisión                              |
| `review.accessibility`              | Accesibilidad                         |
| `review.language`                   | Idioma                                |
| `review.comments`                   | Comentarios                           |
| `review.compare`                    | Comparar                              |
| `review.protect`                    | Proteger                              |
| `review.ink`                        | Entrada de lápiz                      |
| `view.presentationViews`            | Vistas de presentación                |
| `view.masterViews`                  | Vistas patrón                         |
| `view.show`                         | Mostrar                               |
| `view.colorGrayscale`               | Color/Escala de grises                |
| `view.zoom`                         | Zoom                                  |
| `view.window`                       | Ventana                               |
| `help.help`                         | Ayuda                                 |
| `shapeFormat.shapeStyles`           | Estilos de forma                      |
| `shapeFormat.wordArtStyles`         | Estilos de WordArt                    |
| `shapeFormat.arrange`               | Organizar                             |
| `pictureFormat.adjust`              | Ajustar                               |
| `pictureFormat.pictureStyles`       | Estilos de imagen                     |
| `pictureFormat.size`                | Tamaño                                |
| `pictureFormat.accessibility`       | Texto alternativo                     |
| `pictureFormat.arrange`             | Organizar                             |
| `tableDesign.tableStyles`           | Estilos de tabla                      |
| `tableDesign.drawBorders`           | Dibujar bordes                        |
| `tableLayout.table`                 | Tabla                                 |
| `tableLayout.rowsColumns`           | Filas y columnas                      |
| `tableLayout.merge`                 | Combinar                              |
| `tableLayout.cellSize`              | Tamaño de celda                       |
| `tableLayout.alignment`             | Alineación                            |
| `tableLayout.tableSize`             | Tamaño de tabla                       |
| `tableLayout.arrange`               | Organizar                             |
| `chartDesign.chartLayouts`          | Diseños de gráfico                    |
| `chartDesign.chartStyles`           | Estilos de gráfico                    |
| `chartDesign.data`                  | Datos                                 |
| `chartDesign.type`                  | Tipo                                  |
| `chartFormat.currentSelection`      | Selección actual                      |
| `smartArtDesign.createGraphic`      | Crear gráfico                         |
| `smartArtDesign.layouts`            | Diseños                               |
| `smartArtDesign.smartArtStyles`     | Estilos de SmartArt                   |
| `smartArtDesign.reset`              | Restablecer                           |
| `videoFormat.poster`                | Fotograma de póster                   |
| `videoFormat.adjust`                | Ajustar                               |
| `videoFormat.pictureStyles`         | Estilos de vídeo                      |
| `videoFormat.arrange`               | Organizar                             |
| `videoFormat.size`                  | Tamaño                                |
| `audioFormat.adjust`                | Ajustar                               |
| `audioFormat.pictureStyles`         | Estilos de imagen                     |
| `audioFormat.arrange`               | Organizar                             |
| `audioFormat.size`                  | Tamaño                                |
| `playback.bookmarks`                | Marcadores                            |
| `playback.editing`                  | Edición                               |
| `playback.options`                  | Reproducción                          |
| `smartArtFormat.shapes`             | Formas                                |
| `smartArtFormat.shapeStyles`        | Estilos de forma                      |
| `smartArtFormat.wordArtStyles`      | Estilos de WordArt                    |
| `smartArtFormat.arrange`            | Organizar                             |
| `smartArtFormat.size`               | Tamaño                                |

### Controles de la cinta (`ribbon.hiddenButtons`) {#ribbon-controls-ribbon-hiddenbuttons}

| Id                                                | Control                                                                           |
| ------------------------------------------------- | --------------------------------------------------------------------------------- |
| `home.clipboard.paste`                            | Pegar                                                                             |
| `home.clipboard.cut`                              | Cortar                                                                            |
| `home.clipboard.copy`                             | Copiar                                                                            |
| `home.clipboard.formatPainter`                    | Copiar formato                                                                    |
| `home.slides.newSlide`                            | Nueva diapositiva                                                                 |
| `home.slides.layout`                              | Diseño                                                                            |
| `home.slides.reset`                               | Restablecer                                                                       |
| `home.slides.section`                             | Sección                                                                           |
| `home.slides.slideTemplates`                      | Plantillas de diapositiva (entrada del menú Nueva diapositiva)                    |
| `home.font.fontFamily`                            | Fuente                                                                            |
| `home.font.fontSize`                              | Tamaño de fuente                                                                  |
| `home.font.increaseFontSize`                      | Aumentar tamaño de fuente                                                         |
| `home.font.decreaseFontSize`                      | Disminuir tamaño de fuente                                                        |
| `home.font.clearFormatting`                       | Borrar todo el formato                                                            |
| `home.font.bold`                                  | Negrita                                                                           |
| `home.font.italic`                                | Cursiva                                                                           |
| `home.font.underline`                             | Subrayado                                                                         |
| `home.font.strikethrough`                         | Tachado                                                                           |
| `home.font.shadow`                                | Sombra de texto                                                                   |
| `home.font.characterSpacing`                      | Espaciado entre caracteres                                                        |
| `home.font.changeCase`                            | Cambiar mayúsculas y minúsculas                                                   |
| `home.font.fontColor`                             | Color de fuente                                                                   |
| `home.font.highlightColor`                        | Color de resaltado del texto                                                      |
| `home.font.superscript`                           | Superíndice                                                                       |
| `home.font.subscript`                             | Subíndice                                                                         |
| `home.paragraph.bullets`                          | Viñetas (conmutador y galería)                                                    |
| `home.paragraph.numbering`                        | Numeración (conmutador y galería)                                                 |
| `home.paragraph.decreaseIndent`                   | Disminuir nivel de lista                                                          |
| `home.paragraph.increaseIndent`                   | Aumentar nivel de lista                                                           |
| `home.paragraph.lineSpacing`                      | Interlineado                                                                      |
| `home.paragraph.alignLeft`                        | Alinear a la izquierda                                                            |
| `home.paragraph.alignCenter`                      | Centrar                                                                           |
| `home.paragraph.alignRight`                       | Alinear a la derecha                                                              |
| `home.paragraph.justify`                          | Justificar                                                                        |
| `home.paragraph.columns`                          | Columnas                                                                          |
| `home.paragraph.textDirection`                    | Dirección del texto                                                               |
| `home.paragraph.alignText`                        | Alinear texto                                                                     |
| `home.paragraph.convertToSmartArt`                | Convertir a SmartArt                                                              |
| `home.drawing.shapes`                             | Formas                                                                            |
| `home.drawing.arrange`                            | Organizar                                                                         |
| `home.drawing.positionSize`                       | Posición y tamaño                                                                 |
| `home.drawing.selectionPane`                      | Panel de selección                                                                |
| `home.drawing.quickStyles`                        | Galería de Estilos rápidos                                                        |
| `home.drawing.shapeFill`                          | Relleno de forma                                                                  |
| `home.drawing.shapeOutline`                       | Contorno de forma                                                                 |
| `home.drawing.shapeEffects`                       | Galería de Efectos de forma                                                       |
| `home.drawing.rotateRight`                        | Girar 90° a la derecha                                                            |
| `home.drawing.rotateLeft`                         | Girar 90° a la izquierda                                                          |
| `home.arrange.bringForward`                       | Traer adelante                                                                    |
| `home.arrange.sendBackward`                       | Enviar atrás                                                                      |
| `home.arrange.bringToFront`                       | Traer al frente                                                                   |
| `home.arrange.sendToBack`                         | Enviar al fondo                                                                   |
| `home.arrange.flipHorizontal`                     | Voltear horizontalmente                                                           |
| `home.arrange.flipVertical`                       | Voltear verticalmente                                                             |
| `home.arrange.group`                              | Grupo                                                                             |
| `home.arrange.ungroup`                            | Desagrupar                                                                        |
| `home.arrange.align`                              | Alinear y distribuir (alias)                                                      |
| `home.arrange.mergeShapes`                        | Combinar formas                                                                   |
| `home.arrange.crop`                               | Recortar                                                                          |
| `home.arrange.outlineWidth`                       | Ancho del contorno                                                                |
| `home.arrange.duplicate`                          | Duplicar                                                                          |
| `home.arrange.delete`                             | Eliminar                                                                          |
| `home.arrange.align-left`                         | Alinear a la izquierda                                                            |
| `home.arrange.align-center`                       | Alinear al centro                                                                 |
| `home.arrange.align-right`                        | Alinear a la derecha                                                              |
| `home.arrange.align-top`                          | Alinear arriba                                                                    |
| `home.arrange.align-middle`                       | Alinear en el medio                                                               |
| `home.arrange.align-bottom`                       | Alinear abajo                                                                     |
| `home.arrange.distribute-horizontal`              | Distribuir horizontalmente                                                        |
| `home.arrange.distribute-vertical`                | Distribuir verticalmente                                                          |
| `home.editing.find`                               | Buscar                                                                            |
| `home.editing.replace`                            | Reemplazar                                                                        |
| `home.editing.select`                             | Seleccionar                                                                       |
| `home.addIns.addIns`                              | Complementos                                                                      |
| `insert.slides.newSlide`                          | Nueva diapositiva                                                                 |
| `insert.slides.reuseSlides`                       | Reutilizar diapositivas                                                           |
| `insert.tables.table`                             | Tabla                                                                             |
| `insert.images.pictures`                          | Imágenes                                                                          |
| `insert.images.screenshot`                        | Captura de pantalla                                                               |
| `insert.images.photoAlbum`                        | Álbum de fotografías                                                              |
| `insert.camera.cameo`                             | Cameo                                                                             |
| `insert.illustrations.shapes`                     | Formas                                                                            |
| `insert.illustrations.icons`                      | Iconos                                                                            |
| `insert.illustrations.threeDModels`               | Modelos 3D                                                                        |
| `insert.illustrations.smartArt`                   | SmartArt                                                                          |
| `insert.illustrations.chart`                      | Gráfico                                                                           |
| `insert.forms.forms`                              | Formularios                                                                       |
| `insert.addIns.getAddIns`                         | Obtener complementos                                                              |
| `insert.addIns.myAddIns`                          | Mis complementos                                                                  |
| `insert.links.zoom`                               | Zoom                                                                              |
| `insert.links.link`                               | Vínculo                                                                           |
| `insert.links.action`                             | Botón de acción                                                                   |
| `insert.comments.comment`                         | Comentario                                                                        |
| `insert.text.textBox`                             | Cuadro de texto                                                                   |
| `insert.text.headerFooter`                        | Encabezado y pie de página                                                        |
| `insert.text.wordArt`                             | WordArt                                                                           |
| `insert.text.dateTime`                            | Fecha y hora                                                                      |
| `insert.text.slideNumber`                         | Número de diapositiva                                                             |
| `insert.text.object`                              | Objeto                                                                            |
| `insert.text.field`                               | Fecha y hora y Número de diapositiva (alias obsoleto: use dateTime y slideNumber) |
| `insert.symbols.equation`                         | Ecuación                                                                          |
| `insert.symbols.symbol`                           | Símbolo                                                                           |
| `insert.media.media`                              | Vídeo                                                                             |
| `insert.media.audio`                              | Audio                                                                             |
| `insert.media.screenRecording`                    | Grabación de pantalla                                                             |
| `draw.tools.select`                               | Seleccionar                                                                       |
| `draw.tools.pen`                                  | Lápiz                                                                             |
| `draw.tools.highlighter`                          | Resaltador                                                                        |
| `draw.tools.freeform`                             | Forma libre                                                                       |
| `draw.tools.eraser`                               | Borrador                                                                          |
| `draw.tools.penColor`                             | Color del lápiz                                                                   |
| `draw.tools.penWidth`                             | Ancho del lápiz                                                                   |
| `draw.selection.lasso`                            | Selección con lazo                                                                |
| `draw.pens.type`                                  | Tipo de lápiz                                                                     |
| `draw.pens.add`                                   | Agregar lápiz                                                                     |
| `draw.pens.presets`                               | Ajustes preestablecidos de lápiz                                                  |
| `draw.pens.remove`                                | Quitar ajuste preestablecido                                                      |
| `draw.convert.inkToShape`                         | Entrada de lápiz a forma                                                          |
| `draw.convert.inkToMath`                          | Entrada de lápiz a matemáticas                                                    |
| `draw.guides.ruler`                               | Regla                                                                             |
| `draw.guides.angle`                               | Ángulo de la regla                                                                |
| `draw.replay.start`                               | Reproducción de entrada de lápiz                                                  |
| `draw.replay.play`                                | Reproducir o pausar                                                               |
| `draw.replay.seek`                                | Posición de reproducción                                                          |
| `draw.replay.close`                               | Cerrar reproducción                                                               |
| `design.themes.gallery`                           | Temas (galería en línea)                                                          |
| `design.themes.browseThemes`                      | Galería de Temas                                                                  |
| `design.themes.editTheme`                         | Editar tema                                                                       |
| `design.variants.gallery`                         | Variantes (galería en línea)                                                      |
| `design.variants.colors`                          | Variantes: galería de Colores                                                     |
| `design.variants.fonts`                           | Variantes: galería de Fuentes                                                     |
| `design.variants.effects`                         | Variantes: galería de Efectos                                                     |
| `design.variants.backgroundStyles`                | Variantes: galería de Estilos de fondo                                            |
| `design.customize.slideSize`                      | Tamaño de diapositiva                                                             |
| `design.customize.formatBackground`               | Formato del fondo                                                                 |
| `design.designer.designIdeas`                     | Ideas de diseño                                                                   |
| `transitions.preview.preview`                     | Vista previa                                                                      |
| `transitions.transitionToThisSlide.gallery`       | Galería de transiciones                                                           |
| `transitions.transitionToThisSlide.effectOptions` | Opciones de efecto                                                                |
| `transitions.timing.sound`                        | Sonido                                                                            |
| `transitions.timing.duration`                     | Duración                                                                          |
| `transitions.timing.applyToAll`                   | Aplicar a todo                                                                    |
| `transitions.timing.advanceOnClick`               | Al hacer clic con el mouse                                                        |
| `transitions.timing.advanceAfter`                 | Después de                                                                        |
| `animations.preview.preview`                      | Vista previa                                                                      |
| `animations.animation.gallery`                    | Galería de animaciones                                                            |
| `animations.animation.effectOptions`              | Opciones de efecto                                                                |
| `animations.motionPath.gallery`                   | Galería de trayectorias de movimiento                                             |
| `animations.advancedAnimation.addAnimation`       | Agregar animación                                                                 |
| `animations.advancedAnimation.animationPane`      | Panel de animación                                                                |
| `animations.advancedAnimation.trigger`            | Desencadenador                                                                    |
| `animations.advancedAnimation.animationPainter`   | Copiar animación                                                                  |
| `animations.advancedAnimation.remove`             | Quitar animación                                                                  |
| `animations.timing.start`                         | Inicio                                                                            |
| `animations.timing.duration`                      | Duración                                                                          |
| `animations.timing.delay`                         | Retraso                                                                           |
| `animations.timing.reorder`                       | Reordenar                                                                         |
| `slideShow.startSlideShow.fromBeginning`          | Desde el principio                                                                |
| `slideShow.startSlideShow.fromCurrent`            | Desde la diapositiva actual                                                       |
| `slideShow.startSlideShow.customShow`             | Presentación personalizada                                                        |
| `slideShow.present.presenterView`                 | Vista del moderador                                                               |
| `slideShow.present.broadcast`                     | Presentar en línea                                                                |
| `slideShow.setUp.setUpSlideShow`                  | Configurar presentación con diapositivas                                          |
| `slideShow.setUp.hideSlide`                       | Ocultar diapositiva                                                               |
| `slideShow.setUp.rehearseTimings`                 | Ensayar intervalos                                                                |
| `slideShow.setUp.record`                          | Grabar                                                                            |
| `slideShow.setUp.rehearseWithCoach`               | Ensayar con el Entrenador                                                         |
| `slideShow.captions.subtitles`                    | Usar siempre subtítulos                                                           |
| `slideShow.captions.subtitleSettings`             | Configuración de subtítulos                                                       |
| `record.camera.cameo`                             | Cameo                                                                             |
| `record.record.fromBeginning`                     | Desde el principio                                                                |
| `record.record.fromCurrent`                       | Desde la diapositiva actual                                                       |
| `record.manage.clear`                             | Borrar                                                                            |
| `record.manage.reset`                             | Restablecer a Cameo                                                               |
| `record.help.learnMore`                           | Más información                                                                   |
| `review.proofing.spelling`                        | Ortografía                                                                        |
| `review.proofing.thesaurus`                       | Sinónimos                                                                         |
| `review.accessibility.check`                      | Comprobar accesibilidad                                                           |
| `review.language.translate`                       | Traducir                                                                          |
| `review.language.language`                        | Idioma                                                                            |
| `review.comments.newComment`                      | Nuevo comentario                                                                  |
| `review.comments.delete`                          | Eliminar                                                                          |
| `review.comments.deleteSlide`                     | Eliminar comentarios de la diapositiva                                            |
| `review.comments.deleteAll`                       | Eliminar todos los comentarios                                                    |
| `review.comments.previous`                        | Anterior                                                                          |
| `review.comments.next`                            | Siguiente                                                                         |
| `review.comments.showComments`                    | Mostrar comentarios                                                               |
| `review.compare.compare`                          | Comparar                                                                          |
| `review.compare.markAllRead`                      | Marcar todo como leído                                                            |
| `review.compare.showChanges`                      | Mostrar cambios                                                                   |
| `review.protect.readOnly`                         | Solo lectura                                                                      |
| `review.protect.restrictPermission`               | Restringir permisos                                                               |
| `review.ink.hideInk`                              | Ocultar entrada de lápiz                                                          |
| `review.ink.deleteSlide`                          | Eliminar todas las entradas de lápiz de esta diapositiva (menú)                   |
| `review.ink.deleteAll`                            | Eliminar todas las entradas de lápiz de esta presentación (menú)                  |
| `view.presentationViews.normal`                   | Normal                                                                            |
| `view.presentationViews.outline`                  | Vista Esquema                                                                     |
| `view.presentationViews.slideSorter`              | Clasificador de diapositivas                                                      |
| `view.presentationViews.notesPage`                | Página de notas                                                                   |
| `view.presentationViews.readingView`              | Vista de lectura                                                                  |
| `view.masterViews.slideMaster`                    | Patrón de diapositivas                                                            |
| `view.masterViews.handoutMaster`                  | Patrón de documentos                                                              |
| `view.masterViews.notesMaster`                    | Patrón de notas                                                                   |
| `view.show.ruler`                                 | Regla                                                                             |
| `view.show.gridlines`                             | Líneas de cuadrícula                                                              |
| `view.show.guides`                                | Guías                                                                             |
| `view.show.snapToGrid`                            | Ajustar a la cuadrícula                                                           |
| `view.show.snapToShape`                           | Ajustar a la forma                                                                |
| `view.show.addGuide`                              | Agregar guía horizontal / vertical                                                |
| `view.show.selectionPane`                         | Panel de selección                                                                |
| `view.show.eyedropper`                            | Cuentagotas                                                                       |
| `view.show.notes`                                 | Notas                                                                             |
| `view.colorGrayscale.color`                       | Color                                                                             |
| `view.colorGrayscale.grayscale`                   | Escala de grises                                                                  |
| `view.colorGrayscale.blackAndWhite`               | Blanco y negro                                                                    |
| `view.zoom.zoom`                                  | Zoom                                                                              |
| `view.zoom.fitToWindow`                           | Ajustar a la ventana                                                              |
| `view.window.templateEditing`                     | Editar elementos de plantilla                                                     |
| `view.window.macros`                              | Macros                                                                            |
| `help.help.options`                               | Opciones                                                                          |
| `help.help.keyboardShortcuts`                     | Métodos abreviados de teclado                                                     |
| `help.help.accessibility`                         | Comprobador de accesibilidad                                                      |
| `shapeFormat.shapeStyles.gallery`                 | Galería de Estilos de forma                                                       |
| `shapeFormat.shapeStyles.shapeEffects`            | Galería de Efectos de forma                                                       |
| `shapeFormat.wordArtStyles.gallery`               | Galería de Estilos de WordArt                                                     |
| `shapeFormat.arrange.rotateRight`                 | Girar 90° a la derecha                                                            |
| `shapeFormat.arrange.rotateLeft`                  | Girar 90° a la izquierda                                                          |
| `shapeFormat.arrange.selectionPane`               | Panel de selección                                                                |
| `pictureFormat.adjust.corrections`                | Galería de Correcciones                                                           |
| `pictureFormat.adjust.color`                      | Galería de Color                                                                  |
| `pictureFormat.adjust.artisticEffects`            | Galería de Efectos artísticos                                                     |
| `pictureFormat.adjust.removeBackground`           | Quitar fondo                                                                      |
| `pictureFormat.adjust.compress`                   | Comprimir imágenes                                                                |
| `pictureFormat.adjust.changePicture`              | Cambiar imagen                                                                    |
| `pictureFormat.adjust.resetPicture`               | Restablecer imagen                                                                |
| `pictureFormat.adjust.resetSize`                  | Restablecer imagen y tamaño                                                       |
| `pictureFormat.pictureStyles.gallery`             | Galería de Estilos de imagen                                                      |
| `pictureFormat.pictureStyles.pictureEffects`      | Galería de Efectos de imagen                                                      |
| `pictureFormat.pictureStyles.graphicsFill`        | Galería de Relleno de gráficos                                                    |
| `pictureFormat.pictureStyles.border`              | Borde de imagen                                                                   |
| `pictureFormat.pictureStyles.layout`              | Diseño de imagen                                                                  |
| `pictureFormat.size.crop`                         | Recortar                                                                          |
| `pictureFormat.size.cropToShape`                  | Recortar a forma                                                                  |
| `pictureFormat.accessibility.altText`             | Texto alternativo                                                                 |
| `pictureFormat.arrange.rotateRight`               | Girar 90° a la derecha                                                            |
| `pictureFormat.arrange.rotateLeft`                | Girar 90° a la izquierda                                                          |
| `pictureFormat.arrange.selectionPane`             | Panel de selección                                                                |
| `tableDesign.tableStyles.gallery`                 | Galería de Estilos de tabla                                                       |
| `tableDesign.tableStyles.shading`                 | Sombreado                                                                         |
| `tableDesign.tableStyles.borders`                 | Bordes                                                                            |
| `tableDesign.tableStyles.effects`                 | Efectos                                                                           |
| `tableDesign.drawBorders.penStyle`                | Estilo de pluma                                                                   |
| `tableDesign.drawBorders.penWeight`               | Grosor de pluma                                                                   |
| `tableDesign.drawBorders.penColor`                | Color de la pluma                                                                 |
| `tableDesign.drawBorders.drawTable`               | Dibujar tabla                                                                     |
| `tableDesign.drawBorders.eraser`                  | Borrador                                                                          |
| `tableLayout.table.select`                        | Seleccionar                                                                       |
| `tableLayout.table.viewGridlines`                 | Ver líneas de cuadrícula                                                          |
| `tableLayout.rowsColumns.deleteRows`              | Eliminar filas                                                                    |
| `tableLayout.rowsColumns.deleteColumns`           | Eliminar columnas                                                                 |
| `tableLayout.rowsColumns.insertAbove`             | Insertar arriba                                                                   |
| `tableLayout.rowsColumns.insertBelow`             | Insertar debajo                                                                   |
| `tableLayout.rowsColumns.insertLeft`              | Insertar a la izquierda                                                           |
| `tableLayout.rowsColumns.insertRight`             | Insertar a la derecha                                                             |
| `tableLayout.merge.mergeCells`                    | Combinar celdas                                                                   |
| `tableLayout.merge.splitCells`                    | Dividir celdas                                                                    |
| `tableLayout.cellSize.distributeRows`             | Distribuir filas                                                                  |
| `tableLayout.cellSize.distributeColumns`          | Distribuir columnas                                                               |
| `tableLayout.alignment.alignLeft`                 | Alinear a la izquierda                                                            |
| `tableLayout.alignment.alignCenter`               | Centrar                                                                           |
| `tableLayout.alignment.alignRight`                | Alinear a la derecha                                                              |
| `tableLayout.alignment.alignTop`                  | Alinear arriba                                                                    |
| `tableLayout.alignment.alignMiddle`               | Centrar verticalmente                                                             |
| `tableLayout.alignment.alignBottom`               | Alinear abajo                                                                     |
| `tableLayout.alignment.textDirection`             | Dirección del texto                                                               |
| `tableLayout.alignment.cellMargins`               | Márgenes de celda                                                                 |
| `tableLayout.tableSize.size`                      | Tamaño de tabla                                                                   |
| `tableLayout.tableSize.height`                    | Alto                                                                              |
| `tableLayout.tableSize.width`                     | Ancho                                                                             |
| `tableLayout.tableSize.lockAspectRatio`           | Bloquear relación de aspecto                                                      |
| `tableLayout.arrange.arrange`                     | Organizar                                                                         |
| `tableLayout.arrange.selectionPane`               | Panel de selección                                                                |
| `chartDesign.chartLayouts.addChartElement`        | Agregar elemento de gráfico                                                       |
| `chartDesign.chartLayouts.quickLayout`            | Galería de Diseño rápido                                                          |
| `chartDesign.chartStyles.changeColors`            | Galería de Cambiar colores                                                        |
| `chartDesign.chartStyles.gallery`                 | Galería de Estilos de gráfico                                                     |
| `chartDesign.data.selectData`                     | Seleccionar datos                                                                 |
| `chartDesign.data.editData`                       | Editar datos                                                                      |
| `chartDesign.type.changeChartType`                | Cambiar tipo de gráfico                                                           |
| `chartFormat.currentSelection.chartElements`      | Elementos de gráfico                                                              |
| `chartFormat.currentSelection.formatSelection`    | Aplicar formato a la selección                                                    |
| `chartFormat.currentSelection.resetToMatchStyle`  | Restablecer para hacer coincidir el estilo                                        |
| `smartArtDesign.createGraphic.addShape`           | Agregar forma                                                                     |
| `smartArtDesign.createGraphic.addShapeBefore`     | Agregar forma antes                                                               |
| `smartArtDesign.createGraphic.addShapeAbove`      | Agregar forma encima                                                              |
| `smartArtDesign.createGraphic.addBullet`          | Agregar viñeta                                                                    |
| `smartArtDesign.createGraphic.textPane`           | Panel de texto                                                                    |
| `smartArtDesign.createGraphic.promote`            | Aumentar nivel                                                                    |
| `smartArtDesign.createGraphic.demote`             | Disminuir nivel                                                                   |
| `smartArtDesign.createGraphic.rightToLeft`        | De derecha a izquierda                                                            |
| `smartArtDesign.createGraphic.moveUp`             | Subir                                                                             |
| `smartArtDesign.createGraphic.moveDown`           | Bajar                                                                             |
| `smartArtDesign.layouts.gallery`                  | Galería de Diseños                                                                |
| `smartArtDesign.smartArtStyles.changeColors`      | Galería de Cambiar colores                                                        |
| `smartArtDesign.smartArtStyles.gallery`           | Galería de Estilos de SmartArt                                                    |
| `smartArtDesign.reset.resetGraphic`               | Restablecer gráfico                                                               |
| `smartArtDesign.reset.convert`                    | Convertir                                                                         |
| `videoFormat.poster.current`                      | Fotograma actual                                                                  |
| `videoFormat.poster.file`                         | Imagen desde archivo                                                              |
| `videoFormat.poster.reset`                        | Restablecer fotograma de póster                                                   |
| `videoFormat.adjust.corrections`                  | Correcciones                                                                      |
| `videoFormat.adjust.color`                        | Color                                                                             |
| `videoFormat.pictureStyles.gallery`               | Estilos de vídeo                                                                  |
| `videoFormat.pictureStyles.shape`                 | Forma de vídeo                                                                    |
| `videoFormat.pictureStyles.border`                | Borde de vídeo                                                                    |
| `videoFormat.pictureStyles.effects`               | Efectos de vídeo                                                                  |
| `videoFormat.arrange.rotateRight`                 | Girar 90° a la derecha                                                            |
| `videoFormat.size.width`                          | Ancho                                                                             |
| `videoFormat.size.height`                         | Alto                                                                              |
| `videoFormat.size.crop`                           | Recortar                                                                          |
| `audioFormat.adjust.corrections`                  | Correcciones                                                                      |
| `audioFormat.adjust.color`                        | Color                                                                             |
| `audioFormat.pictureStyles.gallery`               | Estilos de imagen                                                                 |
| `audioFormat.pictureStyles.shape`                 | Forma                                                                             |
| `audioFormat.pictureStyles.border`                | Borde                                                                             |
| `audioFormat.pictureStyles.effects`               | Efectos de imagen                                                                 |
| `audioFormat.arrange.rotateRight`                 | Girar 90° a la derecha                                                            |
| `audioFormat.size.width`                          | Ancho                                                                             |
| `audioFormat.size.height`                         | Alto                                                                              |
| `playback.bookmarks.add`                          | Agregar marcador                                                                  |
| `playback.bookmarks.remove`                       | Quitar marcador                                                                   |
| `playback.editing.trim`                           | Recortar                                                                          |
| `playback.editing.fadeIn`                         | Aparecer gradualmente                                                             |
| `playback.editing.fadeOut`                        | Desvanecer                                                                        |
| `playback.options.volume`                         | Volumen                                                                           |
| `playback.options.start`                          | Inicio                                                                            |
| `playback.options.fullScreen`                     | Reproducir a pantalla completa                                                    |
| `playback.options.hide`                           | Ocultar mientras no se reproduce                                                  |
| `playback.options.loop`                           | Repetir hasta detener                                                             |
| `playback.options.rewind`                         | Rebobinar después de reproducir                                                   |
| `playback.options.across`                         | Reproducir en todas las diapositivas                                              |
| `smartArtFormat.shapes.shape`                     | Cambiar forma                                                                     |
| `smartArtFormat.shapes.larger`                    | Más grande                                                                        |
| `smartArtFormat.shapes.smaller`                   | Más pequeño                                                                       |
| `smartArtFormat.shapeStyles.gallery`              | Estilos de forma                                                                  |
| `smartArtFormat.shapeStyles.fill`                 | Relleno de forma                                                                  |
| `smartArtFormat.shapeStyles.border`               | Contorno de forma                                                                 |
| `smartArtFormat.wordArtStyles.gallery`            | Estilos de WordArt                                                                |
| `smartArtFormat.wordArtStyles.color`              | Relleno de texto                                                                  |
| `smartArtFormat.wordArtStyles.bold`               | Negrita                                                                           |
| `smartArtFormat.wordArtStyles.italic`             | Cursiva                                                                           |
| `smartArtFormat.arrange.bringForward`             | Traer adelante                                                                    |
| `smartArtFormat.arrange.sendBackward`             | Enviar atrás                                                                      |
| `smartArtFormat.arrange.bringToFront`             | Traer al frente                                                                   |
| `smartArtFormat.arrange.sendToBack`               | Enviar al fondo                                                                   |
| `smartArtFormat.arrange.flipHorizontal`           | Voltear horizontalmente                                                           |
| `smartArtFormat.arrange.flipVertical`             | Voltear verticalmente                                                             |
| `smartArtFormat.arrange.group`                    | Grupo                                                                             |
| `smartArtFormat.arrange.ungroup`                  | Desagrupar                                                                        |
| `smartArtFormat.arrange.align`                    | Alinear                                                                           |
| `smartArtFormat.arrange.mergeShapes`              | Combinar formas                                                                   |
| `smartArtFormat.arrange.crop`                     | Recortar                                                                          |
| `smartArtFormat.arrange.outlineWidth`             | Ancho del contorno                                                                |
| `smartArtFormat.size.width`                       | Ancho                                                                             |
| `smartArtFormat.size.height`                      | Alto                                                                              |

### Botones de la barra de herramientas (`ribbon.hiddenButtons`) {#toolbar-buttons-ribbon-hiddenbuttons}

| Id            | Qué elimina                                                                                                                                 |
| ------------- | ------------------------------------------------------------------------------------------------------------------------------------------- |
| `share`       | Botón Compartir / colaboración en la fila de pestañas y en la barra de herramientas móvil.                                                  |
| `broadcast`   | Botón Difundir (presentar en línea).                                                                                                        |
| `export`      | Botón Exportar y la página Archivo > Exportar.                                                                                              |
| `undo`        | Botón Deshacer de la franja de acceso rápido.                                                                                               |
| `redo`        | Botón Rehacer de la franja de acceso rápido.                                                                                                |
| `record`      | Botón Grabar y la pestaña Grabar de la cinta.                                                                                               |
| `notes`       | Conmutador de Notas de la barra de estado.                                                                                                  |
| `fullscreen`  | Conmutador de pantalla completa.                                                                                                            |
| `zoom`        | El grupo de zoom (acercar, alejar, ajustar).                                                                                                |
| `navigation`  | El grupo de diapositiva anterior / siguiente.                                                                                               |
| `mergeShapes` | La lista desplegable Combinar formas (Unión, Combinar, Fragmentar, Intersección, Restar) del grupo Organizar de la pestaña Inicio.          |
| `crop`        | Ambos botones Recortar de imagen (modo de recorte, relación de aspecto, Rellenar, Ajustar): Inicio > Organizar, Formato de imagen > Tamaño. |

### Páginas de Opciones (`options.hiddenPages`) {#options-pages-options-hiddenpages}

| Id              | Página                                 |
| --------------- | -------------------------------------- |
| `general`       | General                                |
| `proofing`      | Revisión                               |
| `save`          | Guardar                                |
| `language`      | Idioma                                 |
| `accessibility` | Accesibilidad                          |
| `advanced`      | Avanzadas                              |
| `ribbon`        | Personalizar cinta                     |
| `quickAccess`   | Barra de herramientas de acceso rápido |
| `addIns`        | Complementos                           |
| `trust`         | Centro de confianza                    |
| `ai`            | IA                                     |

### Secciones de Opciones (`options.hiddenSections`) {#options-sections-options-hiddensections}

| Id                               | Sección                                               |
| -------------------------------- | ----------------------------------------------------- |
| `general.userInterface`          | Opciones de la interfaz de usuario                    |
| `general.personalize`            | Personalice su copia del visualizador                 |
| `general.appearance`             | Tema del visualizador                                 |
| `general.fonts`                  | Fuentes                                               |
| `general.startup`                | Opciones de inicio                                    |
| `proofing.autoCorrect`           | Opciones de autocorrección                            |
| `proofing.spellingOffice`        | Al corregir la ortografía                             |
| `proofing.spellingViewer`        | Al corregir la ortografía en el visualizador          |
| `save.savePresentations`         | Guardar presentaciones                                |
| `save.cache`                     | Configuración de la caché                             |
| `accessibility.assistant`        | Haga que su documento sea accesible para otros        |
| `accessibility.feedback`         | Opciones de comentarios                               |
| `accessibility.display`          | Opciones de visualización de la aplicación            |
| `advanced.editing`               | Opciones de edición                                   |
| `advanced.cutCopyPaste`          | Cortar, copiar y pegar                                |
| `advanced.imageQuality`          | Tamaño y calidad de imagen                            |
| `advanced.chart`                 | Gráfico                                               |
| `advanced.display`               | Pantalla                                              |
| `advanced.comments`              | Comentarios                                           |
| `advanced.slideShow`             | Presentación con diapositivas                         |
| `advanced.print`                 | Imprimir                                              |
| `advanced.pdf`                   | Guardar como PDF                                      |
| `ribbon.shortcutReference`       | Métodos abreviados de teclado                         |
| `quickAccess.quickAccessOptions` | Opciones de la barra de herramientas de acceso rápido |
| `trust.trustSettings`            | Configuración de seguridad                            |

### Ajustes (`options.hiddenSettings`, `options.locked`, `options.defaults`) {#settings-options-hiddensettings-options-locked-options-defaults}

| Id                                           | Tipo    | Valor predeterminado integrado | Etiqueta                                                                |
| -------------------------------------------- | ------- | ------------------------------ | ----------------------------------------------------------------------- |
| `general.displayOptimization`                | string  | `'appearance'`                 | Al usar varias pantallas                                                |
| `general.showMiniToolbar`                    | boolean | `true`                         | Mostrar minibarra de herramientas al seleccionar                        |
| `general.enableLivePreview`                  | boolean | `true`                         | Habilitar vista previa dinámica                                         |
| `general.collapseRibbonAutomatically`        | boolean | `false`                        | Contraer la cinta automáticamente                                       |
| `general.collapseSearchByDefault`            | boolean | `false`                        | Contraer el cuadro de búsqueda de forma predeterminada                  |
| `general.screenTipStyle`                     | string  | `'descriptions'`               | Estilo de información en pantalla                                       |
| `general.userName`                           | string  | `''`                           | Nombre de usuario                                                       |
| `general.userInitials`                       | string  | `''`                           | Iniciales                                                               |
| `general.showStartScreen`                    | boolean | `true`                         | Mostrar la pantalla de inicio cuando se inicie esta aplicación          |
| `general.enableCustomFontUpload`             | boolean | `false`                        | Permitirme agregar archivos de fuentes a esta sesión                    |
| `proofing.autoCorrectTwoInitialCapitals`     | boolean | `true`                         | Corregir DOs INiciales en MAyúscula                                     |
| `proofing.autoCorrectCapitalizeFirstLetter`  | boolean | `true`                         | Poner en mayúscula la primera letra de una oración                      |
| `proofing.autoCorrectCapitalizeDayNames`     | boolean | `true`                         | Poner en mayúscula los nombres de días                                  |
| `proofing.autoCorrectSmartQuotes`            | boolean | `true`                         | Reemplazar comillas rectas por comillas tipográficas                    |
| `proofing.autoCorrectHyphensToDash`          | boolean | `true`                         | Reemplazar guiones (--) por raya                                        |
| `proofing.autoCorrectFractions`              | boolean | `true`                         | Reemplazar fracciones (1/2) por caracteres de fracción (½)              |
| `proofing.autoCorrectOrdinals`               | boolean | `true`                         | Reemplazar ordinales (1st) por superíndice                              |
| `proofing.ignoreUppercase`                   | boolean | `true`                         | Omitir palabras en MAYÚSCULAS                                           |
| `proofing.ignoreWordsWithNumbers`            | boolean | `true`                         | Omitir palabras con números                                             |
| `proofing.ignoreInternetAddresses`           | boolean | `true`                         | Omitir direcciones de Internet y de archivos                            |
| `proofing.flagRepeatedWords`                 | boolean | `true`                         | Marcar palabras repetidas                                               |
| `proofing.checkSpellingAsYouType`            | boolean | `false`                        | Revisar ortografía mientras se escribe                                  |
| `proofing.hideSpellingErrors`                | boolean | `false`                        | Ocultar errores ortográficos                                            |
| `save.autoSave`                              | boolean | `true`                         | Guardar cambios automáticamente (Autoguardado)                          |
| `save.autoRecoverIntervalMinutes`            | number  | `2`                            | Guardar información de Autorrecuperación cada                           |
| `save.keepLastAutoRecoveredVersion`          | boolean | `true`                         | Conservar la última versión autorrecuperada si cierro sin guardar       |
| `save.defaultExportFormat`                   | string  | `'pptx'`                       | Guardar archivos en este formato                                        |
| `save.cacheRetentionDays`                    | number  | `14`                           | Días que se conservan los archivos en la caché local de documentos      |
| `save.clearCacheOnClose`                     | boolean | `false`                        | Eliminar archivos de la caché local de documentos cuando se cierren     |
| `accessibility.subtitleLanguage`             | string  | `'auto'`                       | (no se muestra en el cuadro de diálogo)                                 |
| `accessibility.showAccessibilityStatus`      | boolean | `true`                         | Mostrar el estado de accesibilidad en la barra de estado                |
| `accessibility.feedbackWithSound`            | boolean | `false`                        | Proporcionar comentarios con sonido                                     |
| `accessibility.soundScheme`                  | string  | `'modern'`                     | Combinación de sonidos                                                  |
| `accessibility.showShortcutKeysInScreenTips` | boolean | `true`                         | Mostrar métodos abreviados de teclado en la información en pantalla     |
| `accessibility.reducedMotion`                | boolean | `false`                        | Movimiento reducido                                                     |
| `advanced.autoSelectEntireWord`              | boolean | `true`                         | Al seleccionar, seleccionar automáticamente la palabra completa         |
| `advanced.allowTextDragAndDrop`              | boolean | `true`                         | Permitir arrastrar y colocar texto                                      |
| `advanced.maximumUndoSteps`                  | number  | `100`                          | Número máximo de deshacer                                               |
| `advanced.useSmartCutAndPaste`               | boolean | `true`                         | Usar cortar y pegar inteligente                                         |
| `advanced.showPasteOptionsButton`            | boolean | `true`                         | Mostrar el botón Opciones de pegado cuando se pegue contenido           |
| `advanced.imageDefaultResolution`            | string  | `'highFidelity'`               | Resolución predeterminada                                               |
| `advanced.doNotCompressImages`               | boolean | `false`                        | No comprimir imágenes del archivo                                       |
| `advanced.chartPropertiesFollowDataPoint`    | boolean | `true`                         | Las propiedades siguen al punto de datos del gráfico                    |
| `advanced.recentPresentationsCount`          | number  | `50`                           | Mostrar este número de presentaciones recientes                         |
| `advanced.showVerticalRuler`                 | boolean | `false`                        | Mostrar reglas                                                          |
| `advanced.showGrid`                          | boolean | `false`                        | Mostrar cuadrícula                                                      |
| `advanced.snapToGrid`                        | boolean | `false`                        | Ajustar a la cuadrícula                                                 |
| `advanced.disableHardwareAcceleration`       | boolean | `false`                        | Deshabilitar la aceleración de gráficos por hardware                    |
| `advanced.disable3DRendering`                | boolean | `false`                        | Deshabilitar la representación 3D (por rendimiento)                     |
| `advanced.pixelateMosaicAnimation`           | boolean | `false`                        | Mostrar un efecto de mosaico en las transiciones Pixelar                |
| `advanced.openDocumentsView`                 | string  | `'savedView'`                  | Abrir todos los documentos con esta vista                               |
| `advanced.slideShowShowMenuOnRightClick`     | boolean | `true`                         | Mostrar menú al hacer clic con el botón secundario                      |
| `advanced.slideShowShowPopupToolbar`         | boolean | `true`                         | Mostrar barra de herramientas emergente                                 |
| `advanced.slideShowPromptKeepInkAnnotations` | boolean | `true`                         | Preguntar si conservar las anotaciones de lápiz al salir                |
| `advanced.slideShowEndWithBlackSlide`        | boolean | `true`                         | Terminar con una diapositiva en negro                                   |
| `advanced.slideShowKeepUpdated`              | boolean | `true`                         | Mantener diapositivas actualizadas                                      |
| `advanced.printInBackground`                 | boolean | `true`                         | Imprimir en segundo plano                                               |
| `advanced.printHighQuality`                  | boolean | `false`                        | Alta calidad                                                            |
| `advanced.printUseMostRecentSettings`        | boolean | `true`                         | Usar la última configuración de impresión utilizada                     |
| `advanced.printWhat`                         | string  | `'slides'`                     | Qué imprimir                                                            |
| `advanced.printColorMode`                    | string  | `'color'`                      | Color/escala de grises                                                  |
| `advanced.printHiddenSlides`                 | boolean | `false`                        | Imprimir diapositivas ocultas                                           |
| `advanced.printScaleToFit`                   | boolean | `false`                        | Ajustar al tamaño del papel                                             |
| `advanced.printFrameSlides`                  | boolean | `false`                        | Enmarcar diapositivas                                                   |
| `advanced.pdfIncludeHiddenSlides`            | boolean | `false`                        | Incluir diapositivas ocultas                                            |
| `advanced.pdfSlidesAsPictures`               | boolean | `false`                        | Guardar diapositivas como imágenes                                      |
| `advanced.showUnreadComments`                | boolean | `true`                         | Mostrar qué comentarios están sin leer                                  |
| `advanced.commentReadTrigger`                | string  | `'slide'`                      | Marcar un comentario como leído                                         |
| `advanced.rememberReadComments`              | boolean | `true`                         | Recordar en este dispositivo qué comentarios he leído                   |
| `quickAccess.visible`                        | boolean | `true`                         | Mostrar la barra de herramientas de acceso rápido                       |
| `quickAccess.position`                       | string  | `'above'`                      | Posición de la barra de herramientas                                    |
| `quickAccess.showCommandLabels`              | boolean | `false`                        | Mostrar siempre las etiquetas de los comandos                           |
| `trust.openInProtectedView`                  | boolean | `false`                        | Abrir presentaciones en Vista protegida                                 |
| `trust.allowExternalContent`                 | boolean | `false`                        | Permitir contenido externo (imágenes y multimedia remotos)              |
| `trust.allowFontDownloads`                   | boolean | `true`                         | Descargar fuentes que no estén instaladas ni incrustadas (Google Fonts) |
| `trust.confirmExternalHyperlinks`            | boolean | `true`                         | Confirmar antes de abrir hipervínculos externos                         |

### Páginas de la pestaña Archivo (`backstage.hiddenPages`) {#file-tab-pages-backstage-hiddenpages}

| Id        | Página       |
| --------- | ------------ |
| `home`    | Inicio       |
| `new`     | Nuevo        |
| `open`    | Abrir        |
| `info`    | Información  |
| `save`    | Guardar      |
| `saveAs`  | Guardar como |
| `print`   | Imprimir     |
| `share`   | Compartir    |
| `export`  | Exportar     |
| `close`   | Cerrar       |
| `account` | Cuenta       |
| `options` | Opciones     |

### Tarjetas de la pestaña Archivo (`backstage.hiddenCards`) {#file-tab-cards-backstage-hiddencards}

| Id               | Tarjeta                                     |
| ---------------- | ------------------------------------------- |
| `protect`        | Proteger presentación                       |
| `inspect`        | Inspeccionar presentación                   |
| `embedFonts`     | Incrustar fuentes                           |
| `signatures`     | Firmas digitales                            |
| `versionHistory` | Historial de versiones                      |
| `saveAsPptx`     | Presentación de PowerPoint                  |
| `saveAsPpsx`     | Presentación con diapositivas de PowerPoint |
| `saveAsPptm`     | Presentación habilitada para macros         |
| `saveAsPpt`      | Presentación de PowerPoint 97-2003          |
| `pdf`            | Crear PDF                                   |
| `png`            | Exportar la diapositiva actual              |
| `video`          | Crear un vídeo                              |
| `gif`            | Crear un GIF animado                        |
| `json`           | Exportar como JSON                          |
| `copyImage`      | Copiar como imagen                          |
| `print`          | Imprimir presentación                       |
| `share`          | Compartir con personas                      |

### Comandos de menú contextual del host {#host-context-menu-commands}

Los cinco enlaces aceptan `contextMenu.extraElementCommands` y `contextMenu.extraCanvasCommands`. Estas matrices contienen comandos `{ id, label, group?, disabled?, onSelect }`. Las etiquetas son texto simple suministrado por el host. `group` es `"top"` (el valor predeterminado) o `"bottom"`, separado de los comandos integrados. Los ids están aislados de los ids integrados; si hay ids de host duplicados, se conserva la primera entrada.

Los callbacks de elemento reciben `{ slideIndex, elementIds }`; los callbacks de lienzo reciben `{ slideIndex }`. `slideIndex` es de base cero. El contexto es una instantánea inmutable de la selección efectiva cuando se ofreció el comando. `disabled` acepta un booleano o un predicado que recibe ese contexto. Un comando desactivado no se puede ejecutar. El menú se cierra antes de que se ejecute `onSelect`.

```ts
viewer.setCustomization({
	contextMenu: {
		extraElementCommands: [
			{
				id: 'send-to-chat',
				label: 'Send to chat',
				disabled: ({ elementIds }) => elementIds.length === 0,
				onSelect: ({ slideIndex, elementIds }) => sendToChat(slideIndex, elementIds),
			},
		],
		extraCanvasCommands: [
			{
				id: 'send-slide',
				label: 'Send slide',
				group: 'bottom',
				onSelect: ({ slideIndex }) => sendSlide(slideIndex),
			},
		],
	},
});
```

Use la prop, entrada u opción `customization`, o `setCustomization` / `updateCustomization`, para sustituir comandos en caliente. Los callbacks permanecen en memoria y no se persisten en la configuración del visualizador. Desactivar el menú correspondiente también elimina los comandos del host.

### Menú contextual de elementos (`contextMenu.hiddenElementCommands`) {#element-context-menu-contextmenu-hiddenelementcommands}

| Id                       | Entrada                         |
| ------------------------ | ------------------------------- |
| `copy`                   | Copiar                          |
| `cut`                    | Cortar                          |
| `paste`                  | Pegar                           |
| `duplicate`              | Duplicar                        |
| `edit-text`              | Editar texto                    |
| `edit-points`            | Editar puntos                   |
| `edit-object`            | Editar objeto                   |
| `bring-forward`          | Traer adelante                  |
| `send-backward`          | Enviar atrás                    |
| `bring-front`            | Traer al frente                 |
| `send-back`              | Enviar al fondo                 |
| `ai-ask`                 | Preguntar a la IA sobre esto    |
| `ai-fix`                 | Corregir con IA                 |
| `comment`                | Agregar comentario              |
| `hyperlink`              | Editar hipervínculo             |
| `table-insert-row-above` | Insertar fila encima            |
| `table-insert-row-below` | Insertar fila debajo            |
| `table-delete-row`       | Eliminar fila                   |
| `table-insert-col-left`  | Insertar columna a la izquierda |
| `table-insert-col-right` | Insertar columna a la derecha   |
| `table-delete-col`       | Eliminar columna                |
| `table-merge-selected`   | Combinar celdas seleccionadas   |
| `table-merge-right`      | Combinar a la derecha           |
| `table-merge-down`       | Combinar hacia abajo            |
| `table-split`            | Dividir celda                   |
| `group`                  | Grupo                           |
| `ungroup`                | Desagrupar                      |
| `crop`                   | Recortar                        |
| `merge-union`            | Unir formas                     |
| `merge-combine`          | Combinar formas                 |
| `merge-fragment`         | Fragmentar formas               |
| `merge-intersect`        | Intersectar formas              |
| `merge-subtract`         | Restar formas                   |
| `save-as-picture`        | Guardar como imagen...          |
| `edit-alt-text`          | Editar texto alternativo...     |
| `size-and-position`      | Tamaño y posición...            |
| `format-shape`           | Formato de forma...             |
| `format-chart-element`   | Formato del área del gráfico... |
| `delete`                 | Eliminar                        |

### Menú contextual del lienzo vacío (`contextMenu.hiddenCanvasCommands`) {#empty-canvas-context-menu-contextmenu-hiddencanvascommands}

| Id                  | Entrada                 |
| ------------------- | ----------------------- |
| `paste`             | Pegar                   |
| `layout`            | Diseño                  |
| `reset-slide`       | Restablecer diapositiva |
| `format-background` | Formato del fondo...    |
| `grid-and-guides`   | Cuadrícula y guías      |
| `ruler`             | Regla                   |

### Menú Editar puntos (`contextMenu.hiddenEditPointsCommands`) {#edit-points-menu-contextmenu-hiddeneditpointscommands}

| Id                 | Entrada                |
| ------------------ | ---------------------- |
| `add-point`        | Agregar punto          |
| `delete-point`     | Eliminar punto         |
| `delete-segment`   | Eliminar segmento      |
| `open-path`        | Abrir trazado          |
| `close-path`       | Cerrar trazado         |
| `smooth-point`     | Punto suave            |
| `straight-point`   | Punto recto            |
| `corner-point`     | Punto de esquina       |
| `straight-segment` | Segmento recto         |
| `curved-segment`   | Segmento curvo         |
| `exit`             | Salir de Editar puntos |

### Métodos abreviados del editor (`keyboard.disabled`, `keyboard.remap`) {#editor-shortcuts-keyboard-disabled-keyboard-remap}

| Id                   | Comando                                                                                        |
| -------------------- | ---------------------------------------------------------------------------------------------- |
| `undo`               | Deshacer (Ctrl/Cmd+Z).                                                                         |
| `redo`               | Rehacer (Ctrl/Cmd+Y, Ctrl/Cmd+Shift+Z).                                                        |
| `copy`               | Copiar la selección (Ctrl/Cmd+C).                                                              |
| `cut`                | Cortar la selección (Ctrl/Cmd+X).                                                              |
| `paste`              | Pegar (Ctrl/Cmd+V).                                                                            |
| `duplicate`          | Duplicar la selección (Ctrl/Cmd+D).                                                            |
| `delete`             | Eliminar la selección (Delete, Backspace).                                                     |
| `selectAll`          | Seleccionar todos los elementos de la diapositiva (Ctrl/Cmd+A).                                |
| `group`              | Agrupar la selección (Ctrl/Cmd+G).                                                             |
| `ungroup`            | Desagrupar (Ctrl/Cmd+Shift+G).                                                                 |
| `nudge`              | Mover la selección con las teclas de flecha (solo se puede desactivar; no se puede reasignar). |
| `prevSlide`          | Diapositiva anterior (ArrowLeft sin nada seleccionado).                                        |
| `nextSlide`          | Diapositiva siguiente (ArrowRight sin nada seleccionado).                                      |
| `escape`             | Escape: salir del modo actual (solo se puede desactivar; no se puede reasignar).               |
| `find`               | Buscar (Ctrl/Cmd+F).                                                                           |
| `findReplace`        | Buscar y reemplazar (Ctrl/Cmd+H).                                                              |
| `toggleShortcuts`    | Referencia de métodos abreviados de teclado (?, Ctrl/Cmd+/).                                   |
| `alignLeft`          | Alinear texto a la izquierda (Ctrl/Cmd+L).                                                     |
| `alignCenter`        | Centrar texto (Ctrl/Cmd+E).                                                                    |
| `alignRight`         | Alinear texto a la derecha (Ctrl/Cmd+R).                                                       |
| `alignJustify`       | Justificar texto (Ctrl/Cmd+J).                                                                 |
| `increaseFontSize`   | Aumentar tamaño de fuente (Ctrl/Cmd+Shift+>).                                                  |
| `decreaseFontSize`   | Disminuir tamaño de fuente (Ctrl/Cmd+Shift+<).                                                 |
| `copyFormat`         | Copiar formato (Ctrl/Cmd+Shift+C).                                                             |
| `pasteFormat`        | Pegar formato (Ctrl/Cmd+Shift+V).                                                              |
| `newSlide`           | Nueva diapositiva (Ctrl/Cmd+M).                                                                |
| `hyperlink`          | Insertar o editar un hipervínculo (Ctrl/Cmd+K).                                                |
| `clearFormatting`    | Borrar formato de carácter (Ctrl/Cmd+Space).                                                   |
| `cycleSelectionNext` | Seleccionar el elemento siguiente (Tab, dentro de la diapositiva).                             |
| `cycleSelectionPrev` | Seleccionar el elemento anterior (Shift+Tab, dentro de la diapositiva).                        |
| `editText`           | Editar el texto del objeto seleccionado (Enter, dentro de la diapositiva).                     |
| `pasteSpecial`       | Pegado especial (Ctrl/Cmd+Alt+V).                                                              |

### Paneles (`hiddenPanels`) {#panels-hiddenpanels}

| Id                   | Región                                                                                                               |
| -------------------- | -------------------------------------------------------------------------------------------------------------------- |
| `statusBar`          | La barra de estado bajo el lienzo (contador de diapositivas, zoom, botones de vista).                                |
| `slidesPane`         | El riel de miniaturas de diapositivas a la izquierda.                                                                |
| `inspector`          | El inspector de formato / propiedades a la derecha.                                                                  |
| `notes`              | El panel de notas del orador bajo el lienzo.                                                                         |
| `quickAccessToolbar` | La franja de acceso rápido de la barra de título (guardar, deshacer, rehacer, ...).                                  |
| `titleBar`           | La barra de título sobre la cinta (nombre de archivo, acceso rápido, cuenta).                                        |
| `primaryToolbar`     | La fila sobre las pestañas de la cinta (mostrar diapositivas e inspector, Presentar, configuración, más).            |
| `selectionPane`      | El Panel de selección y Vista > Panel de selección.                                                                  |
| `findReplace`        | El panel Buscar y reemplazar, Inicio > Buscar / Reemplazar y sus métodos abreviados.                                 |
| `accessibilityPane`  | El panel del comprobador de accesibilidad, Revisar > Comprobar accesibilidad y Ayuda > Comprobador de accesibilidad, y el resultado de accesibilidad en la barra de estado. |
| `comparePane`        | El panel Comparar y Revisar > Comparar.                                                                              |

### Funciones (`disabledFeatures`) {#features-disabledfeatures}

| Id              | Qué desactiva                                                                                                                          |
| --------------- | -------------------------------------------------------------------------------------------------------------------------------------- |
| `ai`            | El asistente de IA: conmutador de la barra de herramientas, panel de chat, entradas de IA del menú contextual y página IA de Opciones. |
| `collaboration` | Colaboración en tiempo real: botones, cuadros de diálogo y páginas de Archivo de Compartir y Difundir.                                 |
| `comments`      | Comentarios: la entrada Agregar comentario del menú contextual y los grupos Comentarios de Insertar y Revisar.                         |
| `presentMode`   | Puntos de entrada de la presentación con diapositivas: la pestaña Presentación con diapositivas de la cinta.                           |
| `editPoints`    | Editar puntos: la entrada Editar puntos del menú contextual y el modo de edición de puntos que abre.                                   |

### Cuadros de diálogo (`hiddenDialogs`) {#dialogs-hiddendialogs}

| Id                   | Qué elimina                                                                                                        |
| -------------------- | ------------------------------------------------------------------------------------------------------------------ |
| `options`            | Archivo > Opciones (el cuadro de diálogo de Configuración) y la entrada de la pestaña Archivo que lo abre.         |
| `share`              | El cuadro de diálogo Compartir, su botón de la barra de herramientas, la página Archivo > Compartir y su tarjeta.  |
| `broadcast`          | El cuadro de diálogo Difundir y su botón.                                                                          |
| `print`              | El cuadro de diálogo Imprimir, la página Archivo > Imprimir y su tarjeta.                                          |
| `export`             | La página Archivo > Exportar, sus tarjetas y el botón Exportar.                                                    |
| `hyperlink`          | El cuadro de diálogo Insertar hipervínculo: Insertar > Vínculo, la entrada Vínculo del menú y su método abreviado. |
| `equation`           | El editor de ecuaciones e Insertar > Ecuación.                                                                     |
| `pasteSpecial`       | El cuadro de diálogo Pegado especial y su método abreviado.                                                        |
| `slideTemplates`     | La galería de plantillas de diapositiva y su entrada al final del menú Inicio > Nueva diapositiva.                 |
| `passwordProtection` | El cuadro de diálogo de protección con contraseña y la tarjeta Proteger de Archivo > Información.                  |
| `signatures`         | El cuadro de diálogo de firmas digitales y la tarjeta Firmas de Archivo > Información.                             |

### Formatos de exportación (`hiddenExportFormats`) {#export-formats-hiddenexportformats}

| Id          | Formato                                                   |
| ----------- | --------------------------------------------------------- |
| `pdf`       | Exportar a PDF.                                           |
| `png`       | Exportar la diapositiva actual como PNG.                  |
| `video`     | Exportar la presentación como vídeo.                      |
| `gif`       | Exportar la presentación como GIF animado.                |
| `json`      | Exportar la presentación analizada como JSON.             |
| `copyImage` | Copiar la diapositiva actual al portapapeles como imagen. |

### Capacidades (`capabilities`) {#capabilities-capabilities}

| Id        | Qué elimina `false`                                                                                             |
| --------- | --------------------------------------------------------------------------------------------------------------- |
| `edit`    | Edición. `false` abre la presentación de solo lectura, diga lo que diga la prop de edición.                     |
| `export`  | Exportación: lo mismo que ocultar el cuadro de diálogo `export`.                                                |
| `print`   | Impresión: lo mismo que ocultar el cuadro de diálogo `print`.                                                   |
| `share`   | Uso compartido: oculta los cuadros de diálogo `share` y `broadcast`.                                            |
| `copy`    | Copiar contenido hacia fuera: Copiar, Cortar, Guardar como imagen, sus métodos abreviados y Copiar como imagen. |
| `present` | Presentación: lo mismo que desactivar la función `presentMode`.                                                 |
| `comment` | Comentarios: lo mismo que desactivar la función `comments`.                                                     |

### Regiones sustituibles (`regions`) {#replaceable-regions-regions}

| Id                  | Región                                                                                                                             |
| ------------------- | ---------------------------------------------------------------------------------------------------------------------------------- |
| `inspector`         | La columna del inspector de la derecha (el panel, no su estado abierto/cerrado).                                                   |
| `slidesPane`        | El riel de miniaturas de diapositivas a la izquierda.                                                                              |
| `notes`             | El panel de notas del orador bajo el lienzo.                                                                                       |
| `statusBar`         | La barra de estado bajo el lienzo.                                                                                                 |
| `dialog.options`    | El cuerpo de Archivo > Opciones (el cuadro de diálogo de Configuración). El contexto añade `options`, `setOption`, `resetOptions`. |
| `dialog.share`      | El cuerpo del cuadro de diálogo Compartir.                                                                                         |
| `dialog.broadcast`  | El cuerpo del cuadro de diálogo Difundir.                                                                                          |
| `dialog.print`      | El cuerpo del cuadro de diálogo Imprimir.                                                                                          |
| `backstage.home`    | El cuerpo de Archivo > Inicio.                                                                                                     |
| `backstage.new`     | El cuerpo de Archivo > Nuevo.                                                                                                      |
| `backstage.open`    | El cuerpo de Archivo > Abrir.                                                                                                      |
| `backstage.info`    | El cuerpo de Archivo > Información.                                                                                                |
| `backstage.save`    | El cuerpo de Archivo > Guardar.                                                                                                    |
| `backstage.saveAs`  | El cuerpo de Archivo > Guardar como.                                                                                               |
| `backstage.print`   | El cuerpo de Archivo > Imprimir.                                                                                                   |
| `backstage.share`   | El cuerpo de Archivo > Compartir.                                                                                                  |
| `backstage.export`  | El cuerpo de Archivo > Exportar.                                                                                                   |
| `backstage.close`   | El cuerpo de Archivo > Cerrar.                                                                                                     |
| `backstage.account` | El cuerpo de Archivo > Cuenta.                                                                                                     |
| `backstage.options` | El cuerpo de Archivo > Opciones.                                                                                                   |

### Herramientas de dibujo (`hiddenDrawingTools`) {#drawing-tools-hiddendrawingtools}

| Id              | Herramienta        |
| --------------- | ------------------ |
| `freeformShape` | Forma libre: Forma |
| `curve`         | Curva              |

<!-- customization-reference:end -->
