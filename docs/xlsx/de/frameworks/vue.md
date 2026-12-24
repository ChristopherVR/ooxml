# Vue

`SpreadsheetEditor` ist eine Vue-3-Komponente mit den gemeinsamen Props, Ereignissen in Kebab-Schreibweise, `v-model:readOnly` und dem imperativen Handle über ihre Template-Referenz.

## Installation

```sh
npm install xlsx-vue-viewer
```

Vue 3.5 oder neuer ist eine Peer-Abhängigkeit. Das Paket exportiert die API des Arbeitsmappenmodells erneut (`createWorkbook`, `loadWorkbook`, ...).

## Die Komponente verwenden

```vue
<script setup lang="ts">
import { shallowRef, useTemplateRef } from 'vue';
import { createWorkbook, SpreadsheetEditor, type EditorHandle } from 'xlsx-vue-viewer';

const workbook = shallowRef(createWorkbook());
const readOnly = shallowRef(false);
const zoom = shallowRef(100);
const editor = useTemplateRef<EditorHandle>('editor');
</script>

<template>
	<button @click="editor?.setZoom(zoom + 10)">Zoom in ({{ zoom }}%)</button>
	<button @click="editor?.undo()">Undo</button>
	<SpreadsheetEditor
		ref="editor"
		v-model:read-only="readOnly"
		:workbook="workbook"
		file-name="Budget.xlsx"
		@workbook-change="workbook = $event"
		@zoom-change="zoom = $event"
		@workbook-load="({ fileName }) => console.log('opened', fileName)"
	/>
</template>
```

Verwenden Sie `shallowRef` für die Arbeitsmappe: Sie ist ein großes einfaches Objekt, und tiefe Reaktivität bringt nichts.

## Props

Deklariert als Vue-Props; schreiben Sie sie in Vorlagen in Kebab-Schreibweise (`file-name`, `show-toolbar`).

| Prop              | Typ                                | Hinweise                                                                                                                |
| ----------------- | ---------------------------------- | ----------------------------------------------------------------------------------------------------------------------- |
| `workbook`        | `Workbook`                         | Ein anzuzeigendes Modell; wird nur übernommen, wenn ein neues Objekt übergeben wird, und nie zurückgegeben.             |
| `bytes`           | `Uint8Array \| ArrayBuffer`        | Dateibytes (.xlsx, .xlsm, .xltx, .xls, .csv); wird für jedes neue Array erneut geladen.                                 |
| `src`             | `string`                           | URL, die abgerufen und geöffnet wird, sobald sie sich ändert; der Name ist standardmäßig das letzte URL-Segment.        |
| `fileName`        | `string`                           | Titelleiste und Name beim Speichern (Standard `Book1.xlsx`); wird nur weitergegeben, wenn Sie ihn ändern.               |
| `readOnly`        | `boolean`                          | Der Schreibschutz-Schalter des Hosts (Standard `false`).                                                                |
| `locale`          | `string`                           | `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` oder ein Tag, das auf eine dieser Sprachen abgebildet wird (Standard `en`). |
| `theme`           | `'light' \| 'dark' \| 'auto'`      | Standard `auto` (folgt dem Betriebssystem).                                                                             |
| `authorName`      | `string`                           | Wird bei neuen Kommentaren erfasst (Standard `Author`).                                                                 |
| `validateReplace` | `boolean`                          | Ersetzen prüft die Datenüberprüfung (Standard `false`, wie in Excel).                                                   |
| `showToolbar`     | `boolean`                          | Das Menüband (Standard `true`).                                                                                         |
| `showFormulaBar`  | `boolean`                          | Namensfeld und Bearbeitungsleiste (Standard `true`).                                                                    |
| `hiddenActions`   | `string[]`                         | Befehle des Menübands, der Titelleiste und der Menüs, die über ihre stabile ID ausgeblendet werden.                     |
| `ribbonAddIns`    | `RibbonAddInTab[]`                 | Registerkarten des Hosts nach denen von Excel ([Add-in-Registerkarten](/de/bindings#ribbon-add-in-tabs)).               |
| `themeColors`     | `XlsxThemeColors`                  | Überschreibungen von Token ([Themes](/de/theming)).                                                                     |
| `collaboration`   | `XlsxCollaborationOptions \| null` | Teilt die Arbeitsmappe in einem Raum, solange der Wert gesetzt ist ([Zusammenarbeit](/de/collaboration)).               |
| `storage`         | `DocumentStorage \| null`          | Vom Host verwaltetes Speichern, Speichern unter und Öffnen.                                                             |
| `fileProviders`   | `CloudFileProvider[]`              | Cloud-Speicherorte in Datei > Öffnen ([OneDrive](/de/onedrive)); halten Sie das Array stabil.                           |
| `imageProvider`   | `ImageProvider`                    | Opt-in für `IMAGE`-Formeln.                                                                                             |
| `googleFonts`     | `false \| { baseUrl }`             | Webfont-Ersatz; ohne Angabe entscheidet das Trust Center (aus).                                                         |
| `fonts`           | `HostFont[]`                       | Schriftdateien, die der Host liefert; werden vor dem Layout und dem Drucken registriert.                                |
| `limits`          | `XlsxLoadLimits`                   | Paketgrenzen für spätere Ladevorgänge (`maxInputBytes`, ...).                                                           |
| `customization`   | `ExcelCustomization \| null`       | Funktionen, ausgeblendete Registerkarten, Seiten von Datei und Menübefehle; halten Sie sie stabil.                      |

`v-model:read-only` (oder `v-model:readOnly`) bindet den Schalter des Hosts: Das Update trägt `hostReadOnly`, sodass eine Sperre durch die Rolle `viewer` in der Zusammenarbeit nie zurückgeschrieben wird.

## Ereignisse

Jedes Element-Ereignis wird unter seinem eigenen Namen mit den Argumenten des Callbacks ausgegeben.

| Ereignis                | Element-Ereignis       | Argumente                                       | Wann                                                                                                                                                            |
| ----------------------- | ---------------------- | ----------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `@ready`                | (Binding)              | das Element `<xlsx-editor>`                     | Einmal, nachdem das Element angehängt wurde.                                                                                                                    |
| `@workbook-load`        | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Eine Datei ist fertig geöffnet (nicht bei `newWorkbook()` oder einem Modell).                                                                                   |
| `@workbook-change`      | `workbook-change`      | `Workbook`                                      | Nach einer Bearbeitung, einem Laden oder einer neuen Arbeitsmappe.                                                                                              |
| `@workbook-error`       | `workbook-error`       | `Error`                                         | Ein Laden, Abrufen, Speichern oder ein Befehl ist fehlgeschlagen.                                                                                               |
| `@error`                | `workbook-error`       | `Error`                                         | Der Standardname für denselben Callback: derselbe `Error`, einmal pro Fehler.                                                                                   |
| `@workbook-warning`     | `workbook-warning`     | `string[]`                                      | Inhalt, den der Loader gelesen, aber nicht abbilden konnte.                                                                                                     |
| `@dirty-change`         | `dirty-change`         | `boolean`                                       | Ungespeicherte Änderungen haben gewechselt.                                                                                                                     |
| `@readonly-change`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Spiegelt `hostReadOnly`, nie `readOnly`.                                                                                                                        |
| `@mode-change`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Der wirksame Modus hat gewechselt.                                                                                                                              |
| `@zoom-change`          | `zoom-change`          | Prozentwert, `{ zoom, sheet }`                  | Der Zoom des sichtbaren Blatts hat sich geändert.                                                                                                               |
| `@selection-change`     | `selection-change`     | `{ sheet, ref, active }`                        | A1-Text der Auswahl und der aktiven Zelle.                                                                                                                      |
| `@sheet-change`         | `sheet-change`         | `{ index, name }`                               | Das aktive Blatt hat sich geändert.                                                                                                                             |
| `@file-command`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Abbrechbar: `preventDefault()` übernimmt den Befehl.                                                                                                            |
| `@ribbon-action`        | `ribbon-action`        | `{ id }`                                        | Ein Befehl wurde ausgeführt.                                                                                                                                    |
| `@ribbon-customize`     | `ribbon-customize`     | `string[]`                                      | Menüband anpassen hat die ausgeblendeten Befehle geändert.                                                                                                      |
| `@office-ribbon-add-in` | `office-ribbon-add-in` | `{ tab, command }`                              | Ein Befehl einer Host-Registerkarte wurde gewählt.                                                                                                              |
| `@collaboration-change` | `collaboration-change` | `XlsxCollaborationState`                        | Freigabe, Verbindung oder Personen haben sich geändert.                                                                                                         |
| `@live-status`          | `live-status`          | `LiveStatus`                                    | Live-Änderungen (Automatisches Speichern): Der Zustand hat sich geändert, etwa gespeichert, wird gespeichert, wartet auf eine gesperrte Datei oder in Konflikt. |

## Handle {#handle}

Die Template-Referenz ist ein `EditorHandle`. Vor dem Einbinden liefert `element` in Vorlagen `undefined`, und Methoden lösen `Editor is not mounted` aus.

| Mitglied                    | Wirkung                                                                                                                                                      |
| --------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `element`                   | das Element `<xlsx-editor>`                                                                                                                                  |
| `load(bytes, fileName?)`    | Öffnet `.xlsx`-, `.xlsm`-, `.xls`- und `.csv`-Bytes; lehnt bei einem Fehler ab.                                                                              |
| `newWorkbook()`             | Eine leere `Book1.xlsx`.                                                                                                                                     |
| `save()`                    | Liefert einen `.xlsx`-Blob; setzt `dirty` nicht zurück.                                                                                                      |
| `saveBytes(format?)`        | Bytes als `'xlsx'` (Standard), `'csv'` (aktives Blatt) oder `'ods'`.                                                                                         |
| `download(fileName?)`       | Speichert, lädt herunter und markiert als unverändert.                                                                                                       |
| `markClean()`               | Setzt `dirty` zurück, nachdem Sie die Bytes gespeichert haben.                                                                                               |
| `openCloudFile(file)`       | Öffnet eine Datei aus einem `CloudFileProvider` mit ihrem Namen, Schreibschutz und Speicher.                                                                 |
| `select(ref)`               | Wählt `'B2:D8'` oder `'Sheet2!A1'` aus und scrollt dorthin.                                                                                                  |
| `getSelection()`            | Die Auswahl als A1-Text.                                                                                                                                     |
| `setActiveSheet(index)`     | Wechselt das Blatt.                                                                                                                                          |
| `getActiveSheet()`          | Der Index des angezeigten Blatts.                                                                                                                            |
| `share()`                   | Öffnet den Dialog Freigeben (oder `onOpenShareDialog` der Oberfläche).                                                                                       |
| `undo()`                    | Macht die letzte Änderung rückgängig; bei Freigabe nur die dieses Fensters.                                                                                  |
| `redo()`                    | Stellt die zuletzt rückgängig gemachte Änderung wieder her.                                                                                                  |
| `canUndo()`                 | Ob `undo()` jetzt etwas bewirken würde.                                                                                                                      |
| `canRedo()`                 | Ob `redo()` jetzt etwas bewirken würde.                                                                                                                      |
| `setLiveEnabled(isEnabled)` | Schaltet Live-Änderungen für die geöffnete Arbeitsmappe ein oder aus, wie der Schalter Automatisches Speichern. Ohne Wirkung bei einem Speicher ohne `live`. |
| `getZoom()`                 | Der Zoom des angezeigten Blatts in Prozent.                                                                                                                  |
| `setZoom(percent)`          | Setzt ihn, begrenzt auf 10 bis 400; wird mit dem Blatt gespeichert und ist kein Rückgängig-Schritt.                                                          |
| `getMode()`                 | `'edit'` oder `'view'`.                                                                                                                                      |
| `setMode(mode)`             | Setzt den Schreibschutz-Schalter des Hosts; wird über den Schreibschutz-Callback gemeldet.                                                                   |
| `dirty`                     | Ungespeicherte Änderungen (`false` vor dem Einbinden).                                                                                                       |

## Reaktiver Zustand

`useSpreadsheetEditorState(templateRef)` liefert den Zustand des Editors als schreibgeschütztes `shallowRef`, das der Template-Referenz folgt (Einbinden, Ersetzen, Entfernen):

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { SpreadsheetEditor, useSpreadsheetEditorState, type EditorHandle } from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const state = useSpreadsheetEditorState(editor);
</script>

<template>
	<p>{{ state?.dirty ? 'Unsaved changes' : 'Saved' }} - {{ state?.zoom ?? 100 }}%</p>
	<button :disabled="!state?.canUndo" @click="editor?.undo()">Undo</button>
	<SpreadsheetEditor ref="editor" :bytes="bytes" />
</template>
```

Der Zustand hat diese Felder:

| Feld          | Typ                | Bedeutung                                                                               |
| ------------- | ------------------ | --------------------------------------------------------------------------------------- |
| `dirty`       | `boolean`          | Ungespeicherte Änderungen seit dem letzten Laden, Speichern oder `markClean()`.         |
| `readOnly`    | `boolean`          | Der wirksame Schreibschutzzustand (Schalter des Hosts, Rolle `viewer` oder Funktionen). |
| `mode`        | `'edit' \| 'view'` | Bearbeiten oder Anzeigen.                                                               |
| `zoom`        | `number`           | Der Zoom des angezeigten Blatts in Prozent.                                             |
| `activeSheet` | `number`           | Index des angezeigten Blatts.                                                           |
| `selection`   | `string`           | Die Auswahl als A1-Text.                                                                |
| `loading`     | `boolean`          | Eine Datei wird geöffnet.                                                               |
| `canUndo`     | `boolean`          | Rückgängig hat etwas, das rückgängig gemacht werden kann.                               |
| `canRedo`     | `boolean`          | Wiederholen hat etwas, das wiederhergestellt werden kann.                               |
| `fileName`    | `string`           | Der aktuelle Dateiname.                                                                 |

Der Schnappschuss ist nur dann ein neues Objekt, wenn sich ein Wert geändert hat, daher ist ein Vergleich über die Identität sicher. Vor dem Einbinden des Editors und nach dem Entfernen ist er `null`.

## Bausteine

`useViewerBuildingBlocks(() => options)` (im `setup` aufrufen) bindet nur das Raster ein und liefert `canvasProps`, `handle` und berechnete Refs: `toolbarProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration`, `editError` und `availability`. Übergeben Sie einen Getter, damit reaktive Eingaben und Änderungen von Berechtigungen verfolgt werden. `SpreadsheetCanvas`, `Toolbar`, `FormulaBar` und `SheetTabs` sind Komponenten, die `toolbar-props` entgegennehmen. Siehe [Bausteine](/de/building-blocks#vue).

## Aufräumen

Das Entfernen der Komponente (oder das Entsorgen des Bereichs, der `useViewerBuildingBlocks` aufgerufen hat) entfernt das Element, seine Listener und einen laufenden Abruf und verlässt einen freigegebenen Raum.

## Zusammenarbeit

Setzen Sie die Prop `collaboration` auf einen Raum (`roomId`, `serverUrl` oder `provider`, `user`); ein neues Objekt tritt erneut bei, und `null` verlässt den Raum. `@collaboration-change` meldet `{ active, roomId, status, synced, people }`. Eine Rolle `viewer` macht den Editor schreibgeschützt: `@mode-change` meldet `'view'` mit `locked: true`, und der Schreibschutz-Callback lässt `hostReadOnly` unverändert, sodass ein gesteuertes übergeordnetes Element die Sperre nie speichert. Das Entfernen verlässt den Raum. Siehe [Zusammenarbeit](/de/collaboration).

## Hooks, Standardwerte und Assistent

Importieren Sie die Composables und den Provider aus dem Paket. `useExcelCollaboration(editor)` gibt `{ state, join, leave, reconnect }` für den Editor hinter einer Template-Ref zurück, `useExcelAssistant(editor, options)` stellt die Arbeitsmappen-Werkzeuge Ihrem eigenen Modell bereit, und `provideOfficeDefaults(source)` (oder die Komponente `OfficeDefaultsProvider`) setzt `theme`, `themeColors` und `locale` für die Editoren darunter.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import {
	SpreadsheetEditor,
	useExcelAssistant,
	useExcelCollaboration,
	type EditorHandle,
} from 'xlsx-vue-viewer';

const editor = ref<EditorHandle>();
const sharing = useExcelCollaboration(editor);
const assistant = useExcelAssistant(editor, { mode: 'review' });
</script>

<template>
	<button @click="sharing.join({ roomId: 'budget-2026' })">Freigeben</button>
	<SpreadsheetEditor ref="editor" src="/files/budget.xlsx" />
</template>
```

Die Regeln, die Felder des Zustands und die Grenzen stehen auf [Zusammenarbeit, Standardwerte und Assistent](/de/host-features).

## Themes

`theme` (`'light'`, `'dark'` oder `'auto'`) und `themeColors` (Überschreibungen von Token, angewendet als benutzerdefinierte Eigenschaften `--xve-*`) sind Props; der Editor übernimmt außerdem das `data-office-theme` und die Token `--office-*` des Hosts. Eine Änderung von beidem behält die geöffnete Arbeitsmappe, die Auswahl und den Rückgängig-Verlauf. Siehe [Themes](/de/theming).

Siehe den [vollständigen Binding-Vertrag](/de/bindings), die [Element-API](/de/api) oder [probieren Sie die Vue-Demo aus](/demo-vue/).
