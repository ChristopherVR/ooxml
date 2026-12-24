# Angular

`SpreadsheetEditorComponent` (`<spreadsheet-editor>`) est un composant autonome, avec une entrée (`input`) par
prop, des sorties en camelCase, une liaison bidirectionnelle `[(readOnly)]` et la poignée sur l’instance du composant.
Il fonctionne avec la détection de changements sans zone.

## Installation {#install}

```sh
npm install xlsx-angular-viewer
```

Angular 19 ou une version ultérieure est une dépendance de pair. Le paquet réexporte l’API du modèle de classeur.

## Utiliser le composant {#use-the-component}

```ts
import { Component, viewChild } from '@angular/core';
import { createWorkbook, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

@Component({
	selector: 'app-editor',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<button (click)="editor().undo()">Undo</button>
		<button (click)="editor().setZoom(zoom + 10)">Zoom in ({{ zoom }}%)</button>
		<spreadsheet-editor
			#editor
			[workbook]="workbook"
			[(readOnly)]="readOnly"
			(workbookChange)="workbook = $event"
			(dirtyChange)="dirty = $event"
			(zoomChange)="zoom = $event"
			(workbookLoad)="opened($event.fileName)"
		/>
	`,
})
export class EditorComponent {
	readonly editor = viewChild.required<SpreadsheetEditorComponent>('editor');
	workbook = createWorkbook();
	readOnly = false;
	dirty = false;
	zoom = 100;
	opened(name: string) {
		console.log('opened', name);
	}
}
```

## Entrées {#inputs}

| Prop              | Type                               | Remarques                                                                                                   |
| ----------------- | ---------------------------------- | ----------------------------------------------------------------------------------------------------------- |
| `workbook`        | `Workbook`                         | Un modèle à afficher ; il n’est assigné que lorsqu’un nouvel objet est passé, et n’est jamais renvoyé.      |
| `bytes`           | `Uint8Array \| ArrayBuffer`        | Octets du fichier (.xlsx, .xlsm, .xltx, .xls, .csv) ; rechargés pour chaque nouveau tableau.                |
| `src`             | `string`                           | URL récupérée et ouverte lorsqu’elle change ; le nom par défaut est le dernier segment de l’URL.            |
| `fileName`        | `string`                           | Barre de titre et nom de Enregistrer (par défaut `Book1.xlsx`) ; transmis seulement si vous le changez.     |
| `readOnly`        | `boolean`                          | Le commutateur de lecture seule de l’hôte (par défaut `false`).                                             |
| `locale`          | `string`                           | `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` ou une balise qui correspond à l’une d’elles (par défaut `en`). |
| `theme`           | `'light' \| 'dark' \| 'auto'`      | Par défaut `auto` (suit le système d’exploitation).                                                         |
| `authorName`      | `string`                           | Enregistré sur les nouveaux commentaires (par défaut `Author`).                                             |
| `validateReplace` | `boolean`                          | Remplacer vérifie la validation des données (par défaut `false`, comme Excel).                              |
| `showToolbar`     | `boolean`                          | Le ruban (par défaut `true`).                                                                               |
| `showFormulaBar`  | `boolean`                          | La zone de nom et la barre de formule (par défaut `true`).                                                  |
| `hiddenActions`   | `string[]`                         | Commandes du ruban, de la barre de titre et des menus à masquer, par identifiant stable.                    |
| `ribbonAddIns`    | `RibbonAddInTab[]`                 | Onglets de l’hôte après ceux d’Excel ([onglets complémentaires](/fr/bindings#ribbon-add-in-tabs)).          |
| `themeColors`     | `XlsxThemeColors`                  | Surcharges de jetons ([thèmes](/fr/theming)).                                                               |
| `collaboration`   | `XlsxCollaborationOptions \| null` | Partage le classeur dans une salle tant qu’elle est définie ([collaboration](/fr/collaboration)).           |
| `storage`         | `DocumentStorage \| null`          | Enregistrer, Enregistrer sous et Ouvrir gérés par l’hôte.                                                   |
| `fileProviders`   | `CloudFileProvider[]`              | Emplacements cloud dans Fichier > Ouvrir ([OneDrive](/fr/onedrive)) ; gardez le tableau stable.             |
| `imageProvider`   | `ImageProvider`                    | Accord explicite pour les formules `IMAGE`.                                                                 |
| `googleFonts`     | `false \| { baseUrl }`             | Repli sur des polices web ; non défini, c’est le Centre de confidentialité qui décide (désactivé).          |
| `fonts`           | `HostFont[]`                       | Fichiers de police fournis par l’hôte, enregistrés avant la mise en page et l’impression.                   |
| `limits`          | `XlsxLoadLimits`                   | Limites du paquet pour les chargements suivants (`maxInputBytes`, ...).                                     |
| `customization`   | `ExcelCustomization \| null`       | Capacités, onglets masqués, pages de Fichier et commandes de menu ; gardez-le stable.                       |

## Sorties {#outputs}

Chaque sortie émet le premier argument du rappel correspondant.

| Sortie                  | Événement de l’élément | Arguments                                       | Quand                                                                                                                                                                        |
| ----------------------- | ---------------------- | ----------------------------------------------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `(ready)`               | (liaison)              | l’élément `<xlsx-editor>`                       | Une fois, après que l’élément est attaché.                                                                                                                                   |
| `(workbookLoad)`        | `workbook-load`        | `{ workbook, fileName, sheetCount }`            | Un fichier a fini de s’ouvrir (pas `newWorkbook()` ni un modèle).                                                                                                            |
| `(workbookChange)`      | `workbook-change`      | `Workbook`                                      | Après une modification, un chargement ou un nouveau classeur.                                                                                                                |
| `(workbookError)`       | `workbook-error`       | `Error`                                         | Un chargement, une récupération, un enregistrement ou une commande a échoué.                                                                                                 |
| `(error)`               | `workbook-error`       | `Error`                                         | Nom standard du même rappel : la même `Error`, une fois par échec.                                                                                                           |
| `(workbookWarning)`     | `workbook-warning`     | `string[]`                                      | Contenu que le chargeur a lu mais n’a pas pu modéliser.                                                                                                                      |
| `(dirtyChange)`         | `dirty-change`         | `boolean`                                       | Les modifications non enregistrées ont changé d’état.                                                                                                                        |
| `(readOnlyChange)`      | `readonly-change`      | `boolean`, `{ readOnly, locked, hostReadOnly }` | Recopie `hostReadOnly`, jamais `readOnly`.                                                                                                                                   |
| `(modeChange)`          | `mode-change`          | `'edit' \| 'view'`, `{ mode, locked }`          | Le mode effectif a changé.                                                                                                                                                   |
| `(zoomChange)`          | `zoom-change`          | pourcentage, `{ zoom, sheet }`                  | Le zoom de la feuille affichée a changé.                                                                                                                                     |
| `(selectionChange)`     | `selection-change`     | `{ sheet, ref, active }`                        | Texte A1 de la sélection et de la cellule active.                                                                                                                            |
| `(sheetChange)`         | `sheet-change`         | `{ index, name }`                               | La feuille active a changé.                                                                                                                                                  |
| `(fileCommand)`         | `file-command`         | `CustomEvent<FileCommandDetail>`                | Annulable : `preventDefault()` prend la commande en charge.                                                                                                                  |
| `(ribbonAction)`        | `ribbon-action`        | `{ id }`                                        | Une commande s’est exécutée.                                                                                                                                                 |
| `(ribbonCustomize)`     | `ribbon-customize`     | `string[]`                                      | Personnaliser le ruban a modifié les commandes masquées.                                                                                                                     |
| `(ribbonAddIn)`         | `office-ribbon-add-in` | `{ tab, command }`                              | Une commande d’onglet de l’hôte a été choisie.                                                                                                                               |
| `(collaborationChange)` | `collaboration-change` | `XlsxCollaborationState`                        | Le partage, la connexion ou les participants ont changé.                                                                                                                     |
| `(liveStatus)`          | `live-status`          | `LiveStatus`                                    | Modifications en direct (Enregistrement automatique) : l’état a changé, par exemple enregistré, en cours d’enregistrement, en attente d’un fichier verrouillé ou en conflit. |

`(readOnlyChange)` va de pair avec `[readOnly]` pour `[(readOnly)]` : il transporte le commutateur propre à l’hôte et
ne se déclenche que lorsqu’il diffère de l’entrée, si bien qu’un verrou du rôle `viewer` n’est jamais renvoyé.
`(fileCommand)` émet l’événement annulable lui-même. `(workbookLoad)` est le rappel `onLoad` des autres liaisons : `load` est la
méthode de la poignée sur cette classe.

## Poignée {#handle}

L’instance du composant est la poignée : obtenez-la avec `viewChild` (ou une référence de gabarit) et appelez
ses membres. `element` vaut `undefined` avant l’initialisation de la vue ; les méthodes lèvent l’erreur `Editor is
not mounted` jusque-là.

| Membre                      | Effet                                                                                                                                                    |
| --------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `element`                   | l’élément `<xlsx-editor>`                                                                                                                                |
| `load(bytes, fileName?)`    | Ouvre des octets `.xlsx`, `.xlsm`, `.xls`, `.csv` ; rejette la promesse en cas d’échec.                                                                  |
| `newWorkbook()`             | Un `Book1.xlsx` vierge.                                                                                                                                  |
| `save()`                    | Se résout en un Blob `.xlsx` ; n’efface pas `dirty`.                                                                                                     |
| `saveBytes(format?)`        | Octets `'xlsx'` (par défaut), `'csv'` (feuille active) ou `'ods'`.                                                                                       |
| `download(fileName?)`       | Enregistre, télécharge et marque le classeur comme enregistré.                                                                                           |
| `markClean()`               | Réinitialise `dirty` après que vous avez conservé les octets.                                                                                            |
| `openCloudFile(file)`       | Ouvre un fichier d’un `CloudFileProvider` avec son nom, son état lecture seule et son stockage.                                                          |
| `select(ref)`               | Sélectionne `'B2:D8'` ou `'Sheet2!A1'` et fait défiler jusqu’à elle.                                                                                     |
| `getSelection()`            | La sélection sous forme de texte A1.                                                                                                                     |
| `setActiveSheet(index)`     | Change de feuille.                                                                                                                                       |
| `getActiveSheet()`          | L’index de la feuille affichée.                                                                                                                          |
| `share()`                   | Ouvre la boîte de dialogue Partager (ou `onOpenShareDialog` de la surface).                                                                              |
| `undo()`                    | Annule la dernière modification ; pendant un partage, seulement celles de cette fenêtre.                                                                 |
| `redo()`                    | Rétablit la dernière modification annulée.                                                                                                               |
| `canUndo()`                 | Indique si `undo()` aurait un effet maintenant.                                                                                                          |
| `canRedo()`                 | Indique si `redo()` aurait un effet maintenant.                                                                                                          |
| `setLiveEnabled(isEnabled)` | Active ou désactive les modifications en direct du classeur ouvert, comme le bouton Enregistrement automatique. Sans effet pour un stockage sans `live`. |
| `getZoom()`                 | Le zoom de la feuille affichée, en pourcentage.                                                                                                          |
| `setZoom(percent)`          | Le définit, ramené entre 10 et 400 ; enregistré avec la feuille, pas une étape d’annulation.                                                             |
| `getMode()`                 | `'edit'` ou `'view'`.                                                                                                                                    |
| `setMode(mode)`             | Règle le commutateur de lecture seule de l’hôte ; signalé par le rappel de lecture seule.                                                                |
| `dirty`                     | Modifications non enregistrées (`false` avant le montage).                                                                                               |
| `state`                     | Un signal de l’état de l’éditeur (voir [État réactif](#reactive-state)) ; `null` avant l’initialisation de la vue.                                       |

## État réactif {#reactive-state}

Les deux composants exposent l’état de l’éditeur sous forme de signal, `state()` :

```ts
@Component({
	selector: 'app-workbook',
	standalone: true,
	imports: [SpreadsheetEditorComponent],
	template: `
		<p>
			{{ editor().state()?.dirty ? 'Unsaved changes' : 'Saved' }} - {{ editor().state()?.zoom }}%
		</p>
		<spreadsheet-editor #editor [bytes]="bytes" />
	`,
})
export class WorkbookComponent {
	readonly editor = viewChild.required<SpreadsheetEditorComponent>('editor');
	readonly canUndo = computed(() => this.editor().state()?.canUndo ?? false);
	bytes?: Uint8Array;
}
```

### Composant à signaux {#signal-component}

`SpreadsheetEditorSignalsComponent` (`<spreadsheet-editor-signals>`) est le même éditeur écrit
avec des signaux : chaque entrée est un `input()`, `readOnly` est un `model()` (ce qui permet `[(readOnly)]`),
chaque sortie est un `output()`, et la poignée est son champ `handle` plutôt que des méthodes de la
classe. Ses sorties sont celles du tableau ci-dessus, sauf que `onLoad` est `(load)` (il n’y a pas de
méthode `load` sur cette classe pour entrer en conflit). `SpreadsheetEditorComponent` reste inchangé, si bien que les
gabarits existants continuent de fonctionner ; choisissez l’un ou l’autre.

```ts
@Component({
	standalone: true,
	imports: [SpreadsheetEditorSignalsComponent],
	template: `
		<spreadsheet-editor-signals
			#editor
			[bytes]="bytes()"
			[(readOnly)]="locked"
			(load)="opened($event)"
		/>
		<button (click)="editor.handle.undo()" [disabled]="!editor.state()?.canUndo">Undo</button>
	`,
})
export class WorkbookComponent {
	readonly bytes = input<Uint8Array>();
	readonly locked = signal(false);
	opened(detail: WorkbookLoadDetail) {
		console.log(detail.fileName, detail.sheetCount);
	}
}
```

L’état comporte ces champs :

| Champ         | Type               | Signification                                                                                 |
| ------------- | ------------------ | --------------------------------------------------------------------------------------------- |
| `dirty`       | `boolean`          | Modifications non enregistrées depuis le dernier chargement, enregistrement ou `markClean()`. |
| `readOnly`    | `boolean`          | L’état effectif de lecture seule (commutateur de l’hôte, rôle `viewer` ou capacités).         |
| `mode`        | `'edit' \| 'view'` | Modification ou Affichage.                                                                    |
| `zoom`        | `number`           | Le zoom de la feuille affichée, en pourcentage.                                               |
| `activeSheet` | `number`           | Index de la feuille affichée.                                                                 |
| `selection`   | `string`           | La sélection sous forme de texte A1.                                                          |
| `loading`     | `boolean`          | Un fichier est en cours d’ouverture.                                                          |
| `canUndo`     | `boolean`          | Annuler a quelque chose à annuler.                                                            |
| `canRedo`     | `boolean`          | Rétablir a quelque chose à rétablir.                                                          |
| `fileName`    | `string`           | Le nom du fichier courant.                                                                    |

L’instantané n’est un nouvel objet que lorsqu’une valeur a changé, il est donc sûr de le comparer par identité. Il vaut
`null` avant le montage de l’éditeur et après son démontage.

## Blocs de construction {#building-blocks}

Fournissez `ViewerBuildingBlocks` (aussi exporté sous le nom `SpreadsheetBuildingBlocks`) par hôte et injectez-le.
`options` est un signal inscriptible ; `toolbarProps`, `loading`, `error`, `mode`, `dirty`,
`selection`, `collaboration`, `editError` et `availability` sont des signaux calculés ; `handle` est la
poignée habituelle. `<spreadsheet-canvas>`, `<spreadsheet-toolbar>`, `<spreadsheet-formula-bar>` et
`<spreadsheet-sheet-tabs>` reçoivent `[toolbarProps]`. Voir [Blocs de construction](/fr/building-blocks#angular).

## Nettoyage {#cleanup}

`ngOnDestroy` retire l’élément et ses écouteurs et quitte une salle partagée ; le service de blocs de construction
suit le `DestroyRef` de son injecteur.

## Collaboration {#collaboration}

Définissez l’entrée `collaboration` avec une salle (`roomId`, `serverUrl` ou `provider`, `user`) ; un nouvel objet
rejoint la salle et `null` la quitte. `(collaborationChange)` signale `{ active, roomId, status, synced, people }`.
Un rôle `viewer` rend l’éditeur en lecture seule : `(modeChange)` signale `'view'` avec `locked: true`, et
le rappel de lecture seule laisse `hostReadOnly` inchangé afin qu’un parent contrôlé ne stocke jamais le verrou.
Le démontage quitte la salle. Voir [Collaboration](/fr/collaboration).

## Hooks, valeurs par défaut et assistant {#hooks-defaults-and-the-assistant}

Importez les helpers d’injection et le fournisseur depuis le paquet, et appelez-les dans un contexte d’injection, comme un initialiseur de champ. `injectExcelCollaboration(editor)` renvoie `{ state, join, leave, reconnect }`, `state` étant un signal. `injectExcelAssistant(editor, options)` met les outils du classeur à la disposition de votre propre modèle. `provideOfficeDefaults(source)` dans `providers` définit `theme`, `themeColors` et `locale`, et `injectOfficeDefaults()` les lit. Les deux helpers fonctionnent avec `SpreadsheetEditorComponent` et `SpreadsheetEditorSignalsComponent`.

```ts
import { viewChild } from '@angular/core';
import { injectExcelCollaboration, SpreadsheetEditorComponent } from 'xlsx-angular-viewer';

export class BudgetComponent {
	private readonly editor = viewChild(SpreadsheetEditorComponent);
	readonly sharing = injectExcelCollaboration(this.editor); // sharing.state().active, sharing.join({ roomId })
}
```

Les règles, les champs d’état et les limites figurent sur [Collaboration, valeurs par défaut et assistant](/fr/host-features).

## Thèmes {#theming}

`theme` (`'light'`, `'dark'` ou `'auto'`) et `themeColors` (surcharges de jetons, appliquées sous forme de
propriétés personnalisées `--xve-*`) sont des entrées ; l’éditeur hérite aussi du
`data-office-theme` et des jetons `--office-*` de l’hôte. Modifier l’un ou l’autre conserve le classeur ouvert, la
sélection et l’historique d’annulation. Voir [Thèmes](/fr/theming).

Consultez le [contrat complet des liaisons](/fr/bindings), l’[API de l’élément](/fr/api) ou [essayez la démo Angular](/demo-angular/).
