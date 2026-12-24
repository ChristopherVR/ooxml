# Angular

`WordEditorComponent` (`<word-editor>`) est un composant autonome : une `@Input` par propriété de l’éditeur, une `@Output` par événement, et les membres du handle sur l’instance du composant.

[Essayer la démo](/demo-angular/) · [Contrat des adaptateurs](/fr/bindings) · [API de l’élément](/fr/api)

## Installation

```bash
npm install docx-angular-viewer
```

Dépendance peer : `@angular/core` en version 19 ou ultérieure. Le paquet apporte `docx-core`, `ooxml-core` et `ooxml-ui` et réexporte l’API du modèle Word (`createDocument`, `loadDocument`, `loadDocx`, `saveDocx` et les types), si bien qu’une seule installation suffit. Utilisez un seul paquet d’éditeur Word par application : chacun enregistre le même élément `<docx-editor>`. L’éditeur applique son propre style dans sa shadow root ; donnez une hauteur à son hôte.

## Utilisation

```ts
import { Component, viewChild } from '@angular/core';
import { createDocument, WordEditorComponent } from 'docx-angular-viewer';

@Component({
	standalone: true,
	imports: [WordEditorComponent],
	template: `
		<button (click)="editor().zoomIn()">Zoom in ({{ zoom }}%)</button>
		<word-editor
			class="editor"
			[documentModel]="model"
			[(readOnly)]="readOnly"
			(documentChange)="model = $event"
			(zoomChange)="zoom = $event"
			(documentLoad)="onLoad()"
		/>
	`,
})
export class EditorComponent {
	readonly editor = viewChild.required(WordEditorComponent);
	model = createDocument();
	readOnly = false;
	zoom = 100;
	onLoad() {
		console.log(this.editor().getPageCount());
	}
}
```

## Propriétés

Chaque propriété est facultative.

| Entrée                          | Type                                         | Par défaut                 | Effet                                                                                                                                                                                      |
| ------------------------------- | -------------------------------------------- | -------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `[documentModel]`               | `DocumentModel`                              | aucun (un document vierge) | Le document à afficher. Un autre objet remplace le document ; le modèle émis par l’éditeur ne lui est jamais réaffecté.                                                                    |
| `[readOnly]`                    | `boolean`                                    | `false`                    | L’interrupteur de lecture seule de l’hôte. Un rôle `viewer`, `capabilities.edit` désactivé, un document signé ou un fichier cloud non modifiable rendent aussi l’éditeur en lecture seule. |
| `[fileName]`                    | `string`                                     | `Document1.docx`           | Nom affiché dans la barre de titre, utilisé par Enregistrer et Télécharger. Transmis à la définition ou au changement.                                                                     |
| `[reviewAuthor]`                | `string`                                     | `Author`                   | Auteur des modifications suivies et des commentaires.                                                                                                                                      |
| `[reviewDisplay]`               | `'all' \| 'simple' \| 'final' \| 'original'` | `'all'`                    | Mode d’affichage des modifications suivies.                                                                                                                                                |
| `[locale]`                      | `string`                                     | `'en'`                     | Langue de l’interface : `en`, `fr`, `de`, `es`, `zh-CN`, `ja`, `ko` ou une étiquette qui correspond à l’une d’elles.                                                                       |
| `[theme]`                       | `'light' \| 'dark' \| 'auto'`                | `'auto'`                   | Schéma de couleurs de l’habillage ; voir [Thèmes](/fr/theming).                                                                                                                            |
| `[themeColors]`                 | `Partial<EditorTheme>`                       | aucun                      | Remplacements appliqués sous forme de propriétés personnalisées `--dve-*`.                                                                                                                 |
| `[showToolbar]`                 | `boolean`                                    | `true`                     | Affiche le ruban.                                                                                                                                                                          |
| `[showThumbnails]`              | `boolean`                                    | `false`                    | Colonne de miniatures des pages (mise en page Impression).                                                                                                                                 |
| `[hiddenActions]`               | `RibbonActionInput[]`                        | `[]`                       | Contrôles du ruban à masquer par identifiant (`RIBBON_ACTION_IDS`).                                                                                                                        |
| `[ribbonAddIns]`                | `RibbonAddInTab[]`                           | aucun                      | Onglets de ruban de l’hôte, placés après ceux de Word.                                                                                                                                     |
| `[customization]`               | `WordCustomization \| null`                  | `null`                     | Capacités, onglets masqués, pages du backstage, commandes du menu contextuel. Gardez l’objet stable.                                                                                       |
| `[atomicFields]`                | `boolean`                                    | `false`                    | Chaque champ du corps forme une seule unité.                                                                                                                                               |
| `[highlightEditableControls]`   | `boolean`                                    | `false`                    | Ombre les contrôles de contenu modifiables en mise en page Impression.                                                                                                                     |
| `[contentLockAllowsFormatting]` | `boolean`                                    | `false`                    | Mise en forme des caractères à l’intérieur des contrôles verrouillés.                                                                                                                      |
| `[fieldShading]`                | `'never' \| 'always' \| 'selected'`          | `'never'`                  | Ombrage des champs de Word (affichage seulement).                                                                                                                                          |
| `[decorations]`                 | `DocxDecoration[]`                           | `[]`                       | Cadres de l’hôte posés sur des cibles en mise en page Impression (affichage seulement).                                                                                                    |
| `[readAloud]`                   | `ReadAloudOptions \| null`                   | `null`                     | Options de la lecture à voix haute (`stopOnEdit`).                                                                                                                                         |
| `[collaboration]`               | `DocxCollaborationOptions \| null`           | `null`                     | Partage le document dans une salle tant qu’elle est définie ; `null` quitte la salle. Gardez l’objet stable.                                                                               |
| `[storage]`                     | `DocumentStorage \| null`                    | `null`                     | Stockage de l’hôte pour Fichier > Enregistrer et Ouvrir.                                                                                                                                   |
| `[fileProviders]`               | `CloudFileProvider[] \| null`                | `null`                     | Emplacements cloud dans Fichier > Ouvrir.                                                                                                                                                  |
| `[onlineVideoHosts]`            | `string[] \| null`                           | `null`                     | Sites que Insertion > Vidéo en ligne peut intégrer.                                                                                                                                        |
| `[onlineVideoSearch]`           | `OnlineVideoSearchProvider \| null`          | `null`                     | Recherche de vidéos fournie par l’hôte.                                                                                                                                                    |
| `[buildingBlocksStore]`         | `WordBuildingBlocksStore \| null`            | `null`                     | Blocs de construction partagés par tous les documents.                                                                                                                                     |
| `[fieldFileSource]`             | `WordFieldFileSource \| null`                | `null`                     | Ouvre les fichiers nommés par INCLUDETEXT et INCLUDEPICTURE lors de la mise à jour des champs.                                                                                             |
| `[documentSigner]`              | `PackageSigner \| null`                      | `null`                     | Clé de signature pour Signer.                                                                                                                                                              |
| `[fonts]`                       | `HostFontsOption`                            | aucun                      | Fichiers de polices enregistrés avant la mise en page et intégrés à l’export PDF.                                                                                                          |
| `[limits]`                      | `DocxLoadLimits`                             | valeurs par défaut du cœur | Limites du paquet pour les chargements suivants.                                                                                                                                           |

`collaboration`, `customization`, `storage`, `fileProviders` et les autres objets sont transmis lorsque l’objet change ; gardez-les donc stables plutôt que de créer un nouveau littéral à chaque mise à jour. Un autre objet `documentModel` remplace le document ; ne modifiez jamais un modèle sur place.

## Événements

| Sortie                  | Charge utile                                     | Quand                                                                                    |
| ----------------------- | ------------------------------------------------ | ---------------------------------------------------------------------------------------- |
| `(documentChange)`      | `DocumentModel`                                  | Le document a été modifié.                                                               |
| `(documentError)`       | `Error`                                          | Un chargement, un enregistrement, une impression ou une modification a échoué.           |
| `(documentWarning)`     | `string`                                         | Un avis non bloquant.                                                                    |
| `(documentLoad)`        | `{ model, fileName, source }`                    | Un document est affiché et prêt (`source` : `file`, `cloud` ou `model`).                 |
| `(liveStatus)`          | `{ state, connection, received }`                | Les modifications en direct ont commencé, ou leur état a changé.                         |
| `(dirtyChange)`         | `boolean`                                        | Des modifications non enregistrées sont apparues ou ont été effacées.                    |
| `(pageChange)`          | `{ page, pageCount }`                            | La page ou le nombre de pages en mise en page Impression a changé.                       |
| `(zoomChange)`          | `number`                                         | Le zoom a changé, en pourcentage.                                                        |
| `(modeChange)`          | `{ mode, view }`                                 | Le mode d’édition ou l’affichage du document a changé.                                   |
| `(readOnlyChange)`      | `(readOnly, { readOnly, locked, hostReadOnly })` | Modification / Affichage a changé ; reprenez `hostReadOnly`.                             |
| `(selectionChange)`     | `DocxSelectionRange \| null`                     | La sélection dans le corps s’est déplacée.                                               |
| `(fieldSelect)`         | `FieldSelection`                                 | La sélection est passée sur un autre champ du corps.                                     |
| `(fileCommand)`         | `CustomEvent<FileCommandDetail>`                 | Annulable : `preventDefault()` prend en charge une commande Fichier.                     |
| `(ribbonAction)`        | `RibbonAction`                                   | Un contrôle du ruban a été utilisé.                                                      |
| `(ribbonCustomize)`     | `string[]`                                       | Les commandes affichées du ruban ont changé ; conservez les identifiants.                |
| `(ribbonAddIn)`         | `{ tab, command }`                               | Une commande d’un onglet de l’hôte a été choisie.                                        |
| `(collaborationChange)` | `DocxCollaborationState`                         | Le partage a démarré, s’est arrêté, s’est reconnecté ou les participants ont changé.     |
| `(ready)`               | `EditorHandle`                                   | Une seule fois, juste après le montage de l’éditeur (avant le chargement d’un document). |
| `(error)`               | `Error`                                          | Le nom partagé de `(documentError)`.                                                     |

Le gestionnaire de `file-command` reçoit l’événement annulable lui-même ; les autres reçoivent le détail. Lorsque vous reprenez `readOnly`, enregistrez `hostReadOnly`, afin qu’un rôle `viewer` dans une salle partagée ne devienne jamais votre propre réglage.

Les dernières lignes sont les rappels de cycle de vie standard que partagent les adaptateurs de chaque produit ; chacun se déclenche une fois par événement, en même temps que son nom Word. Il n’existe pas de sortie `(load)` : `load` est la méthode du handle qui ouvre des octets, il faut donc écouter `(documentLoad)`.

## Le handle impératif {#the-imperative-handle}

L’instance du composant est le handle : atteignez-la avec `viewChild(WordEditorComponent)` (ou `@ViewChild`). `element` vaut `undefined` tant que la vue n’est pas initialisée ; les méthodes lèvent une erreur avant cela.

```ts
this.editor().setMode('view');
const page = this.editor().getPage();
```

| Membre                                                   | Renvoie                      | Effet                                                                                    |
| -------------------------------------------------------- | ---------------------------- | ---------------------------------------------------------------------------------------- |
| `element`                                                | `DocxEditorElement`          | Le `<docx-editor>`, pour l’[API de l’élément](/fr/api).                                  |
| `load(bytes)`                                            | `Promise<void>`              | Ouvre des octets `.docx`, `.doc` ou PDF.                                                 |
| `save()`                                                 | `Promise<Blob>`              | Le `.docx` enregistré ; `dirty` reste vrai jusqu’à `markClean()`.                        |
| `download(fileName?)`                                    | `Promise<void>`              | Enregistre, télécharge et marque comme propre.                                           |
| `markClean()`                                            | `void`                       | Déclare le contenu enregistré.                                                           |
| `openCloudFile(file)`                                    | `Promise<void>`              | Ouvre un fichier d’un `CloudFileProvider`.                                               |
| `setLiveEnabled(isEnabled)`                              | `void`                       | Active ou non l'enregistrement automatique et le direct.                                 |
| `dirty`                                                  | `boolean`                    | Modifications non enregistrées (relisez-le à `dirty-change`).                            |
| `getPage()`, `getPageCount()`                            | `number`                     | Page et nombre de pages en mise en page Impression ; `1` sans pages.                     |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | Navigation entre les pages ; `false` s’il n’y a nulle part où aller.                     |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | Zoom en pourcentage (25 à 200, pas de 10).                                               |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | Historique ; `false` en lecture seule, pendant un chargement ou s’il n’y a rien à faire. |
| `getSelection()`                                         | `DocxSelectionRange \| null` | La sélection dans le corps, en positions d’automatisation.                               |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | Mode d’édition effectif ; `setMode` règle l’interrupteur de l’hôte.                      |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | `print`, `draft`, `web`, `read`, `outline` ou `focus`.                                   |

Avant le montage et après le démontage, les méthodes lèvent l’erreur `Editor is not mounted` (les méthodes asynchrones rejettent leur promesse), `markClean()` ne fait rien et `dirty` vaut `false`. Exécutez le code qui a besoin d’un document depuis l’événement document-load : le nombre de pages, le zoom et la sélection le décrivent alors.

## État réactif {#reactive-state}

L’`state` du composant est un signal contenant un instantané `WordEditorState` (`loading`, `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration` et `fileName`) ; il vaut `null` avant l’initialisation de la vue et après la destruction, et garde son identité tant que rien ne change. `handle` est le handle sous forme d’objet unique.

```ts
readonly editor = viewChild.required(WordEditorComponent);
readonly saved = computed(() => !this.editor().state()?.dirty);
```

`state` est en lecture seule (`Signal`, et non `WritableSignal`) : l’éditeur l’écrit, l’hôte le lit.

Les entrées et sorties de `WordEditorComponent` sont des champs `@Input` / `EventEmitter`, si bien qu’un hôte peut affecter une entrée depuis le code (`editor.readOnly = true`) et relier une sortie avec RxJS. Les liaisons de template, `setInput` et `[(readOnly)]` fonctionnent comme avec tout composant, et `toSignal(editor.zoomChange)` transforme une sortie en signal.

### Composant à signaux {#signal-component}

`WordEditorSignalsComponent` (`<word-editor-signals>`) est le même éditeur écrit avec des signaux : chaque entrée est un `input()`, `readOnly` est un `model()` (si bien que `[(readOnly)]` fonctionne), chaque sortie est un `output()`, l’état est le même signal `state` en lecture seule, et le handle est son champ `handle` plutôt que des méthodes de la classe. Ses entrées et sorties portent les mêmes noms que celles de `WordEditorComponent`, `documentLoad` compris. Liez ses entrées dans un template ou avec `setInput` (un signal d’entrée ne peut pas être affecté depuis le code), et abonnez-vous à une sortie avec `subscribe`, qui renvoie un `OutputRefSubscription` et non un abonnement RxJS (`outputToObservable` le convertit). `WordEditorComponent` ne change pas, donc les hôtes existants continuent de fonctionner ; choisissez l’un ou l’autre.

```ts
@Component({
	standalone: true,
	imports: [WordEditorSignalsComponent],
	template: `
		<word-editor-signals
			#editor
			[documentModel]="model()"
			[(readOnly)]="locked"
			(documentLoad)="opened($event)"
		/>
		<button (click)="editor.handle.undo()" [disabled]="!editor.state()?.canUndo">Undo</button>
	`,
})
export class DocumentComponent {
	readonly model = input<DocumentModel>();
	readonly locked = signal(false);
	opened(detail: DocxDocumentLoadDetail) {
		console.log(detail);
	}
}
```

Le paquet est compilé sans le compilateur Angular ; chaque champ à signal porte donc aussi les métadonnées de décorateur que le compilateur ajouterait (un `@Input` et un `@Output` sur signal, appliqués par des alias que la compilation anticipée ignore). Il fonctionne aussi bien dans les applications compilées en AOT que dans celles en JIT.

## Blocs de construction {#building-blocks}

Fournissez `ViewerBuildingBlocks` à chaque composant hôte et appelez `createViewerBuildingBlocks(() => options)` dans un contexte d’injection. Il expose les signaux en lecture seule `toolbarProps`, `navigationProps`, `statusProps`, `loading`, `error`, `mode`, `dirty`, `selection`, `collaboration` et `actions`, le `canvasProps` de `<word-document-canvas>`, le `handle`, ainsi que les émetteurs `documentChange`, `documentError`, `dirtyChange` et `pageChange`.

```html
<button [disabled]="!blocks.actions().availability.undo" (click)="blocks.actions().undo()">
	Undo
</button>
<word-document-canvas [canvasProps]="blocks.canvasProps" />
```

Voir [Blocs de construction](/fr/building-blocks) pour chaque champ et le modèle `actions`.

## Nettoyage {#cleanup}

`ngOnDestroy` détruit l’éditeur : les écouteurs sont retirés, une salle que l’adaptateur a rejointe est quittée et l’élément est supprimé. Le service des blocs de construction est libéré par `DestroyRef`.

## Collaboration {#collaboration}

Définissez `collaboration` pour partager le document chargé dans une salle, et `null` pour la quitter ; `collaboration-change` signale l’état (`{ active, roomId, status, synced, people }`) et les blocs de construction le conservent dans `collaboration`. Un rôle `viewer` verrouille la modification (`getMode()` renvoie `view`). Voir [Collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` vaut `light`, `dark` ou `auto` (suit la portée `data-office-theme` la plus proche, puis le système). L’habillage lit les jetons partagés `--office-*`, si bien qu’un ancêtre `data-office-theme` thème l’éditeur avec le reste de la page ; `themeColors` applique par-dessus les remplacements `--dve-*` de Word. Le thème ne modifie jamais le document. Voir [Thèmes](/fr/theming).

## Collaboration, valeurs par défaut et assistant

Importez depuis `docx-angular-viewer` : `injectWordCollaboration`, `injectWordAssistant`, `provideOfficeDefaults` et `injectOfficeDefaults`. Appelez les injecteurs dans un contexte d’injection, comme un initialiseur de champ, et passez le signal `viewChild` de l’éditeur. `WordEditorComponent` et `WordEditorSignalsComponent` acceptent tous deux les valeurs par défaut.

```ts
providers: [provideOfficeDefaults(() => ({ theme: 'dark', locale: 'de' }))];

export class HostComponent {
	private readonly editor = viewChild(WordEditorComponent);
	protected readonly sharing = injectWordCollaboration(this.editor);
	protected readonly assistant = injectWordAssistant(this.editor, () => ({ mode: 'review' }));
}
```

`state` est un signal sur les deux. Les entrées `locale` et `theme` valent `undefined` tant qu’elles ne sont pas définies ; l’éditeur démarre tout de même avec `en` et `auto`. Les règles, les modes et les limites figurent dans [Collaboration, valeurs par défaut et assistant](/fr/host-features).
