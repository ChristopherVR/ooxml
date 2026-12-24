# Angular

`visio-angular-viewer` vous donne le `<visio-viewer>` partagé sous forme de deux composants Angular autonomes, avec les mêmes entrées, sorties, signal `state` en lecture seule et membres du handle sur l'instance :

- `VisioViewerComponent` (sélecteur `visio-viewer-host`) utilise les décorateurs : des champs `@Input()` que vous pouvez aussi affecter dans le code, des `EventEmitter` en sortie que vous pouvez `pipe()` avec RxJS, et `ngOnChanges`.
- `VisioViewerSignalsComponent` (sélecteur `visio-viewer-signals`) est écrit avec des signaux : des `input()` basés sur les signaux (on en lit une dans le code en l'appelant, `viewer.zoom()` ; le code ne peut pas l'affecter) et des `output()` (`subscribe`, ou `outputToObservable` pour RxJS). Un seul `effect()` transmet les changements d'entrées.

Les liaisons de modèle (`[zoom]`, `(dirtyChange)`) et `ComponentRef.setInput` fonctionnent de la même façon sur les deux, de sorte que vous pouvez basculer en changeant l'import et le sélecteur.

## Installation {#install}

```bash
npm install visio-angular-viewer @angular/core
```

## Utilisation {#usage}

```ts
import { Component, signal, viewChild } from '@angular/core';
import { VisioViewerComponent, type VisioViewerMode } from 'visio-angular-viewer';

@Component({
	selector: 'app-diagram',
	imports: [VisioViewerComponent],
	template: `
		<input type="file" accept=".vsdx,.vsd" (change)="open($event)" />
		<span>Page {{ (viewer().state()?.pageIndex ?? 0) + 1 }}</span>
		<visio-viewer-host
			theme="auto"
			(dirtyChange)="dirty.set($event)"
			(modeChange)="mode.set($event)"
			(documentError)="onError($event)"
		/>
	`,
	styles: ['visio-viewer-host { display: block; height: 600px }'],
})
export class Diagram {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly dirty = signal(false);
	readonly mode = signal<VisioViewerMode>('view');
	async open(event: Event) {
		const file = (event.target as HTMLInputElement).files?.[0];
		if (file) await this.viewer().load(file);
	}
	onError(error: Error) {
		console.error(error);
	}
}
```

Le sélecteur est `visio-viewer-host` (`visio-viewer-signals` pour le composant à signaux) ; donnez-lui `display: block` et une hauteur. Avec les signaux, `viewChild.required(VisioViewerSignalsComponent)` et le même modèle fonctionnent sans modification.

## Entrées {#inputs}

| Entrée          | Type                                | Ce qu'elle fait                                                                                                                                                                  |
| --------------- | ----------------------------------- | -------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `document`      | `VisioDocument \| null`             | Un dessin analysé à afficher, ou `null` pour le vider. Utilisez `load()` pour des octets, un `Blob` ou un `File`.                                                                |
| `pageIndex`     | `number`                            | La page à afficher, à partir de zéro.                                                                                                                                            |
| `zoom`          | `number`                            | Le zoom, où `1` vaut 100 % (10 % à 800 %).                                                                                                                                       |
| `showToolbar`   | `boolean`                           | Affiche ou masque le ruban.                                                                                                                                                      |
| `canEdit`       | `boolean`                           | Autorisation de modification. Le visualiseur est modifiable sauf si vous passez `false`.                                                                                         |
| `readOnly`      | `boolean`                           | `true` rend le dessin en lecture seule et l'emporte sur `canEdit` ; l'omettre ne lève que cette restriction.                                                                     |
| `locale`        | `string`                            | Langue de l'interface, par exemple `fr` ou `zh-CN`. Vide : suit Fichier > Options, `lang`, la page et le navigateur.                                                             |
| `theme`         | `'light' \| 'dark' \| 'auto'`       | Limite le thème Office à ce visualiseur ; `auto` (par défaut, aussi lorsque vous retirez la prop) suit la page. Voir [thèmes](/fr/theming#the-theme-and-themecolors-properties). |
| `themeColors`   | `VisioThemeColors \| null`          | Surcharges de couleurs `--vv-*`, par exemple `{ accent: '#0f6cbd' }` ; retirer la prop les supprime.                                                                             |
| `ribbonAddIns`  | `RibbonAddInTab[]`                  | Onglets que votre application ajoute après Aide, comme le fait un complément Office.                                                                                             |
| `collaboration` | `VisioCollaborationOptions \| null` | Partage le dessin ouvert dans une salle tant qu'elle est définie ; `null` le quitte.                                                                                             |
| `storage`       | `DocumentStorage \| null`           | Enregistrer, Ouvrir et récupération automatique gérés par l'hôte, au lieu des téléchargements et d'IndexedDB.                                                                    |
| `fileProviders` | `CloudFileProvider[]`               | Emplacements cloud pour Fichier > Ouvrir, comme OneDrive.                                                                                                                        |
| `customization` | `VisioCustomization \| null`        | Capacités, onglets du ruban masqués, pages de l'onglet Fichier de l'hôte et commandes du menu contextuel.                                                                        |
| `fonts`         | `HostFontsOption`                   | Fichiers de polices fournis par votre application : dessinés, imprimés et intégrés au PDF.                                                                                       |
| `limits`        | `Partial<VisioPackageLimits>`       | Limites de paquet pour les dessins ouverts ensuite ; retirer la prop restaure les valeurs par défaut.                                                                            |
| `events`        | `ViewerCallbacks`                   | La table de rappels d'événements, indexée par nom d'événement. Renvoyez `false` depuis `file-command` pour l'annuler.                                                            |

## Sorties {#outputs}

Chaque sortie se déclenche après le rappel `events` correspondant. `fileCommand` ne fait que signaler une commande Fichier : pour l'annuler, renvoyez `false` depuis le rappel `events['file-command']`.

| Sortie                | Charge utile                                                                                                                                              |
| --------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `documentLoad`        | Le `VisioDocument` chargé.                                                                                                                                |
| `documentChange`      | `{ document, dirty, kind }`, `kind` valant `edit`, `undo`, `redo`, `remote` ou `save`.                                                                    |
| `documentError`       | Une `Error`, son message dans la langue du visualiseur.                                                                                                   |
| `dirtyChange`         | `true` quand des modifications non enregistrées apparaissent, `false` une fois enregistré (ou annulé jusqu'au point enregistré). Une fois par transition. |
| `modeChange`          | `'edit'` ou `'view'` : le dessin est devenu modifiable ou en lecture seule (autorisation, rôle `viewer`, fichier en lecture seule, ancien dessin).        |
| `pageChange`          | Le nouvel index de page.                                                                                                                                  |
| `zoomChange`          | Le nouveau zoom, une fois par geste de zoom.                                                                                                              |
| `shapeSelect`         | La forme sélectionnée principale, ou `null`.                                                                                                              |
| `selectionChange`     | Chaque forme sélectionnée, dans l'ordre.                                                                                                                  |
| `ribbonAddIn`         | Une commande d'un de vos onglets `ribbonAddIns` a été choisie.                                                                                            |
| `collaborationChange` | Le partage a démarré, s'est arrêté, ou son état, sa synchronisation ou ses personnes ont changé.                                                          |
| `liveStatus`          | Ce que fait l'enregistrement automatique d'un dessin dont le stockage offre les modifications en direct.                                                  |
| `fileCommand`         | Nouveau, Ouvrir, Enregistrer ou Partager est sur le point de s'exécuter ; annulable par `events`.                                                         |

## Rappels de cycle de vie {#lifecycle-callbacks}

Les sorties ci-dessus sont les rappels de cycle de vie standard que chaque liaison de visualiseur OOXML propose (`documentLoad`, `documentError`, `dirtyChange`, `modeChange`, `zoomChange`, `selectionChange`), chacun émis une fois par événement. `(ready)` ajoute la dernière : il émet le handle une fois la vue initialisée et les membres fonctionnels. Le handle est l'argument `onReady` de Visio (et de Word) ; Excel transmet son élément d'éditeur et Teams le détail `teams-ready`.

```html
<visio-viewer-host (ready)="$event.fit()" (dirtyChange)="dirty.set($event)" />
```

## Handle impératif {#imperative-handle}

Les membres du handle se trouvent sur l'instance du composant (`viewChild(VisioViewerComponent)`, ou le composant à signaux), et `viewer.handle` est le même handle sous forme d'objet unique. Ils lèvent une erreur (ou rejettent) avant `ngAfterViewInit` et après `ngOnDestroy`.

| Membre                                         | Ce qu'il fait                                                                                                                                             |
| ---------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `element`                                      | L'élément `<visio-viewer>` (membres propres à l'élément, comme `googleFonts`, `collaborationState`, `reconnectCollaboration()` et `stopCollaboration()`). |
| `controller`                                   | Le contrôleur d'état : `state`, `subscribe(listener)`, `markClean()`, `commitTextEdit()`.                                                                 |
| `load(source, fileName?)`                      | Ouvre un `File`, un `Blob`, un `Uint8Array` ou un `ArrayBuffer`.                                                                                          |
| `createBlankDrawing(options?)`                 | Démarre un dessin vierge.                                                                                                                                 |
| `openCloudFile(file)`                          | Ouvre un fichier d'un `CloudFileProvider`, comme le fait Fichier > Ouvrir.                                                                                |
| `applyEdits(edits)`                            | Modifications validées par le cœur, en une seule étape d'annulation.                                                                                      |
| `replacePlainText(pageId, shapeId, text)`      | Remplace le texte brut d'une forme.                                                                                                                       |
| `selectShapes(shapes)`                         | Sélectionne des formes par leur identité limitée à la page.                                                                                               |
| `selectAll()`                                  | Sélectionne toutes les formes de la page.                                                                                                                 |
| `clearSelection()`                             | Vide la sélection.                                                                                                                                        |
| `duplicateSelection()`                         | Duplique la sélection.                                                                                                                                    |
| `copySelection()`                              | Copie la sélection (nécessite un geste de l'utilisateur).                                                                                                 |
| `cutSelection()`                               | Coupe la sélection (nécessite un geste de l'utilisateur).                                                                                                 |
| `pasteSelection()`                             | Colle des formes (nécessite un geste de l'utilisateur).                                                                                                   |
| `undo()`                                       | Annule une étape.                                                                                                                                         |
| `redo()`                                       | Rétablit une étape.                                                                                                                                       |
| `cancelEdit()`                                 | Annule une modification en cours.                                                                                                                         |
| `exportVsdx()`                                 | Renvoie `{ bytes, dirty, diagnostics }` ; ne modifie jamais `dirty`.                                                                                      |
| `saveDrawing()`                                | Comme `exportVsdx()`, écrit aussi les modifications de projet VBA en attente.                                                                             |
| `fit()`                                        | Ajuste la page à la fenêtre.                                                                                                                              |
| `setLayerVisibility(pageId, layerId, visible)` | Affiche ou masque un calque, dans cette seule vue.                                                                                                        |
| `resetLayerVisibility(pageId?)`                | Restaure la visibilité enregistrée des calques.                                                                                                           |
| `exportSvg(options?)`                          | SVG statique de la page courante.                                                                                                                         |
| `createPrintSnapshot(options?)`                | Pages figées, prêtes à imprimer.                                                                                                                          |

## État réactif {#reactive-state}

`viewer.state` est un signal en lecture seule de l'état du contrôleur (page, zoom, sélection, recherche, état de modification et d'annulation), valant `null` jusqu'à l'initialisation de la vue, et de nouveau après la destruction.

```ts
readonly canUndo = computed(() => this.viewer().state()?.edit.canUndo ?? false);
```

## Blocs de construction {#building-blocks}

Fournissez `ViewerBuildingBlocks` sur l'hôte de l'éditeur et utilisez `DiagramCanvasComponent`, `ToolbarComponent`, `PageNavigationComponent`, `InspectorComponent` et `ShapesPaneComponent`, ou enveloppez-les dans `<visio-building-blocks>` (`ViewerBuildingBlocksComponent`, avec les entrées `content`, `canEdit`, `locale` et `onOpen...`, et les sorties `documentChange`, `dirtyChange`, `modeChange` et `documentError`). `createViewerBuildingBlocks(() => ({ content: bytes(), canEdit: allowed() }))` relie des signaux dans un contexte d'injection. Le service expose les signaux `state`, `toolbarProps`, `loading`, `error` et `mode`.

`toolbarProps` transporte la liste des pages, le zoom, la sélection, la recherche, les `labels` localisés, les indicateurs `can...`, chaque rappel d'action et `actions`, la disponibilité de chaque action avec un code d'échec (`not-ready`, `read-only`, `no-selection` et ainsi de suite ; voir [disponibilité des actions](/fr/building-blocks#action-availability)). Les blocs sont en lecture seule tant que vous ne passez pas `canEdit: true`. `onDirtyChange` et `onModeChange` se déclenchent une fois par transition, et `markClean()` acquitte un enregistrement.

## Nettoyage {#cleanup}

`ngOnDestroy` détruit le visualiseur et remet `state` à `null`. Le service des blocs de construction est détruit avec l'injecteur qui le fournit ; fournissez-le donc par hôte d'éditeur.

## Collaboration {#collaboration}

Définissez l'entrée `collaboration` pour partager le dessin ouvert dans une salle ; `null` le quitte. L'état du partage arrive par l'événement `collaboration-change`, et l'`element` du handle dispose de `collaborationState`, `reconnectCollaboration()` et `stopCollaboration()`. Voir [collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` choisit le mode clair ou sombre pour ce seul visualiseur, et `themeColors` surcharge ses couleurs `--vv-*` ; aucune des deux ne recharge le dessin ni ne modifie ses couleurs. Sans elles, le visualiseur suit les jetons `--office-*` partagés de la page (et `data-office-theme` sur la racine du document). Voir [thèmes](/fr/theming).

## Collaboration, défauts et assistant

`visio-angular-viewer` exporte `injectVisioCollaboration(viewer)`, `injectVisioAssistant(viewer, options)`, `provideOfficeDefaults(source)` et `injectOfficeDefaults()`. Appelez les fonctions `inject` dans un contexte d'injection, comme un initialiseur de champ. Elles prennent une fonction qui renvoie le visualiseur (par exemple un signal `viewChild`) et renvoient un signal `state` avec les commandes. L'assistant ne fait aucune requête réseau et le paquet n'embarque aucun panneau de discussion.

```ts
import { Component, viewChild } from '@angular/core';
import { VisioViewerComponent, injectVisioCollaboration } from 'visio-angular-viewer';

@Component({
	selector: 'app-sharing',
	imports: [VisioViewerComponent],
	template: `
		<button (click)="sharing.join({ roomId: 'plan' })">
			Partager ({{ sharing.state().status }})
		</button>
		<visio-viewer-host style="display: block; height: 600px" />
	`,
})
export class SharingComponent {
	readonly viewer = viewChild.required(VisioViewerComponent);
	readonly sharing = injectVisioCollaboration(this.viewer);
}
```

Lisez les règles et les limites dans [collaboration, défauts et assistant](/fr/host-features).

Voir aussi : le [contrat des liaisons](/fr/bindings), l'[API du visualiseur](/fr/api), les [blocs de construction](/fr/building-blocks). [Essayer la démo Angular](/demo-angular/){target="_self"}.
