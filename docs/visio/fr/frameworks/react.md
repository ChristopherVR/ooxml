# React

`visio-react-viewer` vous donne le `<visio-viewer>` partagé sous forme de composant React natif, avec un handle impératif, des hooks et un hook de blocs de construction pour votre propre interface.

## Installation {#install}

```bash
npm install visio-react-viewer react
```

React 18 ou une version ultérieure. Le paquet embarque l'élément, ses workers et ses styles ; il n'y a aucune feuille de style à importer.

## Utilisation {#usage}

```tsx
import { useRef, useState } from 'react';
import { VisioViewer, useVisioViewerState, type ViewerHandle } from 'visio-react-viewer';

export function Diagram() {
	const viewer = useRef<ViewerHandle>(null);
	const state = useVisioViewerState(viewer);
	const [dirty, setDirty] = useState(false);
	return (
		<>
			<input
				type="file"
				accept=".vsdx,.vsd"
				onChange={(event) => {
					const file = event.currentTarget.files?.[0];
					if (file) void viewer.current?.load(file);
				}}
			/>
			<span>
				Page {(state?.pageIndex ?? 0) + 1}
				{dirty ? ' (unsaved)' : ''}
			</span>
			<VisioViewer
				ref={viewer}
				theme="auto"
				style={{ height: 600 }}
				events={{
					'dirty-change': setDirty,
					'mode-change': (mode) => console.log('now', mode),
					'document-error': console.error,
				}}
			/>
		</>
	);
}
```

`<VisioViewer>` est un composant `forwardRef`. Donnez-lui une hauteur par `className` ou `style` ; `aria-label` va aussi à l'hôte. Les props omises conservent l'état courant du visualiseur, si bien qu'un rendu sans rapport ne défait jamais un chargement ni le zoom de l'utilisateur.

## Props {#props}

| Prop            | Type                                | Ce qu'elle fait                                                                                                                                                                  |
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
| `className`     | `string`                            | Classe de l'élément hôte.                                                                                                                                                        |
| `style`         | `CSSProperties`                     | Style de l'élément hôte ; il doit avoir une hauteur.                                                                                                                             |
| `aria-label`    | `string`                            | Nom accessible de l'hôte.                                                                                                                                                        |

## Événements {#events}

Les événements arrivent par la prop `events`, indexée par nom d'événement. Renvoyez `false` depuis `file-command` pour annuler la commande et la gérer vous-même.

| Événement              | Charge utile                                                                                                                                              |
| ---------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `document-load`        | Le `VisioDocument` chargé.                                                                                                                                |
| `document-change`      | `{ document, dirty, kind }`, `kind` valant `edit`, `undo`, `redo`, `remote` ou `save`.                                                                    |
| `document-error`       | Une `Error`, son message dans la langue du visualiseur.                                                                                                   |
| `dirty-change`         | `true` quand des modifications non enregistrées apparaissent, `false` une fois enregistré (ou annulé jusqu'au point enregistré). Une fois par transition. |
| `mode-change`          | `'edit'` ou `'view'` : le dessin est devenu modifiable ou en lecture seule (autorisation, rôle `viewer`, fichier en lecture seule, ancien dessin).        |
| `page-change`          | Le nouvel index de page.                                                                                                                                  |
| `zoom-change`          | Le nouveau zoom, une fois par geste de zoom.                                                                                                              |
| `shape-select`         | La forme sélectionnée principale, ou `null`.                                                                                                              |
| `selection-change`     | Chaque forme sélectionnée, dans l'ordre.                                                                                                                  |
| `office-ribbon-add-in` | Une commande d'un de vos onglets `ribbonAddIns` a été choisie.                                                                                            |
| `collaboration-change` | Le partage a démarré, s'est arrêté, ou son état, sa synchronisation ou ses personnes ont changé.                                                          |
| `live-status`          | Ce que fait l'enregistrement automatique d'un dessin dont le stockage offre les modifications en direct.                                                  |
| `file-command`         | Nouveau, Ouvrir, Enregistrer ou Partager est sur le point de s'exécuter ; annulable par `events`.                                                         |

## Rappels de cycle de vie {#lifecycle-callbacks}

Les rappels de cycle de vie standard que chaque liaison de visualiseur OOXML propose sous les mêmes noms (Word, Excel, PowerPoint et Visio). Chacun est appelé une fois par événement, après le rappel `events` correspondant, et n'est jamais transmis à l'élément.

| Rappel              | Appelé avec                                                        |
| ------------------- | ------------------------------------------------------------------ |
| `onReady`           | Le handle, une fois par montage, dès que ses membres fonctionnent. |
| `onLoad`            | Le `VisioDocument` chargé (`document-load`).                       |
| `onError`           | Une `Error` (`document-error`).                                    |
| `onDirtyChange`     | `true` ou `false` (`dirty-change`).                                |
| `onModeChange`      | `'edit'` ou `'view'` (`mode-change`).                              |
| `onZoomChange`      | Le nouveau zoom (`zoom-change`).                                   |
| `onSelectionChange` | Chaque forme sélectionnée (`selection-change`).                    |

```tsx
<VisioViewer
	ref={viewer}
	onReady={(handle) => handle.fit()}
	onDirtyChange={setDirty}
	onModeChange={setMode}
/>
```

## Handle impératif {#imperative-handle}

La `ref` reçoit le `ViewerHandle`. Chaque membre lève une erreur (ou rejette) avant le montage du visualiseur et après son démontage.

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
| `cutSelection()`                               | Couper la sélection (nécessite un geste de l'utilisateur).                                                                                                |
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

`useVisioViewerState(ref)` renvoie l'état du contrôleur (page, zoom, sélection, recherche, état de modification et d'annulation, `canEdit`, chargement et erreur) par `useSyncExternalStore`. Il vaut `null` jusqu'au montage du visualiseur, suit un remontage et renvoie `null` côté serveur.

```tsx
const state = useVisioViewerState(viewer);
const canUndo = state?.edit.canUndo ?? false;
```

## Blocs de construction {#building-blocks}

`useViewerBuildingBlocks(options)` renvoie `canvasProps`, `toolbarProps`, `inspectorProps`, `shapesProps`, `loading`, `error`, `mode`, `markClean()` et `commitTextEdit()` pour les composants `DiagramCanvas`, `Toolbar`, `PageNavigation`, `Inspector` et `ShapesPane`. Passez `handle` (une ref) pour recevoir le contrôleur.

```tsx
const blocks = useViewerBuildingBlocks({ content, canEdit, onDirtyChange: setDirty });
<DiagramCanvas {...blocks.canvasProps} />;
<Toolbar {...blocks.toolbarProps} include={['history', 'zoom']} />;
```

`toolbarProps` transporte la liste des pages, le zoom, la sélection, la recherche, les `labels` localisés, les indicateurs `can...`, chaque rappel d'action et `actions`, la disponibilité de chaque action avec un code d'échec (`not-ready`, `read-only`, `no-selection` et ainsi de suite ; voir [disponibilité des actions](/fr/building-blocks#action-availability)). Les blocs sont en lecture seule tant que vous ne passez pas `canEdit: true`. `onDirtyChange` et `onModeChange` se déclenchent une fois par transition, et `markClean()` acquitte un enregistrement.

## Nettoyage {#cleanup}

Le démontage du composant détruit le visualiseur, ses workers et ses écouteurs ; le handle lève alors une erreur. Un `controller` ou un `element` conservé est détruit avec lui. Le hook de blocs de construction détruit son contrôleur lorsque le composant est démonté (le double montage de StrictMode est sans danger).

## Collaboration {#collaboration}

Définissez la prop `collaboration` pour partager le dessin ouvert dans une salle ; `null` le quitte. L'état du partage arrive par l'événement `collaboration-change`, et l'`element` du handle dispose de `collaborationState`, `reconnectCollaboration()` et `stopCollaboration()`. Voir [collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` choisit le mode clair ou sombre pour ce seul visualiseur, et `themeColors` surcharge ses couleurs `--vv-*` ; aucune des deux ne recharge le dessin ni ne modifie ses couleurs. Sans elles, le visualiseur suit les jetons `--office-*` partagés de la page (et `data-office-theme` sur la racine du document). Voir [thèmes](/fr/theming).

## Collaboration, défauts et assistant

`visio-react-viewer` exporte `useVisioCollaboration(ref)`, `useVisioAssistant(ref, options)`, `OfficeDefaultsProvider`, `useOfficeDefaults()` et `useAssistantBridge(bridge)`. Les hooks prennent la référence du visualiseur (et non `ref.current`) et renvoient son état avec les commandes. L'assistant ne fait aucune requête réseau et le paquet n'embarque aucun panneau de discussion.

```tsx
import { useRef } from 'react';
import {
	OfficeDefaultsProvider,
	VisioViewer,
	useVisioCollaboration,
	type ViewerHandle,
} from 'visio-react-viewer';

export function Sharing() {
	const ref = useRef<ViewerHandle>(null);
	const sharing = useVisioCollaboration(ref);
	return (
		<OfficeDefaultsProvider locale="de">
			<button onClick={() => void sharing.join({ roomId: 'plan' })}>
				Partager ({sharing.status})
			</button>
			<VisioViewer ref={ref} style={{ height: 600 }} />
		</OfficeDefaultsProvider>
	);
}
```

Lisez les règles et les limites dans [collaboration, défauts et assistant](/fr/host-features).

Voir aussi : le [contrat des liaisons](/fr/bindings), l'[API du visualiseur](/fr/api), les [blocs de construction](/fr/building-blocks). [Essayer la démo React](/demo-react/){target="_self"}.
