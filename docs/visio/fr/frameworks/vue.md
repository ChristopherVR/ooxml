# Vue 3

`visio-vue-viewer` vous donne le `<visio-viewer>` partagé sous forme de composant natif Vue 3, avec des props, des émissions d'événements, un handle exposé et des composables.

## Installation {#install}

```bash
npm install visio-vue-viewer vue
```

## Utilisation {#usage}

```vue
<script setup lang="ts">
import { ref, shallowRef } from 'vue';
import { VisioViewer, useVisioViewerState, type ViewerHandle } from 'visio-vue-viewer';

const viewer = shallowRef<ViewerHandle | null>(null);
const state = useVisioViewerState(viewer);
const dirty = ref(false);
async function open(event: Event) {
	const file = (event.target as HTMLInputElement).files?.[0];
	if (file) await viewer.value?.load(file);
}
</script>

<template>
	<input type="file" accept=".vsdx,.vsd" @change="open" />
	<span>Page {{ (state?.pageIndex ?? 0) + 1 }}{{ dirty ? ' (unsaved)' : '' }}</span>
	<VisioViewer
		ref="viewer"
		theme="auto"
		style="height: 600px"
		@dirty-change="dirty = $event"
		@mode-change="(mode) => console.log('now', mode)"
		@document-error="console.error"
	/>
</template>
```

La référence de template est le handle (`expose`). Les attributs comme `class` et `style` remontent jusqu'à l'hôte, qui doit avoir une hauteur. Pour les grands documents immuables, utilisez `shallowRef` ou `markRaw` : réenvelopper un document dans un nouveau proxy réactif change son identité et demande un remplacement.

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

## Événements {#events}

Chaque événement est émis sous son nom en kebab-case (`@dirty-change`), après l'exécution du rappel `events` correspondant. Pour annuler une commande Fichier, renvoyez `false` depuis `events['file-command']` ; l'événement `file-command` émis ne fait que la signaler.

| Émission                | Charge utile                                                                                                                                              |
| ----------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `@document-load`        | Le `VisioDocument` chargé.                                                                                                                                |
| `@document-change`      | `{ document, dirty, kind }`, `kind` valant `edit`, `undo`, `redo`, `remote` ou `save`.                                                                    |
| `@document-error`       | Une `Error`, son message dans la langue du visualiseur.                                                                                                   |
| `@dirty-change`         | `true` quand des modifications non enregistrées apparaissent, `false` une fois enregistré (ou annulé jusqu'au point enregistré). Une fois par transition. |
| `@mode-change`          | `'edit'` ou `'view'` : le dessin est devenu modifiable ou en lecture seule (autorisation, rôle `viewer`, fichier en lecture seule, ancien dessin).        |
| `@page-change`          | Le nouvel index de page.                                                                                                                                  |
| `@zoom-change`          | Le nouveau zoom, une fois par geste de zoom.                                                                                                              |
| `@shape-select`         | La forme sélectionnée principale, ou `null`.                                                                                                              |
| `@selection-change`     | Chaque forme sélectionnée, dans l'ordre.                                                                                                                  |
| `@office-ribbon-add-in` | Une commande d'un de vos onglets `ribbonAddIns` a été choisie.                                                                                            |
| `@collaboration-change` | Le partage a démarré, s'est arrêté, ou son état, sa synchronisation ou ses personnes ont changé.                                                          |
| `@live-status`          | Ce que fait l'enregistrement automatique d'un dessin dont le stockage offre les modifications en direct.                                                  |
| `@file-command`         | Nouveau, Ouvrir, Enregistrer ou Partager est sur le point de s'exécuter ; annulable par `events`.                                                         |

## Rappels de cycle de vie {#lifecycle-callbacks}

Les rappels de cycle de vie standard que chaque liaison de visualiseur OOXML propose sont ici des écouteurs Vue : `@document-load`, `@document-error`, `@dirty-change`, `@mode-change`, `@zoom-change` et `@selection-change` ci-dessus (Vue associe déjà `onDirtyChange` à `@dirty-change`, donc chacun se déclenche une fois), plus `@ready`, émis une fois par montage avec le handle :

```vue
<VisioViewer ref="viewer" @ready="(handle) => handle.fit()" @dirty-change="dirty = $event" />
```

## Handle impératif {#imperative-handle}

La référence du composant expose le `ViewerHandle`. Chaque membre lève une erreur (ou rejette) avant le montage et après le démontage.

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

`useVisioViewerState(templateRef)` renvoie un `shallowRef` en lecture seule de l'état du contrôleur (page, zoom, sélection, recherche, état de modification et d'annulation), valant `null` jusqu'au montage du visualiseur. Il suit la référence lorsque le composant se remonte et s'arrête avec la portée appelante.

```ts
const state = useVisioViewerState(viewer);
const zoom = computed(() => Math.round((state.value?.zoom ?? 1) * 100));
```

## Blocs de construction {#building-blocks}

`useViewerBuildingBlocks(options)` accepte une valeur, une référence ou un getter, et renvoie le contrôleur et des références : `state`, `toolbarProps`, `loading`, `error`, `mode`, ainsi que `canvasProps`, `inspectorProps`, `shapesProps`, `markClean()` et `commitTextEdit()`. Les composants sont `DiagramCanvas`, `Toolbar`, `PageNavigation`, `Inspector` et `ShapesPane`.

```ts
const blocks = useViewerBuildingBlocks(() => ({
	content: bytes.value,
	canEdit: allowed.value,
	onModeChange,
}));
```

`toolbarProps` transporte la liste des pages, le zoom, la sélection, la recherche, les `labels` localisés, les indicateurs `can...`, chaque rappel d'action et `actions`, la disponibilité de chaque action avec un code d'échec (`not-ready`, `read-only`, `no-selection` et ainsi de suite ; voir [disponibilité des actions](/fr/building-blocks#action-availability)). Les blocs sont en lecture seule tant que vous ne passez pas `canEdit: true`. `onDirtyChange` et `onModeChange` se déclenchent une fois par transition, et `markClean()` acquitte un enregistrement.

## Nettoyage {#cleanup}

Le démontage du composant détruit le visualiseur ; les composables s'arrêtent avec leur portée d'effets (`onScopeDispose`), et les blocs de construction détruisent leur contrôleur.

## Collaboration {#collaboration}

Définissez la prop `collaboration` pour partager le dessin ouvert dans une salle ; `null` le quitte. L'état du partage arrive par l'événement `collaboration-change`, et l'`element` du handle dispose de `collaborationState`, `reconnectCollaboration()` et `stopCollaboration()`. Voir [collaboration](/fr/collaboration).

## Thèmes {#theming}

`theme` choisit le mode clair ou sombre pour ce seul visualiseur, et `themeColors` surcharge ses couleurs `--vv-*` ; aucune des deux ne recharge le dessin ni ne modifie ses couleurs. Sans elles, le visualiseur suit les jetons `--office-*` partagés de la page (et `data-office-theme` sur la racine du document). Voir [thèmes](/fr/theming).

## Collaboration, défauts et assistant

`visio-vue-viewer` exporte `useVisioCollaboration(viewer)`, `useVisioAssistant(viewer, options)`, `OfficeDefaultsProvider`, `provideOfficeDefaults(defaults)`, `useOfficeDefaults()` et `useAssistantBridge(bridge)`. Les composables prennent la ref du template et renvoient une ref en lecture seule `state` avec les commandes. L'assistant ne fait aucune requête réseau et le paquet n'embarque aucun panneau de discussion.

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { VisioViewer, useVisioCollaboration, type ViewerHandle } from 'visio-vue-viewer';

const viewer = ref<ViewerHandle | null>(null);
const { state, join } = useVisioCollaboration(viewer);
</script>

<template>
	<button @click="join({ roomId: 'plan' })">Partager ({{ state.status }})</button>
	<VisioViewer ref="viewer" style="height: 600px" />
</template>
```

Lisez les règles et les limites dans [collaboration, défauts et assistant](/fr/host-features).

Voir aussi : le [contrat des liaisons](/fr/bindings), l'[API du visualiseur](/fr/api), les [blocs de construction](/fr/building-blocks). [Essayer la démo Vue 3](/demo-vue/){target="_self"}.
