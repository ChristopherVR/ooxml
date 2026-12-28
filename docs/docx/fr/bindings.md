# Adaptateurs de framework

Tous les adaptateurs montent `<docx-editor>` par la même fonction `mountEditor`. Une affectation de propriété est un remplacement externe du document, et non un événement de modification. `document-change` transporte directement un `DocumentModel` ; `document-error` transporte une `Error`. Les deux événements remontent à travers la frontière du shadow DOM.

Tous les adaptateurs, y compris `mountEditorSurface`, acceptent `limits?: DocxLoadLimits`. Par exemple, passez `limits: { maxInputBytes: 100 * 1024 * 1024 }` pour autoriser des paquets DOCX jusqu'à 100 Mio au lieu des 50 Mio par défaut. Les champs omis gardent leurs valeurs par défaut. Les mises à jour s'appliquent aux chargements suivants, y compris `load(bytes)` et Fichier > Ouvrir. Définissez `<docx-editor>.limits` quand vous utilisez l'élément directement.

React :

```tsx
import { WordEditor } from 'docx-react-viewer';
<WordEditor documentModel={model} readOnly={false} onDocumentChange={setModel} />;
```

`ref` expose le [handle impératif](#the-imperative-handle) : `element`, `load(bytes)`, `save()`, `download()`, `markClean()`, `openCloudFile()`, `setLiveEnabled()`, `dirty`, ainsi que les membres de page, de zoom, d'historique et de mode.

Vue :

```vue
<script setup>
import { WordEditor } from 'docx-vue-viewer';
</script>
<template>
	<WordEditor :document-model="model" @document-change="model = $event" />
</template>
```

Angular :

```ts
import { WordEditorComponent } from 'docx-angular-viewer';
// Add WordEditorComponent to your standalone component imports.
```

```html
<word-editor [documentModel]="model" [readOnly]="false" (documentChange)="model = $event" />
```

Svelte 5 :

```svelte
<script>
	import WordEditor from 'docx-svelte-viewer';
	let model = $state(initialDocument);
</script>

<WordEditor documentModel={model} ondocumentchange={(next) => (model = next)} />
```

SolidJS :

```tsx
import { createSignal } from 'solid-js';
import { WordEditor } from 'docx-solid-viewer';

function DocumentEditor() {
	const [model, setModel] = createSignal(initialDocument);
	return <WordEditor documentModel={model()} onDocumentChange={setModel} />;
}
```

Solid utilise les mêmes options `documentModel`, `readOnly`, `locale`, `onDocumentChange` et `onDocumentError` que l'adaptateur partagé. Utilisez `editorRef` pour obtenir le [handle](#the-imperative-handle) de l'éditeur monté. Le propriétaire Solid nettoie l'éditeur et ses écouteurs lorsque le composant est démonté.

Élément personnalisé :

```ts
import { registerDocxEditor } from 'docx-vanilla-viewer';
registerDocxEditor();
const element = document.createElement('docx-editor');
element.documentModel = model;
document.body.append(element);
```

L'adaptateur de montage vanilla est exporté depuis `docx-vanilla-viewer` et renvoie les opérations update, destroy, load, save et element. Il évite les réinitialisations en boucle lorsqu'un parent renvoie le modèle émis. Fournissez un nouvel objet pour les changements de modèle externes ; modifier un modèle sur place n'est pas un mécanisme de réactivité pris en charge.

Les paquets de framework utilisent leur propre cycle de vie natif et leurs propres API de référence. Aucun modèle de framework ne contient de barre d'outils, de moteur de rendu des pages ni d'implémentation de commande de document. Les imports SSR n'enregistrent aucun élément ; le montage est une opération côté client. Le contrat actuel de navigateur valide les versions installées, et non chaque version historique des dépendances peer.

Définissez la propriété facultative `locale` sur n'importe quel éditeur de framework pour localiser le ruban et les contrôles de recherche (`en`, `fr`, `de`, `es`, `zh-CN`, `ja` ou `ko` ; par exemple, `locale="de"`). Cela n'affecte que le texte de l'interface ; cela ne traduit pas le contenu du document.

## Habillage de la fenêtre et commandes de fichier {#window-chrome-and-file-commands}

L'éditeur dessine, dans sa shadow root, un habillage de style Word : une barre de titre (Enregistrer, Annuler et Rétablir dans la barre d'accès rapide, le nom du fichier et l'état d'enregistrement, une recherche de commande « Dites-moi ce que vous voulez faire »), le sélecteur Édition/Affichage, **Commentaires** et **Partager** à l'extrémité droite de la rangée d'onglets du ruban (comme dans Word 365), un onglet **Fichier** avec un backstage (Informations avec les notes de compatibilité, Nouveau, Ouvrir, Enregistrer, Enregistrer une copie au format DOCX, Imprimer), et une barre d'état (page, mots, notes de compatibilité, affichage Web/Mise en page et zoom).

Définissez `element.fileName` pour nommer le document ouvert. Les commandes de fichier sont d'abord annoncées par un événement `file-command` annulable, dont `detail.command` vaut `new`, `open`, `save`, `saveAs`, `export`, `exportText`, `exportPdf`, `print` ou `share`. Appelez `preventDefault()` pour le traiter dans votre application (par exemple pour enregistrer dans votre propre stockage) ; sinon, l'éditeur utilise son comportement par défaut, réservé au navigateur : un sélecteur de fichiers, un téléchargement ou la boîte de dialogue d'impression. `share` (le bouton Partager) ouvre la boîte de dialogue de partage utilisée par tous les éditeurs Office : démarrez une session (nom de la session, votre nom et un serveur facultatif) ou rejoignez-en une à partir d'un lien d'invitation ou du nom de la session, puis copiez le lien d'invitation, consultez les participants et arrêtez le partage, ce qui définit la propriété `collaboration` ; annulez-la pour partager à votre façon. Le choix de **Affichage** déclenche `readonly-change`.

```ts
editor.fileName = 'Quarterly report.docx';
editor.addEventListener('file-command', (event) => {
	const { command } = (event as CustomEvent<{ command: string }>).detail;
	if (command === 'save') {
		event.preventDefault();
		void editor.save().then(uploadToMyStorage);
	}
});
```

## Enregistrement, état des modifications et options de l'interface {#saving-dirty-state-and-ui-options}

`save()` renvoie un `Blob` du document sérialisé (`saveBytes()` renvoie le `Uint8Array` brut), `download(fileName?)` enregistre puis lance un téléchargement du navigateur, et `dirty` / `dirty-change` signalent les modifications non enregistrées. `dirty` passe à vrai sur `document-change` et à faux après Fichier > Enregistrer, `download()`, le chargement d'un document ou `markClean()` ; `save()` seul ne le remet pas à faux, car seul l'hôte sait si le Blob a été conservé. Chaque adaptateur expose `save`, `download`, `markClean` et `dirty` sur son handle, ainsi que `onDirtyChange` / `onPageChange` (ou l'équivalent événementiel du framework).

| Propriété (attribut)                 | Par défaut | Effet                                                                                                                                                                                                                                                                                                                                                                                      |
| ------------------------------------ | ---------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `showThumbnails` (`show-thumbnails`) | `false`    | Colonne de gauche avec les miniatures des pages. Les miniatures nécessitent la mise en page Impression ; en mode Brouillon, la colonne l'indique au lieu de lister les pages.                                                                                                                                                                                                              |
| `readAloud`                          | `null`     | Options de la lecture à voix haute. `stopOnEdit` (`false` par défaut) arrête aussi la lecture lorsque le document est modifié ; le remplacement, le chargement ou le démontage l'arrête toujours.                                                                                                                                                                                          |
| `showToolbar` (`show-toolbar`)       | `true`     | `show-toolbar="false"` masque le ruban ; la barre de titre et la barre d'état restent.                                                                                                                                                                                                                                                                                                     |
| `hiddenActions`                      | `[]`       | Contrôles du ruban à masquer, par identifiant stable en kebab-case (`RIBBON_ACTION_IDS`, par exemple `'bold'`, `'insert-table'`, `'track-changes'`, `'paste'`, `'word-count'`) ; les groupes et onglets vides sont masqués aussi. Un bouton de couleur et sa flèche de liste se masquent ensemble. Les identifiants inconnus sont ignorés. Les identifiants ne changent pas avec `locale`. |
| `ribbonAddIns`                       | aucun      | Onglets que l'hôte ajoute après les onglets intégrés ; voir [Onglets de complément du ruban](#ribbon-add-in-tabs).                                                                                                                                                                                                                                                                         |

**Déprécié :** avant l'existence des identifiants, `hiddenActions` prenait le libellé anglais du contrôle (`'Bold'`, `'Insert table'`). Ces chaînes `LegacyRibbonLabel` sont encore acceptées pendant une version : elles sont converties en identifiants, et l'élément émet un événement `document-warning` par affectation. La lecture de `hiddenActions` renvoie toujours des identifiants. Les événements `ribbon-action` ne transportaient jamais de libellés (leur détail est indexé par type de commande), ils ne changent donc pas.

`page-change` (`{ page, pageCount }`) n'est émis qu'en mise en page Impression. La pagination provient du moteur de mise en page de cet éditeur et reste une approximation, et non la pagination de Word ; la barre d'état et les info-bulles des miniatures l'indiquent.

## Onglets de complément du ruban {#ribbon-add-in-tabs}

Un hôte peut ajouter ses propres onglets de ruban après ceux de Word, comme le fait un complément Office. `ribbonAddIns` prend des données simples et est une propriété de chaque adaptateur ; une commande choisie exécute son callback `run` et est signalée par `onRibbonAddIn` (Vue `office-ribbon-add-in`, Angular `ribbonAddIn`, Svelte `onribbonaddin`) avec `{ tab, command }`.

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
					{ id: 'send', label: 'Send', items: [{ id: 'send-mail', label: 'By mail' }] },
				],
			},
		],
	},
];

<WordEditor ribbonAddIns={tabs} onRibbonAddIn={({ tab, command }) => track(tab, command)} />;
```

`size: 'small'` place les commandes en colonnes de trois et `items` crée une liste déroulante. Transmettre à nouveau un descripteur égal, comme le fait un framework à chaque rendu, conserve les panneaux et remplace seulement les callbacks ; omettre la propriété supprime les onglets. Un onglet ne peut pas prendre l'identifiant d'un onglet intégré, et ses commandes n'atteignent jamais la gestion de commandes propre à l'éditeur. Le même descripteur (`RibbonAddInTab`, de `ooxml-core/ribbon`, réexporté par chaque paquet de framework) fonctionne dans les éditeurs Word, Excel, PowerPoint et Visio. Aucun onglet de complément n'est livré avec l'éditeur.

## Propriétés et événements de l'adaptateur {#binding-props-and-events}

Chaque adaptateur de framework transmet les mêmes propriétés de l'élément et réémet les mêmes événements : les noms ci-dessous ont donc le même sens dans chaque adaptateur. Les noms d'événements sont ceux de l'élément (`file-command`) ; chaque framework les écrit selon sa propre syntaxe.

| Propriété de l'élément | React / Solid / Vanilla | Propriété Vue   | Entrée Angular  | Propriété Svelte |
| ---------------------- | ----------------------- | --------------- | --------------- | ---------------- |
| `fileName`             | `fileName`              | `fileName`      | `fileName`      | `fileName`       |
| `reviewAuthor`         | `reviewAuthor`          | `reviewAuthor`  | `reviewAuthor`  | `reviewAuthor`   |
| `reviewDisplay`        | `reviewDisplay`         | `reviewDisplay` | `reviewDisplay` | `reviewDisplay`  |
| `themeColors`          | `themeColors`           | `themeColors`   | `themeColors`   | `themeColors`    |

`fileName`, `reviewAuthor` et `themeColors` sont transmis dès que la propriété est définie ou change, de sorte qu'un renommage effectué par Fichier > Ouvrir ne soit pas annulé par un rendu qui transmet l'ancien nom.

Les changements de `reviewDisplay` sont eux aussi transmis. Utilisez `final` pour ouvrir le document sans marques, y compris dans un aperçu en lecture seule.

Les autres propriétés sont transmises sous leur propre nom, de la même façon dans chaque adaptateur : `documentModel`, `readOnly`, `locale`, `theme`, `showThumbnails`, `atomicFields`, `highlightEditableControls`, `contentLockAllowsFormatting`, `fieldShading`, `decorations`, `readAloud`, `showToolbar`, `hiddenActions`, `ribbonAddIns`, `collaboration`, `storage`, `fileProviders`, `onlineVideoHosts`, `onlineVideoSearch`, `buildingBlocksStore`, `fieldFileSource`, `documentSigner`, `fonts`, `limits` et `customization`. Leur signification est décrite dans [l’API de l’élément](/fr/api). La liste complète est `EDITOR_PROP_KEYS` dans le contrat partagé (`viewers/docx/packages/bindings/src/contract.ts`).

| Événement de l'élément | Option React / Solid / Vanilla      | Événement Vue          | Sortie Angular        | Callback Svelte         |
| ---------------------- | ----------------------------------- | ---------------------- | --------------------- | ----------------------- |
| `document-change`      | `onDocumentChange(model)`           | `document-change`      | `documentChange`      | `ondocumentchange`      |
| `document-error`       | `onDocumentError(error)`            | `document-error`       | `documentError`       | `ondocumenterror`       |
| `page-change`          | `onPageChange(detail)`              | `page-change`          | `pageChange`          | `onpagechange`          |
| `dirty-change`         | `onDirtyChange(dirty)`              | `dirty-change`         | `dirtyChange`         | `ondirtychange`         |
| `office-ribbon-add-in` | `onRibbonAddIn(detail)`             | `office-ribbon-add-in` | `ribbonAddIn`         | `onribbonaddin`         |
| `collaboration-change` | `onCollaborationChange(state)`      | `collaboration-change` | `collaborationChange` | `oncollaborationchange` |
| `field-select`         | `onFieldSelect(field)`              | `field-select`         | `fieldSelect`         | `onfieldselect`         |
| `selection-change`     | `onSelectionChange(range)`          | `selection-change`     | `selectionChange`     | `onselectionchange`     |
| `file-command`         | `onFileCommand(event)`              | `file-command`         | `fileCommand`         | `onfilecommand`         |
| `document-warning`     | `onDocumentWarning(message, event)` | `document-warning`     | `documentWarning`     | `ondocumentwarning`     |
| `readonly-change`      | `onReadOnlyChange(readOnly)`        | `readonly-change`      | `readOnlyChange`      | `onreadonlychange`      |
| `ribbon-action`        | `onRibbonAction(detail)`            | `ribbon-action`        | `ribbonAction`        | `onribbonaction`        |
| `ribbon-customize`     | `onRibbonCustomize(ids)`            | `ribbon-customize`     | `ribbonCustomize`     | `onribboncustomize`     |
| `document-load`        | `onDocumentLoad(detail)`            | `document-load`        | `documentLoad`        | `ondocumentload`        |
| `live-status`          | `onLiveStatus(detail)`              | `live-status`          | `liveStatus`          | `onlivestatus`          |
| `zoom-change`          | `onZoomChange(percent)`             | `zoom-change`          | `zoomChange`          | `onzoomchange`          |
| `mode-change`          | `onModeChange(detail)`              | `mode-change`          | `modeChange`          | `onmodechange`          |

`file-command` est annulable : son gestionnaire reçoit donc l'événement lui-même et non son détail. Appelez `event.preventDefault()` pour prendre en charge une commande Fichier (Enregistrer, Ouvrir, Nouveau, etc.) ; `event.detail.command` indique laquelle. Les gestionnaires Vue, Angular et Svelte reçoivent le même objet `CustomEvent`. `document-warning` transmet `(message, event)` : l'éditeur affiche lui-même les [avis d'un document partagé](/collaboration#notices), et `event.preventDefault()` l'en empêche lorsque vous les affichez (dans Angular, écoutez l'événement DOM, `(document-warning)="..."`). Les autres événements transmettent directement leur détail.

## Le handle impératif {#the-imperative-handle}

Chaque adaptateur expose un handle unique, avec les mêmes membres (`EDITOR_HANDLE_KEYS` dans le contrat partagé) : la `ref` de React, la référence de template de Vue, l’instance du composant Angular (`viewChild`), le callback `editorRef` de Solid, les exports du composant Svelte (`bind:this`) et l’objet renvoyé par `mountEditor`. Les blocs de construction renvoient le même handle, sous le nom `handle`.

| Membre                                                   | Type                         | Effet                                                                                                                           |
| -------------------------------------------------------- | ---------------------------- | ------------------------------------------------------------------------------------------------------------------------------- |
| `element`                                                | `DocxEditorElement`          | Le `<docx-editor>` monté, pour tout ce que le handle n’enveloppe pas ([API de l’élément](/fr/api)).                             |
| `load(bytes)`                                            | `Promise<void>`              | Ouvre des octets DOCX, DOC hérité ou PDF ; `document-load` suit.                                                                |
| `save()`                                                 | `Promise<Blob>`              | Le document enregistré. Ne remet pas `dirty` à zéro ; appelez `markClean()` une fois que vous l’avez conservé.                  |
| `download(fileName?)`                                    | `Promise<void>`              | Enregistre, télécharge et marque le document comme propre.                                                                      |
| `markClean()`                                            | `void`                       | Déclare le contenu enregistré.                                                                                                  |
| `openCloudFile(file)`                                    | `Promise<void>`              | Ouvre un fichier d’un `CloudFileProvider`, comme le fait Fichier > Ouvrir.                                                      |
| `setLiveEnabled(isEnabled)`                              | `void`                       | Active ou non l'enregistrement automatique et le direct.                                                                        |
| `dirty`                                                  | `boolean`                    | Modifications non enregistrées. Simple getter : utilisez `onDirtyChange` (ou le `dirty` des blocs de construction) pour réagir. |
| `getPage()`, `getPageCount()`                            | `number`                     | Page et nombre de pages de la mise en page Impression (pagination approximative) ; `1` sans pages.                              |
| `goToPage(page)`, `nextPage()`, `previousPage()`         | `boolean`                    | Se déplace entre les pages de la mise en page Impression ; `false` quand il n’y a nulle part où aller.                          |
| `getZoom()`, `setZoom(percent)`, `zoomIn()`, `zoomOut()` | `number` / `boolean`         | Le zoom en pourcentage, borné entre 25 et 200, par pas de 10.                                                                   |
| `undo()`, `redo()`, `canUndo()`, `canRedo()`             | `boolean`                    | L’historique d’édition ; `false` en lecture seule, pendant un chargement ou quand il n’y a rien à annuler ou à rétablir.        |
| `getSelection()`                                         | `DocxSelectionRange \| null` | La sélection dans le corps, en positions d’automatisation (`getSelectionRange()` sur l’élément).                                |
| `getMode()`, `setMode(mode)`                             | `'edit' \| 'view'`           | Le mode d’édition effectif ; `setMode` règle l’interrupteur de lecture seule de l’hôte.                                         |
| `getView()`, `setView(view)`                             | `DocumentView` / `boolean`   | La vue du document (`print`, `draft`, `web`, `read`, `outline`, `focus`).                                                       |

Avant le montage et après le démontage, les méthodes lèvent l’erreur `Editor is not mounted` (les méthodes asynchrones rejettent leur promesse), `markClean()` ne fait rien et `dirty` vaut `false`. Vue et Angular lisent `element` comme `undefined` jusque-là. Exécutez le code qui a besoin d’un document depuis `onDocumentLoad` (Vue `@document-load`, Angular `(documentLoad)`, Svelte `ondocumentload`) : à ce moment, le nombre de pages, le zoom et la sélection décrivent le nouveau document.

## État réactif {#reactive-state}

Chaque adaptateur dispose d’un seul accesseur pour l’état de l’éditeur, un instantané `WordEditorState` avec `dirty`, `mode`, `view`, `zoom`, `page`, `pageCount`, `canUndo`, `canRedo`, `selection`, `collaboration`, `loading` et `fileName`. Il vaut `null` avant le montage et après le démontage, et conserve le même objet tant que rien ne change ; un hôte ne se rend donc à nouveau qu’en cas de changement réel :

| Framework     | Accesseur                                                                                      |
| ------------- | ---------------------------------------------------------------------------------------------- |
| React         | `useWordEditorState(ref)`                                                                      |
| Vue           | `useWordEditorState(templateRef)`, un `shallowRef` en lecture seule                            |
| Solid         | `createWordEditorState(handleAccessor)`, un accesseur                                          |
| Angular       | le signal `state` en lecture seule de `WordEditorComponent` et de `WordEditorSignalsComponent` |
| Svelte        | le store `getState()` du composant, ou `useWordEditorState(() => element)` depuis `/runes`     |
| Vanilla       | `createWordEditorState(element)` : `current`, `subscribe(run)`, `dispose()`                    |
| Web component | les événements, ou `createWordEditorState(element)` depuis `docx-vanilla-viewer`               |

Chaque adaptateur accepte aussi les rappels de cycle de vie standard que partagent les adaptateurs de chaque produit : `onReady(handle)` une fois après le montage, et `onLoad` et `onError`, les noms partagés de `onDocumentLoad` et `onDocumentError` (Angular n’a pas de sortie `load`, car `load` est la méthode du handle ; utilisez `documentLoad`). `onDirtyChange`, `onModeChange`, `onZoomChange` et `onSelectionChange` sont les événements propres à Word, sous les mêmes noms, si bien que rien ne se déclenche deux fois.

Angular propose aussi `WordEditorSignalsComponent` (`<word-editor-signals>`), écrit avec des `input()` à base de signaux, un `model()` pour `[(readOnly)]`, des `output()` et un champ `handle` ; voir la [page Angular](/fr/frameworks/angular#signal-component). `WordEditorComponent` conserve ses champs `@Input` / `EventEmitter`.

Les événements à valeur unique (`onDirtyChange`, `onPageChange`, `onZoomChange`, `onModeChange`, `onSelectionChange` et `onCollaborationChange`) fonctionnent toujours pour un hôte qui n’a besoin que d’une valeur. Les [blocs de construction](/fr/building-blocks) conservent leur propre état sous forme de valeurs réactives natives (état React, refs calculées Vue, signaux Angular, stores ou runes Svelte, accesseurs Solid), y compris un objet `actions` dont `availability` indique quelles opérations peuvent s’exécuter maintenant.

## Nettoyage {#cleanup}

Chaque adaptateur détruit l’éditeur avec son propriétaire : React au démontage, Vue dans `onBeforeUnmount`, Angular dans `ngOnDestroy`, Svelte lorsque l’action est détruite, Solid dans `onCleanup`, et `mountEditor` sur `destroy()`. La destruction retire tous les écouteurs, quitte une salle de collaboration que l’adaptateur a rejointe (une session que l’hôte a démarrée lui-même reste la sienne) et supprime l’élément ; l’événement `collaboration-change` qui signale le départ parvient tout de même à l’hôte.

## Collaboration, valeurs par défaut et assistant

Les hooks de collaboration, le fournisseur de thème et de langue et le pont de l’assistant portent les mêmes noms dans chaque paquet : `useWordCollaboration`, `useWordAssistant`, `OfficeDefaultsProvider` (ou `provideOfficeDefaults`, `setOfficeDefaults`) et `createAssistantBridge`. Les imports de chaque framework figurent sur sa page de guide, et le comportement est décrit sur [Collaboration, valeurs par défaut et assistant](/fr/host-features).
