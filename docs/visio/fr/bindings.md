# Liaisons par framework

Six intégrations natives légères utilisent un seul élément de navigateur et une seule implémentation de `mountViewer`. Chacune est publiée comme son propre paquet autonome ; aucune n'analyse de documents, ne dessine de diagrammes ni ne possède un autre moteur de rendu.

Chaque handle natif expose `createBlankDrawing(options?: CreateVsdxOptions)`.
Le contrôleur partagé crée et accepte la nouvelle source par son cycle de chargement
existant ; les hooks d'état et les événements de document se mettent à jour normalement. Le déplacement du pointeur et la sélection par rectangle s'exécutent dans le même composant web partagé pour toutes les liaisons.

| Framework | Paquet                 | Export                                                                                                                     |
| --------- | ---------------------- | -------------------------------------------------------------------------------------------------------------------------- |
| Vanilla   | `visio-vanilla-viewer` | `createVisioViewer`, `mountViewer`                                                                                         |
| React     | `visio-react-viewer`   | `VisioViewer`                                                                                                              |
| Vue 3     | `visio-vue-viewer`     | `VisioViewer`                                                                                                              |
| Angular   | `visio-angular-viewer` | `VisioViewerComponent` (`visio-viewer-host`, décorateurs), `VisioViewerSignalsComponent` (`visio-viewer-signals`, signaux) |
| Svelte 5  | `visio-svelte-viewer`  | `VisioViewer` par défaut                                                                                                   |
| Solid     | `visio-solid-viewer`   | `VisioViewer`                                                                                                              |

Importez le paquet d'un framework précis pour éviter de charger des environnements d'exécution de frameworks sans rapport. La source des adaptateurs se trouve dans `packages/bindings` du dépôt, et son README répertorie les vérifications qui les protègent.

La mise en place est commune. Le contrat (`VIEWER_CONTRACT`, les clés de propriétés et d'événements, les membres du handle) se trouve dans `packages/bindings/src/contract.ts`, et la transmission des mises à jour de `mountFrameworkViewer`, qui tient compte des révisions, dans `packages/bindings/src/common.ts`. Le mécanisme générique des liaisons (le handle différé, la sélection des propriétés et les fabriques de composants React et Vue) est le kit `ooxml-ui/bindings`. `VIEWER_CONTRACT` déclare aussi l'`state` réactif (l'instantané du contrôleur et son `subscribe`) et les emplacements de cycle de vie standard (`onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onZoomChange`, `onSelectionChange`). React, Vue et Solid sont construits à partir des fabriques du kit (`createReactBinding`, `defineVueBinding`, `createSolidBinding`) ; Angular et Svelte s'appuient sur son `createBindingController`, et Angular installe ses membres de handle à partir de `VIEWER_CONTRACT`. `packages/bindings/tests/contract-parity.test.ts` vérifie chaque adaptateur par rapport au contrat : mêmes propriétés, chaque événement passé par la table de rappels et la sortie native, et chaque membre du handle.

## Contrat partagé {#shared-contract}

Tous les adaptateurs acceptent les mêmes propriétés :

- `document` : un `VisioDocument` ou `null` pour le vider
- `pageIndex` : index de page à partir de zéro
- `zoom` : échelle, où `1` correspond à 100 %
- `showToolbar` : visibilité de la barre d'outils
- `limits` : `Partial<VisioPackageLimits>` pour les dessins ouverts ensuite. Par exemple, `{ maxInputBytes: 64 * 1024 * 1024 }` fait passer la limite d'entrée compressée de 32 Mio à 64 Mio. Les champs omis conservent les valeurs par défaut de l'analyseur. L'édition et le rendu ont toujours leurs propres limites. Définissez `<visio-viewer>.limits` lorsque vous utilisez l'élément directement.
- `canEdit` : autorisation de modification. Le visualiseur complet est modifiable par défaut ; `false` le passe en lecture seule (la sélection, la recherche, le zoom et l'export continuent de fonctionner). Les blocs de construction sont en lecture seule par défaut, voir [blocs de construction](/fr/building-blocks)
- `readOnly` : une restriction propre. `true` rend le dessin en lecture seule et l'emporte sur `canEdit` ; `false` ou omis ne lève que cette restriction
- `locale` : langue de l'interface, par exemple `fr` ou `zh-CN`. Sans valeur, la visionneuse utilise la langue choisie dans Fichier > Options, puis `lang`, la langue de la page et celle du navigateur
- `ribbonAddIns` : onglets que l'hôte ajoute après Aide (voir [Onglets complémentaires du ruban](/fr/api#ribbon-add-in-tabs))
- `collaboration` : partage le dessin ouvert dans une salle tant qu'il est défini ; `null` le quitte (voir [collaboration](/fr/collaboration))
- `storage` et `customization` : enregistrement et ouverture gérés par l'hôte, et l'objet de personnalisation partagé (voir [Personnalisation](/fr/api#customization) et [Stockage géré par l'hôte](/fr/api#host-owned-storage-and-file-commands))
- `fileProviders` : emplacements cloud pour Fichier > Ouvrir, comme OneDrive (voir [OneDrive](/fr/onedrive))
- `fonts` : fichiers de polices fournis par l'hôte, dessinés, imprimés et intégrés au PDF ; un nouveau tableau des mêmes fichiers n'est pas retransmis (voir [API de la visionneuse](/fr/api#properties-and-events))
- `theme` : `'light'`, `'dark'` ou `'auto'` (par défaut). Thématise les jetons Office partagés pour ce seul visualiseur ; retirer la prop revient à `auto` (voir [thèmes](/fr/theming#the-theme-and-themecolors-properties))
- `themeColors` : surcharges de couleurs `--vv-*` sous forme d'objet (`{ accent: '#0f6cbd' }`) ; retirer la prop les supprime
- `events` : table de rappels typée utilisant des noms d'événements littéraux

La table d'événements contient actuellement `document-load`, `document-change`, `document-error`, `dirty-change`, `mode-change`, `page-change`, `zoom-change`, `shape-select`, `selection-change`, `office-ribbon-add-in`, `collaboration-change`, `live-status` et `file-command`. Elle est dérivée du contrat canonique. Tous les adaptateurs transmettent chaque événement ; aucun n'analyse de document ni ne possède un autre moteur de rendu.

Les mises à jour de propriétés sont partielles. Les instantanés natifs des frameworks sont comparés, de sorte que les rendus sans rapport ne défont pas un chargement impératif ni un cadrage modifié par l'utilisateur. Les propriétés omises ou `undefined` conservent l'état courant du visualiseur, sauf que retirer la prop `limits` dans une liaison de framework (ou la définir à `undefined` dans une mise à jour vanilla) rétablit les limites de paquet par défaut. `null` vide explicitement le document. Retirer la propriété `events` supprime les gestionnaires de la table de rappels. Fournissez un nouvel objet document pour un remplacement externe ; la mutation sur place n'est pas un mécanisme de réactivité pris en charge. Les interactions de page et de zoom peuvent modifier l'état interne du visualiseur ; les propriétés demandent des changements lorsque le framework les met à jour.

`document-change` transporte `{ document, dirty, kind }`, où `kind` vaut `edit`, `undo`, `redo`, `remote` (une modification d'un collaborateur) ou `save` (après `markClean()`). `dirty-change` (un booléen) ne se déclenche que lorsque le dessin redevient modifié ou propre (une modification après un enregistrement, `markClean()`, une annulation jusqu'au point enregistré), et non à chaque modification. `mode-change` (`'edit'` ou `'view'`) se déclenche quand le dessin devient modifiable ou en lecture seule : `canEdit`, `readOnly`, `customization.capabilities.edit`, un rôle `viewer` de collaboration, un fichier cloud en lecture seule, ou l'ouverture d'un dessin sans source modifiable (ancien `.vsd`). Le handle impératif `ViewerHandle` expose `element`, `controller`, `load(bytesOrBlob)` et `fit()`. Les méthodes d'édition comprennent `applyEdits(edits)`, `replacePlainText(pageId, shapeId, text)`, `duplicateSelection()`, `copySelection()`, `cutSelection()`, `pasteSelection()`, `undo()`, `redo()`, `cancelEdit()` et `exportVsdx()`. Une fois les octets exportés enregistrés par l'hôte, celui-ci appelle `controller.markClean()`. La collaboration se pilote par la propriété ; `element.collaborationState`, `element.reconnectCollaboration()` et `element.stopCollaboration()` sont disponibles sur l'`element` du handle. L'état du presse-papiers est accessible via `controller.state.clipboard` à travers chaque abonnement réactif natif ; les méthodes du presse-papiers exigent un geste utilisateur dans le navigateur et prennent en charge le format de forme borné du visualiseur. Elles délèguent à la même implémentation adossée à la source et isolée dans un worker. `ViewerEditState` et `VsdxExportResult` sont des types partagés exportés ; l'état est disponible via `controller.state.edit`. Angular expose la sortie native `documentChange` ; chaque adaptateur prend en charge l'événement `document-change` de la table de rappels. L'accès en lecture et les opérations via un handle de framework échouent clairement avant le montage ou après le démontage. Un contrôleur ou un élément conservé est également détruit lorsque son propriétaire est démonté. Vanilla renvoie la liaison partagée complète avec `update()` et `destroy()` idempotent.

L'éditeur lui-même se monte côté client. Des tests Node séparés vérifient que les six points d'entrée s'importent sans globales du navigateur ; React, Vue, Svelte et Solid rendent aussi des hôtes natifs vides côté serveur. React et Vue disposent de tests qui hydratent leur balisage serveur réel avant de monter l'élément partagé. Le rendu serveur d'Angular et l'hydratation de Solid et Svelte restent non vérifiés, de même que le montage inter-documents. Ces contrôles utilisent les versions installées et n'impliquent pas une couverture complète d'intégration aux frameworks à rendu serveur.

## Utilisation native {#native-usage}

React utilise une référence transmise (forwarded ref) et des propriétés ordinaires :

```tsx
const ref = useRef<ViewerHandle>(null);
<VisioViewer ref={ref} document={diagram} events={{ 'document-error': reportError }} />;
```

Vue expose le même handle sur la ref de son composant et émet aussi les événements natifs en kebab-case :

```vue
<VisioViewer ref="viewer" :document="diagram" @document-error="reportError" />
```

Angular expose des entrées et sorties natives. Ajoutez le composant autonome aux imports de l'application :

```html
<visio-viewer-host [document]="diagram" (documentError)="reportError($event)" />
```

Les sorties Angular sont `documentLoad`, `documentChange`, `documentError`, `dirtyChange`, `modeChange`, `pageChange`, `zoomChange`, `shapeSelect`, `selectionChange`, `ribbonAddIn`, `collaborationChange`, `liveStatus` et `fileCommand`. `fileCommand` se contente de signaler la commande ; pour l'annuler, un hôte Angular renvoie `false` depuis le rappel `events['file-command']`. La table de rappels `events` complète est aussi acceptée comme entrée. Vue et Angular appellent le gestionnaire de la table de rappels puis émettent leur sortie native ; utilisez l'une ou l'autre API, sauf si les deux notifications sont voulues.

Pour les grands modèles de document immuables, utilisez `shallowRef`/`markRaw` avec Vue et `$state.raw` avec Svelte, plutôt que de placer dans un proxy profond un objet d'options nouvellement construit à chaque mise à jour. Réenvelopper un document dans un nouveau proxy réactif change son identité et demande un remplacement externe. La mutation sur place n'est pas prise en charge.

Svelte utilise des props de rappel natives via `events`. Son composant exporte `load`, `fit` et `getHandle`, afin que le handle typé complet soit accessible sans exposer le DOM privé :

```svelte
<VisioViewer bind:this={viewer} document={diagram}
  events={{ 'document-error': reportError }} />
```

Solid fournit un rappel de ref qui reçoit le handle au montage et `undefined` au démontage ou au remplacement de la ref :

```tsx
<VisioViewer
	document={diagram()}
	viewerRef={setViewer}
	events={{ 'document-error': reportError }}
/>
```

Vanilla propose un objet contrôleur. `createVisioViewer` renvoie chaque membre du handle, plus `getState()`, `subscribe(listener)`, `on(event, listener)` (chacun renvoie sa fonction de désabonnement), `update(patch)`, `setTheme`, `setLocale`, `setEditable`, `setReadOnly`, `destroyed` et un `destroy()` idempotent ; il accepte à côté des propriétés les emplacements de rappel nommés `onReady`, `onLoad`, `onError`, `onDirtyChange`, `onModeChange`, `onPageChange`, `onZoomChange` et `onSelectionChange` :

```ts
const viewer = createVisioViewer(host, {
	document: diagram,
	theme: 'dark',
	onDirtyChange: (dirty) => setSaveEnabled(dirty),
	onError: reportError,
});
const off = viewer.on('page-change', (index) => console.log(index));
viewer.setReadOnly(true);
// Plus tard :
off();
viewer.destroy();
```

`mountViewer` (la liaison partagée de plus bas niveau, avec `update()` et `destroy()`) reste exporté.

## État réactif du visualiseur {#reactive-viewer-state}

Chaque liaison expose l'état du contrôleur (page, zoom, sélection, recherche, état de modification et d'annulation, `canEdit`, chargement et erreur) par sa propre réactivité, construite sur le `state` du contrat (le `subscribe` du contrôleur) à travers le magasin d'état `ooxml-ui/bindings` que porte chaque handle. Il vaut `null` avant le montage du visualiseur et après son démontage, et suit un remontage.

| Framework | Accesseur                                                                                                            |
| --------- | -------------------------------------------------------------------------------------------------------------------- |
| React     | `useVisioViewerState(ref)`, par `useSyncExternalStore`                                                               |
| Vue       | `useVisioViewerState(templateRef)`, un `shallowRef` en lecture seule                                                 |
| Angular   | `viewer.state`, un signal en lecture seule sur le composant (`viewer.state()?.zoom`)                                 |
| Svelte    | `useVisioViewerState(() => viewer)` depuis `/runes` (runes, `.current`), ou `viewer.getState()`, un store lisible    |
| Solid     | `createVisioViewerState(handle)`, un accesseur d'un accesseur de handle (par exemple un signal posé par `viewerRef`) |
| Vanilla   | `viewer.getState()` et `viewer.subscribe(listener)`                                                                  |

## Rappels de cycle de vie {#lifecycle-callbacks}

Chaque liaison propose les rappels de cycle de vie standard sous les noms qu'utilisent les liaisons Word, Excel et PowerPoint. Chacun est appelé une fois par événement, après le rappel `events` correspondant, et n'est jamais transmis à l'élément.

| Emplacement         | Événement          | React, Svelte, Solid, vanilla | Vue                 | Angular             |
| ------------------- | ------------------ | ----------------------------- | ------------------- | ------------------- |
| `onReady`           | monté (handle)     | prop `onReady`                | `@ready`            | `(ready)`           |
| `onLoad`            | `document-load`    | prop `onLoad`                 | `@document-load`    | `(documentLoad)`    |
| `onError`           | `document-error`   | prop `onError`                | `@document-error`   | `(documentError)`   |
| `onDirtyChange`     | `dirty-change`     | prop `onDirtyChange`          | `@dirty-change`     | `(dirtyChange)`     |
| `onModeChange`      | `mode-change`      | prop `onModeChange`           | `@mode-change`      | `(modeChange)`      |
| `onZoomChange`      | `zoom-change`      | prop `onZoomChange`           | `@zoom-change`      | `(zoomChange)`      |
| `onSelectionChange` | `selection-change` | prop `onSelectionChange`      | `@selection-change` | `(selectionChange)` |

Vue associe déjà `onDirtyChange` à `@dirty-change` et les sorties d'Angular sont les événements eux-mêmes ; ces deux liaisons n'ajoutent donc que `ready`. Angular livre deux composants à l'API de modèle identique : `VisioViewerComponent` garde les champs `@Input()`, les sorties `EventEmitter` et `ngOnChanges`, et `VisioViewerSignalsComponent` utilise les `input()` et `output()` basés sur les signaux.

Ici, `onReady` reçoit le handle de la liaison, une fois par montage, comme dans Word. L'argument n'est pas le même dans chaque produit : le `onReady` d'Excel transmet l'élément de l'éditeur, et celui de Teams transmet le détail `teams-ready`, `{ user }`. Le code partagé entre plusieurs produits ne doit pas supposer une seule forme.

Les points d'accroche de style sont natifs à chaque framework : `className`/`style` pour React, attributs hérités pour Vue, attributs de l'hôte pour Angular, `class`/`style` pour Svelte, et `class`/`style` pour Solid. L'application doit donner à l'hôte une hauteur utilisable. Le style partagé du visualiseur et l'accessibilité sont portés par l'élément personnalisé.

## Collaboration, défauts et assistant

Chaque paquet de framework exporte les mêmes fonctions à côté de son visualiseur. Les noms diffèrent selon le framework. Le guide complet se trouve dans [collaboration, défauts et assistant](/fr/host-features).

| Framework | Collaboration                                   | Assistant                                            | Valeurs par défaut                                                   |
| --------- | ----------------------------------------------- | ---------------------------------------------------- | -------------------------------------------------------------------- |
| React     | `useVisioCollaboration(ref)`                    | `useVisioAssistant(ref, options)`                    | `OfficeDefaultsProvider`, `useOfficeDefaults()`                      |
| Vue       | `useVisioCollaboration(viewer)`                 | `useVisioAssistant(viewer, options)`                 | `OfficeDefaultsProvider`, `provideOfficeDefaults()`                  |
| Solid     | `createVisioCollaboration(handle)`              | `createVisioAssistant(handle, options)`              | `OfficeDefaultsProvider`, `useOfficeDefaults()`                      |
| Angular   | `injectVisioCollaboration(viewer)`              | `injectVisioAssistant(viewer, options)`              | `provideOfficeDefaults(source)`, `injectOfficeDefaults()`            |
| Svelte    | `useVisioCollaboration(viewer)` depuis `/runes` | `useVisioAssistant(viewer, options)` depuis `/runes` | `setOfficeDefaults(source)`, `getOfficeDefaults()`                   |
| Vanilla   | `createVisioCollaboration()`                    | `createVisioAssistant(options)`                      | aucun : définissez les options du visualiseur sur chaque visualiseur |

Chaque paquet exporte aussi `createAssistantBridge(options?)`, qui partage un même assistant entre plusieurs éditeurs, ainsi que les types `EditorCollaborationState`, `CollaborationOwner`, `EditorAssistantOptions`, `AssistantState`, `PendingEdit`, `AssistantBridge` et `OfficeDefaults`.
