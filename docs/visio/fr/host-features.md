# Collaboration, défauts et assistant

Trois fonctions se trouvent à côté du visualiseur dans chaque liaison : des hooks pour partager un dessin dans une salle, un fournisseur pour le thème, les couleurs et la langue de la page, et un pont pour votre propre assistant. Chacune est facultative. Le visualiseur fonctionne de la même façon sans elles.

Les paquets n'incluent ni panneau de discussion ni fournisseur de modèle. L'assistant ne fait aucune requête réseau de son propre chef : votre code envoie ses outils à votre modèle et décide quoi faire de chaque résultat. Le partage ne se connecte que lorsque vous appelez `join` ou définissez l'option `collaboration`.

Les exemples utilisent les paquets React, Vue, Solid, Angular, Svelte et JavaScript vanilla. Chaque page de framework montre les mêmes appels dans son propre style : [React](/fr/frameworks/react), [Vue](/fr/frameworks/vue), [Solid](/fr/frameworks/solid), [Angular](/fr/frameworks/angular), [Svelte](/fr/frameworks/svelte) et [JavaScript vanilla](/fr/frameworks/vanilla).

## Hooks de collaboration

Le hook de collaboration suit un visualiseur et renvoie son état de partage avec trois commandes :

- `join(options)` partage le dessin ouvert dans une salle. Les options sont les options de collaboration du visualiseur (`roomId`, `serverUrl`, `authToken`, `provider`, `webrtc`, `session`, `user`). La promesse se résout lorsque la salle s'ouvre. Elle est rejetée lorsque la prop `collaboration` contient déjà une salle, ou lorsque la salle ne peut pas être ouverte. L'échec figure aussi dans `error`, de sorte que vous pouvez ignorer la promesse.
- `leave()` termine la salle que `join` a ouverte, ou une salle que la personne a lancée dans la boîte de dialogue Partager (propriétaire `editor`), et l'oublie. Il renvoie `false` sans rien modifier lorsqu'il n'existe aucune telle salle, ou lorsque la prop `collaboration` la contient. Effacez la prop pour quitter dans ce cas.
- `reconnect()` relance la connexion et conserve le document ainsi que les modifications non encore envoyées. Il renvoie `false` lorsque le dessin n'est pas partagé.

L'état contient ces champs : `status` (`off` lorsque le partage est inactif, sinon l'état de la connexion), `owner` (`none`, `prop`, `join` ou `editor`), `peers` (tout le monde sauf cette fenêtre), `people` (cette fenêtre en premier), `role` (`owner`, `collaborator` ou `viewer`), `synced`, `roomId`, `active`, `error`, `mounted` et `joining`.

Règles valables pour tous les frameworks :

- La prop `collaboration` l'emporte sur `join`. Tant que la prop contient une salle, `join` est refusé et la prop reste inchangée. Une prop définie après un `join` prend le relais de la salle.
- Démonter le composant qui appelle le hook ne quitte pas la salle. Lorsque le visualiseur se monte à nouveau, le hook rejoint la même salle.
- Passez au hook la référence du visualiseur, et non sa valeur courante. En React, `ref.current` vaut `null` au premier rendu.

```tsx
// React
const ref = useRef<ViewerHandle>(null);
const sharing = useVisioCollaboration(ref);
void sharing.join({ roomId: 'plan', serverUrl: 'wss://example.com/collab' });
```

```vue
<!-- Vue -->
<script setup lang="ts">
const viewer = ref<ViewerHandle | null>(null);
const { state, join, leave, reconnect } = useVisioCollaboration(viewer);
</script>
```

```tsx
// Solid
const [handle, setHandle] = createSignal<ViewerHandle>();
const sharing = createVisioCollaboration(handle);
sharing.join({ roomId: 'plan' });
```

```ts
// Angular, dans un initialiseur de champ (un contexte d'injection)
readonly viewer = viewChild.required(VisioViewerComponent);
readonly sharing = injectVisioCollaboration(this.viewer);
// this.sharing.state().status, this.sharing.join({ roomId: 'plan' })
```

```svelte
<!-- Svelte, avec les helpers runes -->
<script lang="ts">
	import type { VisioViewer } from 'visio-svelte-viewer';
	import { useVisioCollaboration } from 'visio-svelte-viewer/runes';
	let viewer: VisioViewer | undefined = $state();
	const sharing = useVisioCollaboration(() => viewer);
</script>
```

```js
// JavaScript vanilla, ou un élément <visio-viewer>
const sharing = createVisioCollaboration();
sharing.follow(viewer); // un résultat de createVisioViewer, ou l'élément
sharing.subscribe(() => render(sharing.getSnapshot()));
sharing.join({ roomId: 'plan' });
```

## Thème et langue (fournisseur)

Un seul fournisseur définit le thème, les couleurs et la langue de chaque composant Office qui se trouve en dessous, qu'il s'agisse d'un composant Word, Excel ou Visio. Le fournisseur accepte trois valeurs :

- `theme` : `'light'`, `'dark'` ou `'auto'`, qui suit la page.
- `themeColors` : des couleurs désignées par leurs noms partagés (`background`, `card`, `primary`, `ring` et ainsi de suite). Un fournisseur imbriqué fusionne les couleurs une à une.
- `locale` : une balise BCP 47 comme `de` ou `zh-CN`.

Priorité, de la plus forte à la plus faible :

1. Une valeur définie sur le composant lui-même (une prop explicite) l'emporte toujours.
2. Le fournisseur le plus proche fournit la valeur.
3. Un fournisseur plus éloigné fournit la valeur lorsque le plus proche ne la définit pas. Un fournisseur imbriqué hérite de ce qu'il ne définit pas.
4. Sans aucune valeur, le visualiseur garde son propre défaut. Pour Visio, ce défaut est `theme` `auto`, aucune surcharge de couleur et `locale` vide. Une locale vide suit Fichier > Options, puis `lang`, la page et le navigateur. Le fournisseur ne définit pas `en` à votre place : une page en allemand garde un visualiseur en allemand lorsque le fournisseur ne donne qu'un thème.

Une modification des valeurs fournies atteint le visualiseur immédiatement. Le visualiseur conserve son élément et son dessin ouvert, il n'est donc pas monté à nouveau. Chaque framework reçoit les valeurs à sa manière : un getter, un signal ou une ref.

Les noms de couleurs partagés correspondent aux couleurs de Visio comme suit :

| Nom partagé         | Couleur Visio |
| ------------------- | ------------- |
| `background`        | `background`  |
| `card`              | `surface`     |
| `secondary`         | `secondary`   |
| `foreground`        | `ink`         |
| `mutedForeground`   | `muted`       |
| `border`            | `border`      |
| `primary`           | `accent`      |
| `primaryForeground` | `accentInk`   |
| `primaryInk`        | `accentText`  |
| `accent`            | `accentSoft`  |
| `ring`              | `focus`       |
| `destructive`       | `danger`      |

Les noms absents de ce tableau sont ignorés par Visio.

```tsx
// React et Solid : entourez la partie de la page qui a besoin des valeurs
<OfficeDefaultsProvider theme="dark" locale="de">
	<VisioViewer ref={ref} />
</OfficeDefaultsProvider>
```

```vue
<!-- Vue : le fournisseur est un composant ; provideOfficeDefaults est le composable -->
<OfficeDefaultsProvider :theme="theme" :locale="locale">
	<VisioViewer ref="viewer" />
</OfficeDefaultsProvider>
```

```ts
// Angular : dans les providers de l'application, d'une route ou d'un composant
bootstrapApplication(AppComponent, {
	providers: [provideOfficeDefaults(() => ({ theme: theme(), locale: 'de' }))],
});
```

```svelte
<!-- Svelte : dans un composant de mise en page, avec un getter pour que les changements arrivent en direct -->
<script lang="ts">
	import { setOfficeDefaults } from 'visio-svelte-viewer';
	let { theme, locale, children } = $props();
	setOfficeDefaults(() => ({ theme, locale }));
</script>

{@render children()}
```

```js
// JavaScript vanilla n'a pas d'arbre de fournisseurs : définissez theme, themeColors et locale sur chaque visualiseur
createVisioViewer(host, { theme: 'dark', locale: 'de' });
```

## Remplacement du dessin ouvert {#replacing-the-open-drawing}

`replaceContent(bytes)` sur `<visio-viewer>` place les octets que vous passez (un `Uint8Array` ou un `ArrayBuffer`) dans le dessin ouvert, comme une modification. Elle se résout une fois la modification appliquée. Elle rejette avec un `AbortError`, et laisse le dessin tel quel, lorsque la modification est refusée : le dessin est en lecture seule, modifié entre-temps ou fermé. Un dessin partagé ne refuse pas la modification ; elle est fusionnée dans la salle.

Une modification appliquée n'ouvre pas un nouveau fichier. Le nom du fichier, le stockage (y compris un fichier ouvert depuis un fournisseur cloud), l'indicateur de lecture seule et les données de récupération restent, si bien que Enregistrer écrit vers l'emplacement d'origine. Le dessin est marqué comme modifié, les événements de modification se déclenchent et aucun événement de chargement ne se déclenche. La page, le zoom et la visibilité des calques restent, et la modification forme une seule étape d'annulation, sauf dans un dessin contenant des macros, où l'historique d'annulation repart de zéro.

Le pont de l'assistant utilise cet appel pour les modifications approuvées. Un éditeur qu'un hôte enregistre sans `replaceContent` reçoit la même modification qu'un chargement de document.

## Pont vers l'assistant

Le pont de l'assistant donne à votre propre assistant les outils de document du visualiseur. Vous apportez le modèle. Le pont fait trois choses :

- `describe()` renvoie les outils sous forme de spécifications d'appel de fonction. Chacun a besoin d'une `target`. Pour un visualiseur Visio, la cible est `visio`, sauf si vous définissez un autre `id`.
- `call(name, { target, params })` exécute un appel d'outil. Une lecture renvoie son résultat immédiatement. Une modification attend dans `pending` qu'une personne décide.
- `approve(id)` applique une modification en attente, et `reject(id)` la rejette. Une modification rejetée revient avec `changed: false` et `result.discarded: true`.

Les appels pour un même visualiseur s'exécutent un à la fois. Tant qu'une modification attend une décision, l'appel suivant pour ce visualiseur attend aussi. Ne bloquez pas votre interface de discussion sur `call` : affichez la modification en attente et laissez la personne décider.

Trois modes déterminent le sort d'une modification :

- `review` (valeur par défaut) met chaque modification en `pending`.
- `auto` applique les modifications immédiatement.
- `read-only` refuse les modifications.

L'option `policy` prend une politique créée par `normalizeAiPolicy` depuis `ooxml-core/ai`. Une politique ne peut que retirer des droits. Lorsqu'elle désactive la modification ou l'assistant, le mode devient `read-only`. Sans politique, le mode que vous choisissez s'applique.

**Options.** Les options peuvent être un seul objet réactif que vous modifiez sur place (`$state` de Svelte, un store Solid, un objet `reactive` de Vue) : la modification prend effet immédiatement. En JavaScript natif, un objet modifié ne prend effet que lorsque vous le repassez à `update()` ou `configure()`.

Démonter le composant qui appelle le hook d'assistant rejette ce qui est en attente pour ce visualiseur.

Lorsqu'un seul chat doit couvrir plusieurs éditeurs, créez un pont avec `createAssistantBridge(options?)` et passez-le à chaque hook de visualiseur comme option `bridge`. Deux visualiseurs du même format sur un même pont ont besoin de valeurs `id` différentes, sans quoi le second ne peut pas s'ouvrir.

```tsx
// React
const assistant = useVisioAssistant(ref, { mode: 'review' });
const tools = await assistant.describe(); // à transmettre à votre modèle
// Pour chaque appel que fait votre modèle, indiquez l'outil qu'il a choisi :
const result = await assistant.call(toolName, { target: 'visio', params });
// assistant.pending liste les modifications ; approve(id) en applique une, reject(id) la rejette
```

```vue
<script setup lang="ts">
const { state, describe, call, approve, reject } = useVisioAssistant(viewer, { mode: 'review' });
// state.value.pending liste les modifications qui attendent une décision
</script>
```

```tsx
// Solid
const assistant = createVisioAssistant(handle, () => ({ mode: 'review' }));
// assistant.state().pending liste les modifications ; assistant.approve(id) en applique une
```

```ts
// Angular, dans un contexte d'injection
readonly assistant = injectVisioAssistant(this.viewer, () => ({ mode: 'review' }));
// this.assistant.state().pending liste les modifications
```

```svelte
<!-- Svelte, avec les helpers runes -->
<script lang="ts">
	import { useVisioAssistant } from 'visio-svelte-viewer/runes';
	const assistant = useVisioAssistant(
		() => viewer,
		() => ({ mode: 'review' }),
	);
</script>

<!-- assistant.state.pending liste les modifications -->
```

```js
// JavaScript vanilla
const assistant = createVisioAssistant({ mode: 'review' });
assistant.follow(viewer);
const tools = await assistant.describe();
const { pending } = assistant.getSnapshot();
assistant.release(); // rejette ce qui est en attente
```

### Limites

- Les paquets n'incluent ni panneau de discussion ni fournisseur de modèle, et l'assistant ne fait aucune requête réseau. Votre code effectue chaque requête.
- Une modification approuvée change le dessin ouvert sur place (voir [remplacement du dessin ouvert](#replacing-the-open-drawing)).
- En mode `review`, une modification n'est pas appliquée tant qu'une personne ne l'a pas approuvée. En mode `auto`, elle est appliquée immédiatement.
- Les outils sont les outils de document Visio de `ooxml-core/automation`.

## Liens connexes

- [Liaisons de frameworks](/fr/bindings) : le contrat partagé et les props de chaque liaison.
- [Collaboration](/fr/collaboration) : la salle, le serveur et l'état du partage.
- [Thèmes](/fr/theming) : les jetons `--office-*` que suit le visualiseur.
