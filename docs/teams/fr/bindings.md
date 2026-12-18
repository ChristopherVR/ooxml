# Comment fonctionnent les liaisons

Chaque liaison OpenTeams (React, Vue, Angular, Svelte, Solid et JavaScript natif) est un adaptateur
de cycle de vie léger au-dessus d’un seul élément personnalisé, `<teams-app>`. Toutes implémentent le
même contrat, `TEAMS_CONTRACT` (dans `ooxml-ui/teams`) : les propriétés, les événements et le handle
impératif ci-dessous sont donc identiques dans chaque framework ; seule l’écriture suit l’idiome de
chaque framework. Une correction de comportement se fait une seule fois, dans l’élément, et atteint
toutes les liaisons.

```text
votre composant --propriétés--> liaison --propriétés modifiées--> <teams-app> --> TeamsClient du cœur
votre composant <--rappels, émissions, sorties-- liaison <--événements-- <teams-app>
votre composant <--handle (ref, ref de template, composant, bind:handle)-- liaison
```

## Propriétés {#props}

| Propriété     | Type                                                  | Remarques                                                                                                                                   |
| ------------- | ----------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | La salle partagée : 1 à 128 lettres, chiffres, `-` ou `_`. Par défaut `demo`.                                                               |
| `userName`    | `string`                                              | Nom affiché.                                                                                                                                |
| `userId`      | `string`                                              | Identifiant stable pour la signature des messages ; par défaut, un identifiant mémorisé dans ce navigateur.                                 |
| `locale`      | `string`                                              | Étiquette BCP 47 comme `de` ou `zh-CN` ; vide ou inconnue, c’est l’anglais.                                                                 |
| `config`      | `TeamsServerConfig \| null`                           | Paramètres du serveur. `null` les efface ; omettre la propriété conserve le choix de la boîte de dialogue des paramètres, ou le mode local. |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | Destination des pièces jointes ; par défaut, le point d’accès `/files` du serveur.                                                          |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Une fonction par type de fichier, appelée avec le détail de l’ouverture au lieu de l’aperçu intégré.                                        |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Une fonction par type de fichier renvoyant l’URL d’une page de visionneuse pour le volet d’aperçu.                                          |
| `className`   | `string`                                              | Classes de l’élément `<teams-app>` (voir [l’élément hôte](#the-host-element)). Vue, Svelte et Solid acceptent aussi `class`.                |

Seules les valeurs modifiées depuis le dernier rendu atteignent l’élément ; un framework peut donc
passer les propriétés à chaque rendu. Modifier `workspaceId`, `userName`, `userId` ou `config` démarre
un nouveau client.

## Événements {#events}

| Événement (élément)   | Gestionnaire     | Détail                                     | Quand                                                                                                           |
| --------------------- | ---------------- | ------------------------------------------ | --------------------------------------------------------------------------------------------------------------- |
| `teams-ready`         | `onReady`        | `{ user: { id, name } }`                   | Un client a démarré et connaît l’utilisateur (de nouveau après chaque redémarrage).                             |
| `teams-open-file`     | `onOpenFile`     | `(detail, event)`                          | Quelqu’un a ouvert une pièce jointe. Appelez `event.preventDefault()` pour l’ouvrir vous-même.                  |
| `teams-config-change` | `onConfigChange` | `{ config }`                               | La personne a enregistré de nouveaux paramètres de serveur dans l’application.                                  |
| `teams-client-change` | `onClientChange` | `{ client }`                               | Un client a démarré (espace de travail, utilisateur ou serveur modifié) ou s’est arrêté (`client` vaut `null`). |
| `teams-status-change` | `onStatusChange` | `{ status, mode }`                         | L’état de la connexion a changé : `disconnected`, `connecting`, `connected` ou `error`.                         |
| `teams-error`         | `onError`        | `{ kind: 'start' \| 'connection', error }` | Un client n’a pas pu démarrer à partir des paramètres, ou sa connexion a échoué (il réessaie).                  |
| `teams-signed-in`     | `onSignedIn`     | `{ userId, expiresAt? }`                   | Quelqu’un s’est connecté sur un serveur qui exige des comptes.                                                  |
| `teams-signed-out`    | `onSignedOut`    | `{ userId }`                               | La personne s’est déconnectée.                                                                                  |
| `teams-session-ended` | `onSessionEnded` | `{ userId }`                               | Le serveur a mis fin à la session (expirée ou révoquée) ; l’écran de connexion revient.                         |

Les gestionnaires sont lus au moment où l’événement se produit : le plus récent s’exécute donc toujours,
sans nouvelle liaison. `onReady` et `onError` sont aussi les rappels de cycle de vie standard du contrat
(les mêmes noms que dans toutes les liaisons OOXML) ; chacun est délivré une fois par événement.

L’argument de `onReady` diffère selon les produits. Ici, c’est le détail de `teams-ready`,
`{ user: { id, name } }`, qui revient après chaque redémarrage du client. Word et Visio transmettent le
handle de la liaison une fois par montage, et Excel transmet l’élément de l’éditeur. Pour atteindre le
handle de Teams, utilisez la `ref` (ou le composant Angular lui-même) plutôt que l’argument de `onReady`.

## Le handle {#the-handle}

Chaque liaison expose le même handle impératif, `TeamsHandle`. Il lit l’élément monté au moment de
l’appel ; un seul handle sert donc toute la vie du composant.

| Membre                              | Avant le montage                    | Rôle                                                                                                               |
| ----------------------------------- | ----------------------------------- | ------------------------------------------------------------------------------------------------------------------ |
| `element`                           | lève une erreur (Vue : `undefined`) | L’élément `<teams-app>`.                                                                                           |
| `client`                            | `null`                              | Le client du cœur en cours ; `null` lorsqu’on est déconnecté ou hors connexion.                                    |
| `getState()`                        | `undefined`                         | L’état affiché, ou `null` tant qu’aucun client ne fonctionne.                                                      |
| `subscribe(listener)`               | lève une erreur                     | Appelle `listener` après chaque changement et à chaque redémarrage du client ; renvoie la désinscription.          |
| `connect()`                         | lève une erreur                     | Relance le client (après `disconnect()`, ou pour se reconnecter immédiatement).                                    |
| `disconnect()`                      | ne fait rien                        | Arrête le client jusqu’à `connect()` ; l’espace de travail reste affiché.                                          |
| `selectChannel(id)`                 | lève une erreur                     | Ouvre un canal ou une discussion comme s’il avait été cliqué ; `false` lorsqu’un aperçu non enregistré l’a retenu. |
| `send({ text, files?, mentions? })` | rejette la promesse                 | Publie dans le canal ou la discussion sélectionné ; le brouillon de la zone de saisie n’est pas modifié.           |
| `startCall(channelId?)`             | lève une erreur                     | Ouvre l’appel d’un canal ou d’une discussion (par défaut celui sélectionné) sur son écran de pré-connexion.        |
| `leaveCall()`                       | ne fait rien                        | Quitte l’appel.                                                                                                    |
| `previewContent(detail)`            | lève une erreur                     | Affiche un site web ou un fichier dans le volet d’aperçu sans le publier.                                          |
| `focus()`                           | ne fait rien                        | Place le clavier dans la zone de message, ou dans la barre d’application s’il n’y en a pas.                        |

L’erreur levée avant le montage est `Teams is not mounted`. Comment obtenir le handle :

| Framework | Handle                                                                                           |
| --------- | ------------------------------------------------------------------------------------------------ |
| React     | `ref` sur `<Teams>` (`useRef<TeamsHandle>(null)`)                                                |
| Vue       | la ref de template de `<Teams>`                                                                  |
| Angular   | le composant lui-même (`viewChild(TeamsWorkspaceComponent)`), ou sa propriété `handle`           |
| Svelte    | `bind:handle`, ou `bind:this` et ses fonctions exportées (`getClient()`, `getStateStore()`, ...) |
| Solid     | la prop de rappel `ref` : `<Teams ref={setTeams} />`                                             |
| JS natif  | ce que renvoie `mountTeams` (plus `state`, `update` et `destroy`)                                |

## État : client, handle ou élément

Le contrat déclare l’état de l’élément (`TEAMS_STATE`) : l’instantané que `<teams-app>` affiche, qui
suit chaque client démarré par l’élément. Chaque liaison construit à partir de là un **magasin d’état**
partagé (`subscribe(listener)` et `getSnapshot()`, issus de la boîte à outils `ooxml-ui/bindings`) et
le place sur son handle, de sorte qu’un hook d’état qui ne reçoit qu’une ref ou un handle le trouve.
L’instantané vaut `null` avant le montage, tant qu’aucun client ne fonctionne et après le démontage ; il
continue de fonctionner lorsque l’utilisateur change de serveur ou se reconnecte.

Une **source d’état** est tout objet doté de `getState()` et de `subscribe(listener)`. Trois choses en sont :

- le handle d’une liaison montée (lu par son magasin partagé) ;
- un `TeamsClient` du cœur créé par `createTeams` (les hooks bruts le créent ; vous en êtes responsable, il n’y a pas d’interface fournie) ;
- l’élément `<teams-app>` lui-même, par `teamsStateSource(element)`.

`teamsStateStore(source)` (dans `ooxml-ui/teams`) renvoie le magasin partagé d’un handle, ou enveloppe un
client ou une autre source dans la même forme de magasin. Le hook d’état de chaque liaison le lit :

| Framework | État de l’espace de travail affiché                                                                          |
| --------- | ------------------------------------------------------------------------------------------------------------ |
| React     | `useTeamsState(ref)` (`useSyncExternalStore`)                                                                |
| Vue       | `useTeamsState(templateRef)` (une ref superficielle)                                                         |
| Solid     | `createTeamsState(handle)` (un signal)                                                                       |
| Svelte    | `<Teams bind:state />` (un instantané compatible avec les runes), ou `fromStore(teamsState(handle)).current` |
| Angular   | le signal `state` du composant, ou `TeamsService.follow(component)`                                          |
| JS natif  | `mountTeams(...).state` (`subscribe`, `getSnapshot`)                                                         |

Chaque hook accepte aussi un client brut. Utilisez le handle lorsque vous voulez lire l’espace de
travail affiché ; utilisez le client brut seulement pour une interface qui vous appartient.

## L’élément hôte {#the-host-element}

La classe de l’hôte se place toujours sur `<teams-app>` lui-même, dans chaque liaison : `className` pour
React, `class` transmis implicitement par Vue (recopié sur l’élément), `class` ou `className` pour Svelte
et Solid, `className` pour Angular et `mountTeams({ className })` pour le JS natif. React, Vue, Svelte,
Solid et Angular montent l’élément dans une `<div style="display: contents">` hôte, qui ne génère aucune
boîte : l’élément se met en page exactement comme s’il était placé directement. Dans Angular, un attribut
`class` ordinaire stylise l’hôte `<teams-workspace>`. `<teams-app>` est `display: block; height: 100%`,
donc donnez une hauteur à son conteneur.

## Noms des gestionnaires par framework {#handler-names-per-framework}

| Gestionnaire du contrat | React, Solid, JS natif | Émission Vue     | Svelte                               | Sortie Angular                     |
| ----------------------- | ---------------------- | ---------------- | ------------------------------------ | ---------------------------------- |
| `onReady`               | `onReady`              | `@ready`         | `onready` ou `onReady`               | `(ready)`                          |
| `onOpenFile`            | `onOpenFile`           | `@open-file`     | `onopenfile` ou `onOpenFile`         | `(openFile)` : `{ detail, event }` |
| `onConfigChange`        | `onConfigChange`       | `@config-change` | `onconfigchange` ou `onConfigChange` | `(configChange)`                   |
| `onClientChange`        | `onClientChange`       | `@client-change` | `onclientchange` ou `onClientChange` | `(clientChange)`                   |
| `onStatusChange`        | `onStatusChange`       | `@status-change` | `onstatuschange` ou `onStatusChange` | `(statusChange)`                   |
| `onError`               | `onError`              | `@error`         | `onerror` ou `onError`               | `(error)`                          |
| `onSignedIn`            | `onSignedIn`           | `@signed-in`     | `onsignedin` ou `onSignedIn`         | `(signedIn)`                       |
| `onSignedOut`           | `onSignedOut`          | `@signed-out`    | `onsignedout` ou `onSignedOut`       | `(signedOut)`                      |
| `onSessionEnded`        | `onSessionEnded`       | `@session-ended` | `onsessionended` ou `onSessionEnded` | `(sessionEnded)`                   |

L’événement `@open-file` de Vue reçoit `(detail, event)`. Angular utilise des entrées et sorties à
base de signaux (`input()`, `output()`) ; une sortie porte une seule valeur, donc `(openFile)` émet
`{ detail, event }`.

## Cycle de vie et nettoyage

- **Montage :** la liaison crée `<teams-app>`, applique les propriétés, puis l’élément démarre un client
  et émet `teams-client-change`, `teams-ready` et `teams-status-change`.
- **Mises à jour :** les propriétés modifiées sont écrites sur l’élément ; un nouvel espace de travail,
  un nouvel utilisateur ou un nouveau serveur remplace le client (l’ancien est détruit, son instantané
  hors ligne reste dans le localStorage).
- **Démontage :** la liaison cesse d’écouter et retire l’élément, qui détruit son client, ferme les
  connexions de synchronisation et de signalisation, et quitte tout appel. Le magasin d’état partagé
  renvoie `null` à partir de là ; les hooks d’état qui suivent le handle s’arrêtent avec le composant, et
  un client créé par un hook brut est détruit avec sa portée (effet React, portée Vue, propriétaire Solid,
  dernier abonné du magasin Svelte, `ngOnDestroy` pour Angular).
- Appelez `disconnect()` pour passer hors ligne sans démonter, et `connect()` pour revenir.

## Collaboration

Chaque client d’un même `workspaceId` sur un même serveur partage un seul document Yjs : canaux,
messages, réactions, épingles, onglets et fichiers se synchronisent en direct, la présence indique qui
est en ligne, et les appels sont des WebRTC de pair à pair dont la signalisation passe par votre serveur.
Sans serveur, le mode local partage l’espace de travail entre les onglets d’un même navigateur. Voir
[Collaboration](/fr/collaboration) et [Apportez votre propre serveur](/fr/server). Il n’y a pas de
chiffrement de bout en bout : votre serveur peut lire les discussions et les fichiers.

## Blocs de construction

Les éléments autonomes de l’application (liste des canaux, messages, zone de saisie, pré-connexion,
commandes d’appel et scène d’appel) peuvent être placés seuls au-dessus d’un client ou d’un handle monté :
voir [Blocs de construction](/fr/building-blocks).

## Présence, valeurs par défaut et assistant

Trois fonctionnalités se placent à côté du composant et lisent le même handle ou le même client dans
chaque framework : la présence (`useTeamsCollaboration` et ses équivalents), le fournisseur de thème
et de langue, et le pont de l’assistant (`useTeamsAssistant`). Elles sont exportées par chaque paquet
de framework sous leurs propres noms, avec `createAssistantBridge` partagé par toutes. Teams n’a ni
commande pour rejoindre un espace de travail ni commande pour le quitter. La propriété `theme` est
appliquée à l’élément avec `setHostTheme`. Voir
[Collaboration, valeurs par défaut et assistant](/fr/host-features).
