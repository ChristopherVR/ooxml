# Composant web

`<teams-app>` est un élément personnalisé standard : une page sans framework (ou avec un framework pour
lequel ce projet n’a pas de liaison) peut donc l’utiliser directement. Il est fourni par
`openteams-vanilla-viewer` (et par `ooxml-ui/teams`) ; chaque liaison de framework enveloppe ce même élément.

```bash
npm install openteams-vanilla-viewer
```

## Balisage

```html
<script type="module">
	import { defineTeamsApp } from 'openteams-vanilla-viewer';
	defineTeamsApp();
</script>

<teams-app
	workspace-id="acme"
	user-name="Ada"
	server-config='{"mode":"local","iceServers":[]}'
	style="display: block; height: 100vh"
></teams-app>
```

Attributs : `workspace-id`, `user-name`, `user-id`, `locale` et `server-config` (JSON).
Propriétés : `config` (un objet, à préférer à l’attribut), `uploadFile`, `openers`, `embeds`.
Si vous omettez les paramètres du serveur, l’élément propose sa boîte de dialogue de paramètres, ou
s’exécute en mode local.

## Événements

```ts
const app = document.querySelector('teams-app')!;
app.addEventListener('teams-ready', (e) => console.log('ready as', e.detail.user.name));
app.addEventListener('teams-status-change', (e) => console.log(e.detail.status));
app.addEventListener('teams-error', (e) => console.warn(e.detail.kind, e.detail.error));
app.addEventListener('teams-open-file', (e) => {
	e.preventDefault(); // l’ouvrir vous-même
	window.open(e.detail.url);
});
```

Tous les événements remontent et sont composés : `teams-ready`, `teams-open-file` (annulable),
`teams-config-change`, `teams-client-change`, `teams-status-change`, `teams-error`,
`teams-signed-in`, `teams-signed-out` et `teams-session-ended`. Les détails se trouvent dans
[Comment fonctionnent les liaisons](/fr/bindings#events).

## Méthodes et état

```ts
app.client; // le client du cœur en cours, ou null
app.getState(); // l’état affiché, ou null
const stop = app.subscribeState(() => render(app.getState())); // suit les redémarrages du client
app.openChannel(channelId);
app.startCall();
app.disconnect(); // hors ligne jusqu’à app.connect()
app.focusWorkspace();
app.previewContent({ attachment: { name: 'Site', kind: 'other', mime: 'text/html' }, url });
```

## Cycle de vie

La connexion de l’élément démarre un client une fois qu’il connaît l’utilisateur (un `user-name`, une
identité mémorisée, ou une connexion sur les serveurs qui exigent des comptes). Modifier l’espace de
travail, l’utilisateur ou le serveur remplace le client. Retirer l’élément de la page détruit son client,
ferme les connexions de synchronisation et de signalisation, et quitte tout appel.

## Collaboration

Toutes les personnes qui ouvrent le même espace de travail sur le même serveur partagent un seul espace de
travail Yjs, avec la présence et des appels de pair à pair ; le mode local le partage entre les onglets
d’un même navigateur. Voir [Collaboration](/fr/collaboration) et [Apportez votre propre serveur](/fr/server).
Il n’y a pas de chiffrement de bout en bout.

Pour une fonction de montage avec comparaison des propriétés, utilisez [`mountTeams`](/fr/frameworks/vanilla) ;
pour les blocs de construction, voir [Blocs de construction](/fr/building-blocks).

## Thème

`<teams-app>` a une méthode, `setHostTheme(theme)`, que les liaisons utilisent pour leur propriété
`theme`. Elle accepte `'light'`, `'dark'`, `'auto'` (suivre la page) ou `undefined`. Une valeur que
vous définissez l’emporte sur le thème enregistré par la personne, et `undefined` rend le thème
enregistré. La méthode se trouve dans le même paquet que `defineTeamsApp`, `openteams-vanilla-viewer` :

```js
import { defineTeamsApp } from 'openteams-vanilla-viewer';

defineTeamsApp();
const el = document.querySelector('teams-app');
el.setHostTheme('dark'); // l’emporte sur le thème enregistré
el.setHostTheme(undefined); // le thème enregistré s’applique de nouveau
```

L’élément n’a ni présence ni assistant propres. Utilisez `createTeamsCollaboration` et
`createTeamsAssistant` du même paquet avec l’élément. Voir
[Collaboration, valeurs par défaut et assistant](/fr/host-features).
