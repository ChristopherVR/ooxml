# Web-Komponente

`<teams-app>` ist ein standardmäßiges Custom Element, daher kann eine Seite ohne jedes Framework (oder mit einem, für
das dieses Projekt kein Binding hat) es direkt verwenden. Es wird in `openteams-vanilla-viewer` (und in
`ooxml-ui/teams`) ausgeliefert; jedes Framework-Binding umhüllt dasselbe Element.

```bash
npm install openteams-vanilla-viewer
```

## Markup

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

Attribute: `workspace-id`, `user-name`, `user-id`, `locale` und `server-config` (JSON).
Eigenschaften: `config` (ein Objekt, dem Attribut vorzuziehen), `uploadFile`, `openers`, `embeds`.
Lassen Sie die Servereinstellungen weg, dann bietet das Element seinen Einstellungsdialog an oder läuft im lokalen Modus.

## Ereignisse

```ts
const app = document.querySelector('teams-app')!;
app.addEventListener('teams-ready', (e) => console.log('ready as', e.detail.user.name));
app.addEventListener('teams-status-change', (e) => console.log(e.detail.status));
app.addEventListener('teams-error', (e) => console.warn(e.detail.kind, e.detail.error));
app.addEventListener('teams-open-file', (e) => {
	e.preventDefault(); // selbst öffnen
	window.open(e.detail.url);
});
```

Alle Ereignisse steigen auf und sind zusammengesetzt: `teams-ready`, `teams-open-file` (abbrechbar),
`teams-config-change`, `teams-client-change`, `teams-status-change`, `teams-error`,
`teams-signed-in`, `teams-signed-out` und `teams-session-ended`. Die Details stehen unter
[So funktionieren die Bindings](/de/bindings#ereignisse).

## Methoden und Zustand

```ts
app.client; // der laufende Core-Client oder null
app.getState(); // der Zustand auf dem Bildschirm oder null
const stop = app.subscribeState(() => render(app.getState())); // folgt Neustarts des Clients
app.openChannel(channelId);
app.startCall();
app.disconnect(); // offline bis app.connect()
app.focusWorkspace();
app.previewContent({ attachment: { name: 'Site', kind: 'other', mime: 'text/html' }, url });
```

## Lebenszyklus

Sobald das Element den Benutzer kennt, startet es einmal einen Client (über ein `user-name`, eine gespeicherte
Identität oder eine Anmeldung auf Servern, die Konten verlangen). Eine Änderung des Arbeitsbereichs, des Benutzers
oder des Servers ersetzt den Client. Entfernen Sie das Element aus der Seite, zerstört es seinen Client, schließt die
Sync- und Signalisierungsverbindungen und verlässt jeden Anruf.

## Zusammenarbeit

Alle, die über denselben Server denselben Arbeitsbereich öffnen, teilen einen Yjs-Arbeitsbereich, mit Präsenz und
Peer-to-Peer-Anrufen; der lokale Modus teilt ihn zwischen Tabs eines Browsers. Siehe
[Zusammenarbeit](/de/collaboration) und [Eigenen Server mitbringen](/de/server). Es gibt keine Ende-zu-Ende-
Verschlüsselung.

Für eine Mount-Funktion mit Prop-Abgleich verwenden Sie [`mountTeams`](/de/frameworks/vanilla); für Bausteine
siehe [Bausteine](/de/building-blocks).

## Farbschema

`<teams-app>` hat eine Methode, `setHostTheme(theme)`, die die Framework-Bindings für ihre Prop `theme` verwenden. Sie
nimmt `'light'`, `'dark'`, `'auto'` (der Seite folgen) oder `undefined` entgegen. Ein Wert, den Sie setzen, hat Vorrang
vor dem Farbschema, das die Person gespeichert hat, und `undefined` gibt das gespeicherte Farbschema zurück. Die Methode
steht im selben Paket wie `defineTeamsApp`, `openteams-vanilla-viewer`:

```js
import { defineTeamsApp } from 'openteams-vanilla-viewer';

defineTeamsApp();
const el = document.querySelector('teams-app');
el.setHostTheme('dark'); // hat Vorrang vor dem gespeicherten Farbschema
el.setHostTheme(undefined); // das gespeicherte Farbschema gilt wieder
```

Das Element hat keine eigene Präsenz und keinen eigenen Assistenten. Verwenden Sie `createTeamsCollaboration` und
`createTeamsAssistant` aus demselben Paket mit dem Element. Siehe
[Zusammenarbeit, Voreinstellungen und Assistent](/de/host-features).
