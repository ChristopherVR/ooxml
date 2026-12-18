# Vue 3

`openteams-vue-viewer` (Peer: `vue` ab Version 3.4) stellt Ihnen die vollständige Oberfläche als `<Teams>` bereit,
ihr imperatives Handle über die Template-Ref, ein State-Composable, das dem eingebundenen Arbeitsbereich folgt, den
rohen Client als Composable sowie die [Bausteine](/de/building-blocks).

```bash
npm install openteams-vue-viewer vue
```

## Die Komponente {#the-component}

```vue
<script setup lang="ts">
import { Teams } from 'openteams-vue-viewer';

const config = {
	mode: 'server' as const,
	syncUrl: 'wss://teams.example.com/sync',
	signalingUrl: 'wss://teams.example.com/signal',
	iceServers: [{ urls: 'stun:stun.example.com:3478' }],
};
</script>

<template>
	<div style="height: 100vh">
		<Teams
			workspace-id="acme"
			user-name="Ada"
			:config="config"
			@error="({ kind, error }) => console.warn(kind, error.message)"
			@open-file="(detail, event) => console.log(detail.url)"
		/>
	</div>
</template>
```

### Props

`workspaceId`, `userName`, `userId`, `locale`, `config` (`null` löscht die Servereinstellungen; lassen Sie die Prop
weg, bleibt die Wahl der App), `uploadFile`, `openers` und `embeds`; siehe
[die Prop-Tabelle](/de/bindings#props). Ein `class` wird durchgereicht und auf das Element `<teams-app>` gespiegelt
(sein Host-`<div>` ist `display: contents`).

### Ereignisse

| Emit            | Argumente               | Wann                                                                                               |
| --------------- | ----------------------- | -------------------------------------------------------------------------------------------------- |
| `ready`         | `{ user }`              | Ein Client wurde gestartet und kennt den Benutzer.                                                 |
| `open-file`     | `(detail, event)`       | Ein Anhang wurde geöffnet; `event.preventDefault()` übernimmt die Kontrolle.                       |
| `config-change` | `{ config }`            | Neue Servereinstellungen wurden in der App gespeichert.                                            |
| `client-change` | `{ client }`            | Ein Client wurde gestartet oder beendet (`null`).                                                  |
| `status-change` | `{ status, mode }`      | Der Verbindungsstatus hat sich geändert.                                                           |
| `error`         | `{ kind, error }`       | Ein Client konnte nicht starten (`start`) oder seine Verbindung ist fehlgeschlagen (`connection`). |
| `signed-in`     | `{ userId, expiresAt }` | Jemand hat sich angemeldet (Server mit Konten).                                                    |
| `signed-out`    | `{ userId }`            | Die Person hat sich abgemeldet.                                                                    |
| `session-ended` | `{ userId }`            | Der Server hat die Sitzung beendet.                                                                |

## Das Handle {#the-handle}

Die Template-Ref ist ein `TeamsHandle`:

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { Teams, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
</script>

<template>
	<button @click="teams?.startCall()">Call</button>
	<button @click="teams?.send({ text: 'On my way' })">Post</button>
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

Die Member sind: `element`, `client`, `getState()`, `subscribe(listener)`, `connect()`, `disconnect()`,
`selectChannel(id)`, `send(input)`, `startCall(channelId?)`, `leaveCall()`,
`previewContent(detail)` und `focus()`. Vor dem Einbinden liefert `element` `undefined` (Templates lesen Refs früh),
`client` ist `null`, `send` lehnt ab, und die Aufrufe, die das Element brauchen, werfen `Teams is not mounted`.
`element` war bisher das einzige Member; es funktioniert weiterhin.

## Zustand, der der Oberfläche folgt {#state-that-follows-the-ui}

```ts
import { computed, ref } from 'vue';
import { useTeamsState, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
const state = useTeamsState(teams); // ShallowRef<TeamsState | null>
const unread = computed(() => state.value?.channels.reduce((n, c) => n + c.unread, 0) ?? 0);
```

`useTeamsState` nimmt die Template-Ref, einen Client oder eine beliebige Zustandsquelle entgegen (einen Wert, eine Ref
oder einen Getter). Mit der Template-Ref liest er den gemeinsamen State-Store, den das Handle mitführt: Er folgt jedem
Client, den das Element startet, ist vor dem Einbinden und nach dem Ausbinden `null` und endet mit dem Scope.

## Eigene Oberfläche: das rohe Composable {#your-own-ui-the-raw-composable}

```ts
import { useTeams } from 'openteams-vue-viewer';

const { client, state } = useTeams(() => ({ workspaceId: 'acme', user, config }));
// state.value?.channels, client.value?.send({ text: 'hi' })
```

`options` kann ein Wert, eine Ref oder ein Getter sein; der Client wird neu erzeugt, wenn sich dieser ändert, und mit
dem Scope zerstört. `client` und `state` sind Shallow Refs.

## Bausteine

```vue
<script setup lang="ts">
const teams = ref<TeamsHandle>();
const blocks = useTeamsBuildingBlocks(teams);
</script>

<template>
	<TeamsBlock :blocks="blocks" kind="channels" />
	<div :ref="blocks.ref('composer')" />
	<Teams ref="teams" workspace-id="acme" user-name="Ada" />
</template>
```

Siehe [Bausteine](/de/building-blocks).

## Aufräumen

Das Aushängen von `<Teams>` entfernt das Element, das seinen Client zerstört, die Verbindungen schließt und jeden
Anruf verlässt. `useTeams`, `useTeamsState` und `useTeamsBuildingBlocks` räumen mit ihrem Effect-Scope auf.
Rufen Sie `disconnect()` auf, um offline zu gehen, ohne auszuhängen.

## Zusammenarbeit

Alle, die über denselben Server dieselbe `workspaceId` öffnen, teilen einen Yjs-Arbeitsbereich: Kanäle,
Nachrichten, Reaktionen, Anheftungen und Dateien synchronisieren sich live, die Präsenz zeigt, wer online ist und
tippt, und Anrufe laufen Peer-to-Peer über WebRTC, mit Signalisierung über Ihren Server. Ohne `config` teilt der
lokale Modus den Arbeitsbereich zwischen Tabs eines Browsers. Siehe [Zusammenarbeit](/de/collaboration) und
[Eigenen Server mitbringen](/de/server). Es gibt keine Ende-zu-Ende-Verschlüsselung: Ihr Server kann Chats
und Dateien lesen.

Die [Vue-Demo](/demo-vue/){target="_self"} ist `demos/teams/vue`.

## Präsenz, Voreinstellungen und Assistent

`openteams-vue-viewer` exportiert `useTeamsCollaboration` (ein `ComputedRef`), `useTeamsAssistant`,
`OfficeDefaultsProvider`, `provideOfficeDefaults`, `useOfficeDefaults`, `createAssistantBridge` und
`useAssistantBridge`. Ein Provider gibt `theme` und `locale` an jedes `<Teams>` darunter weiter, und eine Prop
an `<Teams>` gewinnt:

```ts
import { ref } from 'vue';
import {
	provideOfficeDefaults,
	useTeamsCollaboration,
	type TeamsHandle,
} from 'openteams-vue-viewer';

const theme = ref<'light' | 'dark' | 'auto'>('dark');
provideOfficeDefaults(() => ({ theme: theme.value, locale: 'de' })); // im setup des Elternelements
const teams = ref<TeamsHandle | null>(null); // <Teams ref="teams" ... />
const presence = useTeamsCollaboration(teams); // presence.value.status
```

Siehe [Zusammenarbeit, Voreinstellungen und Assistent](/de/host-features) für die Regeln und den Assistenten.
