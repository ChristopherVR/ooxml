# Bausteine

Der gesamte Arbeitsbereich ist ein einziges Element, `<teams-app>`. Wenn Sie nur einen Teil davon in Ihrem eigenen
Layout möchten, platzieren Sie seine eigenständigen Teile einzeln. Jeder Baustein ist dasselbe Element `office-ui-*`,
das die App verwendet, und ist genau so mit dem Client verdrahtet wie in der App. Daher wird nichts in Ihrem Framework
neu implementiert, und Aussehen, Tastaturbedienung und Übersetzungen stimmen mit der App überein.

| Baustein        | Element                   | Zeigt                                                                             | Tut                                                                                                                                                       |
| --------------- | ------------------------- | --------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `channels`      | `office-ui-channel-list`  | Kanäle mit Zählern für Ungelesenes und den ausgewählten Kanal.                    | Einen Kanal auswählen; Neuer Kanal (fragt standardmäßig nach einem Namen und legt ihn an).                                                                |
| `messages`      | `office-ui-chat-list`     | Beiträge des ausgewählten Kanals, Antwortzähler, Anheftungen, Besprechungskarten. | Reagieren, anheften, Anheftung lösen, antworten, bearbeiten, einen Thread öffnen, löschen (mit Bestätigung), Anhänge öffnen, einer Besprechung beitreten. |
| `composer`      | `office-ui-chat-composer` | Das Nachrichtenfeld mit dem Entwurf, wer schreibt, und @-Erwähnungen.             | Senden, den Entwurf behalten, eine Antwort oder Bearbeitung abbrechen.                                                                                    |
| `prejoin`       | `office-ui-prejoin`       | Der Vorbeitritts-Bildschirm, während ein Anruf geöffnet wird.                     | Kamera und Mikrofon ein- oder ausschalten, beitreten, abbrechen.                                                                                          |
| `call-controls` | `office-ui-call-controls` | Die Anrufleiste während eines Anrufs.                                             | Mikrofon, Kamera, Bildschirmfreigabe, Hand heben, verlassen; Chat und Personen rufen Ihren Handler auf.                                                   |
| `call`          | `office-ui-call-grid`     | Die Videokacheln der Teilnehmer während eines Anrufs.                             | (nur Anzeige)                                                                                                                                             |

Ein Baustein zeigt nichts an, bis seine Quelle einen Client hat, und die Anrufbausteine zeigen außerhalb eines
Anrufs nichts an (`prejoin` nur vor dem Beitritt, die anderen beiden nur nach dem Beitritt).

## Die Quelle

Die Bausteine lesen aus einer **Quelle**:

- einem Core-Client (`createTeams` oder dem rohen Hook Ihres Bindings): Dann sind die Bausteine Ihre gesamte Oberfläche;
- dem Handle eines eingebundenen Teams-Bindings (siehe [So funktionieren die Bindings](/de/bindings#the-handle)):
  Dann folgen die Bausteine der App auf dem Bildschirm, über jeden Client hinweg, den sie startet. Wenn Sie in einem
  Baustein einen Kanal auswählen, wird er auch in der App geöffnet.

Hosts können übergeben werden, bevor die Quelle existiert (eine Framework-Ref läuft oft, bevor ein benachbartes
`<Teams>` eingebunden ist); sie werden ausgefüllt, sobald die Quelle gesetzt ist.

## Optionen

| Option            | Typ                                   | Standard                                                           |
| ----------------- | ------------------------------------- | ------------------------------------------------------------------ |
| `locale`          | `string`                              | Englisch. Dieselben Tags wie die Prop `locale`.                    |
| `onOpenFile`      | `(detail: OpenFileDetail) => void`    | Öffnet den Link des Anhangs in einem neuen Tab.                    |
| `onCreateChannel` | `() => void`                          | Fragt in einem Dialog nach einem Namen und legt den Kanal an.      |
| `onCallPanel`     | `(panel: 'chat' \| 'people') => void` | Nichts: Die Bereiche Chat und Personen eines Anrufs gehören Ihnen. |
| `onDeleteMessage` | `(messageId: string) => void`         | Bestätigt in einem Dialog, dann wird gelöscht.                     |

## React

```tsx
import { useRef } from 'react';
import {
	Teams,
	TeamsBlock,
	useTeamsBuildingBlocks,
	type TeamsHandle,
} from 'openteams-react-viewer';

export function Layout() {
	const teams = useRef<TeamsHandle>(null);
	const blocks = useTeamsBuildingBlocks(teams, { locale: 'de' });
	return (
		<div className="layout">
			<TeamsBlock blocks={blocks} kind="channels" className="sidebar" />
			<Teams ref={teams} workspaceId="acme" userName="Ada" config={config} />
		</div>
	);
}
```

`useTeamsBuildingBlocks(source, options)` nimmt einen Client, ein Handle oder eine `ref` entgegen und liefert
`{ blocks, ref, client, state }`. Verwenden Sie `<TeamsBlock blocks kind className />` oder
`ref={blocks.ref('composer')}` auf einem eigenen Element. Rufen Sie es in der Komponente auf, die
`<Teams ref>` rendert.

## Vue

```vue
<script setup lang="ts">
import { ref } from 'vue';
import { Teams, TeamsBlock, useTeamsBuildingBlocks, type TeamsHandle } from 'openteams-vue-viewer';

const teams = ref<TeamsHandle>();
const blocks = useTeamsBuildingBlocks(teams, { locale: 'de' });
</script>

<template>
	<TeamsBlock :blocks="blocks" kind="channels" class="sidebar" />
	<Teams ref="teams" workspace-id="acme" user-name="Ada" :config="config" />
</template>
```

Die Quelle und die Optionen können Werte, Refs oder Getter sein. Das Ergebnis hat `blocks`, `ref`, `state`
(eine Shallow Ref) und `client()`.

## Solid

```tsx
import { createSignal } from 'solid-js';
import {
	Teams,
	TeamsBlock,
	createTeamsBuildingBlocks,
	type TeamsHandle,
} from 'openteams-solid-viewer';

export function Layout() {
	const [teams, setTeams] = createSignal<TeamsHandle>();
	const blocks = createTeamsBuildingBlocks(teams);
	return (
		<>
			{TeamsBlock({ blocks, kind: 'channels', class: 'sidebar' })}
			<Teams ref={setTeams} workspaceId="acme" userName="Ada" config={config} />
		</>
	);
}
```

`createTeamsBuildingBlocks(source, options?)` nimmt Accessoren entgegen und liefert
`{ blocks, ref, state, client }`; `ref={blocks.ref('composer')}` funktioniert auf Ihren eigenen Elementen.

## Svelte

```svelte
<script lang="ts">
	import { onDestroy } from 'svelte';
	import Teams from 'openteams-svelte-viewer';
	import {
		teamsBlock,
		teamsBuildingBlocks,
		type TeamsHandle,
	} from 'openteams-svelte-viewer/runtime';

	let handle: TeamsHandle | undefined = $state();
	const blocks = teamsBuildingBlocks();
	$effect(() => blocks.setSource(handle ?? null));
	onDestroy(() => blocks.destroy());
</script>

<div class="sidebar" use:teamsBlock={{ blocks, kind: 'channels' }}></div>
<Teams bind:handle workspaceId="acme" userName="Ada" {config} />
```

## Angular

```ts
import { Component, ViewChild, type AfterViewInit, type OnDestroy } from '@angular/core';
import {
	TeamsBlockDirective,
	TeamsWorkspaceComponent,
	createTeamsBuildingBlocks,
} from 'openteams-angular-viewer';

@Component({
	standalone: true,
	imports: [TeamsWorkspaceComponent, TeamsBlockDirective],
	template: `
		<div class="sidebar" teamsBlock="channels" [teamsBlocks]="blocks"></div>
		<teams-workspace workspaceId="acme" userName="Ada" [config]="config" />
	`,
})
export class Layout implements AfterViewInit, OnDestroy {
	@ViewChild(TeamsWorkspaceComponent) teams!: TeamsWorkspaceComponent;
	readonly blocks = createTeamsBuildingBlocks();
	ngAfterViewInit() {
		this.blocks.setSource(this.teams);
	}
	ngOnDestroy() {
		this.blocks.destroy();
	}
}
```

## Vanilla JavaScript

```ts
import { createTeams, createTeamsBlocks } from 'openteams-vanilla-viewer';

const client = createTeams({ workspaceId: 'acme', user: { id: 'u1', name: 'Ada' }, config });
const blocks = createTeamsBlocks(client, { locale: 'fr' });
const stopChannels = blocks.mount('channels', document.querySelector<HTMLElement>('#channels')!);
blocks.mount('messages', document.querySelector<HTMLElement>('#messages')!);
blocks.mount('composer', document.querySelector<HTMLElement>('#composer')!);

// später
stopChannels(); // ein Baustein
blocks.destroy(); // alle
client.destroy();
```

`createTeamsBlocks(source, options)` liefert `mount(kind, host)`, `ref(kind)` (ein stabiler Callback,
der einen Host oder `null` entgegennimmt), `setSource(source)`, `update(options)` und `destroy()`. Was
`mountTeams` zurückgibt, ist ebenfalls eine Quelle.

## Was die Bausteine nicht abdecken

Die Bausteine sind die Teile, die für sich allein stehen. Der Thread-Bereich, Dateien, Kanal-Tabs, Chats,
der Kalender, Aktivität, Einstellungen, Anmeldung und die Inhaltsvorschau gibt es nur im vollständigen
`<teams-app>`; binden Sie es ein (es kann neben Ihren Bausteinen stehen), wenn Sie sie brauchen. Die Bereiche
Chat und Personen eines Anrufs zeigen Sie selbst an (`onCallPanel`). Das Löschen einer Nachricht fragt in einem
eigenen Dialog nach Bestätigung, sofern Sie nicht `onDeleteMessage` übergeben.
