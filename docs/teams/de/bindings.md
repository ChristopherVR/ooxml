# So funktionieren die Bindings

Jedes OpenTeams-Binding (React, Vue, Angular, Svelte, Solid und Vanilla JavaScript) ist ein schlanker
Lebenszyklus-Adapter über einem Custom Element, `<teams-app>`. Alle implementieren denselben Vertrag,
`TEAMS_CONTRACT` (in `ooxml-ui/teams`), sodass die Props, Ereignisse und das imperative Handle unten in
jedem Framework gleich sind; nur die Schreibweise folgt dem Idiom des jeweiligen Frameworks. Eine Korrektur
am Verhalten landet einmal, im Element, und erreicht jedes Binding.

```text
Ihre Komponente --Props--> Binding --geänderte Props--> <teams-app> --> Core-TeamsClient
Ihre Komponente <--Callbacks, Emits, Outputs-- Binding <--Ereignisse-- <teams-app>
Ihre Komponente <--Handle (ref, Template-Ref, Komponente, bind:handle)-- Binding
```

## Props

| Prop          | Typ                                                   | Hinweise                                                                                                                                  |
| ------------- | ----------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------------- |
| `workspaceId` | `string`                                              | Der gemeinsame Raum: 1 bis 128 Buchstaben, Ziffern, `-` oder `_`. Standard `demo`.                                                        |
| `userName`    | `string`                                              | Anzeigename.                                                                                                                              |
| `userId`      | `string`                                              | Stabile ID für die Urheberschaft; standardmäßig eine, die in diesem Browser gespeichert ist.                                              |
| `locale`      | `string`                                              | BCP-47-Tag wie `de` oder `zh-CN`; leer oder unbekannt bedeutet Englisch.                                                                  |
| `config`      | `TeamsServerConfig \| null`                           | Servereinstellungen. `null` löscht sie; lässt man die Prop weg, bleibt die Wahl des Einstellungsdialogs bzw. der lokale Modus.            |
| `uploadFile`  | `(file, { workspaceId, signal }) => Promise<{ url }>` | Wohin Anhänge gehen; standardmäßig der Endpunkt `/files` des Servers.                                                                     |
| `openers`     | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Eine Funktion je Dateityp; sie wird mit den Details zum Öffnen aufgerufen, statt der eingebauten Vorschau.                                |
| `embeds`      | `{ docx?, xlsx?, pptx?, vsdx?, other? }`              | Eine Funktion je Dateityp, die eine Viewer-Seiten-URL für den Vorschaubereich liefert.                                                    |
| `className`   | `string`                                              | Klassen des Elements `<teams-app>` (siehe [das Host-Element](#the-host-element)). Vue, Svelte und Solid nehmen außerdem `class` entgegen. |

Nur Werte, die sich seit dem letzten Rendern geändert haben, erreichen das Element; ein Framework kann
Props daher bei jedem Rendern übergeben. Ändern Sie `workspaceId`, `userName`, `userId` oder `config`,
startet ein neuer Client.

## Ereignisse

| Ereignis (Element)    | Handler          | Detail                                     | Wann                                                                                                                        |
| --------------------- | ---------------- | ------------------------------------------ | --------------------------------------------------------------------------------------------------------------------------- |
| `teams-ready`         | `onReady`        | `{ user: { id, name } }`                   | Ein Client wurde gestartet und kennt den Benutzer (nach jedem Neustart erneut).                                             |
| `teams-open-file`     | `onOpenFile`     | `(detail, event)`                          | Jemand hat einen Anhang geöffnet. `event.preventDefault()` aufrufen, um ihn selbst zu öffnen.                               |
| `teams-config-change` | `onConfigChange` | `{ config }`                               | Die Person hat neue Servereinstellungen in der App gespeichert.                                                             |
| `teams-client-change` | `onClientChange` | `{ client }`                               | Ein Client wurde gestartet (Arbeitsbereich, Benutzer oder Server hat sich geändert) oder beendet (`client` ist `null`).     |
| `teams-status-change` | `onStatusChange` | `{ status, mode }`                         | Der Verbindungsstatus hat sich geändert: `disconnected`, `connecting`, `connected` oder `error`.                            |
| `teams-error`         | `onError`        | `{ kind: 'start' \| 'connection', error }` | Ein Client konnte mit diesen Einstellungen nicht starten, oder seine Verbindung ist fehlgeschlagen (er versucht es weiter). |
| `teams-signed-in`     | `onSignedIn`     | `{ userId, expiresAt? }`                   | Jemand hat sich auf einem Server angemeldet, der Konten verlangt.                                                           |
| `teams-signed-out`    | `onSignedOut`    | `{ userId }`                               | Die Person hat sich abgemeldet.                                                                                             |
| `teams-session-ended` | `onSessionEnded` | `{ userId }`                               | Der Server hat die Sitzung beendet (abgelaufen oder widerrufen); der Anmeldebildschirm erscheint wieder.                    |

Handler werden gelesen, wenn das Ereignis ausgelöst wird; daher läuft immer der neueste, ohne neu gebunden
werden zu müssen. `onReady` und `onError` sind außerdem die standardmäßigen Lebenszyklus-Callbacks des Vertrags
(dieselben Namen, die jedes OOXML-Binding verwendet); jeder wird einmal pro Ereignis zugestellt.

Das Argument von `onReady` unterscheidet sich zwischen den Produkten. Hier ist es das Detail von `teams-ready`,
`{ user: { id, name } }`, und es kommt nach jedem Neustart des Clients erneut. Word und Visio übergeben das
Handle des Bindings einmal je Einbindung, und Excel übergibt das Editor-Element. Um an das Teams-Handle zu
gelangen, verwenden Sie die `ref` (oder die Angular-Komponente selbst) statt des Arguments von `onReady`.

## Das Handle {#the-handle}

Jedes Binding stellt dasselbe imperative Handle bereit, `TeamsHandle`. Es liest das Element, das zum Zeitpunkt
des Aufrufs eingebunden ist, sodass ein einziges Handle die gesamte Lebensdauer der Komponente bedient.

| Member                              | Vor dem Einbinden        | Tut Folgendes                                                                                                      |
| ----------------------------------- | ------------------------ | ------------------------------------------------------------------------------------------------------------------ |
| `element`                           | wirft (Vue: `undefined`) | Das Element `<teams-app>`.                                                                                         |
| `client`                            | `null`                   | Der laufende Core-Client; `null`, solange man abgemeldet oder getrennt ist.                                        |
| `getState()`                        | `undefined`              | Der angezeigte Zustand oder `null`, solange kein Client läuft.                                                     |
| `subscribe(listener)`               | wirft                    | Ruft `listener` nach jeder Änderung und bei jedem Neustart des Clients auf; gibt die Abmeldefunktion zurück.       |
| `connect()`                         | wirft                    | Startet den Client erneut (nach `disconnect()` oder um sofort neu zu verbinden).                                   |
| `disconnect()`                      | tut nichts               | Stoppt den Client bis `connect()`; der Arbeitsbereich bleibt auf dem Bildschirm.                                   |
| `selectChannel(id)`                 | wirft                    | Öffnet einen Kanal oder Chat, als wäre er angeklickt worden; `false`, wenn eine ungespeicherte Vorschau ihn hielt. |
| `send({ text, files?, mentions? })` | lehnt ab                 | Postet in den ausgewählten Kanal oder Chat; der Entwurf des Eingabefelds bleibt unberührt.                         |
| `startCall(channelId?)`             | wirft                    | Öffnet den Anruf eines Kanals oder Chats (standardmäßig den ausgewählten) auf dessen Vorbeitritts-Bildschirm.      |
| `leaveCall()`                       | tut nichts               | Verlässt den Anruf.                                                                                                |
| `previewContent(detail)`            | wirft                    | Zeigt eine Website oder Datei im Vorschaubereich, ohne sie zu posten.                                              |
| `focus()`                           | tut nichts               | Verschiebt die Tastatur in das Nachrichtenfeld oder, wenn es keines gibt, in die App-Leiste.                       |

Der Fehler, der vor dem Einbinden geworfen wird, lautet `Teams is not mounted`. So gelangen Sie an das Handle:

| Framework | Handle                                                                                                    |
| --------- | --------------------------------------------------------------------------------------------------------- |
| React     | `ref` auf `<Teams>` (`useRef<TeamsHandle>(null)`)                                                         |
| Vue       | die Template-Ref von `<Teams>`                                                                            |
| Angular   | die Komponente selbst (`viewChild(TeamsWorkspaceComponent)`) oder ihre Eigenschaft `handle`               |
| Svelte    | `bind:handle`, oder `bind:this` und seine exportierten Funktionen (`getClient()`, `getStateStore()`, ...) |
| Solid     | der Callback-Prop `ref`: `<Teams ref={setTeams} />`                                                       |
| Vanilla   | was `mountTeams` zurückgibt (plus `state`, `update` und `destroy`)                                        |

## Zustand: Client, Handle oder Element {#state-client-handle-or-element}

Der Vertrag beschreibt den Zustand des Elements (`TEAMS_STATE`): den Snapshot, den `<teams-app>` anzeigt
und der jedem Client folgt, den das Element startet. Jedes Binding baut daraus einen gemeinsamen **State-Store**
(`subscribe(listener)` und `getSnapshot()`, aus dem Baukasten `ooxml-ui/bindings`) und legt ihn auf sein Handle,
sodass ein State-Hook, dem nur eine Ref oder ein Handle übergeben wird, ihn findet. Der Snapshot ist vor dem
Einbinden, solange kein Client läuft, und nach dem Ausbinden `null`; er funktioniert weiter, nachdem der Benutzer
den Server gewechselt oder sich erneut angemeldet hat.

Eine **Zustandsquelle** ist alles, was `getState()` und `subscribe(listener)` besitzt. Drei Dinge sind eines:

- das Handle eines eingebundenen Bindings (gelesen über seinen gemeinsamen Store);
- ein Core-`TeamsClient` aus `createTeams` (die rohen Hooks erzeugen einen; Sie besitzen ihn, es gibt keine
  mitgelieferte Oberfläche);
- das Element `<teams-app>` selbst, über `teamsStateSource(element)`.

`teamsStateStore(source)` (in `ooxml-ui/teams`) liefert den gemeinsamen Store eines Handles oder verpackt einen
Client bzw. eine andere Quelle in derselben Store-Form. Der State-Hook jedes Bindings liest ihn:

| Framework | Zustand des angezeigten Arbeitsbereichs                                                              |
| --------- | ---------------------------------------------------------------------------------------------------- |
| React     | `useTeamsState(ref)` (`useSyncExternalStore`)                                                        |
| Vue       | `useTeamsState(templateRef)` (eine Shallow Ref)                                                      |
| Solid     | `createTeamsState(handle)` (ein Signal)                                                              |
| Svelte    | `<Teams bind:state />` (ein runenfreundlicher Snapshot) oder `fromStore(teamsState(handle)).current` |
| Angular   | das Signal `state` der Komponente oder `TeamsService.follow(component)`                              |
| Vanilla   | `mountTeams(...).state` (`subscribe`, `getSnapshot`)                                                 |

Jeder Hook nimmt auch einen rohen Client entgegen. Verwenden Sie das Handle, wenn Sie den angezeigten
Arbeitsbereich lesen möchten; den rohen Client nur für eine eigene Oberfläche.

## Das Host-Element {#the-host-element}

Die Host-Klasse kommt in jedem Binding immer auf `<teams-app>` selbst: React `className`, Vues durchgereichte
`class` (auf das Element gespiegelt), Svelte und Solid `class` oder `className`, Angular `className` und Vanilla
`mountTeams({ className })`. React, Vue, Svelte, Solid und Angular binden das Element in ein Host-`<div style="display: contents">`
ein, das keinen Kasten erzeugt, sodass das Element genau so layoutet, als stünde es direkt an seiner Stelle.
In Angular formatiert ein einfaches Attribut `class` den Host `<teams-workspace>`. `<teams-app>` ist
`display: block; height: 100%`, daher braucht dessen Container eine Höhe.

## Handler-Namen je Framework {#handler-names-per-framework}

| Vertrags-Handler | React, Solid, Vanilla | Vue-Emit         | Svelte                                 | Angular-Output                    |
| ---------------- | --------------------- | ---------------- | -------------------------------------- | --------------------------------- |
| `onReady`        | `onReady`             | `@ready`         | `onready` oder `onReady`               | `(ready)`                         |
| `onOpenFile`     | `onOpenFile`          | `@open-file`     | `onopenfile` oder `onOpenFile`         | `(openFile)`: `{ detail, event }` |
| `onConfigChange` | `onConfigChange`      | `@config-change` | `onconfigchange` oder `onConfigChange` | `(configChange)`                  |
| `onClientChange` | `onClientChange`      | `@client-change` | `onclientchange` oder `onClientChange` | `(clientChange)`                  |
| `onStatusChange` | `onStatusChange`      | `@status-change` | `onstatuschange` oder `onStatusChange` | `(statusChange)`                  |
| `onError`        | `onError`             | `@error`         | `onerror` oder `onError`               | `(error)`                         |
| `onSignedIn`     | `onSignedIn`          | `@signed-in`     | `onsignedin` oder `onSignedIn`         | `(signedIn)`                      |
| `onSignedOut`    | `onSignedOut`         | `@signed-out`    | `onsignedout` oder `onSignedOut`       | `(signedOut)`                     |
| `onSessionEnded` | `onSessionEnded`      | `@session-ended` | `onsessionended` oder `onSessionEnded` | `(sessionEnded)`                  |

Vues `@open-file` erhält `(detail, event)`. Angular verwendet Signal-Inputs und -Outputs (`input()`,
`output()`); Outputs tragen genau einen Wert, daher liefert `(openFile)` `{ detail, event }`.

## Lebenszyklus und Aufräumen {#lifecycle-and-cleanup}

- **Einbinden:** Das Binding erzeugt `<teams-app>`, wendet die Props an, dann startet das Element einen Client
  und löst `teams-client-change`, `teams-ready` und `teams-status-change` aus.
- **Aktualisierungen:** Geänderte Props werden in das Element geschrieben; ein neuer Arbeitsbereich, Benutzer oder
  Server ersetzt den Client (der alte wird zerstört, sein Offline-Snapshot bleibt im localStorage erhalten).
- **Ausbinden:** Das Binding hört auf und entfernt das Element, das seinen Client zerstört, die Sync- und
  Signalisierungsverbindungen schließt und jeden Anruf verlässt. Der gemeinsame State-Store liefert von da an `null`,
  und State-Hooks, die dem Handle folgen, enden mit der Komponente; ein Client, den Sie mit einem rohen Hook erzeugt
  haben, wird mit seinem Gültigkeitsbereich zerstört (React-Effect, Vue-Scope, Solid-Owner, letzter Abonnent des
  Svelte-Stores, Angular `ngOnDestroy`).
- Rufen Sie `disconnect()` auf, um offline zu gehen, ohne auszubinden, und `connect()`, um zurückzukehren.

## Zusammenarbeit {#collaboration}

Jeder Client mit derselben `workspaceId` auf demselben Server teilt ein Yjs-Dokument: Kanäle,
Nachrichten, Reaktionen, Anheftungen, Tabs und Dateien synchronisieren sich live, die Präsenz zeigt, wer online ist,
und Anrufe laufen Peer-to-Peer über WebRTC, mit Signalisierung über Ihren Server. Ohne Server teilt der lokale Modus
den Arbeitsbereich zwischen Tabs eines Browsers. Siehe [Zusammenarbeit](/de/collaboration) und
[Eigenen Server mitbringen](/de/server). Es gibt keine Ende-zu-Ende-Verschlüsselung: Ihr Server kann Chats
und Dateien lesen.

## Bausteine {#building-blocks}

Die eigenständigen Teile der App (Kanalliste, Nachrichten, Eingabefeld, Vorbeitritt, Anrufsteuerung und
Anrufbühne) lassen sich allein über einen Client oder ein eingebundenes Handle platzieren: siehe
[Bausteine](/de/building-blocks).

## Präsenz, Voreinstellungen und Assistent

Drei Funktionen stehen neben der Komponente und lesen in jedem Framework dasselbe Handle oder denselben Client:
Präsenz (`useTeamsCollaboration` und seine Entsprechungen), den Provider für Farbschema und Sprache sowie die
Assistenten-Brücke (`useTeamsAssistant`). Sie werden aus jedem Framework-Paket unter den eigenen Namen exportiert,
wobei `createAssistantBridge` von allen geteilt wird. Teams hat kein Beitreten und kein Verlassen. Die Prop `theme`
wird mit `setHostTheme` auf das Element angewendet. Siehe
[Zusammenarbeit, Voreinstellungen und Assistent](/de/host-features).
