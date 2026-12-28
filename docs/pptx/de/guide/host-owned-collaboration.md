---
title: Vom Host verwaltete Zusammenarbeit
description: Stellen Sie ein vorhandenes Yjs-Dokument, Awareness und den Synchronisationszustand bereit, ohne dem Viewer die Verantwortung für den Transport zu übergeben.
---

# Vom Host verwaltete Zusammenarbeit

Verwenden Sie `collaboration.externalSession`, wenn Ihre Anwendung bereits Authentifizierung, einen Yjs-Provider, Offline-Speicher oder eine gemeinsame Verbindung verwaltet. React, Vue, Angular, Svelte und Vanilla akzeptieren denselben Vertrag. Der Viewer übernimmt sein Folienschema und die Anwesenheit. Der Host übernimmt das Verbinden, das erneute Verbinden, die Autorisierung und die Lebensdauer der Ressourcen.

```ts
import type { CollaborationConfig, ExternalCollaborationSession } from 'pptx-react-viewer';

// These resources and the store belong to your application, not to a viewer mount.
const session: ExternalCollaborationSession = {
	doc: hostDocument,
	awareness: hostAwareness,
	getSnapshot: () => connectionStore.getSnapshot(),
	subscribe: (listener) => connectionStore.subscribe(listener),
};

const collaboration: CollaborationConfig = {
	roomId: 'presentation-123',
	serverUrl: '', // Required by the shared config, but unused for an external session.
	userName: 'Alice',
	sessionIntent: 'join',
	externalSession: session,
};
```

Importieren Sie die Typen aus dem Paket für Ihr Framework. Übergeben Sie `collaboration` an die übliche Prop bzw. Option des Viewers. Das Dokument muss ein echtes `Y.Doc` sein, und die Awareness muss zu diesem Dokument gehören. Halten Sie das Sitzungsobjekt stabil und benachrichtigen Sie die Abonnenten, wenn sich `status` oder `synced` ändert. Ein Abonnement gibt eine Funktion zum Abmelden zurück.

Der Host und der Viewer müssen dieselbe Yjs-Laufzeit verwenden. Der Viewer lässt Yjs außerhalb seines Bundles und deklariert es als optionale Peer-Abhängigkeit. Installieren Sie `yjs` in der Anwendung, sowohl für integrierte als auch für vom Host verwaltete Zusammenarbeit:

```sh
npm install yjs
```

Ohne Zusammenarbeit, also beim reinen Anzeigen und Bearbeiten, wird diese Peer-Abhängigkeit nicht benötigt. Der Host installiert außerdem seinen gewählten Provider und seine Awareness-Implementierung. Deduplizieren Sie Yjs, wenn Ihr Abhängigkeitsbaum mehrere Versionen enthält: Typen aus getrennten Laufzeitkopien lassen sich nicht sicher mischen.

## Unveröffentlichte Änderungen vor dem Speichern prüfen {#checking-unpublished-edits-before-saving}

Importieren Sie `tryRebaseSlides` aus `ooxml-core/pptx/editor/render/collaboration-reconcile`, um Änderungen an vorhandenen Folien und Formen zu prüfen. Übergeben Sie in dieser Reihenfolge die gelesenen Folien, Ihre bearbeitete Kopie und die aktuellen Folien des Raums. Anders als `rebaseSlides` gibt diese Prüfung keine Präsentation zurück, wenn sie nicht beide Änderungen bestätigen kann.

- `status: 'merged'` liefert `slides`, auch wenn sich nichts geändert hat. Getrennte Felder können sich unabhängig voneinander ändern. Innerhalb eines Textlaufs mit unveränderter Formatierung lassen sich auch unabhängige Wortänderungen zusammenführen.
- `status: 'conflict'` nennt die erste zu prüfende `slideId`, optional `elementId` und `field`. Verschachtelte Felder und Änderungen an mehreren Rich-Text-Läufen werden als ganze Felder geprüft, daher können auch kompatible Änderungen eine Prüfung erfordern.
- `status: 'unsupported'` bedeutet, dass Identität oder Reihenfolge nicht eindeutig sind, ein Element seinen Typ geändert hat oder die Eingaben nicht gelesen werden konnten. Editor-IDs können nach einem erneuten Laden nach Position wiederverwendet werden. Jede Folie muss außerdem eine eindeutige native `slideId` haben und jede Form der obersten Ebene eine innerhalb ihrer Folie eindeutige native `shapeId`. Beide ID-Mengen müssen in allen drei Snapshots in derselben Reihenfolge übereinstimmen. Haben neue Objekte keine nativen IDs, speichern Sie und öffnen Sie die Datei erneut, bevor Sie den Basis-Snapshot erstellen.

Geprüft werden die Foliendaten, nicht die Teile des Pakets oder der Yjs-Verlauf. Verwenden Sie Snapshots derselben Präsentation. Prüfen Sie vor dem Schreiben, dass sich der Raum seit dem Lesen nicht geändert hat; andernfalls wiederholen Sie die Prüfung mit dem neueren Raum. Die Funktion sperrt den Raum nicht und schreibt nicht in ihn.

## Originalbilder in der PPTX belassen {#keeping-original-pictures-in-the-pptx}

Wenn alle Beteiligten eine Kopie der zugrunde liegenden Datei haben, importieren Sie `createPackageCollaboration` aus `ooxml-core/pptx/editor/render/collaboration-sync`. Erstellen Sie pro Ladevorgang eine Instanz mit `createPackageCollaboration(fileBytes, path => handler.getImageData(path))` und verwenden Sie dabei den Handler, der diese Bytes geladen hat. Dies ist eine optionale Alternative zum Hochladen der ursprünglichen Rasterbilder in den Raum. Ein Overlay mit unveränderlicher Basis ist dafür nicht nötig.

1. Rufen Sie vor dem Initialisieren eines **leeren** Raums `media.prepareSeed(slides, budgetBytes)` mit den geladenen Folien auf, bearbeitet oder nicht. Übergeben Sie die zurückgegebenen Folien an `writeSlidesToYDoc`. Unbearbeitete Bilder und Hintergründe, auch ein Layout- oder Masterbild, das viele Folien zeigen, werden über ihren Pfad im Paket geteilt. Lautet das Ergebnis `'unsupported-media'` oder `'size-limit'`, initialisieren Sie den Raum nicht. Das Budget umfasst jedes Bild, das die vorbereiteten Folien eingebettet mitführen, sowohl beibehaltene Data-URLs als auch konvertierte lokale URLs, aber nicht den Rest des kodierten Dokuments. Prüfen Sie das Limit Ihres Transports separat.
2. Übergeben Sie in React, Vue, Svelte, Angular und Vanilla `packageBackedMedia: true` zusammen mit `externalSession`. Der Viewer wartet auf die Initialisierung durch den Host und zeichnet die Bilder und Hintergründe, die nur einen Pfad haben, auf der Zeichenfläche und in der Folienleiste. Übergeben Sie dieselbe zugrunde liegende PPTX als `content` oder `source` des Hosts, wenn Sie den Raum erstellen, ihm beitreten oder ihn wiederherstellen. In Vanilla laden Sie sie entweder vor `startCollaboration`, oder Sie warten `startCollaboration` ab und hängen sie mit `loadFile` oder `loadUrl` an. Solange diese Sitzung aktiv ist, laden diese Methoden das ursprüngliche Paket, ohne dessen Folien zu ersetzen oder zu veröffentlichen. Bewahren Sie die zugrunde liegende Datei getrennt von späteren Exporten auf. Verlassen Sie den Raum, bevor Sie eine andere Präsentation öffnen.
3. Für eigenes Rendering außerhalb der integrierten Oberflächen rufen Sie `await media.resolveDisplay(roomSlides)` auf oder erstellen pro Oberfläche ein `media.bindDisplay(render)`. Rufen Sie bei Modelländerungen `show(roomSlides)` der Bindung und beim erneuten Laden oder Unmount `dispose()` auf; veraltete Ergebnisse werden ignoriert. Oberflächen derselben Instanz teilen sich laufende Lesevorgänge und Cache-Fehlschläge. `media.project(roomSlides)` ist synchron und verwendet nur bereits gecachte Ergebnisse; es startet nie einen Lesevorgang. Bearbeiten und speichern Sie weiterhin die ursprünglichen Folien des Raums.

Verwenden Sie dies nur, wenn alle Clients diese Konvention unterstützen. Ein beitretender Client braucht passende Medienteile unter den ursprünglichen Pfaden, in einem beliebigen Ordner des Pakets. In den Folien des Raums steht `backgroundImagePath` für das Hintergrundbild. Beim Laden wird auf jeder Folie und auf jedem Element, dessen Bildpfade gesetzt werden, `packageFingerprint` eingetragen: ein Digest aus den Namen, CRC-32-Werten und Größen der Bildteile des Pakets. Es sind einfache Daten, daher bleiben sie bei Bearbeitungen, Rückgängig, `structuredClone`, Worker-Nachrichten und JSON erhalten. Ein Pfad gilt nur dann als vertrauenswürdig, wenn der Fingerabdruck daneben zu `fileBytes` passt und der Teil vorhanden ist. Ein Speichern lässt den Fingerabdruck gültig, außer es fügt einen Bildteil hinzu, entfernt ihn oder schreibt ihn neu. Wird das letzte Bild gelöscht, das einen Teil zeigt, entfernt das Speichern diesen Teil aus der gespeicherten Datei. Initialisieren Sie nach einem solchen Speichern mit der geladenen Datei oder laden Sie die gespeicherte Datei erneut. Bilder aus einer anderen Präsentation, etwa auf Folien, die `mergePresentation` hinzufügt, oder eingefügte Elemente, behalten deren Fingerabdruck. Sie behalten ihre eingebetteten Daten, und hat ein solches Bild nur einen Pfad oder eine seitenlokale URL, liefert `preparePackageSlides` `'unsupported-media'`. Wie das ZIP-Verzeichnis unterscheidet der Fingerabdruck Teile nach CRC-32 und Größe, nicht nach einem kryptografischen Digest ihrer Bytes. Ein passender Pfad gilt so, wie er ist, daher muss eine Bearbeitung ihn entfernen. Bearbeiten Sie Hintergründe mit `mergeSlidePatch` aus `ooxml-core/pptx/editor/render/slide-background-patch` oder den eingebauten Hintergrund-Patches, die den Pfad entfernen, wenn das Bild ersetzt oder entfernt wird. Ersetzen Sie ein Bild mit `replacePicturePatch` aus `ooxml-core/pptx`, das seine Pfade entfernt und `imageDataEdited` setzt. Nach dem Löschen und Speichern verbindet Rückgängig in der noch geöffneten Präsentation gewöhnliche Folienbilder wieder: Sie behält deren Teile, die in der gespeicherten Datei fehlen. Bilder eines gelöschten Notizenteils oder fehlende Mediendaten stellt es nicht wieder her. Lokale Bildaufzählungszeichen erfordern einen asynchronen Upload und liefern `'unsupported-media'`. Übergeben Sie für den PDF-Export die Folien des Raums und `loadImage: path => handler.getMediaArrayBuffer(path)`, auch für Notizenseiten und Hintergründe. Der Druck-Renderer benötigt Bytes, keine Anzeige-URLs.

## Nur Änderungen an einer unveränderlichen PPTX teilen {#sharing-only-changes-to-an-immutable-pptx}

Wenn alle Beteiligten dieselbe Originaldatei verwenden, importieren Sie `openPptxOverlay` aus `ooxml-core/pptx/editor/render/collaboration-overlay`. Setzen Sie `initialize: true` nur beim exklusiven Erstellen eines leeren Raums. Stellen Sie vor dem Beitritt den Raum wieder her und synchronisieren Sie ihn. Verwenden Sie pro `room`-Objekt nur ein aktives Overlay, da sonst mehrere Editoren dieselbe Yjs-Client-ID verwenden.

Übergeben Sie nach `await openPptxOverlay({ source, room, initialize, onError })` dem Provider `room` und `overlay.awareness`. Der Viewer erhält `externalSession: overlay.session(connectionStore)` und `sessionIntent: 'join'`.

Speichern Sie `room` getrennt vom unveränderlichen Original `source` (`Uint8Array`). Ersetzen Sie es nicht durch einen Export. Da das Protokoll nur wächst, wechseln Sie gemeinsam vor Erreichen des Limits zu einer neuen Basis und einem neuen Raum. Prüfen Sie vor der Speicherbestätigung `overlay.error`. Stoppen Sie bei Fehlern die Bearbeitung und ermöglichen Sie die Wiederherstellung lokaler Änderungen. Rufen Sie nach dem Abbau des Viewers, dem Speichern und dem Trennen der Verbindung `overlay.destroy()` auf. Paket und serialisierter Ausgangszustand müssen exakt übereinstimmen; legen Sie die Importversion fest und lehnen Sie die Sitzung bei einer Abweichung ab. Bilder und Hintergründe werden im lokalen Ausgangszustand zu Data-URLs dekodiert, nicht zu seitenlokalen Objekt-URLs. Sie zählen zum Limit von 32 MiB für den serialisierten Ausgangszustand, nicht zum Bearbeitungsbudget des Raums. Wie neu eingefügte Medien geteilt werden, ändert sich dadurch nicht. Schlägt das Öffnen fehl, stellen Sie einen aktiven Raum nicht stillschweigend auf Dateibearbeitung um. Auch eine einzelne Operation (etwa das Verschieben einer komplexen Folie) kann noch groß sein.

Jeder Client speichert Diagrammkopien in seinem eigenen Paket. Löscht ein Mitwirkender die Quellfolie, während ein anderer deren Diagramm einfügt, kann das nächste Speichern das Diagramm weiterhin aus der ursprünglichen Präsentation auflösen. Verwenden Sie für alle Beteiligten dieselbe Basisdatei. Der Raum allein kann ein fehlendes Quelldiagramm oder eingebettetes Objekt nicht liefern.

## Den gemeinsamen Kollaborationsvertrag verwenden {#using-the-shared-collaboration-contract}

Word, Excel und Visio übernehmen eine einzige `collaboration`-Option aus `ooxml-core/collab` (`CollaborationOptions`: `roomId`, `serverUrl`, `provider`, `session`, `user`, `intent`). PowerPoint akzeptiert dieselbe Form in seiner `collaboration`-Prop neben seiner eigenen `CollaborationConfig`. So kann ein Host, der mehrere Produkte einbettet, allen eine Sitzung übergeben:

```ts
import { createCollabSession, transportProvider } from 'ooxml-core/collab';

const session = createCollabSession({ roomId, provider: transportProvider({ transport }), user });
// <PowerPointViewer collaboration={{ session, user: { name: 'Ada' }, intent: 'join' }} />
```

- `session` wird nur geliehen: Sie wird zur `externalSession`, und der Viewer zerstört sie nie. Der Host erstellt, verbindet und zerstört sie. `roomId` übernimmt standardmäßig den Raum der Sitzung.
- `user.name`, `color`, `avatar` und `role` werden auf `userName`, `userColor`, `userAvatar` und `role` abgebildet. `intent` wird auf `sessionIntent` abgebildet. Wenn beide gesetzt sind, gewinnen die expliziten Legacy-Felder.
- Jedes Binding führt an der Stelle, an der es die Prop liest, dieselbe `resolveCollaborationConfig` aus (aus `ooxml-ui/pptx`). Sie verhalten sich daher identisch. Eine Legacy-`CollaborationConfig` wird unverändert zurückgegeben.

Ohne `session` decken dieselben Optionen auch die Fälle ab, für die ein Host keine Sitzung erstellen möchte:

```ts
// Your own transport: the viewer opens and destroys the session around it.
collaboration = { roomId, provider: transportProvider({ transport }), user: { name: 'Ada' } };
// No server: tabs and windows of this browser share over a BroadcastChannel.
collaboration = { roomId, user: { name: 'Ada' } };
```

Der Transport wird in dieser gemeinsamen Reihenfolge gewählt: `session` (geliehen, wird nie zerstört) vor `provider` vor `serverUrl` vor BroadcastChannel. Für `provider` und den BroadcastChannel-Raum ruft der Viewer `openCollaborationSession` auf. Die Laufzeit `ooxml-core/collab` wird erst dann importiert, und sie teilt sich die eine Yjs-Kopie. Der Viewer übergibt die Sitzung über denselben Pfad für geliehene Sitzungen, den auch eine Host-`session` nimmt, und zerstört sie beim Beenden, beim Unmount oder wenn sich die Konfiguration ändert. Die Sitzung ist beschreibbar, sobald sie synchronisiert ist, oder nach der Schonfrist für einen einzelnen Teilnehmer in einem Mesh. `intent: 'join'` wartet trotzdem auf die Präsentation des Raums, und `role: 'viewer'` bleibt schreibgeschützt. Der Zustand meldet `connecting`, während die Sitzung geöffnet wird, und `error` bei einem ungültigen Raumnamen oder einem Browser ohne BroadcastChannel.

Eine Legacy-`CollaborationConfig` behält ihre Transporte: `serverUrl` wählt y-websocket, und `transport: 'webrtc'` oder eine leere `serverUrl` wählt das serverlose y-webrtc, das auch Tabs im selben Browser synchronisiert. Nur Eingaben des gemeinsamen Vertrags, die weder `serverUrl` noch `transport` nennen, verwenden den BroadcastChannel-Raum. Die Anwesenheit des Viewers und der Identitäts-Heartbeat der Sitzung teilen sich das Awareness-Feld `presence`. Der Viewer behält seine Folien- und Cursordaten über die Heartbeats hinweg bei, daher bleiben entfernte Cursor sichtbar.

## Den gemeinsamen Zustand melden {#reporting-the-shared-state}

Jedes Binding meldet denselben `CollaborationState`, den Word, Excel und Visio melden (`active`, `roomId`, `status`, `synced`, `people`, wobei die lokale Person mit `self` markiert ist). Der Typ stammt aus `ooxml-core/collab` und wird außerdem von jedem Paket re-exportiert. Die Meldung erfolgt, wenn eine Sitzung startet oder endet (der Aus-Zustand `status: 'off'`), und wenn sich Status, Synchronisiert-Flag oder Personen ändern. Das gilt gleichermaßen für vom Host und für vom Viewer verwaltete Sitzungen. Ein unveränderter Zustand wird nie wiederholt:

| Binding | Benachrichtigung                                             |
| ------- | ------------------------------------------------------------ |
| React   | Prop `onCollaborationChange`                                 |
| Vue     | Ereignis `collaboration-change`                              |
| Angular | Output `collaborationChange`                                 |
| Svelte  | Callback-Prop `oncollaborationchange`                        |
| Vanilla | Option `onCollaborationChange` und `getCollaborationState()` |

Vanilla behält `onCollaborationStatus` und `getCollaborationStatus()` für den rohen Verbindungsstatus.

## Die Bereitschaft entscheidet der Host {#readiness-is-the-host-s-decision}

`getSnapshot()` gibt `{ status, synced }` zurück. Der Status ist `connecting`, `connected`, `disconnected` oder `error`. `synced` bedeutet, dass das maßgebliche Dokument verfügbar ist und der Viewer Bearbeitungen veröffentlichen darf. Das Flag ist unabhängig vom Netzwerkstatus:

- Halten Sie `synced: false`, solange das gemeinsame Dokument geladen oder befüllt wird. Kein Timeout aktiviert Schreibzugriffe im Namen des Hosts.
- Setzen Sie `synced: true` nach der initialen Synchronisation. Vorhandene Folien des Raums werden übernommen, bevor ein lokales Start-Deck veröffentlicht werden kann.
- Lassen Sie es während einer Offline-Phase auf `true`, wenn Bearbeitungen im Yjs-Provider des Hosts in eine Warteschlange gestellt werden dürfen.
- Setzen Sie es auf `false`, um den Editor schreibgeschützt zu machen und das dauerhafte Zurückschreiben während einer neuen Synchronisation auszusetzen. Das Bearbeiten wird fortgesetzt, sobald der maßgebliche Zustand des Raums übernommen wurde.

Angenommene Texteingaben und Gestenvorschauen werden synchron in das geliehene Dokument geschrieben. So verwirft eine spätere Änderung der Bereitschaft einen noch ausstehenden letzten Tastendruck nicht. Der Provider des Hosts kann den Netzwerkverkehr weiterhin bündeln. Eine aktive Textbearbeitung wird geschlossen, wenn die Bereitschaft entzogen wird. Beim Fortsetzen wird der maßgebliche Raumzustand übernommen, statt einen veralteten lokalen Entwurf zu wiederholen.

Verwenden Sie `sessionIntent: 'create'` für den Teilnehmer, der einen leeren Raum befüllen darf, und `'join'` für Teilnehmer, deren Start-Deck den Raum nicht befüllen darf. In einem paketgestützten Raum bereitet der Host den Ausgangszustand unabhängig vom Intent vor. **File > Open** (Datei > Öffnen) ist eine bewusste Ersetzung des Dokuments und kein Weg, das zugrunde liegende Paket anzuhängen. Verwenden Sie die [oben](#keeping-original-pictures-in-the-pptx) beschriebenen Ladeschritte des Hosts. Stimmen Sie die Erstellung des Raums im Host ab. Dies ist keine serverseitige Autorisierung und kein Wahlprotokoll.

## Eigentum und Persistenz {#ownership-and-persistence}

Der Viewer erstellt nie einen zweiten Provider, trennt nicht den Provider des Hosts und zerstört das übergebene Dokument oder die Awareness nicht. Beim Unmount entfernt er seine Listener und stellt nur das Anwesenheitsfeld wieder her, das ihm noch gehört. Nicht zugehörige Awareness-Felder und spätere Schreibvorgänge des Hosts bleiben erhalten. Verwenden Sie pro Awareness-Instanz genau einen aktiven Schreiber für die Folienanwesenheit.

Der Host darf Yjs-Updates direkt speichern. Alternativ bestimmen Sie einen Teilnehmer mit `role: 'owner'` und `onWriteBack(bytes)`, der entprellte PPTX-Snapshots erhält. Diese verwenden dieselbe Quell-PPTX und dieselben Speicheroptionen wie der Editor. Ausstehende und laufende Snapshots werden abgebrochen, wenn die Sitzung endet oder der Host die Bereitschaft entzieht. Die Wahl des Schreibers bleibt Aufgabe des Hosts. Geben Sie aus `onWriteBack` ein Promise zurück, um die Speicherung zu bestätigen: Der Viewer meldet `saving`, `saved` oder `failed` in `collaborationState.writeBack` (nur für Owner). Er serialisiert Schreibvorgänge (einer ist in Bearbeitung, spätere Änderungen werden zu einem Folgeschreiben zusammengefasst) und wiederholt eine Ablehnung als `writeBackRetry` (`{ attempts, baseDelayMs?, maxDelayMs? }`), wie es beschrieben ist. Eine einfache Rückgabe zählt sofort als bestätigt. Ein ausstehendes Zurückschreiben wird bei `pagehide` und dann geleert, wenn die Seite ausgeblendet wird. Browser warten beim Schließen einer Seite nicht auf asynchrone Arbeit. Ein Schreibvorgang, der einen Netzwerk-Roundtrip benötigt, kann daher beim Schließen trotzdem verloren gehen. Ein Host, dessen `write` ein Schließen überstehen muss, sollte die Bytes mit `navigator.sendBeacon(url, bytes)` oder `fetch(url, { method: 'PUT', body: bytes, keepalive: true })` senden. Der Browser schließt diese Anfragen ab, nachdem die Seite verschwunden ist. Keepalive-Bodys sind auf etwa 64 KiB begrenzt, daher kann ein großes Dokument trotzdem nicht ankommen.
Eine aktive Sitzung mit `role: 'viewer'` macht den Editor schreibgeschützt und blockiert die Veröffentlichung, sowohl für integrierte als auch für vom Host verwaltete Zusammenarbeit. Der Server muss die Zugriffskontrolle unabhängig davon erzwingen.

## Grenzen der Integration {#integration-boundaries}

Der Viewer verwaltet `pptx:slides`, `pptx:assets` und `pptx:media` mit ihren verschachtelten Yjs-Typen. Der Raum überträgt eingebettete Bilder und Medien in `pptx:media` (bis zu 16 MiB pro Raum bzw. 128 KiB bei Peer-to-Peer). Für Master, Layouts und Design benötigen alle dieselbe Quell-PPTX. Verwenden Sie für Anwendungsdaten eigene Yjs-Schlüssel. Gleichen Sie vollständige Folien-Snapshots nicht im Host ab.

Dateien, die während der Sitzung eingefügt werden, und alles, was ein aus einer anderen Präsentation eingefügtes Element mitbringt (etwa die Arbeitsmappe eines Diagramms), zählen zum selben Budget. Eine Datei, die nicht mehr passt, bleibt bei der Person, die sie hinzugefügt hat: Dort trägt die Folie die Warnung `COLLABORATION_MEDIA_UNSENT`, bei allen anderen `COLLABORATION_MEDIA_WITHHELD`, und der Viewer weist darauf hin. Beim Einfügen aus einer anderen Präsentation wird für alle weggelassen, was nicht passt, und der Hinweis nennt es. Mit `storeMedia` zählt nur, was der Raum selbst enthält: Eine Datei in Ihrem Speicher ist nur ein Verweis und kostet nichts, die Teile eines eingefügten Elements bleiben dagegen im Raum und werden nie an `storeMedia` übergeben. Der benutzerdefinierte Stil einer eingefügten Tabelle gehört nicht zum Raum: Nur die einfügende Person hat ihn, und ein Hinweis weist darauf hin.

Prüfen Sie die Nachrichten- und Speicherlimits des Hosts anhand repräsentativer Präsentationen. Dazu gehören das initiale Dokument-Update und `Y.encodeStateAsUpdate(doc)` nach dem Bearbeiten. Die Dateigröße einer komprimierten PPTX ist nicht ihre Yjs-Snapshot-Größe: Das gemeinsame Schema trägt außerdem geparstes XML, Form- und Gruppenmetadaten sowie Asset-Nutzdaten. Allein das Auslagern von Bildern aus dem Dokument reicht möglicherweise nicht aus. Diese Sitzungs-API fügt kein Transport-Chunking hinzu und ändert keine Limits des Hosts.

Sie ergänzt keine Anbindung an ein Kommentar-Backend, keine neue lokale Rückgängig-Implementierung und keine Synchronisation für jedes Feld auf Präsentationsebene. Prüfen Sie diese Abläufe separat, bevor Sie sie in einem kollaborativen Produkt anbieten. Ein erneutes Öffnen in nativem PowerPoint ist ebenfalls eine eigene Treueprüfung, getrennt davon, ob zwei Browser-Teilnehmer konvergieren.

### Verschiedene Versionen in einem Raum {#mixed-versions}

Aktualisieren Sie alle Teilnehmer, bevor zwischen Präsentationen eingefügt wird. Ein Bild, Diagramm, SmartArt, Clip oder eingebettetes Objekt, das aus einer anderen Präsentation eingefügt wurde, bringt seine eigenen Teile in den Raum mit. Version 3.0.0 kennt sie nicht: Ein Teilnehmer mit dieser Version kann nicht speichern, solange ein solches Element auf einer Folie liegt. Das Speichern funktioniert wieder, sobald das Element gelöscht ist oder der Teilnehmer die neue Version hat. Das gilt auch für einen Owner, dessen `onWriteBack` die Präsentation speichert; aktualisieren Sie diesen Client zuerst.

### Medien im Speicher des Hosts {#host-stored-media}

Ein Host, der Dateien bereits speichert, kann neue Bilder und Medien aus dem Raum heraushalten. Konfigurieren Sie das Dokument des Raums, bevor der Viewer hineinschreibt:

```ts
import { configureCollaborationMedia } from 'ooxml-core/pptx/editor/render/collaboration-sync';

configureCollaborationMedia(doc, {
	// Called once per new file this page shares. Return the reference to keep, or
	// undefined to put the bytes in the room as before.
	storeMedia: async ({ bytes, type }) => (await uploadFile(bytes, type)).id,
	// Called on every participant that shows the file. Any participant can write any reference
	// into the room: check that the file was stored for this room or deck, and that this user
	// may read it.
	loadMedia: async (reference) =>
		new Uint8Array(await (await downloadFile(reference)).arrayBuffer()),
	// Optional: display room media through data: URLs rather than blob: URLs.
	preferDataUrls: true,
});
```

Der Raum hält dann für jede neue Datei `{ t: <MIME-Typ>, r: <Referenz>, n: <Größe> }` statt ihrer Bytes, und die Referenz zählt nicht zum Medienbudget des Raums. Ist `storeMedia` gesetzt, wird auch ein Bild, das aus einer `data:`-URL eingefügt wurde, als Medien-Token geteilt statt als Base64-Text auf der Folie. Eine `data:`-URL, die der Raum bereits als Text hält, bleibt unverändert.

Ein Teilnehmer zeichnet die Datei, sobald ihr `loadMedia` die Bytes liefert; bis dahin behält die Folie das Token und zeichnet nichts. Es werden einige Dateien gleichzeitig gelesen, daher muss `loadMedia` immer abgeschlossen werden (erfüllt oder abgelehnt). Schlägt ein Lesevorgang fehl oder hat ein Teilnehmer kein `loadMedia`, trägt die Folie eine Warnung `COLLABORATION_MEDIA_UNREADABLE`, und der Viewer meldet, dass die Datei nicht gelesen werden konnte. Konfigurieren Sie eine neue `loadMedia`-Funktion, um diese Dateien erneut zu versuchen. Ein Teilnehmer mit einer älteren Version meldet die Datei als zurückgehalten (`COLLABORATION_MEDIA_WITHHELD`). Geben Sie allen Teilnehmern dieselbe `loadMedia`.

::: warning Prüfen Sie, wozu eine Referenz gehört
„Dieser Benutzer darf die Datei lesen“ reicht nicht aus. Ein Teilnehmer kann die Referenz der privaten Datei eines anderen Benutzers in den Raum schreiben, und der Viewer eines Benutzers, der sie lesen darf, würde sie dort anzeigen. Der Viewer schreibt nie Bytes, die er von `loadMedia` erhalten hat, zurück in den Raum oder in `storeMedia`; nur Ihre Prüfung hält aber Dateien anderer Dokumente aus diesem heraus.
:::

Gibt `storeMedia` einen Fehler zurück oder nichts, gehen die Bytes wie bisher in den Raum. Während es läuft, hält die Folie bereits das Token der Datei: Schließt sich die Seite, bevor `storeMedia` fertig ist, kann kein Teilnehmer diese Datei anzeigen. Warten Sie auf laufende Uploads, bevor Sie den Viewer schließen.

Für Integrationen, die Änderungen vor dem Schreiben vorbereiten, verwenden Sie `storage: 'host-only'` mit `storeMedia` und `loadMedia`. Warten Sie vor dem Aufruf von `writeSlidesToYDoc` oder `reconcileSlidesInYDoc` auf `prepareSlidesForHostMedia(candidateSlides, doc, signal)`. Die Funktion lädt neue Medien hoch, schreibt aber nichts in das gemeinsame Dokument. Prüfen Sie nach dem `await`, dass die Änderung noch aktuell ist. Schreiben Sie denselben Kandidaten über den üblichen synchronen Schreibpfad; die neuen Medienreferenzen und die Folien werden dann gemeinsam übernommen. Nicht vorbereitete Schreibvorgänge werden abgelehnt, ohne die alten Folien zu ersetzen. Schlägt ein Upload fehl, gibt es keinen Rückfall auf eingebettete Daten. `storeMedia` darf erst erfüllt werden, wenn die Referenz dauerhaft gespeichert und für andere berechtigte Teilnehmer lesbar ist.

Halten Sie fehlgeschlagene oder abgebrochene Änderungen aus dem Raum heraus. Wiederholen Sie sie, indem Sie die Änderung erneut vorbereiten, statt einen veralteten Kandidaten über inzwischen eingetroffene Änderungen zu schreiben. Ein Abbruch stoppt die Veröffentlichung, nicht einen bereits laufenden Upload in den Speicher des Hosts. Vorhandene eingebettete Medien im Raum bleiben lesbar und werden nicht migriert.

Bei einem integrierten Viewer mit geliehener Sitzung setzen Sie `hostMedia` in der `collaboration`-Konfiguration des Viewers, statt jeden Befehl selbst vorzubereiten:

```ts
const collaboration = {
	...roomConfig,
	externalSession,
	hostMedia: { storeMedia, loadMedia, onWriteError: showSaveError },
};
```

Der Viewer stellt neue Medien beim Einfügen, Einfügen aus der Zwischenablage und Ersetzen bereit. Lehnt der Speicher ab, behält der Raum seine zuletzt akzeptierten Folien, und `onWriteError` erhält den Fehler. Die Änderung bleibt auf dem Bildschirm, und die nächste lokale Änderung versucht es erneut. Ändert sich der Raum inzwischen, wird die Änderung in die geänderten Folien eingearbeitet und mit dem bereits erfolgten Upload veröffentlicht oder nach einem Fehler einige Sekunden später erneut versucht. Das Schließen der Sitzung oder der Verlust der Bereitschaft bricht die ausstehende Veröffentlichung ab. Beim Lösen werden die Callbacks des Viewers freigegeben, ohne eine vom Host separat im Core installierte Medienrichtlinie zu löschen.

Verwenden Sie `packageBackedMedia` und `hostMedia` zusammen, um die ursprünglichen Medien in der angehängten PPTX zu belassen und neu hinzugefügte oder ersetzte Medien über den Host zu speichern. Der Viewer lädt vorhandene Paketmedien nicht erneut hoch. Lassen Sie die passende zugrunde liegende PPTX für das Speichern angehängt.

`hostMedia.preferDataUrls` kann weiterhin mit einer Inhaltsrichtlinie für Data-URLs verwendet werden. Anzeige-URLs für Medien-Token in Rich Text und verschachtelten Foliendaten (etwa Tabellenzellen und Gruppeninhalten) gelten nur lokal im Raum, auch wenn die Bytes mit eingebetteten Medien oder einem anderen Token übereinstimmen. Lassen Sie diese URLs beim Bearbeiten oder Kopieren innerhalb desselben Raums unverändert. Das Teilen eines Textlaufs oder das Umordnen verschachtelter Inhalte behält die Medienquelle bei. Verwenden Sie für eigenständige eingebettete Daten den Export-Snapshot.

Speichern in PowerPoint serialisiert einen mit Daten aufgefüllten Snapshot der gemeinsamen Folien und verweigert dies, solange eine lokale Medienänderung aussteht oder fehlgeschlagen ist oder eine referenzierte Datei nicht gelesen werden kann. Folien wiederverwenden und das Einfügen aus einem Folienpaket erfordern ebenfalls ein Ziel mit bereiten Medien. Sie behalten die vorhandenen Medienreferenzen des Ziels und stellen nur Medien der importierten Folien bereit. Steht ein Lesevorgang noch aus oder schlägt ein Upload fehl, wird der Befehl abgelehnt, ohne die geöffnete Präsentation oder den Raum zu ändern. Wiederholen Sie ihn, nachdem das Lesen abgeschlossen oder der Speicher verfügbar ist. Jeder Teilnehmer benötigt eine `loadMedia`-Implementierung, die sowohl die Zugehörigkeit der Referenz zum Raum als auch die Leseberechtigung des Teilnehmers prüft.

Ein Raum teilt Folien, nicht die Tabellenformatvorlagen und eingebetteten Schriftarten einer Präsentation. Folien, die solche mitbringen, behalten sie in der Kopie der Person, die sie eingefügt hat, und der Viewer weist in einem Hinweis darauf hin.

Nachdem ausstehende lokale Änderungen übernommen wurden, verwenden Sie `readSlidesForExport(doc)` für einen Export des aktuellen Raums durch den Host. Gemeinsame Medien werden unabhängig von der Einstellung für Anzeige-URLs als eingebettete Daten an den PPTX-Writer übergeben. Der Export meldet nicht aufgelöste Medien, statt leere Bilder zu speichern. Steht ein Lesevorgang des Hosts noch aus, wiederholen Sie den Export, nachdem der Medienbeobachter dessen Eintreffen gemeldet hat.

## Die Demos ausprobieren {#trying-the-demos}

Starten Sie das Demo-Relais (`bun run collab`) und eine Framework-Demo. Öffnen Sie dann:

```text
/?externalSession=1&room=example&sample=1&server=ws://localhost:1234
```

Ein zweiter Teilnehmer verwendet denselben Raum ohne `sample=1`. Die Host-Leiste stellt Steuerelemente für die Bereitschaft und das Einhängen des Editors bereit und behält Dokument und Provider bei. Die Demo deaktiviert BroadcastChannel, damit die Synchronisation über das WebSocket-Relais läuft.

Fügen Sie `&headless=1` hinzu, um eigene Oberflächen in einer der fünf Demos auszuprobieren. Diese Beispiele verwenden die öffentlichen Bausteine des Bindings, ohne einen versteckten vollständigen Viewer einzubinden. Die vom Host verwaltete Schaltfläche Speichern ruft den öffentlichen Serialisierungspfad auf. Mit der Zoomauswahl prüfen Sie entfernte Cursor und Auswahlumrisse bei verschiedenen Maßstäben.

Siehe [React-Hooks](/react/hooks), [Vue-Zusammenarbeit](/vue/collaboration), [Angular-Zusammenarbeit](/angular/collaboration), [Svelte-Zusammenarbeit](/svelte/collaboration) und [Vanilla-Eigene-Oberflächen](/vanilla/api#custom-shell-collaboration) für die jeweilige Komposition.

Für eine vollständige Anwendung um diese Option herum (Konten, ein berechtigungsgeprüftes Relais, Live-Änderungen der Zugriffsrechte, Owner-Versionen und eine geschützte KI-Route) siehe [Prüfung innerhalb Ihrer Anwendung](/de/guide/review-workflow).
