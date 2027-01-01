# Zusammenarbeit

Mehrere Personen können gleichzeitig dieselbe Arbeitsmappe bearbeiten. Der Editor bildet die Arbeitsmappe über `ooxml-core/xlsx/collab` auf ein Yjs-Dokument ab und tritt über die gemeinsame Sitzung `ooxml-core/collab` einem Raum bei (dieselbe Sitzung und dieselben Provider, die auch die Word- und Visio-Editoren verwenden). Jede Änderung wird sofort gesendet, gleichzeitige Änderungen an verschiedenen Zellen werden zusammengeführt, und jede Person sieht, wo sich die anderen befinden.

## Freigabe starten

Im Editor: Die Schaltfläche „Freigeben“ am rechten Ende der Registerkartenzeile des Menübands (oder **Datei > Freigeben > Für Personen freigeben**) öffnet das Dialogfeld „Freigeben“, das jeder Office-Editor verwendet: eine Sitzung starten (Sitzungsname, Ihr Name und ein optionaler Server) oder einer Sitzung über einen Einladungslink oder Sitzungsnamen beitreten, dann den Einladungslink kopieren, sehen, wer in der Sitzung ist, und die Freigabe beenden. Ein weiteres Fenster oder ein weiterer Tab, in dem eine Arbeitsmappe geöffnet ist und das dieselbe Sitzung startet oder ihr beitritt, tritt ihr bei. Ohne Server verlässt nichts den Browser: Die Sitzung läuft über einen `BroadcastChannel`. Die Schaltfläche „Freigeben“ wird zuerst als `share`-`file-command` gemeldet, sodass ein Host mit eigener Freigabe sie abbrechen kann.

Im Code setzen Sie die Eigenschaft `collaboration` (in jedem Binding als Prop):

```ts
editor.newWorkbook(); // a window joining an existing room still needs a workbook open
editor.collaboration = {
	roomId: 'budget-2026',
	serverUrl: 'wss://collab.example.com/rooms', // y-websocket compatible; omit for same-browser only
	user: { name: 'Ada', color: '#2563eb' },
};
editor.addEventListener('collaboration-change', (event) => console.log(event.detail));
```

| Option      | Hinweise                                                                                                                                                                           |
| ----------- | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `roomId`    | 1 bis 128 Buchstaben, Ziffern, Bindestriche oder Unterstriche.                                                                                                                     |
| `serverUrl` | Basis-URL eines y-websocket-kompatiblen Servers; die Raum-ID wird angehängt.                                                                                                       |
| `authToken` | Wird als Abfrageparameter `token` an `serverUrl` gesendet und als Raumpasswort über WebRTC.                                                                                        |
| `provider`  | Eine eigene Provider-Factory (ein beliebiger Transport oder ein vorhandener Yjs-Provider, eingehüllt mit `adaptYjsProvider` aus `ooxml-core/collab`). Hat Vorrang vor `serverUrl`. |
| `webrtc`    | Synchronisation von Peer zu Peer über das `y-webrtc` des Hosts, erstellt mit `webrtcProvider` aus `ooxml-core/collab`.                                                             |
| `session`   | Eine vorhandene `CollabSession`, erstellt mit `sanitizePayload: sanitizeXlsxPresence`. Der Editor zerstört nie eine Sitzung, die ihm übergeben wurde.                              |
| `user`      | `name` (Standard: `authorName`), `color` (Standard: eine Farbe aus der Palette), `role` (`viewer` macht den Editor schreibgeschützt).                                              |

Solange `collaboration` gesetzt ist, tritt eine später geöffnete Arbeitsmappe demselben Raum bei; enthält der Raum bereits eine Arbeitsmappe, ersetzt deren Inhalt die geöffnete. Wird die Eigenschaft auf `null` gesetzt, verlässt der Editor den Raum. Die imperativen Formen sind `startCollaboration(options)` (wird aufgelöst, sobald der Raum beigetreten ist), `stopCollaboration()`, `reconnectCollaboration()`, `collaborationState` und `share()` (öffnet das Dialogfeld „Freigeben“). Jedes Binding leitet `collaboration` weiter, meldet `collaboration-change` (`onCollaborationChange`, Vue `collaboration-change`, Angular `collaborationChange`, Svelte `oncollaborationchange`) und stellt `share()` an seinem Handle bereit; das Entfernen des Editors verlässt den Raum.

## Was geteilt wird

- Zellwerte, Formeln (mit ihren zwischengespeicherten Werten), Zahlenformate und Zellformatierung.
- Blätter: hinzufügen, umbenennen, verschieben, löschen, ausblenden und Registerfarbe.
- Zeilenhöhen, Spaltenbreiten, ausgeblendete Zeilen und Spalten, verbundene Zellen und definierte Namen.
- Filter und ihre Kriterien, die gespeicherte Sortierung, fixierte Bereiche, die Größen einer Teilung und die Ansichtsoptionen (Gitternetzlinien, Überschriften, Nullwerte, rechts nach links, Formeln), Seiteneinrichtung, Druckoptionen und Blattschutz, jede Einstellung für sich; Dokumenteigenschaften und der Schutz der Arbeitsmappenstruktur.
- Notizen und Antworten, Hyperlinks, bedingte Formate, Datenüberprüfung, Tabellen, Diagramme, Freihand, PivotTables und Bilder (unverankert und in Zellen), jedes Element für sich.
- Formen, Textfelder, WordArt, Linien und Verbinder sowie Gruppen aus diesen mit den darin enthaltenen Bildern und Diagrammen; und die Reihenfolge, in der alle Zeichnungen übereinander liegen. Die Position einer Form und was sie ist, werden getrennt zusammengeführt, sodass eine Person ein Textfeld verschieben kann, während eine andere darin schreibt.
- Formularsteuerelemente: ein Kontrollkästchen, Optionsfeld, eine Liste, ein Drehfeld oder eine Bildlaufleiste, die eine Person betätigt, ändert sich für alle, zusammen mit der verknüpften Zelle.
- SmartArt mit seinen Texten, Layout, Farben und Format.
- Das Design (Farben, Schriftarten und Effekte), benannte Zellformatvorlagen, manuelle oder automatische Berechnung und Iteration, die Gliederungen mit ihrer Zusammenfassung, das Hintergrundbild eines Blattes, die Bilder in Kopf- und Fußzeilen sowie benutzerdefinierte Ansichten.
- Die Auswahl jeder Person, in den Rastern der anderen als Umriss in ihrer Farbe mit ihrem Namen gezeichnet, sowie die Personen der Sitzung als Avatare in der Titelleiste.

Rückgängig (Strg+Z, das Menüband und die Symbolleiste für den Schnellzugriff) macht in einer freigegebenen Arbeitsmappe nur Ihre eigenen Änderungen rückgängig; die Arbeit anderer wird nie zurückgenommen. Bricht die Verbindung ab, weist der Editor darauf hin und behält Ihre Änderungen; sie werden gesendet, sobald die Verbindung wieder besteht, und ein zweiter Hinweis bestätigt die Wiederverbindung.

Eingebettete XLSX-, DOCX-, PPTX- und VSDX-Dateien werden vollständig geteilt, auch wenn nur ein Symbol zu sehen ist. Verschiebt jemand ein Objekt, während eine andere Person den Inhalt bearbeitet, bleiben beide Änderungen erhalten. Jede Datei darf bis zu 16 MB groß sein, die PNG-, JPEG- oder GIF-Vorschau bis zu 4 MB. Jeder Editor liest pro Blatt bis zu 512 Dateien mit insgesamt höchstens 32 MB. Frühere Versionen können nach dem Bearbeiten oder Löschen im Raum bleiben.

Während eine neue Dateiversion geladen wird, können Sie das Objekt verschieben oder löschen. Warten Sie mit dem Bearbeiten des Inhalts, bis die neue Datei vorliegt. Wenn zwei Personen gleichzeitig den letzten freien Platz belegen, sieht eine von ihnen möglicherweise ein zusätzliches Objekt, bis wieder Platz für alle Dateien ist.

## Was nicht geteilt wird

Ändern zwei Personen dasselbe Element oder dieselbe Einstellung gleichzeitig, gewinnt die letzte Änderung, in jedem Fenster gleich. Zoom, die Ansichten Normal und Seitenlayout, die Bildlaufposition und die Auswahl gehören jeder Person selbst. ActiveX-Steuerelemente, nicht unterstützte eingebettete Objekte, SmartArt mit einem Layout, das nicht eines von Office ist, sowie Bilder über 4 MB oder in einem anderen Format als PNG, JPEG oder GIF bleiben in jedem Fenster lokal und werden von dort gespeichert (wer ein solches Bild oder ein nicht unterstütztes Objekt während der Freigabe einfügt, erfährt, dass es nur auf diesem Gerät ist). Das Makro einer Form oder Schaltfläche, der Hyperlink einer Form, woran ein Verbinder angeheftet ist, und die Formatierung einzelner Texte in SmartArt werden nie gesendet: sie bleiben in der Datei, die sie enthält. Diagramme und Bilder können nicht gruppiert oder getrennt werden, solange jemand in der Arbeitsmappe eine ältere Version verwendet. Das Einfügen und Löschen von Zeilen und Spalten wird als die Zellen übertragen, die dabei verschoben werden; eine gleichzeitige Änderung an einer verschobenen Zelle landet daher an ihrer alten Adresse. Eine Formel, die eine andere Person mit einem Blattnamen eingegeben hat, der gleichzeitig umbenannt wurde, behält den alten Namen. Die Konfliktregeln sind im Repository `ooxml` aufgeführt (`docs/shared/collab.md`).

## Was der Host verantwortet

Der Editor liefert keinen Server mit. Ihre Anwendung verantwortet den Transport (die Server-URL oder den Provider), Authentifizierung und Autorisierung (Rollen sind im Client nur beratend), die Persistenz der Räume sowie den Zeitpunkt und das Fenster, aus dem die Arbeitsmappe gespeichert wird: Der Editor koordiniert gleichzeitiges Speichern nicht. Dies ist keine Excel-Koautorenschaft und erhebt keinen Anspruch auf Gleichwertigkeit damit.
