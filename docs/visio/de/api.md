# Viewer-API {#viewer-api}

Die frameworkneutrale API hinter jedem Viewer-Paket. Jedes Framework-Paket
(`visio-react-viewer`, `visio-vue-viewer`, `visio-angular-viewer`,
`visio-svelte-viewer`, `visio-solid-viewer`, `visio-vanilla-viewer`) reicht
dieselben Handle-Methoden und Ereignisse weiter; die nativen Props, Ereignisse
und den Lebenszyklus jedes Adapters beschreibt `packages/bindings/README.md`.
Rendering und Bearbeitung sind Beta-Funktionen; das
[Funktionsverzeichnis](/de/parity) listet auf, was fehlt.

## Einhängen und Laden {#mount-and-load}

```ts
import { mountViewer } from 'visio-vanilla-viewer';
const viewer = mountViewer(container, {
	zoom: 1,
	events: { 'document-error': (error) => console.error(error) },
});
await viewer.load(file); // Blob, Uint8Array or ArrayBuffer
viewer.fit();
viewer.update({ pageIndex: 1 });
const snapshot = viewer.exportSvg(); // SVG string, dimensions, byteLength and diagnostics
const prepared = viewer.createPrintSnapshot(); // Frozen current-page artifacts, no printing
viewer.destroy(); // idempotent; later commands reject
```

Das Importieren des Moduls ist SSR-sicher; das Einhängen und die Registrierung
des Elements gibt es nur im Browser. `ViewerController` kommt ohne DOM aus,
sodass ein anderer Renderer denselben Zustand und dieselben Ereignisse
abonnieren kann. `renderPage` ist der Port des SVG-Renderers. Die
Modulzuständigkeiten stehen in der [Architektur](/de/architecture).

Ein eingebettetes Diagramm wird erst gezeichnet, wenn die Diagramm-Engine geladen ist; vorher erscheint nur sein beschrifteter Rahmen. Auch 3-D-Formen erscheinen flach, bis der Code für ihr Licht geladen ist. Direkte Aufrufer warten zuvor auf `prepareVisioCharts(document)`. Der Viewer übernimmt das selbst und lädt beides nur, wenn die Zeichnung es braucht.

Bilder mit Weichzeichnung, Schärfung oder Rauschminderung werden zuerst unverändert gezeichnet und ersetzt, sobald ein Worker sie berechnet hat. Das Ergebnis von `renderPage` hat dann ein Promise `ready`. `exportPageSvg` und `exportSvg()` können nicht warten: Sie enthalten die berechneten Bilder einer Seite, die sie bereits anzeigt, sonst die unveränderten mit einem Hinweis in `diagnostics`. Um eine nicht angezeigte Seite zu exportieren, zeichnen Sie sie, warten auf `ready`, exportieren sie und rufen danach `dispose()` auf.

## Eigenschaften und Ereignisse {#properties-and-events}

Jedes Binding akzeptiert dieselben Eigenschaften und meldet dieselben Ereignisse (der Vertrag sind `ViewerProperties` und `ViewerEvents` in `ooxml-ui/visio`; die [Bindings](/de/bindings) listen die nativen Formen auf).

| Oberfläche    | Vertrag                                                                                                                                                                                                                              |
| ------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| Eigenschaften | `document`, `pageIndex`, `zoom`, `showToolbar`, `canEdit`, `readOnly`, `locale`, `ribbonAddIns`, `collaboration`, `storage`, `fileProviders`, `customization`, `theme`, `themeColors`, `fonts`                                       |
| Ereignisse    | `document-load`, `document-change`, `document-error`, `dirty-change`, `mode-change`, `page-change`, `zoom-change`, `shape-select`, `selection-change`, `office-ribbon-add-in`, `collaboration-change`, `live-status`, `file-command` |

- `canEdit` (boolean) ist die Bearbeitungsberechtigung. Der vollständige Viewer ist standardmäßig bearbeitbar, und `canEdit: false` macht ihn schreibgeschützt; die [Bausteine](/de/building-blocks) sind schreibgeschützt, bis der Host `true` übergibt. Eine Zeichnung ohne Paket-Bytes (ein als `document` übergebenes Modell, eine ältere `.vsd`) ist unabhängig von `canEdit` schreibgeschützt.
- `readOnly` (boolean) ist eine eigene Einschränkung: `true` macht die Zeichnung schreibgeschützt und hat Vorrang vor `canEdit`; `false` (oder das Weglassen nach `true`) hebt nur diese Einschränkung auf.
- `document-change` liefert `{ document, dirty, kind }`. `kind` ist `edit`, `undo` oder `redo` für Änderungen dieses Fensters, `remote`, wenn die Änderung eines Mitwirkenden angewendet wurde, und `save` nach `markClean()`.
- `dirty-change` (boolean) wird ausgelöst, wenn die Zeichnung geändert oder wieder unverändert wird, einmal pro Übergang: die erste Bearbeitung nach einem Speichern, `markClean()` oder ein Rückgängigmachen bis zum gespeicherten Stand.
- `mode-change` (`'edit' | 'view'`) wird ausgelöst, wenn die Zeichnung bearbeitbar oder schreibgeschützt wird. Sie folgt der wirksamen Berechtigung (`canEdit`, `readOnly`, `customization.capabilities.edit`, einer Rolle `viewer` bei der Zusammenarbeit, einer schreibgeschützten Cloud-Datei, einer zu großen Zeichnung zum Bearbeiten) und davon, ob die geöffnete Zeichnung eine bearbeitbare Quelle hat. Es ist derselbe Wert wie `mode` der Bausteine.
- `theme` (`'light' | 'dark' | 'auto'`) und `themeColors` (`VisioThemeColors | null`) gestalten nur diesen Viewer: ein begrenztes `data-office-theme` und Überschreibungen `--vv-*` als Inline-Stil. Siehe [Design](/de/theming#the-theme-and-themecolors-properties).
- `markClean()` (auf `viewer.controller` und auf den Bausteinen) erklärt den aktuellen Inhalt für gespeichert. Ein Host, der `exportVsdx()` selbst speichert, ruft es danach auf: `edit.dirty` wird `false`, ein `document-change` der Art `save` wird ausgelöst, und spätere Bearbeitungen und Rückgängig-Schritte werden ab diesem Punkt gemessen. Bei einer Zeichnung, die nicht zurückgespeichert werden kann, bewirkt es nichts.
- Während eines interaktiven Zooms (Strg+Mausrad, Zusammenziehen mit zwei Fingern, der Zoomregler, die Tasten + und -) wird die Zeichnung als Vorschau skaliert; der Zoom wird angewendet, sobald die Eingabe 300 ms pausiert, die Geste endet oder ein Zeigerdruck oder ein Bildlauf die gerenderte Seite braucht. Erst dann feuert `zoom-change` (der neue Zoom), einmal pro Geste, mit dem Zoom am Ende der Geste; bis dahin enthalten die Eigenschaft `zoom` und der Controller-Zustand noch den Zoom vom Beginn der Geste, bis zu 300 ms hinter dem, was der Benutzer sieht.
- `collaboration` (`VisioCollaborationOptions | null`) teilt die geöffnete Zeichnung in einem Raum, solange sie gesetzt ist. `collaboration-change` liefert einen `CollaborationState`, wenn das Teilen beginnt oder endet und sich Status, Synchronisierung oder Teilnehmer ändern. Am Element (`viewer.element` eines Handles) liest `collaborationState` den aktuellen Zustand, und `reconnectCollaboration()` und `stopCollaboration()` wirken darauf. Siehe [Zusammenarbeit](/de/collaboration).
- `live-status` meldet, was das automatische Speichern mit der geöffneten Zeichnung tut, wenn deren Speicher Live-Änderungen anbietet: einen `LiveStatus` mit `state` (`off`, `live`, `pending`, `receiving`, `saving`, `locked`, `conflict` oder `offline`), `connection` und `received`. `setLiveEnabled(isEnabled)` bewirkt dasselbe wie der Schalter in der Titelleiste. Siehe [Live-Änderungen](/de/onedrive#live-changes).
- `fonts` (`HostFontsOption`) übergibt dem Viewer Schriftdateien, die der Host besitzt, für Zeichnungen in einer lizenzierten Schrift, die auf dem Gerät fehlen kann: TrueType-Bytes `{ family, data, bold?, italic? }`, vom Host bereitgestellte URLs `{ family, src }` (`blob:`, `data:` oder `http(s):`) oder fertige `FontFace`-Objekte. Sie werden dem Dokument des Viewers hinzugefügt, bevor der Text einer geladenen Zeichnung zum ersten Mal gemessen und gezeichnet wird (eine langsame URL hält die Zeichnung höchstens 3 Sekunden zurück; ein als `document` übergebenes Modell wird sofort gezeichnet), und die Seite wird neu gesetzt, wenn sich die Option ändert. Datei > Drucken registriert sie in seinem Druckrahmen, und Datei > Exportieren > PDF bettet die Byte-Einträge (und `data:`- oder `blob:`-URL-Einträge) als Teilmengen ein. Die Schriften werden entfernt, wenn sich die Option ändert und solange der Viewer nicht eingehängt ist; ein neues Array mit denselben Dateien ändert nichts. Abgerufen wird nur eine URL, die der Host nennt, und nichts wird gespeichert.

## Nur am Element verfügbare Member {#element-only-members}

Diese Member von `<visio-viewer>` gehören nicht zum gemeinsamen Bindungsvertrag (siehe [Bindings](/de/bindings)); verwenden Sie sie direkt am Element.

| Member                         | Typ                              | Beschreibung                                                                                                                                                                                                                                                                                                       |
| ------------------------------ | -------------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `googleFonts`                  | `GoogleFontsOption \| undefined` | Webfont-Ersatz für nicht installierte Zeichnungsschriften: `false` (aus), `{ baseUrl }` (ein CSS2-Spiegel) oder nicht gesetzt für die Entscheidung im Trust Center des Lesers.                                                                                                                                     |
| `pdfFonts`                     | `readonly PdfFontFile[]`         | Veraltet: verwenden Sie `fonts`. TrueType-Dateien, die Datei > Exportieren > PDF als Teilmengen einbettet (ein `fonts`-Eintrag gewinnt für dieselbe Familie und denselben Stil).                                                                                                                                   |
| `createFromTemplate(template)` | `Promise<void>`                  | Erstellt eine Zeichnung aus einer Vorlage von Datei > Neu (Leere Zeichnung, Flussdiagramme, Organigramm).                                                                                                                                                                                                          |
| `replaceContent(bytes)`        | `Promise<void>`                  | Ersetzt die geöffnete Zeichnung durch `bytes` als Bearbeitung an Ort und Stelle. Wird aufgelöst, sobald die Bearbeitung angewendet ist; wird mit einem `AbortError` abgelehnt und lässt die Zeichnung unverändert, wenn sie abgelehnt wird. Siehe [Host-Funktionen](/de/host-features#replacing-the-open-drawing). |
| `openBackstage(page?)`         | `void`                           | Öffnet Visios Backstage-Ansicht „Datei“ auf einer Seite (standardmäßig Info).                                                                                                                                                                                                                                      |
| `closeBackstage()`             | `void`                           | Verlässt die Backstage-Ansicht „Datei“ und kehrt zur Zeichnung zurück.                                                                                                                                                                                                                                             |
| `startPresentation()`          | `void`                           | Startet den Präsentationsmodus auf der aktuellen Vordergrundseite (F5).                                                                                                                                                                                                                                            |
| `exitPresentation()`           | `void`                           | Beendet den Präsentationsmodus; Seite, Zoom und Auswahl bleiben unverändert.                                                                                                                                                                                                                                       |
| `presenting`                   | `boolean` (nur lesen)            | True, solange der Präsentationsmodus aktiv ist.                                                                                                                                                                                                                                                                    |
| `fileName`                     | `string` (nur lesen)             | Name der zuletzt geöffneten lokalen Datei, leer bei Bytes, Modellen und geschlossenen Zeichnungen.                                                                                                                                                                                                                 |
| `renderWarnings`               | `readonly string[]` (nur lesen)  | Warnungen, die das letzte Seitenrendering gemeldet hat.                                                                                                                                                                                                                                                            |

## Formen auswählen {#select-shapes}

Jedes eingehängte bzw. native Handle stellt `selectShapes(targets)`,
`selectAll()` und `clearSelection()` bereit. Ein Ziel hat die Form
`{ id, name, pageId? }`; ein ausgelassenes `pageId` bedeutet die aktuelle Seite.
`controller.state.selectedShapes` ist ein geordnetes, unveränderliches Array,
dessen erstes Element die primäre `selectedShape` ist. Das bestehende Ereignis
`shape-select` meldet dieses primäre Element; `selection-change` meldet das
vollständige Array. Diese Zustände sind über den nativen Hook, das Composable,
das Signal oder den Store des jeweiligen Frameworks verfügbar. Vue sendet
`selection-change`; Angular stellt `selectionChange` bereit; alle sechs Adapter
akzeptieren `events['selection-change']`.

Ein Klick mit Umschalt, Strg oder Meta schaltet eine Form um. Klicks auf den
Hintergrund und Escape heben die Auswahl auf. Ausgeblendete oder gelöschte Ziele
werden entfernt, die Auswahl einer Gruppe schließt ihre Nachkommen aus, und ein
Wechsel von Seiten oder Dokumenten leert die Auswahl. „Alles auswählen“ umfasst
sichtbare Vordergrundformen. Die Panels für Text und Geometrie einer einzelnen
Form erfordern genau eine ausgewählte Form. Formatierung auf der Registerkarte
Start und Löschen wirken atomar auf mehrere ausgewählte Formen; der
Quellschutz eines beliebigen Ziels lehnt den gesamten Stapel ab.

## Eine leere Zeichnung erstellen {#create-a-blank-drawing}

Jedes eingehängte bzw. native Handle und das gemeinsame Element stellen
`createBlankDrawing(options?: CreateVsdxOptions): Promise<void>` bereit. Der
Controller bietet dieselbe Methode. Die optionalen Werte `width` und `height`
verwenden physische Zoll; die Vorgaben sind 8,5 mal 11 mit einer leeren Seite
und einem Zeichnungsmaßstab von 1:1. Datei > Neu > Leere Zeichnung und Strg+N
rufen denselben Lebenszyklus auf. Bearbeitbare Steuerelemente behalten ihr
natives Tastaturverhalten.

Eine akzeptierte Neu-Anfrage ersetzt Dokument, Auswahl und Verlauf, und das
Element nennt es `New drawing.vsdx`. Die Quellbytes können sofort exportiert
werden; `dirty` hält spätere Bearbeitungen fest. Überholte Ladevorgänge,
Abbrüche und das Entsorgen können kein verspätetes Ergebnis mehr annehmen.
Zustandsänderungen laufen über die bereits vorhandene reaktive Zustands-API
jedes Bindings.

## Zeigerbewegung und Auswahlrahmen {#pointer-movement-and-marquee-selection}

Das Ziehen einer geeigneten lokalen 2D-Form verschiebt die aktuelle Auswahl um
eine gemeinsame Translation. Eine Schwelle von vier Client-Pixeln erhält
gewöhnliche Klicks. Die Vorschau ändert nur die SVG-Darstellung; beim Loslassen
wird eine atomare Quellbearbeitung übermittelt. Escape, verlorene
Zeigererfassung, Änderungen von Quelle, Seite oder Auswahl sowie Werkzeugwechsel
brechen sie ab. Die Bewegung nutzt physische Seitenkoordinaten und rechnet im
Kern in Zeichnungseinheiten um, wobei gespeicherte Drehung und lokale Pins
erhalten bleiben. Quellschutz bleibt maßgeblich.

Das Ziehen über leeren Seitenraum wählt vollständig umschlossene sichtbare
Vordergrundformen anhand ihrer transformierten Breiten- und Höhenausdehnung aus.
Umschalt, Strg oder Meta fügen sie der aktuellen Auswahl hinzu. Die
Zeigerbewegung schließt derzeit Master, Gruppen, Ebenen, Fremdobjekte und
verklebte Verbinder aus. Größenänderungs-Griffe und Verbinder-Routing sind
getrennte Funktionen; die Größenänderungs-Griffe werden unten beschrieben, das
Routing liegt außerhalb dieses Gestenumfangs.

## Größenänderungs-Griffe und Größe & Position {#resize-handles-and-size-position}

Das gemeinsame Zeigerwerkzeug zeigt acht Größenänderungs-Griffe für eine
geeignete lokale 2D-Form. Kantengriffe ändern eine Dimension, Eckgriffe beide.
Die gegenüberliegende Kante bzw. Ecke bleibt in den gespeicherten gedrehten und
gespiegelten lokalen Achsen der Form fest. Gespeicherte außermittige lokale Pins
werden proportional skaliert, soweit der Quellnachweis das erlaubt. Während des
Ziehens zeigt nur der Auswahlrahmen die neuen Grenzen als Vorschau; beim
Loslassen werden eine Quellbearbeitung und ein Rückgängig-Schritt übermittelt.
Wird der gegenüberliegende Griff überschritten, wird die Dimension auf den
kleineren Wert aus ursprünglicher Größe und 1/16 physischem Zoll begrenzt,
ohne die Spiegelungs-Flags zu ändern. Einrasten, Gesten mit
Seitenverhältnis-Modifikator, Vorschau des vollständigen Inhalts und die
Größenänderung mehrerer Formen sind nicht implementiert.

Ansicht > Aufgabenbereiche > Größe & Position öffnet den gemeinsamen
numerischen Bereich. X/Y sind der Drehpunkt (Pin) in Zeichnungszoll vom Ursprung
unten links, wobei Y nach oben wächst. Breite und Höhe verwenden ebenfalls
Zeichnungszoll, unabhängig vom physischen Seitenmaßstab. Der Winkel wird in Grad
angegeben, positiv gegen den Uhrzeigersinn. Eingabetaste oder das Verlassen
eines Feldes übernimmt dieses Feld genau einmal; Escape stellt den gespeicherten
Wert wieder her. Änderungen von Breite und Höhe in diesem Bereich halten den
Drehpunkt fest, anders als die verankerten Zeigergriffe. Die Eingabe des exakten
aktuellen Werts lässt Quellbytes, Formeln und Verlauf unverändert. Entwürfe
überstehen Zoom und andere Bearbeitungen an derselben Quelle bzw. Auswahl; ein
Ersetzen oder eine andere Auswahl verwirft sie.

Beide Steuerelemente erfordern ein quellbasiertes VSDX und eine gewöhnliche
lokale, ebenenlose, unverklebte 2D-Form mit gespeicherten Pins. Gruppen, Master,
Fremdobjekte und Mehrfachauswahl sind nicht verfügbar. Die Eignung der Szene ist
vorläufig: Der Kern prüft bei der Übermittlung Quellgeometrie, Schutz, Formeln
und Abhängigkeiten. Eine Ablehnung zeigt einen Fehler an, ohne Quellbytes oder
Verlauf zu ändern. Abbruch, Entsorgen und neuere Absichten bezüglich Quelle,
Seite oder Auswahl verhindern, dass eine ausstehende Bearbeitung angenommen wird.

Der Kern-Helfer `visioSizePositionState(page, shapeId)` liefert den
eingefrorenen numerischen Zustand. `visioSizePositionCommand(page, shapeId, field, value)`
liefert gewöhnliche Bearbeitungen, ein leeres Array für exakte Eingaben ohne
Wirkung oder `undefined` für einen ungültigen oder nicht unterstützten Kandidaten.
Eigene Steuerelemente können diese Helfer mit der bestehenden atomaren
Bearbeitungs-API nutzen. Einheitenstrings, Formeleingabe und das Ändern der
Pin-Position werden vom numerischen Bereich nicht unterstützt.

## Diagrammtext suchen {#find-diagram-text}

Die gemeinsamen Suchsteuerelemente finden Literaltext über sichtbare Formen und
Seiten hinweg. Programmatische Hosts nutzen `controller.setSearchQuery(query)`,
`nextSearchResult()`, `previousSearchResult()` und `selectSearchResult(index)`;
die unveränderliche Anfrage und die Ergebnisse stehen in
`controller.state.search`. Eine Suchanfrage lässt die Auswahl unberührt, bis
ausdrücklich navigiert wird. Ein neues Dokument leert die Suche, und neuere
reentrante Host-Aktionen verdrängen die alte Ergebnisnavigation.

Die Suche liefert ein Ergebnis pro passender Form, mit einer begrenzten
Textvorschau. Sie verwendet den ECMAScript-Vergleich in Kleinschreibung, keine
regulären Ausdrücke und keine sprachabhängige Sortierung. Die Limits sind 256
Zeichen pro Anfrage, 500 passende Formen, 32.768 indizierte Zeichen pro Form und
2 Millionen indizierte Zeichen insgesamt. Der Status kennzeichnet Teilergebnisse
ausdrücklich. Ausgeblendete Teilbäume und unterdrückter Gruppentext sind
ausgeschlossen; Hintergrundseiten werden einmal als eigene Seiten indiziert. Die
Hervorhebung einzelner Vorkommen und die Suche in Shape-Daten sind nicht
implementiert.

## Ebenen anzeigen {#display-layers}

Nutzen Sie die gemeinsamen Ebenen-Steuerelemente oder
`setLayerVisibility(pageId, layerId, visible)` jedes eingehängten bzw. nativen
Handles, um die Anzeigesichtbarkeit zu überschreiben. `visible: null` stellt ein
gespeichertes Flag wieder her; `resetLayerVisibility(pageId?)` setzt eine
Quellseite oder das gesamte Dokument zurück. Quellseiten-IDs unterscheiden
Vordergrund- und Hintergrundebenen. Eingefrorene Überschreibungen stehen in
`controller.state.layerVisibilityOverrides`.

Ebenenänderungen synchronisieren Rendering, Auswahl und Suche, ohne das Dokument
zu ändern. Hilfslinien, NoShow und unvollständig beschriebene ältere
ausgeblendete Formen lassen sich durch eine Ebenenüberschreibung nicht
einblenden. Das barrierefreie Panel zeigt höchstens 200 eindeutige Ebenen und
meldet eine Kürzung; die API erlaubt höchstens 25.000 dokumentbezogene
Überschreibungen. Exporte und Druckartefakte verwenden weiterhin, was die Zeichnung
gespeichert hat: siehe [Was ein Export auslässt](#what-an-export-leaves-out). Formen
werden wie in Visio in der Farbe ihrer Ebenen gezeichnet; das Ändern dieser Farbe ist nicht
implementiert. Bei einer solchen Form
enthalten `style` und `text` die Farbe der Ebene. Ihre eigene Formatierung, etwa um sie mit
`format-shape` zurückzuschreiben, liefert `visioOwnPaint(shape)` aus `ooxml-core/visio/ui`.

## Add-in-Registerkarten im Menüband {#ribbon-add-in-tabs}

Ein Host kann nach Hilfe Registerkarten hinzufügen, so wie es ein Add-in in
Visio tut. `ribbonAddIns` ist eine Eigenschaft des Elements und eine Prop jedes
Framework-Bindings, und `office-ribbon-add-in` gehört zur Ereigniszuordnung:

```tsx
const tabs = [
	{
		id: 'reports',
		label: 'Reports',
		groups: [
			{
				label: 'Export',
				commands: [{ id: 'export', label: 'Export', icon: 'save', run: () => exportReport() }],
			},
		],
	},
];

<VisioViewer
	ribbonAddIns={tabs}
	events={{ 'office-ribbon-add-in': ({ tab, command }) => track(tab, command) }}
/>;
```

Vue nimmt `:ribbon-add-ins` entgegen und sendet `office-ribbon-add-in`; Angular
nimmt `[ribbonAddIns]` entgegen und hat die Ausgabe `(ribbonAddIn)`; das
Vanilla-Binding nimmt `mountViewer(host, { ribbonAddIns })` und
`viewer.update({ ribbonAddIns })` entgegen. Am Element selbst setzen Sie
`element.ribbonAddIns` und hören auf das DOM-Ereignis.

Ein Befehl führt seinen `run`-Callback aus und löst dann das Ereignis aus.
Lassen Sie die Prop weg, bleiben die aktuellen Registerkarten erhalten; ein
leeres Array entfernt sie. Wird ein gleichwertiger Deskriptor erneut übergeben,
wie es ein Framework bei jedem Rendern tut, bleiben die Panels erhalten und nur
die Callbacks werden ersetzt. Der Deskriptor (`RibbonAddInTab`, aus
`ooxml-core/ribbon`, auch von `ooxml-ui` und jedem Framework-Paket exportiert)
wird mit den Editoren für Word, Excel und PowerPoint geteilt. Eine
Registerkarte darf nicht die ID einer eingebauten Registerkarte verwenden
(`home`, `insert`, `design`, `data`, `process`, `review`, `view`, `help`).

## Anpassung {#customization}

`customization` nimmt ein einziges Objekt `VisioCustomization` entgegen, den gemeinsamen Vertrag von `ooxml-core/embedding`, den auch Word, Excel und PowerPoint verwenden. Es ist eine Eigenschaft des Elements und eine Prop (Input) jedes Framework-Bindings:

```tsx
const customization = {
	capabilities: { export: false, print: false, copy: false },
	backstage: {
		extraPages: [{ id: 'policies', label: 'Policies', render: 'acme-policies' }],
	},
	contextMenu: {
		extraCommands: [{ id: 'send', label: 'Send to chat', onSelect: ({ shapes }) => send(shapes) }],
	},
};

<VisioViewer customization={customization} />;
```

| Feld                        | Wirkung                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                |
| --------------------------- | ------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------ |
| `capabilities`              | `false` entfernt jeden Weg zur Fähigkeit (`VISIO_CAPABILITY_IDS`): `edit` (schreibgeschützt, was `canEdit` auch sagt), `open` (Neu, Öffnen), `save` (Speichern, Speichern unter), `export`, `print`, `share`, `settings` (Optionen), `copy` (Ausschneiden, Kopieren und ihre Tasten), `comment` (Neuer Kommentar, Kommentar hinzufügen) und `find` (Suchen, Ersetzen). Seiten des Datei-Reiters sowie Befehle des Menübands und der Menüs werden ausgeblendet, und die passenden Aktionen werden abgelehnt.                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| `ribbon.hiddenTabs`         | Native Registerkarten des Menübands, die entfernt werden (`VISIO_RIBBON_TAB_IDS`), kontextbezogene eingeschlossen. `file` entfernt die Registerkarte Datei und ihre Backstage in jeder Breite: Weder eine Zugriffstaste (Alt, F) noch ein anderer Weg in der Oberfläche öffnet sie, `openBackstage()` tut nichts, solange sie ausgeblendet ist, und eine offene Backstage schließt sich und gibt den Fokus an das Menüband zurück. Speichern über die Schnellzugriffsleiste, `storage` und `file-command` funktionieren weiter, sofern keine Fähigkeit sie entfernt. Eine ausgeblendete ausgewählte Registerkarte übergibt an die erste verbleibende; Host-Registerkarten (`ribbonAddIns`) sind nicht betroffen. Das Signatur-Abzeichen und die Meldungsleiste zeigen den Prüfstand weiterhin als Klartext, und „Was möchten Sie tun?“ lässt Befehle aus, die nur auf ausgeblendeten Registerkarten liegen. Änderungen wirken zur Laufzeit je Instanz. |
| `backstage.extraPages`      | Host-Seiten des Datei-Reiters `{ id, label, group?, order?, render }` nach den eingebauten Seiten ihrer Gruppe. `render` ist eine Mount-Funktion `(container, context) => cleanup \| { update, destroy }`, ein Custom-Element-Tag oder `{ element, properties }`. Sie wird beim ersten Anzeigen der Seite gemountet, erhält einen `VisioRegionContext` (`viewer`, `locale`, `canEdit`, `pageIndex`, `pageCount`, `close`) und wird abgebaut, wenn die Seite entfernt wird.                                                                                                                                                                                                                                                                                                                                                                                                                                                                             |
| `contextMenu.extraCommands` | Host-Befehle `{ id, label, icon?, group?, when?, disabled?, onSelect }` in den Form- und Seitenmenüs, oberhalb (`top`, Standard) oder unterhalb (`bottom`) der eingebauten Einträge. `onSelect` erhält einen `VisioMenuContext` (`target`, `pageIndex`, `pageId`, `shapes`). Beschriftungen werden wie angegeben angezeigt.                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                            |
| `activeContent`             | `{ fileOrigin?, linkedMacros?, activeX? }`: was der Host von den Makros und Steuerelementen einer Datei zulässt. `fileOrigin: 'internet'` blockiert ihre Makros: Die Meldungsleiste ist rot und bietet kein „Inhalt aktivieren“. Die Option aktiviert nie etwas, und `disable-macros` hat Vorrang. Siehe [Einbettungsleitfaden](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/embedding.md#macros-and-controls-in-files).                                                                                                                                                                                                                                                                                                                                                                                                                                                                                                               |

Das Objekt wird angewendet, sobald sich seine Identität ändert; halten Sie es daher stabil. Wie bei den anderen Props behält es bei einer partiellen Aktualisierung seinen aktuellen Wert, wenn Sie es weglassen; übergeben Sie `null`, um die Standardwerte wiederherzustellen. `edit: false` ist eine eigene Sperre neben `canEdit`, `readOnly` und einer Rolle `viewer` bei der Zusammenarbeit: Keine von ihnen hebt eine andere auf, und das Verlassen eines Raums lässt sie bestehen. Fähigkeiten sind eine Richtlinie der Oberfläche, kein Schutz des Dokuments. Das Ersetzen eingebauter Bereiche (der Dialog Optionen, die Bereiche) wird für Visio noch nicht angeboten. Alle Produkte nebeneinander sind im [Einbettungsleitfaden](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/embedding.md) abgebildet.

## Vom Host verwalteter Speicher und Dateibefehle {#host-owned-storage-and-file-commands}

Neu, Öffnen, Speichern und Teilen (die Backstage, die Schnellzugriffsleiste und Strg+N) lösen zuerst
das abbrechbare Ereignis `file-command` mit `{ command: 'new' | 'open' | 'save' | 'share' }` aus,
derselbe Vertrag wie bei Word und Excel. Rufen Sie `preventDefault()` auf dem DOM-Ereignis auf oder
geben Sie `false` aus dem Binding-Callback `events['file-command']` zurück, um den Befehl selbst zu
behandeln; der Viewer unternimmt dann nichts. Der Angular-Output `(fileCommand)` meldet den Befehl nur,
daher bricht ein Angular-Host über den Input `events` ab.

Beim Speichern oder Herunterladen einer Kopie sowie beim SVG-, PNG- oder PDF-Export über Datei
meldet der Viewer Fehler über `document-error` mit einem `Error` als Detail. Der Viewer zeigt
die Fehlermeldung an, sofern der Host das abbrechbare DOM-Ereignis nicht mit `preventDefault()`
selbst behandelt. Der Abbruch des Vorgangs ist kein Fehler.

`storage` (eine Eigenschaft des Elements und eine Prop jedes Bindings) nimmt ein `DocumentStorage` aus
`ooxml-core/embedding` entgegen. Ist es gesetzt:

- Speichern übergibt die Zeichnung an `storage.save(bytes, meta)`, statt eine Kopie herunterzuladen.
  `meta` ist `{ fileName, mimeType: 'application/vnd.ms-visio.drawing', reason: 'save' }`, wobei der
  Name der eigene Name der Zeichnung als `.vsdx` ist. Sobald der Aufruf abgeschlossen ist, gilt die
  Zeichnung als gespeichert; ein `{ fileName }`, mit dem er abschließt, wird zum Namen der Zeichnung.
  Eine Ablehnung wird als `document-error` gemeldet, und die Zeichnung bleibt geändert, samt ihrer
  AutoRecover-Kopie. Es läuft jeweils ein Speichern (ein Speichern während eines laufenden wird
  ignoriert), und eine Änderung während des Host-Speicherns hält die Zeichnung geändert und ihre
  AutoRecover-Kopie bestehen.
- Ein Befehl, den eine Capability entfernt hat (`save: false`, `open: false`), löst kein
  `file-command` aus und erreicht `storage` nie.
- Öffnen ruft `storage.open()` auf, wenn der Speicher es besitzt, statt der Dateiauswahl.
- AutoRecover hält seine Kopien über `readRecovery`, `writeRecovery` und `clearRecovery` (nach
  Dateiname geschlüsselt) statt in der IndexedDB-Datenbank des Viewers, wenn der Speicher alle drei
  bereitstellt. Eine Kopie wird angeboten, wenn eine Zeichnung dieses Namens geöffnet wird, und
  gelöscht, wenn sie gespeichert wird.

```tsx
<VisioViewer
	storage={{ save: (bytes, { fileName }) => myDrive.put(fileName, bytes) }}
	events={{ 'file-command': ({ command }) => command !== 'new' }}
/>
```

## Auf die Übernahme des Formtexts warten {#awaited-text-commit}

`commitTextEdit(): Promise<TextEditOutcome>` übernimmt den Text, der gerade in eine Form auf der
eingebundenen Zeichenfläche getippt wird, damit ein Speichern des Hosts ihn exportiert. Der Aufruf
wird erst aufgelöst, wenn die Bearbeitung des Entwurfs abgeschlossen ist. Ein Commit, den ein
Verlassen des Feldes oder Esc bereits gestartet hat, wird abgewartet und nicht wiederholt. Der
Ablauf steht unter [Speichern während der Text einer Form bearbeitet wird](building-blocks.md#saving-while-editing-text).

Verfügbarkeit:

| Oberfläche                                                                                     | Aufruf                        |
| ---------------------------------------------------------------------------------------------- | ----------------------------- |
| `ViewerController` (die React-Prop `handle` erhält ihn, und `viewer.controller` eines Handles) | `controller.commitTextEdit()` |
| Ergebnis von React `useViewerBuildingBlocks`                                                   | `commitTextEdit()`            |
| Ergebnis von Vue `useViewerBuildingBlocks`                                                     | `commitTextEdit()`            |
| Ergebnis von Solid und Svelte `createViewerBuildingBlocks`                                     | `commitTextEdit()`            |
| Angular `createViewerBuildingBlocks` (der Dienst `ViewerBuildingBlocks`)                       | `commitTextEdit()`            |
| Ergebnis von Vanilla `createViewerBuildingBlocks`                                              | `commitTextEdit()`            |

Die Zeichenfläche registriert ihren Committer bei `ViewerController.registerTextCommitter`; Hosts
rufen es nicht auf. `ViewerController.destroyed` ist nach `destroy()` `true`.

Die Typen werden zusammen mit `TextEditCommitter` von `ooxml-ui/visio` exportiert:

```ts
interface TextEditIdentity {
	readonly sourceGeneration: number;
	readonly documentGeneration: number;
	readonly pageId?: string;
	readonly shapeId?: string;
}

type TextEditOutcome =
	| (TextEditIdentity & { readonly status: 'committed'; readonly text: string })
	| (TextEditIdentity & { readonly status: 'unchanged'; readonly reason: 'no-draft' | 'same-text' })
	| (TextEditIdentity & {
			readonly status: 'refused';
			readonly reason: 'read-only' | 'rejected';
			readonly message: string;
			readonly text: string;
	  })
	| (TextEditIdentity & {
			readonly status: 'cancelled';
			readonly reason: 'stale-document' | 'superseded' | 'destroyed';
			readonly text?: string;
	  });
```

`sourceGeneration` ist die Generation der geladenen Quelle (die des Entwurfs, falls es einen gab),
`documentGeneration` die Generation des akzeptierten Dokuments zum Zeitpunkt der Entscheidung.
`pageId` und `shapeId` sind vorhanden, wenn ein Entwurf existierte.

| `status`    | `reason`         | Felder               | Wann es auftritt                                                                                                                                                                                                            |
| ----------- | ---------------- | -------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `committed` |                  | `text`               | Der Entwurf wurde als eine rückgängig machbare Bearbeitung über den üblichen Bearbeitungsweg übernommen, Prüfung und Rückgängig/Wiederholen bleiben unverändert.                                                            |
| `unchanged` | `no-draft`       |                      | Es war kein Entwurf offen oder keine Zeichenfläche eingebunden.                                                                                                                                                             |
| `unchanged` | `same-text`      |                      | Der Entwurf ist gleich dem Text der Form.                                                                                                                                                                                   |
| `refused`   | `read-only`      | `message`, `text`    | Die Zeichnung ist beim Commit schreibgeschützt oder wurde während eines offenen Entwurfs schreibgeschützt. `message` lautet „The drawing is read-only.“.                                                                    |
| `refused`   | `rejected`       | `message`, `text`    | Die Bearbeitung ist bei der Prüfung gescheitert. `message` ist die Meldung des Editors, `text` behält den Entwurf zur Wiederherstellung.                                                                                    |
| `cancelled` | `stale-document` | `text`               | Die geladene Quelle hat sich geändert, während der Entwurf offen war oder die Bearbeitung lief. Ein Entwurf, den ein Laden verworfen hat, wird einmal mit seiner alten `sourceGeneration` zurückgegeben und nie übernommen. |
| `cancelled` | `superseded`     | `text`               | Eine andere Bearbeitung hat diese während ihrer Ausführung ersetzt.                                                                                                                                                         |
| `cancelled` | `destroyed`      | `text` (mit Entwurf) | Der Controller wurde zerstört: Ein Aufruf auf einem zerstörten Controller liefert dies ohne `text`, ein laufender Entwurf wird mit seinem `text` abgebrochen.                                                               |

Nur bei `status` `committed` oder `unchanged` speichern:

```ts
const outcome = await controller.commitTextEdit();
if (outcome.status === 'refused') showError(outcome.message, outcome.text);
else if (outcome.status === 'cancelled') showError(`Not saved: ${outcome.reason}`, outcome.text);
else save(controller.exportVsdx().bytes);
```

## Statischer SVG-Export {#static-svg-export}

`exportPageSvg(model, pageIndex, { maxBytes, output, hairline, pictureLineWidth })` und das `exportSvg()` jedes
eingehängten bzw. nativen Handles liefern einen Snapshot der aktuellen Seite,
ohne Dokument, Auswahl oder Viewport zu ändern. Der Export umfasst unterstützte
Hintergründe, eingebettete Rasterressourcen und sichtbare Kompatibilitätshinweise
in Beschreibung und Metadaten des SVG. Der SVG-Export hat keine entfernten
Assets und keine automatischen Downloads. Die Demo lädt erst nach einem
ausdrücklichen Klick auf die Schaltfläche herunter.

Für eine Seite, die als Bild gezeichnet wird, gibt `hairline` die Breite eines Bildpixels in Zoll an: Keine durchgezogene Linie
ist dann dünner, wie in den PNG-Dateien von Visio. Ohne diese Angabe behalten Linien ihre gespeicherte Breite.
Zulässig ist eine Zahl von 1e-6 bis zur längeren Seite der Seite, alles andere löst einen Fehler aus. `renderPage`
nimmt `zoomed: true` von einem Host an, der die CSS-Eigenschaft `--vv-hairline` am SVG auf der Breite eines
Bildschirmpixels in Zoll hält; dünne Linien bleiben dann bei jedem Zoom einen Pixel breit: Eine Linie unter
eineinhalb Pixeln wird einen Pixel breit. Optional ist `--vv-pixel` dieser Pixel als CSS-Länge, für Bildschirme mit mehr
als einem Pixel je CSS-Pixel; ohne die Angabe gilt ein CSS-Pixel.

`pictureLineWidth` ist die kleinste Breite einer Linie in einer eingebetteten Metadatei, in Zoll bei der Größe, in der
das Bild gezeigt wird. Standard ist 0,25 pt (`0.25 / 72`); 0 behält die Breiten des Bildes, und bei einem größeren Wert
laufen die Linien kleiner, dichter Bilder ineinander. Auch `renderPage` nimmt die Option an. Ein Export, der damit
seine Obergrenze überschreiten würde, behält die Breiten der Bilder.

Die UTF-8-Obergrenze beträgt 16 MiB; Aufrufer können sie senken. Konservative
Vorabprüfungen können Inhalte ablehnen, deren spätere Serialisierung kleiner
wäre. Schriften werden nicht eingebettet, und Text und Layout bleiben
näherungsweise. Die physischen Seitenabmessungen bleiben erhalten; nachgelagerte
Rasterisierer müssen ihre Ausgabeabmessungen und Pixelfläche begrenzen, bevor
sie eine Bildfläche anlegen. Diese Funktion schreibt nur SVG; Datei > Exportieren im Viewer schreibt Bildseiten als PNG und PDF. Datei > Drucken zeigt eine Vorschau der aktuellen Seite und druckt diese eine Seite über einen versteckten Rahmen; Visios Druckkacheln und gespeicherte Druckereinstellungen werden nicht angewendet.

Was die meisten Shapes einer Seite gemeinsam haben (Attribute für Füllung, Linie und Schrift), steht einmal an der
Gruppe um die Seite, und ein Shape hat nur, was davon abweicht. Um Farbe oder Schrift eines Shapes im exportierten
SVG zu lesen, verwenden Sie `getComputedStyle` statt seiner Attribute.

### Was ein Export auslässt {#what-an-export-leaves-out}

Eine Ebene hat ein Kennzeichen für Sichtbar und eines für Drucken, und eine Form kann als `NonPrinting`
(nicht druckbare Form) markiert sein. Wie in Visio 16:

| `output`              | Verwendet von                       | Enthält                                                                    |
| --------------------- | ----------------------------------- | -------------------------------------------------------------------------- |
| `'screen'` (Standard) | SVG-Export, Miniaturansichten       | was angezeigt wird, unabhängig von den Druckkennzeichen                    |
| `'picture'`           | PNG-Export                          | was angezeigt und gedruckt wird                                            |
| `'print'`             | Drucken, `createPrintSnapshot`, PDF | was gedruckt wird, auch wenn seine Ebenen es auf dem Bildschirm ausblenden |

Eine Form wird gedruckt, solange eine ihrer Ebenen gedruckt wird. Die Ebenen einer Gruppe lassen nur aus,
was die Gruppe selbst zeichnet; ihre Mitglieder folgen den eigenen. Eine als `NonPrinting` markierte Gruppe
wird mit ihren Mitgliedern ausgelassen.

Optionale sekundäre Pixeltests unter Linux laufen nach dem Build mit
`node scripts/test-svg-rasterization.mjs`, mit dem System-Python 3,
librsvg/Cairo und der nativen Canvas-Abhängigkeit des Kerns. Diese Prüfungen
sind von der Validierung im Browser oder mit Microsoft Visio getrennt.

## Artefakte für Zeichnungsseiten vorbereiten {#prepare-drawing-page-artifacts}

`createPrintSnapshot(model, { pageIndices: [0, 2] })` erhält die ausdrücklich
angegebene Seitenreihenfolge und liefert tief eingefrorene, getrennte
SVG-Datensätze mit Zeichnungsabmessungen und allen Export-Diagnosen. Das
`createPrintSnapshot()` jedes eingehängten bzw. nativen Handles erfasst dessen
aktuelle Seite. Es lehnt einen Dokumentwechsel während der Vorbereitung ab, ohne
den Ansichtszustand zu ändern. Es gibt keine Frames, Dialoge, Downloads oder
Druckerbefehle.

Der Snapshot nutzt die gespeicherte Anzeigedarstellung und enthält, was gedruckt wird: Die
Druckkennzeichen der Ebenen und `NonPrinting` werden angewendet (siehe
[Was ein Export auslässt](#what-an-export-leaves-out)). Gespeicherte Druckereinstellungen
werden nicht angewendet; Zeichnungsabmessungen sind weder Papierformat noch Druckmaßstab.
Das Ergebnis nennt diese Einschränkungen. Schutzmechanismen begrenzen die
gewählten Seiten, aggregierte Bytes, wiederholte Hintergründe, Rasterabmessungen,
Text- und Pfadarbeit sowie wiederholte Validierung des gesamten Modells.
Aufrufer können die Limits senken. Getrennte SVGs müssen isoliert bleiben, weil
sich ihre internen Ressourcen-IDs wiederholen können. Dies ist die Vorbereitung
eines künftigen Druck-Workflows, keine native Visio-Druckunterstützung.

## Suchen und Ersetzen mit Geltungsbereich {#scoped-find-and-replace}

Start > Suchen > Ersetzen und Strg+H öffnen die gemeinsamen Ersetzen-Steuerelemente.
Weitersuchen, Zurück, Ersetzen und Alle ersetzen verwenden vollständige,
literale, groß- und kleinschreibungsabhängige Vorkommen. Die Geltungsbereiche
sind Auswahl, Aktuelle Seite und Alle Seiten. Die Auswahl umfasst ausgewählte
Gruppen-Teilbäume in der Reihenfolge von Auswahl bzw. Quelle, wobei sich
überlappende Ziele dedupliziert werden. Seitenbereiche verwenden die gespeicherte
Quellreihenfolge, einschließlich ausgeblendeten Quelltexts. Die Navigation
springt am Ende an den Anfang und wählt nach Möglichkeit ein sichtbares Ziel aus.
„Groß-/Kleinschreibung beachten“ ist aktiviert und derzeit fest; ganze Wörter,
Groß-/Kleinschreibungs-Faltung und spezielle Suchcodes sind nicht implementiert.
Diese Regeln für Geltungsbereich und Durchlauf sind begrenzte Anwendungsrichtlinien
und keine Aussage über die Gleichwertigkeit mit dem nativen Suchdialog.

Jedes native Binding stellt denselben `controller` bereit: Hosts können
`captureTextReplaceToken(scope)`, `getTextReplaceOccurrences(token, query)`,
`selectTextReplaceOccurrence(token, occurrence, query)`,
`planTextReplacement(token, { query, replacement, mode, current? })` und
`applyTextReplacePlan(plan, token)` verwenden. Navigation und Anwendung liefern
ein neues opakes Token. Behalten Sie dieses Token, um beim Wechsel zwischen
Treffern den ursprünglich ausgewählten Geltungsbereich zu bewahren. Manuelle
Änderungen von Auswahl oder Seite, das Ersetzen der Quelle oder eine andere
Operation machen frühere Tokens ungültig. `cancelTextReplace(token)` bricht nur
die aktive Anwendung dieses Tokens ab; neuere, unabhängige Bearbeitungen laufen
weiter. Pläne und Tokens gehören ihrem Controller und können nicht gefälscht
oder über Instanzen hinweg wiederverwendet werden.

Das Ersetzen nutzt eine atomare Quellbearbeitung und eine Rückgängig-Kante,
auch bei seitenübergreifender Ergebnisnavigation. Die nativen Ereignisse
`document-change`, `selection-change` und `shape-select` bleiben über die
Framework-Callbacks verfügbar. „Alle ersetzen“ erhält die Auswahl; das Ersetzen
des aktuellen Vorkommens springt zum nächsten. Ein Ersetzen durch denselben Text
erhält die exakten Quellbytes und fügt dem Verlauf nichts hinzu, navigiert aber
weiterhin. Nicht unterstützter passender Rich Text, Text mit Feldern,
geschützter oder abhängiger Text lehnt den gesamten Stapel
ab. Der Entwurf zeigt den Fehler an und bleibt bearbeitbar. Das Schließen der
Steuerelemente oder ein Wechsel der Absicht bricht die ausstehende Operation ab.

## Experimentelle lokale Nur-Text-Bearbeitung {#experimental-local-plain-text-editing}

Bleibt experimentell. Es fehlen: das native Wiederöffnen der von Visio gespeicherten Referenz über COM (die Prüfung hing am 2026-10-09), Nachweise am Referenzkorpus, Rich Text und Felder, die abgelehnt werden.

Nach `load(bytesOrBlob)` wählen Sie eine lokale Form aus und nutzen die
gemeinsamen Textsteuerelemente, oder Sie rufen `replacePlainText(pageId, shapeId, text)`
an einem beliebigen eingehängten bzw. nativen Handle auf. `undo()` und `redo()`
nutzen den begrenzten Dokumentverlauf; `cancelEdit()` bricht ausstehende Arbeit
ab. Alle sechs Adapter leiten dieselben Methoden und das Ereignis
`document-change` weiter, dessen Detail `{ document, dirty, kind }` ist (kind `edit`, `undo` oder `redo` sowie `remote` und `save`; siehe oben).
Prüfen Sie `controller.state.edit` auf Quellverfügbarkeit, Beschäftigt- und Geändert-Status, Verfügbarkeit von Rückgängig/Wiederholen, Kürzung des Verlaufs, Fehler und Diagnosen.

Quellbasierte VSDX-Dokumente, die der Viewer geladen oder erstellt hat, lassen
sich bearbeiten oder als VSDX exportieren.
Importe des binären VSD v11 nutzen den veröffentlichten ole2-Codec über
ooxml-core: Unterstützte explizite Seiten- und Formtransformationen,
Verschiebe- und Liniengeometrie sowie Nur-Text werden mit diagnostizierten
Ersatzstilen als Vorschau dargestellt. Die ursprünglichen Legacy-Bytes bleiben
privat erhalten; Bearbeitung, Rückgängig/Wiederholen und VSDX-Export sind für
Legacy-Quellen deaktiviert. Frühere Binärversionen, Gruppen und Master,
komplexe Geometrie, Schablonen, Vorlagen und makroaktivierte Formate bleiben
nicht unterstützt. Die Zuweisung eines Modells mit `document` liefert keine
bearbeitbaren Paketbytes. Die Kern-Validierung lehnt nicht unterstützten
Rich Text, Felder, signierte Pakete und makroaktivierte
Inhalte ab. XML- und Paketbearbeitungen laufen in einem isolierten Worker;
Framework-Wrapper implementieren keine Formatlogik. Nur-Text-Bearbeitungen
verweigern betroffene oder unbekannte textabhängige Formel-Caches, statt sie
veraltet zu belassen, und beachten den effektiven Schutz `LockTextEdit`. Der
logische VSDX-Text schließt den gespeicherten abschließenden Absatzmarker aus,
behält aber beabsichtigte nachgestellte LF-Zeichen und leere Absätze bei. Die
Textsemantik des Legacy-VSD bleibt unverändert. Die Bearbeitung von Rich-Text-Inhalten
bleibt nicht unterstützt.

`exportVsdx()` liefert `{ bytes, dirty, diagnostics }` für eine ausdrücklich
heruntergeladene Kopie. Es überschreibt die Quelldatei nicht, lädt sie nicht
hoch und behauptet keine native Round-Trip-Treue. Die gemeinsame Oberfläche
lädt erst nach der ausdrücklichen Aktion des Benutzers herunter. Der Verlauf
ist begrenzt und kann ältere Rückgängig-Zustände verwerfen, was
`historyTruncated` meldet. Das Ersetzen von Nur-Text bleibt auf die oben
zugelassene Teilmenge beschränkt. Für die folgenden Formatierungs- und
Geometrieoperationen gelten eigene Zulassungsregeln. Die Nachweise zum nativen
Wiederöffnen decken bestimmte aufgezeichnete Fälle ab und stehen im
[Verifikationsprotokoll](/verification); sie belegen keine allgemeine Treue.

Solange ein Makro der Zeichnung läuft, löst `exportVsdx()` des Viewers einen Fehler
aus, weil das Makro vielleicht erst die Hälfte seiner Änderungen vorgenommen hat;
`await saveDrawing()` wartet auf sein Ende. `viewer.controller.exportVsdx()` weiß
nichts von Makros und liefert immer die Zeichnung, wie sie gerade ist.

## Formatierung und Anordnung {#experimental-formatting-and-arrangement}

Stabiler Umfang: die Befehle `format-text`, `format-shape` und `reorder-shape` für gewöhnliche lokale Blattformen und für Master-Instanzen mit einer einzigen Form, wie unten aufgeführt. Native Nachweise: Visio 16.0 öffnete jedes aufgezeichnete Ergebnis ohne Reparatur, las jede zwischengespeicherte Zelle zurück, berechnete die Formeln neu und speicherte eine Kopie (`evidence/native-edit-families-full-2026-10-29.json`, Fälle `formatting`, `arrangement`, `master-instance-format`, `master-instance-arrange`; [Verifikationsprotokoll](/verification)). Grenzen: eine Visio-Version und ein Rechner, kein Pixelvergleich mit Visio-Renderings, Gruppen, Ebenen und verklebte Verbinder außerhalb des Zulassungsumfangs von Ausrichten und Position. Alles außerhalb des aufgeführten Umfangs wird abgelehnt und niemals angenähert. Die Form dieser Befehle ist durch `src/core/visio/public-surface.test.ts` und die Typen `VisioEdit` unter der [Stabilitätsrichtlinie](../../project/stability.md) festgelegt.

Das Menüband Start und `applyEdits()` teilen sich die Befehle `format-text`,
`format-shape` und `reorder-shape`. Die Textformatierung umfasst gespeicherte
Schriftfamilien, Punktgröße, Fett/Kursiv/Unterstrichen/Durchgestrichen, Farbe,
Aufzählungszeichen, Einzug sowie horizontale und vertikale Ausrichtung. Die
Formformatierung umfasst Volltonfüllung sowie Linienfarbe und -stärke,
Linienmuster 0-23, Füllmuster 0-24, Hintergrundfarbe und Transparenz. Die
Formatierung erfordert gewöhnliche lokale Blattformen. Die Textformatierung der
gesamten Form aktualisiert jede effektive Zeichen- bzw. Absatzzeile und erhält
dabei Laufmarker, Text, nicht betroffene Stilbits und unterstützte
zwischengespeicherte Felder. Zeichen- und Absatzformatierung haben getrennte
Quellzulassungen; die vertikale Ausrichtung schreibt keinen der beiden
Abschnitte um. Geschützte oder mehrdeutige Zeilen und betroffene
Formelabhängigkeiten lehnen die gesamte Transaktion ab. Das Vergrößern und
Verkleinern der Schriftgröße erfordert eine einheitliche Größe; die
Größenauswahl kann eine Auswahl mit gemischten Größen festlegen. Lokale
Zellen `F="Inh"` für Zeichen und Absatz sind bearbeitbar, wenn sich ihr Vorfahr
und der zwischengespeicherte Wert bzw. die Einheiten belegen lassen. Eine
Delegation ohne Cache erfordert einen echten Vorfahren; eine ausdrückliche
Formatierungswahl erzeugt eine lokale Überschreibung, auch wenn der Wert
unverändert ist. Geerbte Schutz- und Transformationszellen der obersten Ebene
bleiben geschützt. Schriften müssen bereits in der Quellzeichnung vorhanden sein.
Die Stapelbefehle unterstützen Ganz nach vorn/hinten sowie Eine Ebene nach
vorn/hinten für eine gewöhnliche Form der obersten Ebene im Anzeigeband null.

`format-shape` akzeptiert `linePattern`, `fillPattern`, `fillBackgroundColor`
(`'#RRGGBB'`), `lineTransparency` und `fillTransparency` (Prozent von 0 bis 100).
Die Transparenz wird in Halbprozentschritten gerundet, wobei Gleichstände
aufgerundet werden. Die Füllungstransparenz setzt Vorder- und Hintergrund
gemeinsam. Muster 0 bedeutet keine Farbe; Muster 1 ist Vollton. Ein explizites
`linePattern: 1` aktiviert eine Kontur unabhängig von der Linienfarbe. Ein
explizites Füllmuster überschreibt das durch `fillColor` implizierte
Vollton-Muster; `fillColor: 'none'` mit einem Füllmuster ungleich null wird
abgelehnt. Eine aktive Verlaufstransparenz erfordert das ausdrückliche Ersetzen
der Füllung, während gewöhnliche geerbte Volltonfüllungen aus dem Design
unterstützt werden.

Das gemeinsame Linienmenü bietet „Keine Linie“ und die eingebauten Muster. Die
Einträge „Weitere Optionen“ beider Farbmenüs und das Kontextmenü der Form öffnen
den Aufgabenbereich „Form formatieren“, der jede Änderung sofort als eine
Auswahltransaktion anwendet. Gemischte Quellwerte erscheinen leer, bis sie
geändert werden. `fillColorTheme`, `lineColorTheme` und (bei `format-text`)
`fontColorTheme` benennen das Farbfeld aus den Designfarben, aus dem eine Farbe
stammt, sodass sie als Design-Formel von Visio gespeichert wird; `beginArrow`,
`endArrow`, `beginArrowSize`, `endArrowSize`, `lineCap` und `rounding` legen
Linienenden, Linienabschluss und Eckenrundung fest. Alle sechs nativen Bindings
nutzen das bestehende `applyEdits()` und die reaktiven Dokument- und
Auswahlereignisse; es wird keine frameworkspezifische Farb-Engine hinzugefügt.
`visioShapeFormattingState(shapes)` liefert aggregierte Farbwerte der Quelle für
eigene Steuerelemente. Diese Werte sind von den Deckkraft-Multiplikatoren für
Verläufe und Kacheln getrennt.

Sechs Ausrichten-Befehle richten sich an der zuerst ausgewählten Form aus. Die
Position sorgt bei drei oder mehr Formen für gleichmäßige horizontale und
vertikale Kantenabstände. Der Kern-Helfer
`visioArrangeCommands(page, selectedIds, action)` erzeugt atomare Bearbeitungen
für Hosts mit eigenen Steuerelementen. Er misst gedrehte Breiten- und Höhenboxen,
ordnet die Verteilung nach Mittelpunkten und erhält bei Gleichstand die
Auswahlreihenfolge. Gruppen, Master, Ebenen und verklebte Verbinder liegen
außerhalb seines Zulassungsbereichs. Diese Aktionen teilen sich Verlauf,
Beibehaltung der Auswahl und VSDX-Download bzw. -Wiederöffnen mit anderen
Bearbeitungen.

## Duplizieren {#experimental-duplication}

Stabiler Umfang: `duplicate-shapes` für gewöhnliche lokale 2D-Blätter, Master-Instanzen, Linien und Verbinder sowie eine Form, an die Verbinder verklebt sind. Ein Verbinder-Master mit einer einzigen Wurzel behält seine Geometrie und seine Unterformen. Kopien, die einen dynamischen Verbinder kreuzen, erhalten die Sprungstellen der Seite. Die rechtwinklige Kreuzung ist in `src/core/visio/__fixtures__/native-connector-copy-drop.json` festgehalten. Parallele und deckungsgleiche Verläufe können sich weiterhin vom Layout von Visio unterscheiden. Der Befehl wendet den mitgelieferten Versatz an, auch für einen einzelnen verklebten dynamischen Verbinder. Lokal gezeichnete Gruppen, gezeichnete Formen auf Ebenen, fremde Inhalte und ein Verbinder, der mit seinem Klebeziel ausgewählt ist, bleiben außerhalb des Duplizierens.

**Verklebung.** Wie bei Visio behält eine Kopie einer verklebten Linie ihre Endpunkte und verliert ihre Verklebung: Es werden keine Connect-Zeilen geschrieben, Endformeln werden zu einfachen Werten (ein Schablonen-Verbinder behält seine `_WALKGLUE`-Formeln, und seine Auslöser nennen das eigene Blatt der Kopie). Das Kopieren einer Form, an die Verbinder verklebt sind, lässt die Verbinder beim Original. Das Verschieben oder Ändern der Größe einer verklebten Form folgt ihren Verbindern (das Wandern der Verklebung bei rechtwinkligen dynamischen Verbindern von Visio, Punktverklebung bei gezeichneten Linien); Formen ohne Verbindungspunkte lassen den Verbinder entlang der gemeinsamen Ausdehnung schweben, wie Visio es tut.

`duplicateSelection(): Promise<void>` am Controller und an jedem eingehängten
bzw. nativen Handle dupliziert zugelassene ausgewählte Formen der aktuellen
Seite. Das Einfügen-Menü auf der Registerkarte Start, das Kontextmenü der Form,
„Was möchten Sie tun?“ und Strg+D rufen dieselbe Methode auf. Texteingabefelder
behalten ihr natives Tastaturverhalten. Duplizieren verwendet nicht die
Systemzwischenablage.

Der Kern-Helfer `visioDuplicateCommand(page, selectedIds)` erzeugt einen
Quellbefehl `duplicate-shapes` mit neuen seitenlokalen IDs. Kopien behalten
Quell-XML, gemischten Text und Stapelreihenfolge, erhalten neue Namen ohne
kopierte eindeutige IDs und werden 0,33 Zeichnungszoll nach rechts und nach unten
verschoben. Die Quellvalidierung prüft außerdem mehrdeutige Identitäten und
nicht unterstützte Abhängigkeiten. Pin-Schutz und betroffene Formel-Caches werden
geprüft, bevor eine Quelländerung angenommen wird.

Die entstandenen Kopien werden in einem einzigen atomaren Verlaufsschritt zur
Auswahl. Rückgängig stellt die ursprüngliche Auswahl wieder her, und Wiederholen
stellt die Kopien wieder her, sofern keine neuere Auswahl- oder Seitenaktion sie
ersetzt. Fehlgeschlagene, abgebrochene oder ersetzte Vorgänge können Quellbytes
oder die Auswahl nicht teilweise ändern. Die gewöhnlichen Ereignisse
`selection-change` und `document-change` machen das angenommene Ergebnis für den
nativen Zustand des Frameworks sichtbar.

## Formen-Zwischenablage {#shape-clipboard}

Stabiler Umfang: `captureVisioClipboard`, `serializeVisioClipboard`, `deserializeVisioClipboard`, `paste-shapes` und `visioPasteCommand` mit dem versionierten `text/plain`-Übertragungsformat `OOXML-VISIO-SHAPES/1`. Nativer Nachweis: Visio 16.0 Build 20625 öffnete, prüfte, speicherte und öffnete erneut `clipboard-repeated-paste`, `clipboard-cross-document` und `clipboard-scaled-page` (Zeichnungsmaßstab 2:1) ohne Reparatur ([Verifikationsprotokoll](../verification.md)). Grenzen: Einfügen über Maßstäbe hinweg, nicht übereinstimmende Dokumentressourcen oder Seiteneinstellungen, native Systemzwischenablage-Formate von Microsoft Visio und „Inhalte einfügen“ bleiben außerhalb des zugelassenen Umfangs und werden sauber abgelehnt.

Jeder eingehängte bzw. native Handle stellt `copySelection()`, `cutSelection()` und
`pasteSelection()` bereit, die jeweils `Promise<void>` zurückgeben. Rufen Sie sie aus einer
Benutzergeste auf, damit der Browser den Zugriff auf die Zwischenablage gewährt.
Start, Kontextmenüs, „Was möchten Sie tun?“ und Strg/Meta+C, X und V verwenden
denselben gemeinsamen Adapter. Texteingabefelder behalten das native Verhalten der
Zwischenablage. Fehler der Zwischenablage erscheinen im Viewer, ohne Quellbytes, Verlauf
oder Auswahl zu ändern. Ausschneiden schreibt zuerst in die Zwischenablage, bevor gelöscht wird;
verhindert der Schutz das Löschen, bleiben die kopierten Formen in der Zwischenablage, und der
Viewer meldet, dass sie nicht ausgeschnitten werden konnten.

Die Nutzlast ist `text/plain` mit begrenzter Größe und der Markierung `OOXML-VISIO-SHAPES/1`. Sie
enthält das erfasste Form-XML und den nötigen Quellkontext, sodass das Bearbeiten oder Ausschneiden
der Originale den kopierten Inhalt nicht ungültig macht. Das Einfügen liest immer die aktuelle
Systemzwischenablage; es verwendet nicht stillschweigend eine interne frühere Kopie wieder.
Native Zwischenablage-Formate von Microsoft Visio, beliebiger Text, Bilder und „Inhalte einfügen“ (Spezial)
werden nicht unterstützt. Eingefügte Formen erhalten neue IDs und Namen sowie einen Versatz
von 0,33 Zeichnungszoll nach rechts und nach unten. Wiederholtes Einfügen verwendet denselben
Versatz; eine native Einfüge-Kaskade und die Platzierung über Seiten hinweg sind nicht belegt.

Der erste unterstützte Umfang sind gewöhnliche lokale, nicht verklebte 2D-Blätter mit
passenden Schrift-, Stil- und Designdefinitionen des Dokuments sowie den Seiteneinstellungen,
der Ordinalzahl, dem Hintergrundkontext und dem Zeichnungsverhältnis. Verweise müssen innerhalb
der kopierten Auswahl bleiben. Gruppen, Master, Ebenen, fremde Inhalte, Fragmente mit Beziehungen,
nicht unterstützte Formeln und der Import von Ressourcen bleiben abgelehnt. Der Kern prüft die
gesamte Nutzlast, bevor eine atomare Quellbearbeitung erfolgt. Das Einfügen wählt seine Kopien aus
und teilt sich den begrenzten Verlauf und die Auswahlregeln des Duplizierens.

`controller.state.clipboard` stellt unveränderliche Zustände `ready`, `preparing` und `error` über die
bestehende reaktive Abonnierung jedes Frameworks bereit. Die Erfassung der Quelle läuft in einem
abbrechbaren Worker und wird durch Änderungen an Auswahl, Seite, Sichtbarkeit oder Dokument ungültig.
Hosts mit eigenem Transportweg für die Zwischenablage können am Controller `captureClipboardToken()`,
`prepareClipboardSelection(token)`, `getPreparedClipboard(token)`, `cutPreparedSelection(token)` und
`pasteClipboardText(text, token)` verwenden. Tokens weisen veraltete Aktionen zurück.
Der DOM-freie Kern exportiert `captureVisioClipboard`, `serializeVisioClipboard`,
`deserializeVisioClipboard`, die Bearbeitung `paste-shapes` und den Befehlsersteller
`visioPasteCommand(page, clipboard, offset?)`.

## Geometriebearbeitung {#experimental-geometry-editing}

Stabiler Umfang: Erstellen, Verschieben, Größe ändern (mit Anker), Drehen, Spiegeln, Endpunkte von Linien und sicheres Löschen auf lokalen Formen, Master-Instanzen mit einer einzigen Form, Gruppen (Größe ändern mit Anker, Drehen) sowie verklebte Formen mit ihren Verbindern. Native Nachweise: die Fälle `geometry-*`, `multi-selection-resize`, `group-resize`, `master-instance-move`, `master-instance-resize`, `glue-move-*`, `glue-resize-target`, `glue-delete-line` sowie die Befunde zum Löschen `evidence/native-delete-freeze-2026-10-29.json` und `native-delete-error-2026-10-29.json` (Visio friert eine Zelle, die eine gelöschte Form gelesen hat, auf ihr letztes Ergebnis ein; der Kern tut dasselbe). Grenzen: Formeln, die der Kern nicht auswerten kann, lehnen eine Bearbeitung nur ab, wenn die Bearbeitung sie erreicht; das Routing von Verbindern ist die in den Nachweisen festgehaltene Teilmenge des Verklebens, nicht der Router von Visio, und vertikale schwebende Ausrichtung und nicht aufgeführte Layouts sind ungeprüft; eine Visio-Version.

Die gemeinsamen Geometriesteuerelemente bieten Rechteck erstellen, Verschieben, Größe ändern und
sicheres Löschen. Jeder native bzw. eingehängte Framework-Handle leitet außerdem
`applyEdits(edits: readonly VisioEdit[])` für einen atomaren Stapel über denselben Worker, Verlauf
und Abbruchpfad weiter.

Menüband Start > Textwerkzeug und Einfügen > Textfeld verwenden denselben gemeinsamen Entwurf
für ein Textfeld mit fester Größe. Ziehen Sie auf eine leere Stelle der Seite, geben Sie Klartext ein
und verwenden Sie dann „Textfeld hinzufügen“ oder Strg/Meta+Eingabe; Escape bricht ihn ab. Leere
Entwürfe erzeugen keine Quellformen; beabsichtigte Leerzeichen und Zeilenumbrüche bleiben erhalten.
Ein Klick auf eine vorhandene Form mit dem Textwerkzeug wählt sie aus und zeigt die vorhandenen
Steuerelemente zur Textbearbeitung. Das Zeichnen von Rechteck, Ellipse und Linie nutzt denselben
abgesicherten Erstellungsablauf. Ihre interne Transaktion des Controllers erfasst vor dem Zeichnen
Quelle, Seite, geordnete Auswahl, Zoom und die Absicht zur Sichtbarkeit, prüft diese Absicht vor der
Annahme der Quelle und wählt die erstellten Formen im selben Verlaufsschritt aus. Eine neuere Absicht
oder das Verwerfen ersetzt eine ausstehende Erstellung. Interne Erstellungs-Tokens sind keine
zusätzliche API der nativen Bindings.

Alle sechs öffentlichen Handles akzeptieren den neuen gewöhnlichen Befehl über `applyEdits()`:

```ts
await handle.applyEdits([
	{
		type: 'create-text-box',
		pageId: '0',
		shapeId: '10',
		x: 4,
		y: 5,
		width: 3,
		height: 2,
		text: 'Text with an intentional trailing blank paragraph\n',
	},
]);
```

Text ist erforderlich. Der gespeicherte Standardstil für Text liefert die anfängliche Zeichenformatierung.
Ausdrückliches `FillPattern=0` und `LinePattern=0` machen das neue Feld ohne Farbfläche; das Ändern
allein der Linienfarbe aktiviert keine Kontur. Das Erstellen mit fester Größe legt keine nativen
Standardwerte des GUI-Textwerkzeugs, keine automatische Textgrößenanpassung und keine Bearbeitung von
Rich-Text-Inhalten fest. Das generische `applyEdits()` behält sein bestehendes Auswahlverhalten; das
gemeinsame Zeichenwerkzeug bestimmt die Auswahl der erstellten Form. Die nativen Nachweise decken 24
gespeicherte Fälle mit fester Feldgröße bei drei Zeichnungsmaßstäben ab, mit Standardstilen und
eigenen Stilen Nur Text/Arial 18 pt, wobei die Ausgaben des Kerns in Visio wieder geöffnet wurden.
Diese Fälle mit gespeichertem Stil messen keine interaktiven GUI-Standardwerte; siehe das
[Verifikationsprotokoll](/verification).

Einfügen > Neue Seite läuft über den bestehenden quellgestützten Befehl zum Einfügen einer Seite und
wählt danach die neue Seite aus. Er teilt sich das Verhalten der Seitenleiste beim Einfügen,
Rückgängig/Wiederholen und die Zulassung der Quelle; dies fügt keine auf Schablonen gestützte
Seitenerstellung hinzu.

```ts
await handle.applyEdits([
	{
		type: 'create-rectangle',
		pageId: '0',
		shapeId: '9',
		x: 4,
		y: 5,
		width: 3,
		height: 2,
		text: 'New shape',
	},
	{ type: 'move-shape', pageId: '0', shapeId: '1', x: 6, y: 7 },
]);
```

Koordinaten sind Positionen des Drehpunkts in Zeichnungszoll mit Ursprung unten links und
Richtung nach oben. Beim Ändern der Größe bleibt der Drehpunkt fest, sofern der Befehl nicht
`anchor: { x, y }` enthält. Jede Ankerkoordinate ist `0`, `0.5` oder `1` und kennzeichnet den
festen Punkt in den normalisierten, nach oben gerichteten lokalen Breiten- und Höhengrenzen der
Form. `{ x: 0, y: 0 }` hält zum Beispiel die lokale untere linke Ecke fest. Das Ändern der Größe
mit Anker hat einen eigenen Quellnachweis für lokale Pins, betroffene Caches sowie feste
Dreh- und Spiegelwerte. IDs sind explizit. Bestehende zugelassene lokale 2D-Formen der obersten
Ebene können bearbeitet werden, auch Formen, die aus anderen Erzeugern importiert wurden. Der Kern
wertet unterstützte betroffene numerische ShapeSheet-Abhängigkeiten aus und bewahrt unberührte
ZIP-Nutzlasten. Der Viewer verändert das XML nie selbst.

Dies ist ein eng zugelassener Teilbereich. Master, Gruppen und fremde Formen,
Verbinder und Verklebung, unsicherer Schutz oder unsichere Umleitung, nicht
unterstützte betroffene Formeln, mehrdeutige Paketabhängigkeiten und das Löschen
einer referenzierten Form schlagen mit einem sichtbaren Fehler fehl. Relative
Liniengeometrie skaliert; absolute Liniengeometrie benötigt eine unterstützte
Maßabhängigkeit. Siehe den Kern
[`src/core/visio/README.md`](https://github.com/ChristopherVR/ooxml/blob/main/src/core/visio/README.md)
für den Befehlsvertrag, numerische Grenzen, Ausschlussgründe und die nächsten Erweiterungen.
Das [Funktionsverzeichnis](/de/parity) hält den aktuell zugelassenen Umfang fest, der jetzt
auch begrenzte primitive Verschiebungen von Master-Instanzen mit ausdrücklichen lokalen Pins
umfasst.

Generierte bzw. importierte einfache Formtests und ein lokaler Chrome-Ablauf bestehen. Die 19
akzeptierten öffentlichen Korpus-Diagramme lassen derzeit null Geometriebearbeitungen zu, weil sich
der Bereich nicht seitenfremder Abhängigkeiten noch nicht unabhängig belegen lässt. Dreizehn haben
außerdem keine geeignete lokale Form. Praktische Bearbeitungsabdeckung für diesen Korpus bleibt
blockiert; die nächste Arbeit ist ein eng gefasster Abhängigkeitsgraph für Paket, Master und Design
mit der Bearbeitung von Master-Instanzen, gefolgt vom Routing verklebter Endpunkte. Das native
Wiederöffnen wurde inzwischen für die konkreten Aufzeichnungen zu Formatierung und Anordnung im
[Verifikationsprotokoll](/verification) verifiziert; die allgemeine Treue bleibt unverifiziert.
