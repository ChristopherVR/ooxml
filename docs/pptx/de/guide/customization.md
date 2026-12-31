---
title: Oberfläche anpassen
description: Blenden Sie jeden Teil der Viewer-Oberfläche per Code aus, sperren, belegen neu oder ersetzen ihn - Menüband-Registerkarten und -Schaltflächen, Seiten, Abschnitte und Einstellungen unter Datei > Optionen, die Registerkarte Datei, Kontextmenüs, Tastenkürzel, Bereiche, Funktionen, Dialoge und Fähigkeiten, oder tauschen Sie den Einstellungsdialog, den Inspektor, die Bereiche und die Datei-Seiten gegen Ihre eigene Oberfläche aus - mit einem einzigen frameworkneutralen Objekt, das in React, Vue, Angular, Svelte und Vanilla JS gleich funktioniert.
---

# Oberfläche anpassen {#ui-customization}

Setzen Sie die Viewer-Option `inspectorInitiallyOpen` auf `false`, damit der
Eigenschaften-Inspektor zunächst geschlossen ist. Die Schaltfläche für den Bereich
und die Dialogstarter der Menüband-Gruppen können ihn weiterhin öffnen. Lassen Sie
die Option weg, um den Desktop- bzw. Mobil-Standard der Bindung beizubehalten;
spätere Änderungen an dieser Anfangsoption setzen den Bereichszustand des
Benutzers nicht zurück.

Blenden Sie einzelne Inspektor-Karten ohne Auswahl mit der gemeinsamen
Anpassung aus:

```ts
const customization: ViewerCustomization = {
	inspector: { hiddenCards: ['presentation', 'theme', 'themeOverride', 'slideSize'] },
};
```

Die Karten-IDs lauten `presentation`, `theme`, `themeOverride`, `slideSize`,
`slideTransition`, `notesHandout`, `document`, `tags`, `slide`, `slideBackground`
und `templateBackground`. Jede ID blendet die Karte überall dort aus, wo die
Bindung sie bereitstellt. `updateCustomization({ inspector: { hiddenCards: [] } })`
stellt die Karten live wieder her. Die Sichtbarkeit der Karten gilt je Viewer,
unabhängig vom Öffnen und Schließen des Inspektors.

Die Registerkarte Eigenschaften ist ein Formatbereich mit einklappbaren
Abschnitten, die zur Auswahl passen (Schriftart und Absatz für ein Textfeld,
Füllung und Kontur für eine Form, Bild, Tabelle, Diagramm, Anordnen, Größe und
Position, ...). Blenden Sie Abschnitte mit `inspector.hiddenSections` aus und
verschieben Sie Abschnitte mit `inspector.sectionOrder` an den Anfang; die Tabulatortaste
folgt dieser Reihenfolge:

```ts
const customization: ViewerCustomization = {
	inspector: { hiddenSections: ['effects'], sectionOrder: ['sizePosition'] },
};
```

Die Abschnitts-IDs lauten `slide`, `font`, `paragraph`, `picture`, `table`, `chart`,
`smartArt`, `media`, `object`, `fill`, `outline`, `effects`, `arrange`,
`sizePosition`, `altText` und `action`. Welche Abschnitte geöffnet sind, wird je
Auswahlart nur für die Sitzung gemerkt; es wird nichts gespeichert.

Jede Bindung rendert dieselbe Oberfläche im PowerPoint-Stil: ein Menüband, eine
Registerkarte Datei, einen Dialog Datei > Optionen (Einstellungen), Rechtsklick-Menüs,
eine Tastenbelegung, eine Folienleiste, einen Inspektor, eine Statusleiste und eine
Handvoll Dialoge. Die meisten Einbettungen brauchen nicht alles davon. Ein Kiosk
will überhaupt keine Bearbeitungsoberfläche; ein Firmenportal will den
KI-Assistenten entfernen und den Autorennamen auf den angemeldeten Benutzer
festlegen; ein Lernwerkzeug will ein Menüband mit drei Registerkarten.

All das ist ein einziges Objekt, `ViewerCustomization`, das Sie dem Viewer übergeben
und zur Laufzeit ändern können:

```ts
import type { ViewerCustomization } from 'pptx-react-viewer'; // or vue / angular / svelte / vanilla

const customization: ViewerCustomization = {
	ribbon: {
		hiddenTabs: ['draw', 'record'],
		hiddenGroups: ['insert.media'],
		hiddenButtons: ['broadcast', 'home.font.changeCase'],
	},
	options: {
		hiddenPages: ['trust', 'addIns'],
		locked: { 'general.userName': 'Ada Lovelace' },
		defaults: { 'advanced.showGrid': true },
	},
	contextMenu: { hiddenElementCommands: ['save-as-picture'] },
	keyboard: { disabled: ['newSlide'], remap: { duplicate: 'Mod+Shift+D' } },
	hiddenPanels: ['notes'],
	disabledFeatures: ['ai'],
	hiddenDialogs: ['broadcast'],
	hiddenExportFormats: ['video', 'gif'],
	capabilities: { print: false },
	regions: { 'dialog.options': 'acme-settings' }, // your own Settings view
};
```

Das Objekt, seine Typen, seine ID-Kataloge und die Hilfsmethoden sind in allen
fünf Bindungen identisch. Die Logik liegt einmal in `ooxml-ui/pptx`
(`src/ui/src/pptx/render/customization/`), sodass eine Anpassung, die in React
funktioniert, in Svelte genauso funktioniert.

[[toc]]

## Was Sie konfigurieren können {#what-you-can-configure}

Alles Folgende ist entweder ein Feld von `customization` (dieser Leitfaden) oder
eine Prop der Viewer-Komponente (der Leitfaden der jeweiligen Bindung). Die Felder
der Anpassung:

| Sie möchten                                                                                                                 | Feld                                                                                                            |
| --------------------------------------------------------------------------------------------------------------------------- | --------------------------------------------------------------------------------------------------------------- |
| Menüband-Registerkarten, -Gruppen, -Steuerelemente und Symbolleisten-Schaltflächen ausblenden                               | `ribbon.hiddenTabs`, `ribbon.hiddenGroups`, `ribbon.hiddenButtons`                                              |
| Eigene Menüband-Registerkarten hinzufügen                                                                                   | die Prop `ribbonAddIns` ([unten](#host-ribbon-tabs-ribbonaddins))                                               |
| Seiten, Abschnitte und Einstellungen unter Datei > Optionen ausblenden, sperren oder mit Standardwerten belegen             | `options.hiddenPages`, `options.hiddenSections`, `options.hiddenSettings`, `options.locked`, `options.defaults` |
| Datei > Optionen vollständig entfernen                                                                                      | `hiddenDialogs: ['options']`                                                                                    |
| Datei > Optionen durch eine eigene Einstellungsansicht ersetzen                                                             | `regions['dialog.options']`                                                                                     |
| Seiten und Karten der Registerkarte Datei ausblenden                                                                        | `backstage.hiddenPages`, `backstage.hiddenCards`                                                                |
| Eigene Seiten der Registerkarte Datei hinzufügen                                                                            | `backstage.extraPages`                                                                                          |
| Eine Seite der Registerkarte Datei ersetzen                                                                                 | `regions['backstage.<page>']`                                                                                   |
| Kontextmenü-Befehle ausblenden oder hinzufügen                                                                              | `contextMenu.*`                                                                                                 |
| Tastenkürzel deaktivieren oder neu belegen                                                                                  | `keyboard.*`                                                                                                    |
| Bereiche ausblenden (Inspektor, Folienleiste, Notizen, Statusleiste, Titelleiste, Auswahlbereich, Suchen und Ersetzen, ...) | `hiddenPanels`                                                                                                  |
| Inspektor, Folienleiste, Notizen oder Statusleiste ersetzen                                                                 | `regions.inspector`, `regions.slidesPane`, `regions.notes`, `regions.statusBar`                                 |
| Inspektor-Karten ausblenden                                                                                                 | `inspector.hiddenCards`                                                                                         |
| KI, Zusammenarbeit, Kommentare, Präsentationsmodus, Punkte bearbeiten abschalten                                            | `disabledFeatures`                                                                                              |
| Dialoge und jeden Einstiegspunkt, der sie öffnet, entfernen                                                                 | `hiddenDialogs`                                                                                                 |
| Den Inhalt des Dialogs Freigeben, Übertragen oder Drucken ersetzen                                                          | `regions['dialog.share']`, `regions['dialog.broadcast']`, `regions['dialog.print']`                             |
| Exportformate entfernen                                                                                                     | `hiddenExportFormats`                                                                                           |
| Zeichenwerkzeuge entfernen                                                                                                  | `hiddenDrawingTools`                                                                                            |
| Die Präsentation schreibgeschützt machen oder Export, Druck, Freigabe, Kopieren, Präsentieren oder Kommentieren verbieten   | `capabilities`                                                                                                  |

## Konzepte {#concepts}

### Ausblenden, sperren, Standardwert {#hide-lock-default}

Für eine Einstellung unter Datei > Optionen gibt es drei verschiedene Möglichkeiten,
die sich kombinieren lassen:

| Sie möchten                                                               | Verwenden Sie                                                                       |
| ------------------------------------------------------------------------- | ----------------------------------------------------------------------------------- |
| Der Benutzer sieht die Einstellung nie                                    | `options.hiddenSettings: ['general.userInitials']`                                  |
| Die Einstellung hat einen festen Wert, den der Benutzer nicht ändern kann | `options.locked: { 'general.userName': 'Ada' }` (wird schreibgeschützt dargestellt) |
| Beides: ein fester Wert und gar kein Steuerelement                        | die ID in `locked` **und** `hiddenSettings` eintragen                               |
| Ein anderer Startwert, den der Benutzer weiterhin ändern darf             | `options.defaults: { 'advanced.showGrid': true }`                                   |

- Ein **gesperrter** Wert wird sofort in den Optionsspeicher erzwungen, und jeder
  spätere Schreibzugriff darauf wird ignoriert, gleich über welchen Weg er kommt
  (den Dialog, einen Menüband-Schalter, der dieselbe Option schreibt, Zurücksetzen).
  Das Steuerelement wird deaktiviert dargestellt, mit dem Tooltip "Diese Einstellung
  wird von Ihrer Organisation verwaltet". Gesperrte Werte werden nie in die
  gespeicherten Einstellungen des Benutzers geschrieben; hebt man die Sperre auf,
  erhält der Benutzer also seinen eigenen Wert zurück.
- Ein **Standardwert** ersetzt den eingebauten Standard für Benutzer, die keine
  eigene Auswahl gespeichert haben, und wird zu dem Wert, auf den Zurücksetzen
  zurückgeht. Auch Host-Standardwerte werden nicht gespeichert: Ändern Sie den
  Standardwert in einer späteren Version, folgt jeder Benutzer, der diese
  Einstellung nie angefasst hat, dem neuen Wert, während Benutzer mit eigener
  Auswahl diese behalten.

### Abgeleitete Regeln {#derived-rules}

Manche IDs schalten mehr als einen Einstiegspunkt ab, sodass Sie nicht jede
Schaltfläche auflisten müssen, die einen Dialog öffnet. Diese Regeln werden einmal
im gemeinsamen Resolver angewendet:

- `hiddenDialogs: ['share']` entfernt die Schaltfläche Freigeben, die Seite
  Datei > Freigeben und die Karte Freigeben. `['print']` entfernt Datei > Drucken
  und die Karte Drucken; `['export']` entfernt die Schaltfläche Exportieren und
  Datei > Exportieren; `['options']` entfernt Datei > Optionen.
- `disabledFeatures: ['collaboration']` blendet die Dialoge Freigeben und Übertragen
  aus (und damit alles Obige dafür).
- `disabledFeatures: ['ai']` entfernt den KI-Umschalter und -Bereich, die
  Kontextmenü-Einträge "Ask AI" / "Fix with AI" und die Seite KI unter
  Datei > Optionen, auch wenn der Host eine `ai`-Konfiguration übergibt.
- `disabledFeatures: ['comments']` entfernt den Kontextmenü-Eintrag Kommentar
  hinzufügen und die Gruppen Kommentare der Registerkarten Einfügen und Überprüfen.
- `disabledFeatures: ['presentMode']` entfernt die Registerkarte Bildschirmpräsentation
  und die Tastenkürzel F5 / Umschalt+F5 zum Starten der Präsentation.
- `hiddenExportFormats` entfernt einzelne Karten unter Datei > Exportieren; werden
  alle sechs ausgeblendet, entfallen auch die Schaltfläche Exportieren und die Seite.
- Das Ausblenden eines Bereichs entfernt die Menüband-Steuerelemente und Tastenkürzel,
  die ihn öffnen: `findReplace` nimmt Start > Suchen / Ersetzen und Strg+F / Strg+H
  mit, `selectionPane` Ansicht > Auswahlbereich, `accessibilityPane` Überprüfen >
  Barrierefreiheit prüfen und Hilfe > Barrierefreiheitsprüfung, `comparePane`
  Überprüfen > Vergleichen und `notes` die Schaltflächen für Notizen.
- Das Ausblenden eines Dialogs wirkt ebenso auf seine Einstiegspunkte: `hyperlink`
  entfernt Einfügen > Link, den Menüeintrag Link und Strg+K; `equation`
  Einfügen > Formel; `pasteSpecial` sein Tastenkürzel; `slideTemplates` den Eintrag
  Folienvorlagen von Start > Neue Folie; `passwordProtection` und `signatures`
  ihre Karten unter Datei > Informationen.
- `capabilities` werden in die obigen Listen aufgelöst (siehe [Fähigkeiten](#capabilities)).
- Ein Optionsabschnitt, der alle Steuerelemente verliert, wird entfernt; eine
  Optionsseite, die alle Abschnitte verliert, wird entfernt. Menüs reparieren ihre
  Trennlinien, wenn der erste Eintrag einer Gruppe ausgeblendet wird.

### Props und die imperative API {#props-and-the-imperative-api}

Übergeben Sie das Objekt als Prop `customization` (Input, Option), um es von
vornherein zu setzen, und nutzen Sie die imperativen Hilfsmethoden am
Komponenten-Handle, um es zu ändern, während der Viewer läuft. Jede Änderung
rendert die betroffene Oberfläche sofort neu; nichts muss neu eingehängt werden.

- Die **Prop ersetzt**: Wenn Sie dem Viewer ein neues `customization`-Objekt geben,
  wird es zur gesamten Anpassung und verwirft Änderungen, die seitdem über
  Hilfsmethoden vorgenommen wurden. Halten Sie das Objekt stabil (memoisieren Sie
  es oder halten Sie es im State), solange Sie es nicht ersetzen wollen.
- Die **Hilfsmethoden führen zusammen**: `hideRibbonTab('draw')` fügt dem
  Vorhandenen eine ID hinzu. `updateCustomization(patch)` führt eine Ebene tief
  zusammen (jeder Abschnitt wird Feld für Feld zusammengeführt; eine übergebene
  Liste ersetzt die jeweilige Liste).

### Abwärtskompatibilität: `hiddenActions` und Menüband anpassen {#back-compat-hiddenactions-and-customize-ribbon}

Die ältere Prop `hiddenActions` funktioniert weiterhin. Sie wird mit
`ribbon.hiddenTabs` und `ribbon.hiddenButtons` vereinigt, sodass Sie in Ihrem
eigenen Tempo migrieren können. Die eigenen Auswahlen des Benutzers unter
Datei > Optionen > Menüband anpassen werden obendrauf vereinigt: Eine Registerkarte
wird nur angezeigt, wenn weder der Host noch der Benutzer sie ausgeblendet hat.

### Menüband-Gruppen und -Steuerelemente {#ribbon-groups-and-controls}

Unterhalb der Registerkartenebene hat jede Menüband-Gruppe und jedes Steuerelement
innerhalb einer Gruppe eine stabile ID aus einem gemeinsamen Katalog:
`<tab>.<group>` für eine Gruppe und `<tab>.<group>.<control>` für ein Steuerelement,
benannt nach den eigenen Beschriftungen von PowerPoint (`home.font`,
`home.font.bold`, `insert.media.media`, `view.show.ruler`). Die kontextbezogenen
Registerkarten, die bei einer Auswahl erscheinen (`shapeFormat`, `pictureFormat`,
`tableDesign`, `tableLayout`, `chartDesign`, `chartFormat`, `smartArtDesign`),
werden auf dieselbe Weise adressiert, und ihre Registerkarten-IDs werden von
`ribbon.hiddenTabs` akzeptiert.

```ts
const customization: ViewerCustomization = {
	ribbon: {
		hiddenGroups: ['home.editing', 'insert.media'],
		hiddenButtons: ['home.font.changeCase', 'home.paragraph.columns', 'mergeShapes'],
		hiddenTabs: ['chartDesign'],
	},
};
```

`ribbon.hiddenButtons` nimmt beide Arten von IDs: die älteren Symbolleisten-
Schaltflächen der obersten Ebene (`share`, `zoom`, ...) und die katalogisierten
Menüband-Steuerelemente. `mergeShapes` / `home.arrange.mergeShapes` und `crop` /
`home.arrange.crop` benennen dasselbe Steuerelement, sodass jede Schreibweise es
ausblendet. Jede der beiden Crop-Schreibweisen blendet auch den zweiten
Crop-Einstiegspunkt aus, `pictureFormat.size.crop` (Bildformat > Größe); wer
`pictureFormat.size` oder `pictureFormat.size.crop` nennt, blendet nur diesen
einen aus.
Die vollständigen Listen stehen in der [Referenz](#ribbon-groups-ribbon-hiddengroups) unten.

Eine Registerkarte ohne verbleibenden Befehl blendet sich aus und kehrt mit dem ersten Befehl
zurück. Bildschirmpräsentation bleibt immer, da ihre Vorführoptionen keine Id haben. Blenden Sie
in einer kontextbezogenen Registerkarte die Gruppe Anordnen über ihre eigene Id aus: Ihre Befehle
tragen die Ids der Registerkarte Start. Eine leere Registerkarte Aufzeichnen lässt die
Schaltfläche Aufzeichnen neben den Registerkarten stehen.

Das Menü Präsentieren folgt denselben Gruppen- und Schaltflächeneinstellungen wie die Registerkarte Bildschirmpräsentation. Das Ausblenden von `slideShow.setUp` entfernt Neue Einblendzeiten testen und Bildschirmpräsentation einrichten aus diesem Menü. Das Ausblenden von `slideShow.captions` oder nur von `slideShow.captions.subtitles` entfernt außerdem den Untertitel-Schalter aus der Referentenansicht. Sie können diese Einstellungen während einer Präsentation ändern.

Live-Untertitel verwenden die Spracherkennung des Browsers, die in manchen Browsern den Ton des Mikrofons an einen Server des Browserherstellers sendet. Das Ausblenden der Schaltfläche lässt die Taste `J` und das Kontrollkästchen unter Bildschirmpräsentation einrichten aktiv. So schalten Sie Untertitel überall aus:

```ts
const customization = { captions: { enabled: false } };
```

Mit Coach üben misst den Ton des Mikrofons auf dem Gerät. Wörter erkennt es nur, wo der Browser das auf dem Gerät tut; mit `speech` übernimmt das Ihr eigener Dienst. Das Dialogfeld vor der Übung nennt den Dienst, und er erhält den Ton erst, wenn die Person ihn angekreuzt hat:

```ts
const customization: ViewerCustomization = {
	coach: {
		speech: { name: 'Contoso Speech', languages: ['en', 'de'], listen: listenWithContoso },
		pace: { min: 110, max: 150 },
	},
};
```

`coach: { enabled: false }` entfernt den Befehl. Mit `allowsDeviceSpeech: false` bleiben nur der Ton und `speech`. `allowsOnlineSpeech: true` bietet auch die Online-Erkennung des Browsers an, die die Stimme an den Hersteller des Browsers sendet; die Person wird vor jeder Übung gefragt. `fillers` und `wording` ergänzen die eingebauten Wortlisten. Die Typen stammen aus `ooxml-core/speech`.

Designideen entstehen auf dem Gerät. Ihr eigener Dienst kann weitere hinzufügen: eine Funktion, die den Text und die Positionen der Objekte auf der Folie erhält und mit Positionen antwortet. Jede Antwort wird geprüft; eine, die Inhalt abschneiden, verdecken oder verlieren würde, entfällt. Der Bereich nennt den Dienst, und solange er geöffnet ist, geht der Text der Folie dorthin:

```ts
const customization: ViewerCustomization = {
	designer: { provider: { name: 'Contoso Design', suggest: askContoso } },
};
```

`hasOnlyProviderIdeas: true` lässt die eingebauten Ideen weg, und `designer: { enabled: false }` entfernt den Befehl und den Bereich. Die Typen stammen aus `ooxml-core/pptx/designer`.

Jede Bindung versieht ihr Menüband-Markup mit `data-ribbon-group` und
`data-ribbon-control` und rendert ein Stylesheet, das das gemeinsame Modell aus der
aufgelösten Anpassung erzeugt und auf diesen Viewer beschränkt
(`data-pptx-ribbon-scope`), sodass eine ausgeblendete Gruppe oder ein
ausgeblendetes Steuerelement in allen fünf Bindungen gleichermaßen aus dem Layout
und aus dem Barrierefreiheitsbaum entfernt wird. Die Attribute sind zugleich ein
stabiler Anker für Ihr eigenes Styling oder Ihre Tests.

### Menüband-Registerkarten des Hosts (`ribbonAddIns`) {#host-ribbon-tabs-ribbonaddins}

Die Anpassung entfernt Dinge; `ribbonAddIns` fügt nach Hilfe eine eigene
Registerkarte hinzu, wie es ein Office-Add-in tut. Es ist eine eigene Prop in jeder
Bindung (`ribbonAddIns` in React, Svelte und den Vanilla-Optionen,
`:ribbon-add-ins` in Vue, `[ribbonAddIns]` in Angular; die Vanilla-Instanz hat
außerdem `setRibbonAddIns(tabs)`) und nimmt denselben einfachen Deskriptor, den
auch die Editoren von Word, Excel und Visio nehmen:

```tsx
const tabs = [
	{
		id: 'reports',
		label: 'Reports',
		groups: [
			{
				label: 'Export',
				commands: [
					{ id: 'export', label: 'Export', icon: 'save', run: () => exportReport() },
					{ id: 'options', label: 'Options', size: 'small' },
				],
			},
		],
	},
];

<PowerPointViewer content={bytes} ribbonAddIns={tabs} />;
```

Ein gewählter Befehl führt seinen `run`-Callback aus und löst dann aus dem Viewer
heraus ein aufsteigendes (bubbling) DOM-Ereignis `office-ribbon-add-in` aus
(`detail: { tab, command }`), sodass ein einziger Listener am Container des Viewers
jeden Host-Befehl hört. Dafür gibt es keine Callback-Prop je Bindung.

- Eine Registerkarte darf nicht die ID einer eingebauten oder kontextbezogenen
  Registerkarte tragen; eine solche Registerkarte wird ausgelassen. `label` ist Ihr
  eigener Text und wird nicht übersetzt.
- Befehle mit `size: 'small'` füllen Spalten zu je drei. Das PowerPoint-Menüband hat
  kein Dropdown für Host-Befehle, daher wird ein Befehl mit `items` als seine Einträge
  gezeichnet, als kleine Befehle mit der Beschriftung des übergeordneten Befehls.
- Wird ein gleicher Deskriptor erneut übergeben, wie es ein Framework bei jedem
  Rendern tut, bleiben die Steuerelemente der Registerkarte erhalten, und nur die
  Callbacks werden ersetzt. Wird die gerade angezeigte Registerkarte entfernt,
  kehrt das Menüband zu Start zurück.
- Host-Registerkarten erscheinen nur im Desktop-Menüband; die Telefon-Symbolleiste und
  ihr Menüblatt führen sie nicht auf.
- `hiddenActions` und `ribbon.hiddenTabs` gelten nicht für Host-Registerkarten:
  Lassen Sie eine Registerkarte aus der Liste weg, um sie auszublenden.

## Die imperative API {#the-imperative-api}

Jede Bindung stellt diese Methoden am Handle ihrer Komponente bereit (React `ref`,
Vue-Template-Ref, Angular-Komponenteninstanz, Svelte `bind:this`, Vanilla-Instanz):

| Methode                                                                 | Wirkung                                                                                                             |
| ----------------------------------------------------------------------- | ------------------------------------------------------------------------------------------------------------------- |
| `getCustomization()`                                                    | Die aktuelle `ViewerCustomization` (ein Snapshot; nicht verändern).                                                 |
| `setCustomization(c)`                                                   | Ersetzt die gesamte Anpassung.                                                                                      |
| `updateCustomization(patch)`                                            | Führt eine Teil-Anpassung zusammen.                                                                                 |
| `resetCustomization()`                                                  | Zurück zur Standardoberfläche.                                                                                      |
| `hideRibbonTab(id)` / `showRibbonTab(id)`                               | Schaltet eine Menüband-Registerkarte um (eine ID einer kontextbezogenen Registerkarte verhindert deren Erscheinen). |
| `hideRibbonGroup(id)` / `showRibbonGroup(id)`                           | Schaltet eine Gruppe innerhalb einer Registerkarte um (`home.font`).                                                |
| `hideToolbarButton(id)` / `showToolbarButton(id)`                       | Schaltet eine Symbolleisten-Schaltfläche, einen Steuerelement-Cluster oder ein Menüband-Steuerelement um.           |
| `hideRibbonControl(id)` / `showRibbonControl(id)`                       | Schaltet ein Menüband-Steuerelement um (`home.font.bold`).                                                          |
| `hideOptionsPage(id)` / `showOptionsPage(id)`                           | Schaltet eine Seite unter Datei > Optionen um.                                                                      |
| `hideOptionsSection(id)` / `showOptionsSection(id)`                     | Schaltet einen Abschnitt einer Optionsseite um.                                                                     |
| `hideSetting(id)` / `showSetting(id)`                                   | Schaltet eine Einstellung um.                                                                                       |
| `lockSetting(id, value, hidden?)`                                       | Legt eine Einstellung auf `value` fest; `hidden: true` entfernt auch ihr Steuerelement.                             |
| `unlockSetting(id)`                                                     | Hebt eine Sperre auf.                                                                                               |
| `setSettingDefault(id, value)`                                          | Setzt einen Host-Standardwert (`undefined` löscht ihn).                                                             |
| `hideBackstagePage(id)` / `showBackstagePage(id)`                       | Schaltet eine Seite der Registerkarte Datei um.                                                                     |
| `hideBackstageCard(id)` / `showBackstageCard(id)`                       | Schaltet eine Aktionskarte der Registerkarte Datei um.                                                              |
| `hideContextMenuCommand(id)` / `showContextMenuCommand(id)`             | Schaltet einen Eintrag des Element-Kontextmenüs um.                                                                 |
| `hideCanvasContextMenuCommand(id)` / `showCanvasContextMenuCommand(id)` | Schaltet einen Eintrag des Kontextmenüs der leeren Zeichenfläche um.                                                |
| `disableShortcut(id)` / `enableShortcut(id)`                            | Schaltet ein Editor-Tastenkürzel um.                                                                                |
| `remapShortcut(id, chords)`                                             | Legt einen Befehl auf neue Tastenkombination(en); `undefined` stellt die eingebaute Kombination wieder her.         |
| `setPanelVisible(id, visible)`                                          | Zeigt oder verbirgt einen Oberflächenbereich.                                                                       |
| `setFeatureEnabled(id, enabled)`                                        | Schaltet einen Funktionsbereich ein oder aus.                                                                       |
| `setDialogAvailable(id, available)`                                     | Erlaubt einen Dialog samt Einstiegspunkten oder entfernt ihn.                                                       |
| `setCapability(id, allowed)`                                            | Schaltet eine Fähigkeit um; `undefined` setzt sie auf den Standard zurück.                                          |
| `setRegion(id, renderer)`                                               | Ersetzt einen Bereich durch Ihre Oberfläche; `undefined` stellt den eingebauten wieder her.                         |
| `addBackstagePage(page)` / `removeBackstagePage(id)`                    | Fügt eine Host-Seite der Registerkarte Datei hinzu (oder ersetzt sie per ID) bzw. entfernt sie.                     |

### Tastenkombinationen {#shortcut-chords}

Eine Tastenkombination (Chord) hat die Form `Modifier+Modifier+Key`: Modifikatoren
sind `Mod` (Strg unter Windows und Linux, Cmd unter macOS), `Ctrl`, `Meta`, `Alt`
und `Shift`; die Taste ist ein `KeyboardEvent.key`-Wert wie `D`, `Delete`,
`ArrowLeft` oder `F2` (schreiben Sie `Plus` für `+`). Buchstaben werden ohne
Beachtung der Groß- und Kleinschreibung verglichen. Ein neu belegter Befehl
reagiert nicht mehr auf seine eingebaute Kombination. Neu belegte Kombinationen
behalten jede eingebaute Schutzbedingung: Sie lösen nie in einem schreibgeschützten
Viewer aus, nie während einer Bildschirmpräsentation, nie während der Benutzer in
ein Textfeld tippt und (bei Auswahlbefehlen) nie ohne Auswahl. `nudge` und
`escape` lassen sich deaktivieren, aber nicht neu belegen.

## Verwendung je Bindung {#per-binding-usage}

::: code-group

```tsx [React]
import { PowerPointViewer } from 'pptx-react-viewer';
import type { PowerPointViewerHandle, ViewerCustomization } from 'pptx-react-viewer';
import { useMemo, useRef } from 'react';

export function Deck({ bytes }: { bytes: Uint8Array }) {
	const viewer = useRef<PowerPointViewerHandle>(null);
	// Memoise: a new object each render would replace helper edits.
	const customization = useMemo<ViewerCustomization>(
		() => ({ ribbon: { hiddenTabs: ['draw'] }, disabledFeatures: ['ai'] }),
		[],
	);
	return (
		<>
			<button onClick={() => viewer.current?.hideRibbonTab('insert')}>Hide Insert</button>
			<PowerPointViewer ref={viewer} content={bytes} canEdit customization={customization} />
		</>
	);
}
```

```vue [Vue]
<script setup lang="ts">
import { PowerPointViewer } from 'pptx-vue-viewer';
import type { PowerPointViewerExpose, ViewerCustomization } from 'pptx-vue-viewer';
import { ref } from 'vue';

defineProps<{ bytes: Uint8Array }>();
const viewer = ref<PowerPointViewerExpose | null>(null);
const customization: ViewerCustomization = {
	ribbon: { hiddenTabs: ['draw'] },
	disabledFeatures: ['ai'],
};
</script>

<template>
	<button @click="viewer?.hideRibbonTab('insert')">Hide Insert</button>
	<PowerPointViewer ref="viewer" :content="bytes" can-edit :customization="customization" />
</template>
```

```ts [Angular]
import { Component, viewChild } from '@angular/core';
import { PowerPointViewerComponent } from 'pptx-angular-viewer';
import type { ViewerCustomization } from 'pptx-angular-viewer';

@Component({
	selector: 'app-deck',
	imports: [PowerPointViewerComponent],
	template: `
		<button (click)="viewer()?.hideRibbonTab('insert')">Hide Insert</button>
		<pptx-viewer #viewer [content]="bytes" [canEdit]="true" [customization]="customization" />
	`,
})
export class DeckComponent {
	bytes: Uint8Array | null = null;
	readonly viewer = viewChild<PowerPointViewerComponent>('viewer');
	readonly customization: ViewerCustomization = {
		ribbon: { hiddenTabs: ['draw'] },
		disabledFeatures: ['ai'],
	};
}
```

```svelte [Svelte]
<script lang="ts">
	import { PowerPointViewer } from 'pptx-svelte-viewer';
	import type { ViewerCustomization } from 'pptx-svelte-viewer';

	let { bytes }: { bytes: Uint8Array } = $props();
	let viewer: ReturnType<typeof PowerPointViewer> | undefined = $state();
	const customization: ViewerCustomization = {
		ribbon: { hiddenTabs: ['draw'] },
		disabledFeatures: ['ai'],
	};
</script>

<button onclick={() => viewer?.hideRibbonTab('insert')}>Hide Insert</button>
<PowerPointViewer bind:this={viewer} source={bytes} editable {customization} />
```

```ts [Vanilla]
import { createPptxViewer } from 'pptx-vanilla-viewer';
import type { ViewerCustomization } from 'pptx-vanilla-viewer';

const customization: ViewerCustomization = {
	ribbon: { hiddenTabs: ['draw'] },
	disabledFeatures: ['ai'],
};
const viewer = createPptxViewer(document.getElementById('deck')!, {
	source: bytes,
	editable: true,
	customization,
});

document.getElementById('hide-insert')!.addEventListener('click', () => {
	viewer.hideRibbonTab('insert');
});
```

:::

## Einen Bereich durch Ihre eigene Oberfläche ersetzen {#replace-a-region-with-your-own-ui}

Ausblenden entfernt einen Bereich; Ersetzen behält seinen Platz im Layout und
übergibt diesen Platz an Sie. Der Viewer rendert dort, wo die eingebaute Oberfläche
wäre (die Spalte des Inspektors, der Inhalt des Dialogs Optionen, eine Seite der
Registerkarte Datei), einen leeren Container, den Sie füllen, in einem beliebigen
Framework oder in keinem. Legen Sie den Renderer unter `regions` ab:

```ts
const customization: ViewerCustomization = {
	regions: {
		'dialog.options': 'acme-settings', // a custom element you registered
		inspector: (container, context) => {
			const view = new AcmeInspector(container, context.viewer);
			view.show(context.selectedElementIds);
			return {
				update: (next) => view.show(next.selectedElementIds),
				destroy: () => view.dispose(),
			};
		},
	},
};
```

### Bereiche {#regions}

| Bereich                                            | Was Sie ersetzen                                                                           | Was der Viewer behält                                                                   |
| -------------------------------------------------- | ------------------------------------------------------------------------------------------ | --------------------------------------------------------------------------------------- |
| `inspector`                                        | Den Inspektorbereich                                                                       | Seine Spalte, Breite, Größenanfasser, Zustand geöffnet/geschlossen und das mobile Blatt |
| `slidesPane`                                       | Die Leiste mit den Folienminiaturen                                                        | Ihre Breite und ihren Zustand eingeklappt                                               |
| `notes`                                            | Den Sprechernotizen-Bereich                                                                | Seine Höhe, Größenanfasser und Zustand eingeklappt                                      |
| `statusBar`                                        | Die Statusleiste                                                                           | Ihre Zeile unter der Zeichenfläche                                                      |
| `dialog.options`                                   | Den Inhalt von Datei > Optionen (dem Einstellungsdialog)                                   | Den Dialograhmen: Hintergrund, Titel, Schließen-Schaltfläche, Escape                    |
| `dialog.share`, `dialog.broadcast`, `dialog.print` | Den Inhalt des jeweiligen Dialogs                                                          | Den Dialograhmen                                                                        |
| `backstage.<page>`                                 | Den Inhalt einer Seite der Registerkarte Datei (`backstage.info`, `backstage.export`, ...) | Die Navigation, den Titel und die Zurück-Schaltfläche der Registerkarte Datei           |

Die vollständige Liste steht in der [Referenz](#replaceable-regions-regions).
Ausblenden hat Vorrang vor Ersetzen: Ein Bereich, der zugleich ausgeblendet ist
(über `hiddenPanels`, `hiddenDialogs`, `backstage.hiddenPages` oder eine Fähigkeit),
wird überhaupt nicht gerendert.

### Renderer-Formen {#renderer-forms}

Ein Bereich akzeptiert eine von drei Formen. Verwenden Sie die, die zu Ihrem Stack passt:

- **Eine Mount-Funktion** `(container, context) => cleanup | handle | void`. Sie
  läuft einmal, wenn der Bereich erscheint. Geben Sie eine Cleanup-Funktion zurück
  oder ein Handle `{ update?(context), destroy?() }`, um auch Kontextänderungen zu
  erhalten.
- **Ein Custom-Element-Tag** als String (`'acme-settings'`). Der Viewer erzeugt das
  Element, hängt es an den Container an und weist seine Eigenschaft `context` zu;
  danach weist er `context` bei jeder Änderung des Kontexts erneut zu. Registrieren
  Sie das Element selbst, bevor der Bereich zum ersten Mal erscheint.
- **Eine Custom-Element-Spezifikation** `{ element: 'acme-settings', properties: { tenant } }`.
  Dasselbe, wobei `properties` einmal vor dem Anhängen des Elements zugewiesen
  werden. Wird eine gleiche Spezifikation erneut übergeben (gleiches Tag, gleiche
  Property-Werte), bleibt das Element erhalten.

Der Viewer hängt einen Bereich nur dann neu ein, wenn sich sein Renderer ändert:
eine andere Funktion, ein anderes Tag oder andere `properties`. Definieren Sie
Mount-Funktionen einmalig (außerhalb einer Render-Funktion oder memoisiert), wie
Sie es für den Rest des `customization`-Objekts tun.

Ein Renderer, der eine Ausnahme wirft, wird abgefangen und protokolliert; er legt
den Viewer nie lahm.

### Wann ein Bereich eingehängt wird {#when-a-region-is-mounted}

Ein ersetzter Bereich erscheint genau dort und dann, wo und wann es der eingebaute
täte, und der Viewer behält das eigene Verhalten des Platzes bei:

- **Sichtbarkeitsregeln bleiben erhalten.** Eine schreibgeschützte Präsentation hat
  keinen Inspektor, also auch keinen Host-Inspektor; ein Bereich, den der
  eingebaute nur auf dem Desktop oder nur beim Bearbeiten zeigt, folgt derselben Regel.
- **Einklappen verbirgt, es hängt nicht aus.** Eingeklappte Notizen oder ein
  geschlossener Inspektor lassen Ihren Renderer eingehängt und verborgen, sodass
  sein Zustand erhalten bleibt; er wird zerstört, wenn der Bereich nicht mehr
  ersetzt wird, sich sein Renderer ändert oder der Viewer zerstört wird.
- **Die Größe bleibt beim Viewer.** Der Inspektor behält Breite und Größenanfasser,
  der Notizenbereich Höhe, Größenanfasser und Einklapp-Schalter. Ihr Inhalt füllt
  den Container (`width` und `height` sind 100 %).
- **Telefon-Layouts** ersetzen denselben Inhalt in den unteren Blättern, die
  Inspektor, Notizen und Folienleiste enthalten.
- **`close()` bei einem Dialog** verhält sich wie die Schließen-Schaltfläche (X) des
  Dialogs: Es schließt den Dialog und behält jede Änderung, die über `setOption`
  vorgenommen wurde.

Jeder Container trägt ein Attribut `data-pptx-region="<id>"`, einen stabilen Anker
für Ihr eigenes CSS und Ihre Tests.

### Der Kontext {#the-context}

Jeder Renderer erhält einen `ViewerRegionContext`:

| Feld                             | Bedeutung                                                                                                                                                                               |
| -------------------------------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `region`                         | Die Bereichs-ID (`inspector`, `dialog.options`, `backstage.host.<id>`, ...)                                                                                                             |
| `viewer`                         | Die imperative API des Viewers, dasselbe Objekt wie das Komponenten-Handle: `getSlides()`, `getElementById()`, `updateElement()`, `goTo()`, `undo()`, die Anpassungs-Hilfsmethoden, ... |
| `mode`                           | `'edit'`, `'preview'`, `'present'` oder `'master'`                                                                                                                                      |
| `canEdit`                        | `false`, wenn die Präsentation schreibgeschützt ist (Edit-Prop, `capabilities.edit` oder Schutz)                                                                                        |
| `activeSlideIndex`, `slideCount` | Die aktive Folie (nullbasiert) und die Folienanzahl                                                                                                                                     |
| `selectedElementIds`             | Die ausgewählten Elemente der aktiven Folie (leer: nichts ausgewählt)                                                                                                                   |
| `locale`                         | Das aktive Oberflächen-Gebietsschema                                                                                                                                                    |
| `close()`                        | Schließt den Dialog, verlässt die Registerkarte Datei oder schließt den Inspektor; bei Statusleiste, Notizen und Folienbereich ohne Wirkung                                             |

`dialog.options` ergänzt das Modell von Datei > Optionen, sodass eine
Einstellungsansicht des Hosts dieselben Einstellungen lesen und schreiben kann wie
der eingebaute Dialog:

| Feld                   | Bedeutung                                                                                                         |
| ---------------------- | ----------------------------------------------------------------------------------------------------------------- |
| `options`              | Die aktuellen `ViewerOptions` (Host-Sperren angewendet)                                                           |
| `setOption(id, value)` | Ändert eine Einstellung über ihre ID `<group>.<key>` (`advanced.showGrid`); gesperrte Einstellungen ignorieren es |
| `resetOptions()`       | Zurück zu den Host-Standardwerten oder den eingebauten                                                            |

`close`, `setOption` und `resetOptions` sind stabil: Einen älteren Kontext zu
behalten und sie später aufzurufen ist unbedenklich.

Jede Bindung zeigt Datei > Optionen im gemeinsamen Element `<pptx-ui-options-dialog>`.
Ein ersetzter Inhalt wird in es eingeschoben (`slot="body"`), und zwar im eigenen
DOM der Seite statt im Shadow-Tree des Elements, sodass Ihre Seitenstile ihn
erreichen. Ihre Ansicht bestimmt ihre Größe selbst; der Dialog scrollt sie, wenn sie
höher ist als das Fenster. Die Schließen-Schaltfläche und Escape behalten Ihre
`setOption`-Änderungen, wie im eingebauten Dialog.

### Eine Framework-Komponente einhängen {#mounting-a-framework-component}

Die Mount-Funktion ist frameworkneutral, sodass ein Bereich eine Komponente aus
jedem Framework enthalten kann, auch aus einem anderen als dem der Bindung des Viewers:

::: code-group

```tsx [React]
import type { ViewerRegionMount } from 'ooxml-ui/pptx';
import { createRoot } from 'react-dom/client';

const settings: ViewerRegionMount = (container, context) => {
	const root = createRoot(container);
	root.render(<AcmeSettings context={context} />);
	return {
		update: (next) => root.render(<AcmeSettings context={next} />),
		destroy: () => root.unmount(),
	};
};

<PowerPointViewer content={bytes} customization={{ regions: { 'dialog.options': settings } }} />;
```

```ts [Vue]
import type { ViewerRegionContext, ViewerRegionMount } from 'ooxml-ui/pptx';
import { createApp, shallowRef } from 'vue';

const settings: ViewerRegionMount = (container, context) => {
	const current = shallowRef<ViewerRegionContext>(context);
	const app = createApp(AcmeSettings, { context: current });
	app.mount(container);
	return { update: (next) => (current.value = next), destroy: () => app.unmount() };
};
```

```ts [Angular]
import { createComponent, type ApplicationRef, type EnvironmentInjector } from '@angular/core';
import type { ViewerRegionMount } from 'pptx-angular-viewer';

function settingsRegion(app: ApplicationRef, injector: EnvironmentInjector): ViewerRegionMount {
	return (container, context) => {
		const ref = createComponent(AcmeSettingsComponent, {
			environmentInjector: injector,
			hostElement: container.appendChild(document.createElement('acme-settings-host')),
		});
		ref.setInput('context', context);
		app.attachView(ref.hostView);
		return {
			update: (next) => ref.setInput('context', next),
			destroy: () => {
				app.detachView(ref.hostView);
				ref.destroy();
			},
		};
	};
}
```

```ts [Svelte]
import type { ViewerRegionMount } from 'ooxml-ui/pptx';
// settings-region.svelte.ts (runes need a .svelte.ts module)
import { mount, unmount } from 'svelte';

const settings: ViewerRegionMount = (container, context) => {
	const props = $state({ context });
	const component = mount(AcmeSettings, { target: container, props });
	return { update: (next) => (props.context = next), destroy: () => unmount(component) };
};
```

```ts [Vanilla]
import type { ViewerRegionMount, ViewerSettingsRegionContext } from 'ooxml-ui/pptx';

const settings: ViewerRegionMount = (container, context) => {
	// `dialog.options` receives the settings model on top of the base context.
	const { options, setOption } = context as ViewerSettingsRegionContext;
	const grid = document.createElement('label');
	const box = document.createElement('input');
	box.type = 'checkbox';
	box.checked = options.advanced.showGrid;
	box.addEventListener('change', () => setOption('advanced.showGrid', box.checked));
	grid.append(box, ' Show gridlines');
	container.append(grid);
};
```

:::

### Ihre eigenen Seiten der Registerkarte Datei {#your-own-file-tab-pages}

`backstage.extraPages` fügt der Registerkarte Datei Seiten hinzu, und zwar nach den
eingebauten Seiten ihrer Gruppe. Der Inhalt jeder Seite ist ein Bereich
(`backstage.host.<id>`) und nimmt dieselben Renderer-Formen:

```ts
const customization: ViewerCustomization = {
	backstage: {
		extraPages: [
			{ id: 'policies', label: 'Policies', render: 'acme-policies' },
			{ id: 'about', label: 'About Acme', group: 'footer', render: mountAbout },
		],
	},
};
```

`label` ist Ihr eigener Text und wird nicht übersetzt. Seiten-IDs müssen unter
Ihren Seiten eindeutig sein; eine wiederholte ID wird ignoriert.
`addBackstagePage(page)` und `removeBackstagePage(id)` ändern sie zur Laufzeit.

## Fähigkeiten {#capabilities}

`capabilities` legt fest, was der Benutzer tun darf, mit einem Schalter je
Fähigkeit, und entfernt jeden Weg zu dem, was abgeschaltet ist: Schaltflächen,
Menüeinträge, Tastenkürzel, Dateiseiten und Karten. Ein ausgelassener Schlüssel
(oder `true`) überlässt die Regie den eigenen Regeln des Viewers.

```ts
const portal: ViewerCustomization = {
	capabilities: { edit: false, export: false, print: false, copy: false },
};
```

| Fähigkeit | `false` bedeutet                                                                                                        |
| --------- | ----------------------------------------------------------------------------------------------------------------------- |
| `edit`    | Die Präsentation wird schreibgeschützt geöffnet, was auch immer die Edit-Prop sagt (`canEdit`, `editable`).             |
| `export`  | Keine Seite Datei > Exportieren, keine Schaltfläche Exportieren, keine Export-Karten.                                   |
| `print`   | Kein Dialog Drucken, keine Seite Datei > Drucken, keine Karte Drucken.                                                  |
| `share`   | Keine Dialoge Freigeben oder Übertragen, keine Schaltflächen, Seiten oder Karten dafür.                                 |
| `copy`    | Kein Kopieren, Ausschneiden oder Als Bild speichern (Menüs, Menüband, Tastenkürzel) und kein Als Bild kopieren.         |
| `present` | Keine Registerkarte Bildschirmpräsentation und kein F5 / Umschalt+F5 (die Funktion `presentMode`).                      |
| `comment` | Kein Eintrag Kommentar hinzufügen und keine Gruppen Kommentare unter Einfügen und Überprüfen (die Funktion `comments`). |

Fähigkeiten sind eine Oberflächenrichtlinie, kein Dokumentschutz. Ein Benutzer mit
den Entwicklerwerkzeugen des Browsers hat weiterhin die Bytes, die Sie dem Viewer
übergeben haben; wenn eine Präsentation nicht kopiert oder exportiert werden darf,
senden Sie sie nicht an den Browser.

`setCapability(id, allowed)` ändert eine zur Laufzeit. Übergeben Sie `undefined`, um sie auf den
Standard zurückzusetzen. Zum Beispiel schließt `setCapability('edit', false)` ein geöffnetes Menü der Folienminiaturen und blendet den Footer Folie hinzufügen aus. Mit den Miniaturen können Sie weiterhin durch die Präsentation navigieren.

## Rezepte {#recipes}

### Kiosk: ein Viewer ohne Bearbeitungsoberfläche {#kiosk-a-viewer-with-no-editing-chrome}

Schreibgeschützt blendet die Bearbeitungsbefehle bereits aus; dies entfernt außerdem
alles, wohin sich ein Kiosk-Besucher verirren könnte.

```ts
const kiosk: ViewerCustomization = {
	ribbon: {
		hiddenTabs: [
			'file',
			'home',
			'insert',
			'draw',
			'design',
			'transitions',
			'animations',
			'record',
			'review',
			'view',
			'help',
		],
		hiddenButtons: ['share', 'broadcast', 'export', 'undo', 'redo', 'record'],
	},
	hiddenPanels: ['inspector', 'notes', 'quickAccessToolbar'],
	disabledFeatures: ['ai', 'collaboration', 'comments'],
	hiddenDialogs: ['options', 'print', 'export'],
	contextMenu: { disableElementMenu: true, disableCanvasMenu: true },
	keyboard: { disableAll: true },
};
```

Lassen Sie `slideShow` (sowie die Schaltflächen `navigation` und `fullscreen`)
sichtbar, damit Besucher weiterhin präsentieren können.

### Die Einstellungsseiten ausblenden, die Benutzer nicht brauchen {#hide-the-settings-pages-users-do-not-need}

```ts
const settings: ViewerCustomization = {
	options: {
		hiddenPages: ['proofing', 'addIns', 'trust', 'quickAccess', 'ribbon'],
		hiddenSections: ['general.startup', 'save.cache', 'advanced.print'],
		hiddenSettings: ['advanced.disableHardwareAcceleration'],
	},
};
```

Um Datei > Optionen vollständig zu entfernen, verwenden Sie `hiddenDialogs: ['options']`.

### Benutzeridentität, Gebietsschema und Design festlegen {#pin-the-user-identity-locale-and-theme}

Der Autorenname stammt vom angemeldeten Benutzer und darf nicht bearbeitet werden:

```ts
viewer.lockSetting('general.userName', currentUser.displayName);
viewer.lockSetting('general.userInitials', currentUser.initials, true); // locked and hidden
```

Gebietsschema und Design sind Host-Props und keine Einstellungen unter Optionen.
Legen Sie sie mit den Props für Gebietsschema und Design Ihrer Bindung fest
(`defaultLocale` / `locale`, `theme` / `defaultThemeKey`, siehe die Leitfäden
[Lokalisierung](/de/guide/localization) und [Design und Farben](/de/guide/theming)),
und entfernen Sie dann die Auswahlfelder:

```ts
const pinned: ViewerCustomization = {
	options: {
		hiddenPages: ['language'], // the display-language picker
		hiddenSections: ['general.appearance'], // the viewer theme picker
	},
};
```

### KI und Zusammenarbeit entfernen {#remove-ai-and-collaboration}

```ts
const noCloud: ViewerCustomization = { disabledFeatures: ['ai', 'collaboration'] };
```

Bei deaktiviertem `ai` bleibt der Assistent auch dann aus, wenn eine `ai`-Konfiguration
übergeben wird; so kann ein Build an Mandanten mit und ohne Zusatzmodul ausgeliefert
werden:

```ts
viewer.setFeatureEnabled('ai', tenant.hasAiAddOn);
```

### Das Menüband auf einen minimalen Satz beschneiden {#trim-the-ribbon-to-a-minimal-set}

```ts
import { RIBBON_TAB_IDS } from 'pptx-react-viewer';

const keep = new Set(['file', 'home', 'insert']);
const minimal: ViewerCustomization = {
	ribbon: {
		hiddenTabs: RIBBON_TAB_IDS.filter((id) => !keep.has(id)),
		hiddenButtons: ['broadcast', 'record'],
	},
};
```

### Firmenweite Tastenkürzel {#company-shortcuts}

```ts
const keys: ViewerCustomization = {
	keyboard: {
		disabled: ['newSlide', 'toggleShortcuts'],
		remap: { duplicate: 'Mod+Shift+D', group: ['Mod+G', 'Alt+G'] },
	},
};
```

### Ihre eigene Einstellungsansicht {#your-own-settings-view}

Behalten Sie den Rahmen des Optionsdialogs des Viewers, zeigen Sie aber Ihre eigenen
Einstellungen und lesen und schreiben Sie dabei dasselbe Modell:

```ts
customElements.define(
	'acme-settings',
	class extends HTMLElement {
		set context(context: ViewerSettingsRegionContext) {
			this.textContent = '';
			const grid = document.createElement('input');
			grid.type = 'checkbox';
			grid.checked = context.options.advanced.showGrid;
			grid.onchange = () => context.setOption('advanced.showGrid', grid.checked);
			const done = document.createElement('button');
			done.textContent = 'Done';
			done.onclick = () => context.close();
			this.append(grid, done);
		}
	},
);

const customization: ViewerCustomization = { regions: { 'dialog.options': 'acme-settings' } };
```

Um Benutzer stattdessen auf die eigene Einstellungsseite Ihrer Anwendung zu leiten,
blenden Sie den Dialog aus (`hiddenDialogs: ['options']`) und fügen eine Seite der
Registerkarte Datei oder einen Add-in-Befehl im Menüband hinzu, der dorthin navigiert.

### Ein schreibgeschütztes Portal {#a-read-only-portal}

```ts
const portal: ViewerCustomization = {
	capabilities: { edit: false, export: false, print: false, share: false, copy: false },
	disabledFeatures: ['ai'],
	hiddenPanels: ['inspector'],
};
```

### Eigene Verwaltungsansicht bauen {#build-your-own-admin-screen}

Jede ID-Liste wird neben den Typen als Laufzeit-Array exportiert:
`RIBBON_TAB_IDS`, `TOOLBAR_BUTTON_IDS`, `OPTIONS_PAGE_IDS`,
`OPTIONS_SECTION_IDS`, `OPTIONS_SETTING_IDS`, `BACKSTAGE_PAGE_IDS`,
`BACKSTAGE_CARD_IDS`, `ELEMENT_CONTEXT_MENU_COMMAND_IDS`,
`CANVAS_CONTEXT_MENU_COMMAND_IDS`, `EDITOR_SHORTCUT_ACTION_IDS`,
`VIEWER_PANEL_IDS`, `VIEWER_FEATURE_IDS`, `VIEWER_DIALOG_IDS`,
`VIEWER_EXPORT_FORMAT_IDS`. `VIEWER_CAPABILITY_IDS` und `VIEWER_REGION_IDS` werden aus `ooxml-ui/pptx` exportiert. Rendern Sie daraus Kontrollkästchen, speichern Sie das
entstehende Objekt je Mandant und geben Sie es über `setCustomization` zurück.

## Was noch nicht anpassbar ist {#what-is-not-customisable-yet}

- **Steuerelemente innerhalb eines aufklappbaren Menüs oder Katalogs** (ein einzelner
  Eintrag der Aufzählungsbibliothek, eine Kachel der Formenvorlagen) sind nicht
  adressierbar; blenden Sie stattdessen das Steuerelement aus, das das Menü öffnet.
- **Die Tastenbelegungen für Bildschirmpräsentation, Foliensortierung und
  Referentenansicht.** `keyboard` deckt die Editor-Tastenbelegung ab. Die einzige
  Präsentationstaste, die es beeinflusst, ist F5 / Umschalt+F5, über die Funktion
  `presentMode`.
- **Die Übersicht der Tastenkürzel** (das Overlay `?` und Optionen > Menüband anpassen >
  Tastenkürzel) listet die eingebauten Kombinationen auf, nicht Ihre Neubelegungen.
  Blenden Sie sie mit `keyboard.disabled: ['toggleShortcuts']` und
  `options.hiddenSections: ['ribbon.shortcutReference']` aus, falls das wichtig ist.
- **Inspektor-Abschnitte** und das eigene Kontextmenü der Folienleiste sind nicht
  einzeln adressierbar; blenden Sie den gesamten Bereich mit `hiddenPanels` aus
  oder ersetzen Sie den gesamten Inspektor mit `regions.inspector`.
- **Ersetzbare Bereiche** sind die unter [Bereiche](#regions) aufgeführten. Das
  Menüband, die Titelleiste, die Schnellzugriffsleiste und die übrigen Dialoge
  lassen sich ausblenden, aber nicht ersetzen; fügen Sie stattdessen mit
  `ribbonAddIns` eine eigene Menüband-Registerkarte hinzu.
- **Framework-native Slots** (React-Render-Props, Vue-Slots, Angular-Templates,
  Svelte-Snippets) werden nicht angeboten; jede Bindung nimmt dieselbe
  Mount-Funktion oder dasselbe Custom Element, das eine Komponente eines beliebigen
  Frameworks rendern kann (siehe [Eine Framework-Komponente einhängen](#mounting-a-framework-component)).
- **Mobile Layouts** berücksichtigen die Anpassung von Menüband, Menüs, Dialogen und
  Funktionen, aber die mobilen unteren Blätter haben keine eigenen Bereichs-IDs, und
  einige Schaltflächen der mobilen unteren Leiste (Folien, Notizen, Format) bleiben
  sichtbar, wenn ihr Bereich ausgeblendet ist (Antippen bewirkt nichts).
- **Vom Benutzer hinzugefügte Schnellzugriffsbefehle** (zum Beispiel Drucken) bleiben
  in der Leiste, wenn ihr Dialog entfernt wird; sie sind wirkungslos statt ausgeblendet.
- **`presentMode`** entfernt die Registerkarte Bildschirmpräsentation und F5 /
  Umschalt+F5, aber nicht jedes sekundäre Präsentieren-Angebot (zum Beispiel die
  Option Präsentieren eines Ansichtsumschalters in manchen Bindungen).
- **Vanilla** hat kein `update(options)`, daher ist seine Option `customization`
  nur der Anfangswert; ändern Sie sie zur Laufzeit mit `setCustomization` und den
  übrigen Hilfsmethoden. Eine Änderung baut die Oberfläche neu auf (wie `setLocale`),
  wodurch das Menüband zu seiner ersten Registerkarte zurückkehrt.
- **Reacts headless Komposition `useViewerBuildingBlocks`** nimmt keine
  `customization` entgegen; verwenden Sie die Komponente `PowerPointViewer`.

## Referenz {#reference}

Erzeugt aus den gemeinsamen ID-Katalogen (`bun run docs:customization`); ein
Unit-Test schlägt fehl, wenn hier eine ID fehlt.

Das Menü Anordnen von Start wurde in Zeichnen verschoben. Bestehende Einstellungen
`hiddenGroups: ['home.arrange']` blenden das Menü und seine Befehle weiterhin aus.
Verwenden Sie `home.drawing.arrange`, um nur den Menü-Auslöser auszublenden.
Verwenden Sie `home.arrange.align-left` und die übrigen unten aufgeführten IDs der
Zeilen für Ausrichten und Verteilen, um einzelne Zeilen auszublenden. Die ältere ID
`home.arrange.align` blendet alle acht Zeilen in Zeichnen und das
Ausrichten-Steuerelement in kontextbezogenen Registerkarten aus. Verwenden Sie
`shapeFormat.arrange` oder `pictureFormat.arrange`, um eine kontextbezogene Gruppe
auszublenden.
Duplizieren und Löschen sind über das Kontextmenü und ihre Tastenkürzel verfügbar.
Der Formatpinsel verwendet `home.clipboard.formatPainter`. SmartArt-Format behält
`smartArtFormat.arrange.align` für sein Menü Ausrichten und seine bestehenden
Arrange-Steuerelement-IDs.
<!-- customization-reference:start -->

### Menüband-Registerkarten (`ribbon.hiddenTabs`) {#ribbon-tabs-ribbon-hiddentabs}

| Id               | Registerkarte          |
| ---------------- | ---------------------- |
| `file`           | Datei                  |
| `home`           | Start                  |
| `insert`         | Einfügen               |
| `draw`           | Zeichnen               |
| `design`         | Entwurf                |
| `transitions`    | Übergänge              |
| `animations`     | Animationen            |
| `slideShow`      | Bildschirmpräsentation |
| `record`         | Aufzeichnen            |
| `review`         | Überprüfen             |
| `view`           | Ansicht                |
| `help`           | Hilfe                  |
| `shapeFormat`    | Formformat             |
| `pictureFormat`  | Bildformat             |
| `tableDesign`    | Tabellenentwurf        |
| `tableLayout`    | Tabellenlayout         |
| `chartDesign`    | Diagrammentwurf        |
| `chartFormat`    | Diagrammformat         |
| `smartArtDesign` | SmartArt-Entwurf       |
| `videoFormat`    | Videoformat            |
| `audioFormat`    | Audioformat            |
| `playback`       | Wiedergabe             |
| `smartArtFormat` | SmartArt-Format        |

### Menüband-Gruppen (`ribbon.hiddenGroups`) {#ribbon-groups-ribbon-hiddengroups}

| Id                                  | Gruppe                             |
| ----------------------------------- | ---------------------------------- |
| `home.clipboard`                    | Zwischenablage                     |
| `home.slides`                       | Folien                             |
| `home.font`                         | Schriftart                         |
| `home.paragraph`                    | Absatz                             |
| `home.drawing`                      | Zeichnung                          |
| `home.arrange`                      | Anordnen (veralteter Gruppenalias) |
| `home.editing`                      | Bearbeiten                         |
| `home.addIns`                       | Add-ins                            |
| `insert.slides`                     | Folien                             |
| `insert.tables`                     | Tabellen                           |
| `insert.images`                     | Bilder                             |
| `insert.camera`                     | Kamera                             |
| `insert.illustrations`              | Illustrationen                     |
| `insert.forms`                      | Formulare                          |
| `insert.addIns`                     | Add-ins                            |
| `insert.links`                      | Links                              |
| `insert.comments`                   | Kommentare                         |
| `insert.text`                       | Text                               |
| `insert.symbols`                    | Symbole                            |
| `insert.media`                      | Medien                             |
| `draw.tools`                        | Zeichenwerkzeuge                   |
| `draw.selection`                    | Auswählen                          |
| `draw.pens`                         | Stift-Voreinstellungen             |
| `draw.convert`                      | Konvertieren                       |
| `draw.guides`                       | Führungslinien                     |
| `draw.replay`                       | Freihandwiedergabe                 |
| `design.themes`                     | Designs                            |
| `design.variants`                   | Varianten                          |
| `design.customize`                  | Anpassen                           |
| `design.designer`                   | Designer                           |
| `transitions.preview`               | Vorschau                           |
| `transitions.transitionToThisSlide` | Übergang zu dieser Folie           |
| `transitions.timing`                | Anzeigedauer                       |
| `animations.preview`                | Vorschau                           |
| `animations.animation`              | Animation                          |
| `animations.motionPath`             | Animationspfade                    |
| `animations.advancedAnimation`      | Erweiterte Animation               |
| `animations.timing`                 | Anzeigedauer                       |
| `slideShow.startSlideShow`          | Bildschirmpräsentation starten     |
| `slideShow.present`                 | Präsentieren                       |
| `slideShow.setUp`                   | Einrichten                         |
| `slideShow.captions`                | Beschriftungen und Untertitel      |
| `record.camera`                     | Kamera                             |
| `record.record`                     | Aufzeichnen                        |
| `record.manage`                     | Verwalten                          |
| `record.help`                       | Hilfe                              |
| `review.proofing`                   | Dokumentprüfung                    |
| `review.accessibility`              | Barrierefreiheit                   |
| `review.language`                   | Sprache                            |
| `review.comments`                   | Kommentare                         |
| `review.compare`                    | Vergleichen                        |
| `review.protect`                    | Schützen                           |
| `review.ink`                        | Freihand                           |
| `view.presentationViews`            | Präsentationsansichten             |
| `view.masterViews`                  | Masteransichten                    |
| `view.show`                         | Anzeigen                           |
| `view.colorGrayscale`               | Farbe/Graustufen                   |
| `view.zoom`                         | Zoom                               |
| `view.window`                       | Fenster                            |
| `help.help`                         | Hilfe                              |
| `shapeFormat.shapeStyles`           | Formenvorlagen                     |
| `shapeFormat.wordArtStyles`         | WordArt-Formate                    |
| `shapeFormat.arrange`               | Anordnen                           |
| `pictureFormat.adjust`              | Anpassen                           |
| `pictureFormat.pictureStyles`       | Bildformatvorlagen                 |
| `pictureFormat.size`                | Größe                              |
| `pictureFormat.accessibility`       | Alternativtext                     |
| `pictureFormat.arrange`             | Anordnen                           |
| `tableDesign.tableStyles`           | Tabellenformatvorlagen             |
| `tableDesign.drawBorders`           | Rahmenlinien zeichnen              |
| `tableLayout.table`                 | Tabelle                            |
| `tableLayout.rowsColumns`           | Zeilen und Spalten                 |
| `tableLayout.merge`                 | Zusammenführen                     |
| `tableLayout.cellSize`              | Zellengröße                        |
| `tableLayout.alignment`             | Ausrichtung                        |
| `tableLayout.tableSize`             | Tabellengröße                      |
| `tableLayout.arrange`               | Anordnen                           |
| `chartDesign.chartLayouts`          | Diagrammlayouts                    |
| `chartDesign.chartStyles`           | Diagrammformatvorlagen             |
| `chartDesign.data`                  | Daten                              |
| `chartDesign.type`                  | Typ                                |
| `chartFormat.currentSelection`      | Aktuelle Auswahl                   |
| `smartArtDesign.createGraphic`      | Grafik erstellen                   |
| `smartArtDesign.layouts`            | Layouts                            |
| `smartArtDesign.smartArtStyles`     | SmartArt-Formatvorlagen            |
| `smartArtDesign.reset`              | Zurücksetzen                       |
| `videoFormat.poster`                | Posterbild                         |
| `videoFormat.adjust`                | Anpassen                           |
| `videoFormat.pictureStyles`         | Videoformatvorlagen                |
| `videoFormat.arrange`               | Anordnen                           |
| `videoFormat.size`                  | Größe                              |
| `audioFormat.adjust`                | Anpassen                           |
| `audioFormat.pictureStyles`         | Bildformatvorlagen                 |
| `audioFormat.arrange`               | Anordnen                           |
| `audioFormat.size`                  | Größe                              |
| `playback.bookmarks`                | Lesezeichen                        |
| `playback.editing`                  | Bearbeiten                         |
| `playback.options`                  | Wiedergabe                         |
| `smartArtFormat.shapes`             | Formen                             |
| `smartArtFormat.shapeStyles`        | Formenvorlagen                     |
| `smartArtFormat.wordArtStyles`      | WordArt-Formate                    |
| `smartArtFormat.arrange`            | Anordnen                           |
| `smartArtFormat.size`               | Größe                              |

### Menüband-Steuerelemente (`ribbon.hiddenButtons`) {#ribbon-controls-ribbon-hiddenbuttons}

| Id                                                | Steuerelement                                                                                   |
| ------------------------------------------------- | ----------------------------------------------------------------------------------------------- |
| `home.clipboard.paste`                            | Einfügen                                                                                        |
| `home.clipboard.cut`                              | Ausschneiden                                                                                    |
| `home.clipboard.copy`                             | Kopieren                                                                                        |
| `home.clipboard.formatPainter`                    | Format übertragen                                                                               |
| `home.slides.newSlide`                            | Neue Folie                                                                                      |
| `home.slides.layout`                              | Layout                                                                                          |
| `home.slides.reset`                               | Zurücksetzen                                                                                    |
| `home.slides.section`                             | Abschnitt                                                                                       |
| `home.slides.slideTemplates`                      | Folienvorlagen (Eintrag im Menü Neue Folie)                                                     |
| `home.font.fontFamily`                            | Schriftart                                                                                      |
| `home.font.fontSize`                              | Schriftgrad                                                                                     |
| `home.font.increaseFontSize`                      | Schriftgrad vergrößern                                                                          |
| `home.font.decreaseFontSize`                      | Schriftgrad verkleinern                                                                         |
| `home.font.clearFormatting`                       | Gesamte Formatierung löschen                                                                    |
| `home.font.bold`                                  | Fett                                                                                            |
| `home.font.italic`                                | Kursiv                                                                                          |
| `home.font.underline`                             | Unterstreichen                                                                                  |
| `home.font.strikethrough`                         | Durchgestrichen                                                                                 |
| `home.font.shadow`                                | Textschatten                                                                                    |
| `home.font.characterSpacing`                      | Zeichenabstand                                                                                  |
| `home.font.changeCase`                            | Groß-/Kleinschreibung ändern                                                                    |
| `home.font.fontColor`                             | Schriftfarbe                                                                                    |
| `home.font.highlightColor`                        | Farbe für Texthervorhebung                                                                      |
| `home.font.superscript`                           | Hochgestellt                                                                                    |
| `home.font.subscript`                             | Tiefgestellt                                                                                    |
| `home.paragraph.bullets`                          | Aufzählungszeichen (Umschalter und Katalog)                                                     |
| `home.paragraph.numbering`                        | Nummerierung (Umschalter und Katalog)                                                           |
| `home.paragraph.decreaseIndent`                   | Listenebene verringern                                                                          |
| `home.paragraph.increaseIndent`                   | Listenebene erhöhen                                                                             |
| `home.paragraph.lineSpacing`                      | Zeilenabstand                                                                                   |
| `home.paragraph.alignLeft`                        | Linksbündig                                                                                     |
| `home.paragraph.alignCenter`                      | Zentriert                                                                                       |
| `home.paragraph.alignRight`                       | Rechtsbündig                                                                                    |
| `home.paragraph.justify`                          | Blocksatz                                                                                       |
| `home.paragraph.columns`                          | Spalten                                                                                         |
| `home.paragraph.textDirection`                    | Textrichtung                                                                                    |
| `home.paragraph.alignText`                        | Text ausrichten                                                                                 |
| `home.paragraph.convertToSmartArt`                | In SmartArt konvertieren                                                                        |
| `home.drawing.shapes`                             | Formen                                                                                          |
| `home.drawing.arrange`                            | Anordnen                                                                                        |
| `home.drawing.positionSize`                       | Position und Größe                                                                              |
| `home.drawing.selectionPane`                      | Auswahlbereich                                                                                  |
| `home.drawing.quickStyles`                        | Katalog Schnellformatvorlagen                                                                   |
| `home.drawing.shapeFill`                          | Fülleffekt                                                                                      |
| `home.drawing.shapeOutline`                       | Formkontur                                                                                      |
| `home.drawing.shapeEffects`                       | Katalog Formeffekte                                                                             |
| `home.drawing.rotateRight`                        | Um 90° nach rechts drehen                                                                       |
| `home.drawing.rotateLeft`                         | Um 90° nach links drehen                                                                        |
| `home.arrange.bringForward`                       | Eine Ebene nach vorne                                                                           |
| `home.arrange.sendBackward`                       | Eine Ebene nach hinten                                                                          |
| `home.arrange.bringToFront`                       | In den Vordergrund                                                                              |
| `home.arrange.sendToBack`                         | In den Hintergrund                                                                              |
| `home.arrange.flipHorizontal`                     | Horizontal kippen                                                                               |
| `home.arrange.flipVertical`                       | Vertikal kippen                                                                                 |
| `home.arrange.group`                              | Gruppe                                                                                          |
| `home.arrange.ungroup`                            | Gruppierung aufheben                                                                            |
| `home.arrange.align`                              | Ausrichten und Verteilen (Alias)                                                                |
| `home.arrange.mergeShapes`                        | Formen vereinigen                                                                               |
| `home.arrange.crop`                               | Zuschneiden                                                                                     |
| `home.arrange.outlineWidth`                       | Konturbreite                                                                                    |
| `home.arrange.duplicate`                          | Duplizieren                                                                                     |
| `home.arrange.delete`                             | Löschen                                                                                         |
| `home.arrange.align-left`                         | Linksbündig                                                                                     |
| `home.arrange.align-center`                       | Zentriert ausrichten                                                                            |
| `home.arrange.align-right`                        | Rechtsbündig                                                                                    |
| `home.arrange.align-top`                          | Oben ausrichten                                                                                 |
| `home.arrange.align-middle`                       | Mittig ausrichten                                                                               |
| `home.arrange.align-bottom`                       | Unten ausrichten                                                                                |
| `home.arrange.distribute-horizontal`              | Horizontal verteilen                                                                            |
| `home.arrange.distribute-vertical`                | Vertikal verteilen                                                                              |
| `home.editing.find`                               | Suchen                                                                                          |
| `home.editing.replace`                            | Ersetzen                                                                                        |
| `home.editing.select`                             | Auswählen                                                                                       |
| `home.addIns.addIns`                              | Add-ins                                                                                         |
| `insert.slides.newSlide`                          | Neue Folie                                                                                      |
| `insert.slides.reuseSlides`                       | Folien wiederverwenden                                                                          |
| `insert.tables.table`                             | Tabelle                                                                                         |
| `insert.images.pictures`                          | Bilder                                                                                          |
| `insert.images.screenshot`                        | Screenshot                                                                                      |
| `insert.images.photoAlbum`                        | Fotoalbum                                                                                       |
| `insert.camera.cameo`                             | Cameo                                                                                           |
| `insert.illustrations.shapes`                     | Formen                                                                                          |
| `insert.illustrations.icons`                      | Symbole                                                                                         |
| `insert.illustrations.threeDModels`               | 3D-Modelle                                                                                      |
| `insert.illustrations.smartArt`                   | SmartArt                                                                                        |
| `insert.illustrations.chart`                      | Diagramm                                                                                        |
| `insert.forms.forms`                              | Formulare                                                                                       |
| `insert.addIns.getAddIns`                         | Add-ins abrufen                                                                                 |
| `insert.addIns.myAddIns`                          | Meine Add-ins                                                                                   |
| `insert.links.zoom`                               | Zoom                                                                                            |
| `insert.links.link`                               | Link                                                                                            |
| `insert.links.action`                             | Aktionsschaltfläche                                                                             |
| `insert.comments.comment`                         | Kommentar                                                                                       |
| `insert.text.textBox`                             | Textfeld                                                                                        |
| `insert.text.headerFooter`                        | Kopf- und Fußzeile                                                                              |
| `insert.text.wordArt`                             | WordArt                                                                                         |
| `insert.text.dateTime`                            | Datum und Uhrzeit                                                                               |
| `insert.text.slideNumber`                         | Foliennummer                                                                                    |
| `insert.text.object`                              | Objekt                                                                                          |
| `insert.text.field`                               | Datum und Uhrzeit sowie Foliennummer (veralteter Alias: verwenden Sie dateTime und slideNumber) |
| `insert.symbols.equation`                         | Formel                                                                                          |
| `insert.symbols.symbol`                           | Symbol                                                                                          |
| `insert.media.media`                              | Video                                                                                           |
| `insert.media.audio`                              | Audio                                                                                           |
| `insert.media.screenRecording`                    | Bildschirmaufzeichnung                                                                          |
| `draw.tools.select`                               | Auswählen                                                                                       |
| `draw.tools.pen`                                  | Stift                                                                                           |
| `draw.tools.highlighter`                          | Textmarker                                                                                      |
| `draw.tools.freeform`                             | Freihandform                                                                                    |
| `draw.tools.eraser`                               | Radierer                                                                                        |
| `draw.tools.penColor`                             | Stiftfarbe                                                                                      |
| `draw.tools.penWidth`                             | Stiftbreite                                                                                     |
| `draw.selection.lasso`                            | Lasso-Auswahl                                                                                   |
| `draw.pens.type`                                  | Stifttyp                                                                                        |
| `draw.pens.add`                                   | Stift hinzufügen                                                                                |
| `draw.pens.presets`                               | Stift-Voreinstellungen                                                                          |
| `draw.pens.remove`                                | Voreinstellung entfernen                                                                        |
| `draw.convert.inkToShape`                         | Freihand in Form                                                                                |
| `draw.convert.inkToMath`                          | Freihand in Formel                                                                              |
| `draw.guides.ruler`                               | Lineal                                                                                          |
| `draw.guides.angle`                               | Linealwinkel                                                                                    |
| `draw.replay.start`                               | Freihandwiedergabe                                                                              |
| `draw.replay.play`                                | Wiedergabe oder Pause                                                                           |
| `draw.replay.seek`                                | Wiedergabeposition                                                                              |
| `draw.replay.close`                               | Wiedergabe schließen                                                                            |
| `design.themes.gallery`                           | Designs (Inline-Katalog)                                                                        |
| `design.themes.browseThemes`                      | Katalog Designs                                                                                 |
| `design.themes.editTheme`                         | Design bearbeiten                                                                               |
| `design.variants.gallery`                         | Varianten (Inline-Katalog)                                                                      |
| `design.variants.colors`                          | Varianten: Katalog Farben                                                                       |
| `design.variants.fonts`                           | Varianten: Katalog Schriftarten                                                                 |
| `design.variants.effects`                         | Varianten: Katalog Effekte                                                                      |
| `design.variants.backgroundStyles`                | Varianten: Katalog Hintergrundformate                                                           |
| `design.customize.slideSize`                      | Foliengröße                                                                                     |
| `design.customize.formatBackground`               | Hintergrund formatieren                                                                         |
| `design.designer.designIdeas`                     | Designideen                                                                                     |
| `transitions.preview.preview`                     | Vorschau                                                                                        |
| `transitions.transitionToThisSlide.gallery`       | Katalog Übergänge                                                                               |
| `transitions.transitionToThisSlide.effectOptions` | Effektoptionen                                                                                  |
| `transitions.timing.sound`                        | Sound                                                                                           |
| `transitions.timing.duration`                     | Dauer                                                                                           |
| `transitions.timing.applyToAll`                   | Auf alle anwenden                                                                               |
| `transitions.timing.advanceOnClick`               | Bei Mausklick                                                                                   |
| `transitions.timing.advanceAfter`                 | Nach                                                                                            |
| `animations.preview.preview`                      | Vorschau                                                                                        |
| `animations.animation.gallery`                    | Katalog Animationen                                                                             |
| `animations.animation.effectOptions`              | Effektoptionen                                                                                  |
| `animations.motionPath.gallery`                   | Katalog Animationspfade                                                                         |
| `animations.advancedAnimation.addAnimation`       | Animation hinzufügen                                                                            |
| `animations.advancedAnimation.animationPane`      | Animationsbereich                                                                               |
| `animations.advancedAnimation.trigger`            | Trigger                                                                                         |
| `animations.advancedAnimation.animationPainter`   | Animation übertragen                                                                            |
| `animations.advancedAnimation.remove`             | Animation entfernen                                                                             |
| `animations.timing.start`                         | Start                                                                                           |
| `animations.timing.duration`                      | Dauer                                                                                           |
| `animations.timing.delay`                         | Verzögerung                                                                                     |
| `animations.timing.reorder`                       | Neu anordnen                                                                                    |
| `slideShow.startSlideShow.fromBeginning`          | Von Beginn an                                                                                   |
| `slideShow.startSlideShow.fromCurrent`            | Ab aktueller Folie                                                                              |
| `slideShow.startSlideShow.customShow`             | Benutzerdefinierte Bildschirmpräsentation                                                       |
| `slideShow.present.presenterView`                 | Referentenansicht                                                                               |
| `slideShow.present.broadcast`                     | Online präsentieren                                                                             |
| `slideShow.setUp.setUpSlideShow`                  | Bildschirmpräsentation einrichten                                                               |
| `slideShow.setUp.hideSlide`                       | Folie ausblenden                                                                                |
| `slideShow.setUp.rehearseTimings`                 | Neue Einblendzeiten testen                                                                      |
| `slideShow.setUp.record`                          | Aufzeichnen                                                                                     |
| `slideShow.setUp.rehearseWithCoach`               | Mit Coach üben                                                                                  |
| `slideShow.captions.subtitles`                    | Immer Untertitel verwenden                                                                      |
| `slideShow.captions.subtitleSettings`             | Untertiteleinstellungen                                                                         |
| `record.camera.cameo`                             | Cameo                                                                                           |
| `record.record.fromBeginning`                     | Von Beginn an                                                                                   |
| `record.record.fromCurrent`                       | Ab aktueller Folie                                                                              |
| `record.manage.clear`                             | Löschen                                                                                         |
| `record.manage.reset`                             | Auf Cameo zurücksetzen                                                                          |
| `record.help.learnMore`                           | Weitere Informationen                                                                           |
| `review.proofing.spelling`                        | Rechtschreibung                                                                                 |
| `review.proofing.thesaurus`                       | Thesaurus                                                                                       |
| `review.accessibility.check`                      | Barrierefreiheit prüfen                                                                         |
| `review.language.translate`                       | Übersetzen                                                                                      |
| `review.language.language`                        | Sprache                                                                                         |
| `review.comments.newComment`                      | Neuer Kommentar                                                                                 |
| `review.comments.delete`                          | Löschen                                                                                         |
| `review.comments.deleteSlide`                     | Kommentare der Folie löschen                                                                    |
| `review.comments.deleteAll`                       | Alle Kommentare löschen                                                                         |
| `review.comments.previous`                        | Zurück                                                                                          |
| `review.comments.next`                            | Weiter                                                                                          |
| `review.comments.showComments`                    | Kommentare anzeigen                                                                             |
| `review.compare.compare`                          | Vergleichen                                                                                     |
| `review.compare.markAllRead`                      | Alle als gelesen markieren                                                                      |
| `review.compare.showChanges`                      | Änderungen anzeigen                                                                             |
| `review.protect.readOnly`                         | Schreibgeschützt                                                                                |
| `review.protect.restrictPermission`               | Berechtigung einschränken                                                                       |
| `review.ink.hideInk`                              | Freihand ausblenden                                                                             |
| `review.ink.deleteSlide`                          | Alle Freihandeingaben auf dieser Folie löschen (Menü von Freihand ausblenden)                   |
| `review.ink.deleteAll`                            | Alle Freihandeingaben in dieser Präsentation löschen (Menü von Freihand ausblenden)             |
| `view.presentationViews.normal`                   | Normal                                                                                          |
| `view.presentationViews.outline`                  | Gliederungsansicht                                                                              |
| `view.presentationViews.slideSorter`              | Foliensortierung                                                                                |
| `view.presentationViews.notesPage`                | Notizenseite                                                                                    |
| `view.presentationViews.readingView`              | Leseansicht                                                                                     |
| `view.masterViews.slideMaster`                    | Folienmaster                                                                                    |
| `view.masterViews.handoutMaster`                  | Handzettelmaster                                                                                |
| `view.masterViews.notesMaster`                    | Notizenmaster                                                                                   |
| `view.show.ruler`                                 | Lineal                                                                                          |
| `view.show.gridlines`                             | Gitternetzlinien                                                                                |
| `view.show.guides`                                | Führungslinien                                                                                  |
| `view.show.snapToGrid`                            | Am Raster ausrichten                                                                            |
| `view.show.snapToShape`                           | An Form ausrichten                                                                              |
| `view.show.addGuide`                              | Horizontale / vertikale Führungslinie hinzufügen                                                |
| `view.show.selectionPane`                         | Auswahlbereich                                                                                  |
| `view.show.eyedropper`                            | Pipette                                                                                         |
| `view.show.notes`                                 | Notizen                                                                                         |
| `view.colorGrayscale.color`                       | Farbe                                                                                           |
| `view.colorGrayscale.grayscale`                   | Graustufen                                                                                      |
| `view.colorGrayscale.blackAndWhite`               | Schwarzweiß                                                                                     |
| `view.zoom.zoom`                                  | Zoom                                                                                            |
| `view.zoom.fitToWindow`                           | An Fenster anpassen                                                                             |
| `view.window.templateEditing`                     | Vorlagenelemente bearbeiten                                                                     |
| `view.window.macros`                              | Makros                                                                                          |
| `help.help.options`                               | Optionen                                                                                        |
| `help.help.keyboardShortcuts`                     | Tastenkürzel                                                                                    |
| `help.help.accessibility`                         | Barrierefreiheitsprüfung                                                                        |
| `shapeFormat.shapeStyles.gallery`                 | Katalog Formenvorlagen                                                                          |
| `shapeFormat.shapeStyles.shapeEffects`            | Katalog Formeffekte                                                                             |
| `shapeFormat.wordArtStyles.gallery`               | Katalog WordArt-Formate                                                                         |
| `shapeFormat.arrange.rotateRight`                 | Um 90° nach rechts drehen                                                                       |
| `shapeFormat.arrange.rotateLeft`                  | Um 90° nach links drehen                                                                        |
| `shapeFormat.arrange.selectionPane`               | Auswahlbereich                                                                                  |
| `pictureFormat.adjust.corrections`                | Katalog Korrekturen                                                                             |
| `pictureFormat.adjust.color`                      | Katalog Farbe                                                                                   |
| `pictureFormat.adjust.artisticEffects`            | Katalog Künstlerische Effekte                                                                   |
| `pictureFormat.adjust.removeBackground`           | Hintergrund entfernen                                                                           |
| `pictureFormat.adjust.compress`                   | Bilder komprimieren                                                                             |
| `pictureFormat.adjust.changePicture`              | Bild ändern                                                                                     |
| `pictureFormat.adjust.resetPicture`               | Bild zurücksetzen                                                                               |
| `pictureFormat.adjust.resetSize`                  | Bild und Größe zurücksetzen                                                                     |
| `pictureFormat.pictureStyles.gallery`             | Katalog Bildformatvorlagen                                                                      |
| `pictureFormat.pictureStyles.pictureEffects`      | Katalog Bildeffekte                                                                             |
| `pictureFormat.pictureStyles.graphicsFill`        | Katalog Grafikfüllung                                                                           |
| `pictureFormat.pictureStyles.border`              | Bildrahmen                                                                                      |
| `pictureFormat.pictureStyles.layout`              | Bildlayout                                                                                      |
| `pictureFormat.size.crop`                         | Zuschneiden                                                                                     |
| `pictureFormat.size.cropToShape`                  | Auf Form zuschneiden                                                                            |
| `pictureFormat.accessibility.altText`             | Alternativtext                                                                                  |
| `pictureFormat.arrange.rotateRight`               | Um 90° nach rechts drehen                                                                       |
| `pictureFormat.arrange.rotateLeft`                | Um 90° nach links drehen                                                                        |
| `pictureFormat.arrange.selectionPane`             | Auswahlbereich                                                                                  |
| `tableDesign.tableStyles.gallery`                 | Katalog Tabellenformatvorlagen                                                                  |
| `tableDesign.tableStyles.shading`                 | Schattierung                                                                                    |
| `tableDesign.tableStyles.borders`                 | Rahmenlinien                                                                                    |
| `tableDesign.tableStyles.effects`                 | Effekte                                                                                         |
| `tableDesign.drawBorders.penStyle`                | Stiftart                                                                                        |
| `tableDesign.drawBorders.penWeight`               | Stiftstärke                                                                                     |
| `tableDesign.drawBorders.penColor`                | Stiftfarbe                                                                                      |
| `tableDesign.drawBorders.drawTable`               | Tabelle zeichnen                                                                                |
| `tableDesign.drawBorders.eraser`                  | Radierer                                                                                        |
| `tableLayout.table.select`                        | Auswählen                                                                                       |
| `tableLayout.table.viewGridlines`                 | Gitternetzlinien anzeigen                                                                       |
| `tableLayout.rowsColumns.deleteRows`              | Zeilen löschen                                                                                  |
| `tableLayout.rowsColumns.deleteColumns`           | Spalten löschen                                                                                 |
| `tableLayout.rowsColumns.insertAbove`             | Oberhalb einfügen                                                                               |
| `tableLayout.rowsColumns.insertBelow`             | Unterhalb einfügen                                                                              |
| `tableLayout.rowsColumns.insertLeft`              | Links einfügen                                                                                  |
| `tableLayout.rowsColumns.insertRight`             | Rechts einfügen                                                                                 |
| `tableLayout.merge.mergeCells`                    | Zellen verbinden                                                                                |
| `tableLayout.merge.splitCells`                    | Zellen teilen                                                                                   |
| `tableLayout.cellSize.distributeRows`             | Zeilen verteilen                                                                                |
| `tableLayout.cellSize.distributeColumns`          | Spalten verteilen                                                                               |
| `tableLayout.alignment.alignLeft`                 | Linksbündig                                                                                     |
| `tableLayout.alignment.alignCenter`               | Zentriert                                                                                       |
| `tableLayout.alignment.alignRight`                | Rechtsbündig                                                                                    |
| `tableLayout.alignment.alignTop`                  | Oben ausrichten                                                                                 |
| `tableLayout.alignment.alignMiddle`               | Vertikal zentrieren                                                                             |
| `tableLayout.alignment.alignBottom`               | Unten ausrichten                                                                                |
| `tableLayout.alignment.textDirection`             | Textrichtung                                                                                    |
| `tableLayout.alignment.cellMargins`               | Zellenränder                                                                                    |
| `tableLayout.tableSize.size`                      | Tabellengröße                                                                                   |
| `tableLayout.tableSize.height`                    | Höhe                                                                                            |
| `tableLayout.tableSize.width`                     | Breite                                                                                          |
| `tableLayout.tableSize.lockAspectRatio`           | Seitenverhältnis sperren                                                                        |
| `tableLayout.arrange.arrange`                     | Anordnen                                                                                        |
| `tableLayout.arrange.selectionPane`               | Auswahlbereich                                                                                  |
| `chartDesign.chartLayouts.addChartElement`        | Diagrammelement hinzufügen                                                                      |
| `chartDesign.chartLayouts.quickLayout`            | Katalog Schnelllayout                                                                           |
| `chartDesign.chartStyles.changeColors`            | Katalog Farben ändern                                                                           |
| `chartDesign.chartStyles.gallery`                 | Katalog Diagrammformatvorlagen                                                                  |
| `chartDesign.data.selectData`                     | Daten auswählen                                                                                 |
| `chartDesign.data.editData`                       | Daten bearbeiten                                                                                |
| `chartDesign.type.changeChartType`                | Diagrammtyp ändern                                                                              |
| `chartFormat.currentSelection.chartElements`      | Diagrammelemente                                                                                |
| `chartFormat.currentSelection.formatSelection`    | Auswahl formatieren                                                                             |
| `chartFormat.currentSelection.resetToMatchStyle`  | Zurücksetzen, um Format anzupassen                                                              |
| `smartArtDesign.createGraphic.addShape`           | Form hinzufügen                                                                                 |
| `smartArtDesign.createGraphic.addShapeBefore`     | Form davor hinzufügen                                                                           |
| `smartArtDesign.createGraphic.addShapeAbove`      | Form darüber hinzufügen                                                                         |
| `smartArtDesign.createGraphic.addBullet`          | Aufzählungszeichen hinzufügen                                                                   |
| `smartArtDesign.createGraphic.textPane`           | Textbereich                                                                                     |
| `smartArtDesign.createGraphic.promote`            | Höher stufen                                                                                    |
| `smartArtDesign.createGraphic.demote`             | Tiefer stufen                                                                                   |
| `smartArtDesign.createGraphic.rightToLeft`        | Von rechts nach links                                                                           |
| `smartArtDesign.createGraphic.moveUp`             | Nach oben                                                                                       |
| `smartArtDesign.createGraphic.moveDown`           | Nach unten                                                                                      |
| `smartArtDesign.layouts.gallery`                  | Katalog Layouts                                                                                 |
| `smartArtDesign.smartArtStyles.changeColors`      | Katalog Farben ändern                                                                           |
| `smartArtDesign.smartArtStyles.gallery`           | Katalog SmartArt-Formatvorlagen                                                                 |
| `smartArtDesign.reset.resetGraphic`               | Grafik zurücksetzen                                                                             |
| `smartArtDesign.reset.convert`                    | Konvertieren                                                                                    |
| `videoFormat.poster.current`                      | Aktuelles Bild                                                                                  |
| `videoFormat.poster.file`                         | Bild aus Datei                                                                                  |
| `videoFormat.poster.reset`                        | Posterbild zurücksetzen                                                                         |
| `videoFormat.adjust.corrections`                  | Korrekturen                                                                                     |
| `videoFormat.adjust.color`                        | Farbe                                                                                           |
| `videoFormat.pictureStyles.gallery`               | Videoformatvorlagen                                                                             |
| `videoFormat.pictureStyles.shape`                 | Videoform                                                                                       |
| `videoFormat.pictureStyles.border`                | Videorahmen                                                                                     |
| `videoFormat.pictureStyles.effects`               | Videoeffekte                                                                                    |
| `videoFormat.arrange.rotateRight`                 | Um 90° nach rechts drehen                                                                       |
| `videoFormat.size.width`                          | Breite                                                                                          |
| `videoFormat.size.height`                         | Höhe                                                                                            |
| `videoFormat.size.crop`                           | Zuschneiden                                                                                     |
| `audioFormat.adjust.corrections`                  | Korrekturen                                                                                     |
| `audioFormat.adjust.color`                        | Farbe                                                                                           |
| `audioFormat.pictureStyles.gallery`               | Bildformatvorlagen                                                                              |
| `audioFormat.pictureStyles.shape`                 | Form                                                                                            |
| `audioFormat.pictureStyles.border`                | Rahmen                                                                                          |
| `audioFormat.pictureStyles.effects`               | Bildeffekte                                                                                     |
| `audioFormat.arrange.rotateRight`                 | Um 90° nach rechts drehen                                                                       |
| `audioFormat.size.width`                          | Breite                                                                                          |
| `audioFormat.size.height`                         | Höhe                                                                                            |
| `playback.bookmarks.add`                          | Lesezeichen hinzufügen                                                                          |
| `playback.bookmarks.remove`                       | Lesezeichen entfernen                                                                           |
| `playback.editing.trim`                           | Kürzen                                                                                          |
| `playback.editing.fadeIn`                         | Einblenden                                                                                      |
| `playback.editing.fadeOut`                        | Ausblenden                                                                                      |
| `playback.options.volume`                         | Lautstärke                                                                                      |
| `playback.options.start`                          | Start                                                                                           |
| `playback.options.fullScreen`                     | Im Vollbild wiedergeben                                                                         |
| `playback.options.hide`                           | Bei Nichtwiedergabe ausblenden                                                                  |
| `playback.options.loop`                           | Wiederholen, bis zum Beenden                                                                    |
| `playback.options.rewind`                         | Zurückspulen nach der Wiedergabe                                                                |
| `playback.options.across`                         | Folienübergreifend wiedergeben                                                                  |
| `smartArtFormat.shapes.shape`                     | Form ändern                                                                                     |
| `smartArtFormat.shapes.larger`                    | Größer                                                                                          |
| `smartArtFormat.shapes.smaller`                   | Kleiner                                                                                         |
| `smartArtFormat.shapeStyles.gallery`              | Formenvorlagen                                                                                  |
| `smartArtFormat.shapeStyles.fill`                 | Fülleffekt                                                                                      |
| `smartArtFormat.shapeStyles.border`               | Formkontur                                                                                      |
| `smartArtFormat.wordArtStyles.gallery`            | WordArt-Formate                                                                                 |
| `smartArtFormat.wordArtStyles.color`              | Textfüllung                                                                                     |
| `smartArtFormat.wordArtStyles.bold`               | Fett                                                                                            |
| `smartArtFormat.wordArtStyles.italic`             | Kursiv                                                                                          |
| `smartArtFormat.arrange.bringForward`             | Eine Ebene nach vorne                                                                           |
| `smartArtFormat.arrange.sendBackward`             | Eine Ebene nach hinten                                                                          |
| `smartArtFormat.arrange.bringToFront`             | In den Vordergrund                                                                              |
| `smartArtFormat.arrange.sendToBack`               | In den Hintergrund                                                                              |
| `smartArtFormat.arrange.flipHorizontal`           | Horizontal kippen                                                                               |
| `smartArtFormat.arrange.flipVertical`             | Vertikal kippen                                                                                 |
| `smartArtFormat.arrange.group`                    | Gruppe                                                                                          |
| `smartArtFormat.arrange.ungroup`                  | Gruppierung aufheben                                                                            |
| `smartArtFormat.arrange.align`                    | Ausrichten                                                                                      |
| `smartArtFormat.arrange.mergeShapes`              | Formen vereinigen                                                                               |
| `smartArtFormat.arrange.crop`                     | Zuschneiden                                                                                     |
| `smartArtFormat.arrange.outlineWidth`             | Konturbreite                                                                                    |
| `smartArtFormat.size.width`                       | Breite                                                                                          |
| `smartArtFormat.size.height`                      | Höhe                                                                                            |

### Symbolleisten-Schaltflächen (`ribbon.hiddenButtons`) {#toolbar-buttons-ribbon-hiddenbuttons}

| Id            | Was es entfernt                                                                                                                                     |
| ------------- | --------------------------------------------------------------------------------------------------------------------------------------------------- |
| `share`       | Schaltfläche Freigeben / Zusammenarbeit in der Registerkartenzeile und der mobilen Symbolleiste.                                                    |
| `broadcast`   | Schaltfläche Übertragen (online präsentieren).                                                                                                      |
| `export`      | Schaltfläche Exportieren und die Seite Datei > Exportieren.                                                                                         |
| `undo`        | Schaltfläche Rückgängig in der Schnellzugriffsleiste.                                                                                               |
| `redo`        | Schaltfläche Wiederholen in der Schnellzugriffsleiste.                                                                                              |
| `record`      | Schaltfläche Aufzeichnen und die Menüband-Registerkarte Aufzeichnen.                                                                                |
| `notes`       | Umschalter für Notizen in der Statusleiste.                                                                                                         |
| `fullscreen`  | Vollbild-Umschalter.                                                                                                                                |
| `zoom`        | Der Zoom-Cluster (Vergrößern, Verkleinern, Anpassen).                                                                                               |
| `navigation`  | Der Cluster Vorherige / Nächste Folie.                                                                                                              |
| `mergeShapes` | Das Dropdown Formen vereinigen (Vereinigen, Kombinieren, Fragmentieren, Schnittmenge, Subtrahieren) in der Gruppe Anordnen der Registerkarte Start. |
| `crop`        | Beide Schaltflächen Zuschneiden für Bilder (Zuschneidemodus, Seitenverhältnis, Füllen, Einpassen): Start > Anordnen, Bildformat > Größe.            |

### Optionsseiten (`options.hiddenPages`) {#options-pages-options-hiddenpages}

| Id              | Seite                               |
| --------------- | ----------------------------------- |
| `general`       | Allgemein                           |
| `proofing`      | Dokumentprüfung                     |
| `save`          | Speichern                           |
| `language`      | Sprache                             |
| `accessibility` | Barrierefreiheit                    |
| `advanced`      | Erweitert                           |
| `ribbon`        | Menüband anpassen                   |
| `quickAccess`   | Symbolleiste für den Schnellzugriff |
| `addIns`        | Add-ins                             |
| `trust`         | Trust Center                        |
| `ai`            | KI                                  |

### Optionsabschnitte (`options.hiddenSections`) {#options-sections-options-hiddensections}

| Id                               | Abschnitt                                        |
| -------------------------------- | ------------------------------------------------ |
| `general.userInterface`          | Benutzeroberflächenoptionen                      |
| `general.personalize`            | Ihre Kopie des Viewers personalisieren           |
| `general.appearance`             | Viewer-Design                                    |
| `general.fonts`                  | Schriftarten                                     |
| `general.startup`                | Startoptionen                                    |
| `proofing.autoCorrect`           | AutoKorrektur-Optionen                           |
| `proofing.spellingOffice`        | Bei der Rechtschreibkorrektur                    |
| `proofing.spellingViewer`        | Bei der Rechtschreibkorrektur im Viewer          |
| `save.savePresentations`         | Präsentationen speichern                         |
| `save.cache`                     | Cache-Einstellungen                              |
| `accessibility.assistant`        | Machen Sie Ihr Dokument für andere zugänglich    |
| `accessibility.feedback`         | Feedbackoptionen                                 |
| `accessibility.display`          | Anzeigeoptionen der Anwendung                    |
| `advanced.editing`               | Bearbeitungsoptionen                             |
| `advanced.cutCopyPaste`          | Ausschneiden, Kopieren und Einfügen              |
| `advanced.imageQuality`          | Bildgröße und -qualität                          |
| `advanced.chart`                 | Diagramm                                         |
| `advanced.display`               | Anzeige                                          |
| `advanced.comments`              | Kommentare                                       |
| `advanced.slideShow`             | Bildschirmpräsentation                           |
| `advanced.print`                 | Drucken                                          |
| `advanced.pdf`                   | Als PDF speichern                                |
| `ribbon.shortcutReference`       | Tastenkürzel                                     |
| `quickAccess.quickAccessOptions` | Optionen der Symbolleiste für den Schnellzugriff |
| `trust.trustSettings`            | Sicherheitseinstellungen                         |

### Einstellungen (`options.hiddenSettings`, `options.locked`, `options.defaults`) {#settings-options-hiddensettings-options-locked-options-defaults}

| Id                                           | Typ     | Eingebauter Standard | Beschriftung                                                                                |
| -------------------------------------------- | ------- | -------------------- | ------------------------------------------------------------------------------------------- |
| `general.displayOptimization`                | string  | `'appearance'`       | Bei Verwendung mehrerer Bildschirme                                                         |
| `general.showMiniToolbar`                    | boolean | `true`               | Minisymbolleiste bei Auswahl anzeigen                                                       |
| `general.enableLivePreview`                  | boolean | `true`               | Livevorschau aktivieren                                                                     |
| `general.collapseRibbonAutomatically`        | boolean | `false`              | Menüband automatisch einklappen                                                             |
| `general.collapseSearchByDefault`            | boolean | `false`              | Suchfeld standardmäßig einklappen                                                           |
| `general.screenTipStyle`                     | string  | `'descriptions'`     | QuickInfo-Stil                                                                              |
| `general.userName`                           | string  | `''`                 | Benutzername                                                                                |
| `general.userInitials`                       | string  | `''`                 | Initialen                                                                                   |
| `general.showStartScreen`                    | boolean | `true`               | Startbildschirm beim Start dieser Anwendung anzeigen                                        |
| `general.enableCustomFontUpload`             | boolean | `false`              | Schriftdateien zu dieser Sitzung hinzufügen                                                 |
| `proofing.autoCorrectTwoInitialCapitals`     | boolean | `true`               | ZWei GRoßbuchstaben am Wortanfang korrigieren                                               |
| `proofing.autoCorrectCapitalizeFirstLetter`  | boolean | `true`               | Ersten Buchstaben im Satz großschreiben                                                     |
| `proofing.autoCorrectCapitalizeDayNames`     | boolean | `true`               | Wochentage großschreiben                                                                    |
| `proofing.autoCorrectSmartQuotes`            | boolean | `true`               | Gerade Anführungszeichen durch typografische ersetzen                                       |
| `proofing.autoCorrectHyphensToDash`          | boolean | `true`               | Bindestriche (--) durch Gedankenstrich ersetzen                                             |
| `proofing.autoCorrectFractions`              | boolean | `true`               | Brüche (1/2) durch Bruchzeichen (½) ersetzen                                                |
| `proofing.autoCorrectOrdinals`               | boolean | `true`               | Ordnungszahlen (1st) durch Hochstellung ersetzen                                            |
| `proofing.ignoreUppercase`                   | boolean | `true`               | Wörter in GROSSBUCHSTABEN ignorieren                                                        |
| `proofing.ignoreWordsWithNumbers`            | boolean | `true`               | Wörter mit Zahlen ignorieren                                                                |
| `proofing.ignoreInternetAddresses`           | boolean | `true`               | Internet- und Dateiadressen ignorieren                                                      |
| `proofing.flagRepeatedWords`                 | boolean | `true`               | Wiederholte Wörter markieren                                                                |
| `proofing.checkSpellingAsYouType`            | boolean | `false`              | Rechtschreibung während der Eingabe prüfen                                                  |
| `proofing.hideSpellingErrors`                | boolean | `false`              | Rechtschreibfehler ausblenden                                                               |
| `save.autoSave`                              | boolean | `true`               | Änderungen automatisch speichern (AutoSave)                                                 |
| `save.autoRecoverIntervalMinutes`            | number  | `2`                  | AutoWiederherstellen-Informationen speichern alle                                           |
| `save.keepLastAutoRecoveredVersion`          | boolean | `true`               | Letzte automatisch wiederhergestellte Version beibehalten, wenn ich ohne Speichern schließe |
| `save.defaultExportFormat`                   | string  | `'pptx'`             | Dateien in diesem Format speichern                                                          |
| `save.cacheRetentionDays`                    | number  | `14`                 | Tage, die Dateien im lokalen Dokumentcache aufbewahrt werden                                |
| `save.clearCacheOnClose`                     | boolean | `false`              | Dateien aus dem lokalen Dokumentcache löschen, wenn sie geschlossen werden                  |
| `accessibility.subtitleLanguage`             | string  | `'auto'`             | (im Dialog nicht angezeigt)                                                                 |
| `accessibility.showAccessibilityStatus`      | boolean | `true`               | Barrierefreiheitsstatus in der Statusleiste anzeigen                                        |
| `accessibility.feedbackWithSound`            | boolean | `false`              | Feedback mit Sound geben                                                                    |
| `accessibility.soundScheme`                  | string  | `'modern'`           | Soundschema                                                                                 |
| `accessibility.showShortcutKeysInScreenTips` | boolean | `true`               | Tastenkombinationen in QuickInfos anzeigen                                                  |
| `accessibility.reducedMotion`                | boolean | `false`              | Reduzierte Bewegung                                                                         |
| `advanced.autoSelectEntireWord`              | boolean | `true`               | Beim Auswählen automatisch das ganze Wort auswählen                                         |
| `advanced.allowTextDragAndDrop`              | boolean | `true`               | Ziehen und Ablegen von Text zulassen                                                        |
| `advanced.maximumUndoSteps`                  | number  | `100`                | Maximale Anzahl von Rückgängig-Schritten                                                    |
| `advanced.useSmartCutAndPaste`               | boolean | `true`               | Intelligentes Ausschneiden und Einfügen verwenden                                           |
| `advanced.showPasteOptionsButton`            | boolean | `true`               | Schaltfläche Einfügeoptionen anzeigen, wenn Inhalt eingefügt wird                           |
| `advanced.imageDefaultResolution`            | string  | `'highFidelity'`     | Standardauflösung                                                                           |
| `advanced.doNotCompressImages`               | boolean | `false`              | Bilder in der Datei nicht komprimieren                                                      |
| `advanced.chartPropertiesFollowDataPoint`    | boolean | `true`               | Eigenschaften folgen dem Diagrammdatenpunkt                                                 |
| `advanced.recentPresentationsCount`          | number  | `50`                 | Diese Anzahl zuletzt verwendeter Präsentationen anzeigen                                    |
| `advanced.showVerticalRuler`                 | boolean | `false`              | Lineale anzeigen                                                                            |
| `advanced.showGrid`                          | boolean | `false`              | Raster anzeigen                                                                             |
| `advanced.snapToGrid`                        | boolean | `false`              | Am Raster ausrichten                                                                        |
| `advanced.disableHardwareAcceleration`       | boolean | `false`              | Hardwaregrafikbeschleunigung deaktivieren                                                   |
| `advanced.disable3DRendering`                | boolean | `false`              | 3D-Rendering deaktivieren (für bessere Leistung)                                            |
| `advanced.pixelateMosaicAnimation`           | boolean | `false`              | Mosaikeffekt für Übergänge vom Typ Verpixeln anzeigen                                       |
| `advanced.openDocumentsView`                 | string  | `'savedView'`        | Alle Dokumente in dieser Ansicht öffnen                                                     |
| `advanced.slideShowShowMenuOnRightClick`     | boolean | `true`               | Menü bei Klick mit der rechten Maustaste anzeigen                                           |
| `advanced.slideShowShowPopupToolbar`         | boolean | `true`               | Popup-Symbolleiste anzeigen                                                                 |
| `advanced.slideShowPromptKeepInkAnnotations` | boolean | `true`               | Beim Beenden fragen, ob Freihandanmerkungen beibehalten werden sollen                       |
| `advanced.slideShowEndWithBlackSlide`        | boolean | `true`               | Mit schwarzer Folie beenden                                                                 |
| `advanced.slideShowKeepUpdated`              | boolean | `true`               | Folien aktuell halten                                                                       |
| `advanced.printInBackground`                 | boolean | `true`               | Im Hintergrund drucken                                                                      |
| `advanced.printHighQuality`                  | boolean | `false`              | Hohe Qualität                                                                               |
| `advanced.printUseMostRecentSettings`        | boolean | `true`               | Zuletzt verwendete Druckeinstellungen verwenden                                             |
| `advanced.printWhat`                         | string  | `'slides'`           | Druckbereich                                                                                |
| `advanced.printColorMode`                    | string  | `'color'`            | Farbe/Graustufen                                                                            |
| `advanced.printHiddenSlides`                 | boolean | `false`              | Ausgeblendete Folien drucken                                                                |
| `advanced.printScaleToFit`                   | boolean | `false`              | An Papier anpassen                                                                          |
| `advanced.printFrameSlides`                  | boolean | `false`              | Folien einrahmen                                                                            |
| `advanced.pdfIncludeHiddenSlides`            | boolean | `false`              | Ausgeblendete Folien einschließen                                                           |
| `advanced.pdfSlidesAsPictures`               | boolean | `false`              | Folien als Bilder speichern                                                                 |
| `advanced.showUnreadComments`                | boolean | `true`               | Ungelesene Kommentare kennzeichnen                                                          |
| `advanced.commentReadTrigger`                | string  | `'slide'`            | Kommentar als gelesen markieren                                                             |
| `advanced.rememberReadComments`              | boolean | `true`               | Auf diesem Gerät merken, welche Kommentare ich gelesen habe                                 |
| `quickAccess.visible`                        | boolean | `true`               | Symbolleiste für den Schnellzugriff anzeigen                                                |
| `quickAccess.position`                       | string  | `'above'`            | Position der Symbolleiste                                                                   |
| `quickAccess.showCommandLabels`              | boolean | `false`              | Befehlsbeschriftungen immer anzeigen                                                        |
| `trust.openInProtectedView`                  | boolean | `false`              | Präsentationen in der geschützten Ansicht öffnen                                            |
| `trust.allowExternalContent`                 | boolean | `false`              | Externe Inhalte zulassen (Remote-Bilder und -Medien)                                        |
| `trust.allowFontDownloads`                   | boolean | `true`               | Schriftarten herunterladen, die nicht installiert oder eingebettet sind (Google Fonts)      |
| `trust.confirmExternalHyperlinks`            | boolean | `true`               | Vor dem Öffnen externer Hyperlinks bestätigen                                               |

### Seiten der Registerkarte Datei (`backstage.hiddenPages`) {#file-tab-pages-backstage-hiddenpages}

| Id        | Seite           |
| --------- | --------------- |
| `home`    | Start           |
| `new`     | Neu             |
| `open`    | Öffnen          |
| `info`    | Informationen   |
| `save`    | Speichern       |
| `saveAs`  | Speichern unter |
| `print`   | Drucken         |
| `share`   | Freigeben       |
| `export`  | Exportieren     |
| `close`   | Schließen       |
| `account` | Konto           |
| `options` | Optionen        |

### Karten der Registerkarte Datei (`backstage.hiddenCards`) {#file-tab-cards-backstage-hiddencards}

| Id               | Karte                             |
| ---------------- | --------------------------------- |
| `protect`        | Präsentation schützen             |
| `inspect`        | Präsentation prüfen               |
| `embedFonts`     | Schriftarten einbetten            |
| `signatures`     | Digitale Signaturen               |
| `versionHistory` | Versionsverlauf                   |
| `saveAsPptx`     | PowerPoint-Präsentation           |
| `saveAsPpsx`     | PowerPoint-Bildschirmpräsentation |
| `saveAsPptm`     | Präsentation mit Makros           |
| `saveAsPpt`      | PowerPoint 97-2003-Präsentation   |
| `pdf`            | PDF erstellen                     |
| `png`            | Aktuelle Folie exportieren        |
| `video`          | Video erstellen                   |
| `gif`            | Animiertes GIF erstellen          |
| `json`           | Als JSON exportieren              |
| `copyImage`      | Als Bild kopieren                 |
| `print`          | Präsentation drucken              |
| `share`          | Mit anderen teilen                |

### Kontextmenü-Befehle des Hosts {#host-context-menu-commands}

Alle fünf Bindungen akzeptieren `contextMenu.extraElementCommands` und `contextMenu.extraCanvasCommands`. Diese Arrays enthalten Befehle der Form `{ id, label, group?, disabled?, onSelect }`. Beschriftungen sind vom Host gelieferter reiner Text. `group` ist `"top"` (der Standard) oder `"bottom"`, getrennt von den eingebauten Befehlen. IDs sind von den eingebauten IDs isoliert; bei doppelten Host-IDs bleibt der erste Eintrag erhalten.

Element-Callbacks erhalten `{ slideIndex, elementIds }`; Zeichenflächen-Callbacks erhalten `{ slideIndex }`. `slideIndex` ist nullbasiert. Der Kontext ist ein unveränderlicher Snapshot der wirksamen Auswahl zu dem Zeitpunkt, als der Befehl angeboten wurde. `disabled` akzeptiert einen booleschen Wert oder ein Prädikat, das diesen Kontext erhält. Ein deaktivierter Befehl kann nicht ausgeführt werden. Das Menü schließt sich, bevor `onSelect` ausgeführt wird.

```ts
viewer.setCustomization({
	contextMenu: {
		extraElementCommands: [
			{
				id: 'send-to-chat',
				label: 'Send to chat',
				disabled: ({ elementIds }) => elementIds.length === 0,
				onSelect: ({ slideIndex, elementIds }) => sendToChat(slideIndex, elementIds),
			},
		],
		extraCanvasCommands: [
			{
				id: 'send-slide',
				label: 'Send slide',
				group: 'bottom',
				onSelect: ({ slideIndex }) => sendSlide(slideIndex),
			},
		],
	},
});
```

Verwenden Sie die Prop, den Input oder die Option `customization` oder `setCustomization` / `updateCustomization`, um Befehle live zu ersetzen. Callbacks bleiben im Speicher und werden nicht in den Viewer-Einstellungen gespeichert. Das Deaktivieren des entsprechenden Menüs entfernt auch die Host-Befehle.

### Element-Kontextmenü (`contextMenu.hiddenElementCommands`) {#element-context-menu-contextmenu-hiddenelementcommands}

| Id                       | Eintrag                        |
| ------------------------ | ------------------------------ |
| `copy`                   | Kopieren                       |
| `cut`                    | Ausschneiden                   |
| `paste`                  | Einfügen                       |
| `duplicate`              | Duplizieren                    |
| `edit-text`              | Text bearbeiten                |
| `edit-points`            | Punkte bearbeiten              |
| `edit-object`            | Objekt bearbeiten              |
| `bring-forward`          | Eine Ebene nach vorne          |
| `send-backward`          | Eine Ebene nach hinten         |
| `bring-front`            | In den Vordergrund             |
| `send-back`              | In den Hintergrund             |
| `ai-ask`                 | KI dazu befragen               |
| `ai-fix`                 | Mit KI korrigieren             |
| `comment`                | Kommentar hinzufügen           |
| `hyperlink`              | Hyperlink bearbeiten           |
| `table-insert-row-above` | Zeile oberhalb einfügen        |
| `table-insert-row-below` | Zeile unterhalb einfügen       |
| `table-delete-row`       | Zeile löschen                  |
| `table-insert-col-left`  | Spalte links einfügen          |
| `table-insert-col-right` | Spalte rechts einfügen         |
| `table-delete-col`       | Spalte löschen                 |
| `table-merge-selected`   | Ausgewählte Zellen verbinden   |
| `table-merge-right`      | Nach rechts verbinden          |
| `table-merge-down`       | Nach unten verbinden           |
| `table-split`            | Zelle teilen                   |
| `group`                  | Gruppe                         |
| `ungroup`                | Gruppierung aufheben           |
| `crop`                   | Zuschneiden                    |
| `merge-union`            | Formen vereinigen              |
| `merge-combine`          | Formen kombinieren             |
| `merge-fragment`         | Formen fragmentieren           |
| `merge-intersect`        | Formen schneiden               |
| `merge-subtract`         | Formen subtrahieren            |
| `save-as-picture`        | Als Grafik speichern...        |
| `edit-alt-text`          | Alternativtext bearbeiten...   |
| `size-and-position`      | Größe und Position...          |
| `format-shape`           | Form formatieren...            |
| `format-chart-element`   | Diagrammbereich formatieren... |
| `delete`                 | Löschen                        |

### Kontextmenü der leeren Zeichenfläche (`contextMenu.hiddenCanvasCommands`) {#empty-canvas-context-menu-contextmenu-hiddencanvascommands}

| Id                  | Eintrag                    |
| ------------------- | -------------------------- |
| `paste`             | Einfügen                   |
| `layout`            | Layout                     |
| `reset-slide`       | Folie zurücksetzen         |
| `format-background` | Hintergrund formatieren... |
| `grid-and-guides`   | Raster und Führungslinien  |
| `ruler`             | Lineal                     |

### Menü Punkte bearbeiten (`contextMenu.hiddenEditPointsCommands`) {#edit-points-menu-contextmenu-hiddeneditpointscommands}

| Id                 | Eintrag                  |
| ------------------ | ------------------------ |
| `add-point`        | Punkt hinzufügen         |
| `delete-point`     | Punkt löschen            |
| `delete-segment`   | Segment löschen          |
| `open-path`        | Pfad öffnen              |
| `close-path`       | Pfad schließen           |
| `smooth-point`     | Weicher Punkt            |
| `straight-point`   | Gerader Punkt            |
| `corner-point`     | Eckpunkt                 |
| `straight-segment` | Gerades Segment          |
| `curved-segment`   | Gekrümmtes Segment       |
| `exit`             | Punktbearbeitung beenden |

### Editor-Tastenkürzel (`keyboard.disabled`, `keyboard.remap`) {#editor-shortcuts-keyboard-disabled-keyboard-remap}

| Id                   | Befehl                                                                               |
| -------------------- | ------------------------------------------------------------------------------------ |
| `undo`               | Rückgängig (Strg/Cmd+Z).                                                             |
| `redo`               | Wiederholen (Strg/Cmd+Y, Strg/Cmd+Umschalt+Z).                                       |
| `copy`               | Die Auswahl kopieren (Strg/Cmd+C).                                                   |
| `cut`                | Die Auswahl ausschneiden (Strg/Cmd+X).                                               |
| `paste`              | Einfügen (Strg/Cmd+V).                                                               |
| `duplicate`          | Die Auswahl duplizieren (Strg/Cmd+D).                                                |
| `delete`             | Die Auswahl löschen (Entf, Rücktaste).                                               |
| `selectAll`          | Alle Elemente der Folie auswählen (Strg/Cmd+A).                                      |
| `group`              | Die Auswahl gruppieren (Strg/Cmd+G).                                                 |
| `ungroup`            | Gruppierung aufheben (Strg/Cmd+Umschalt+G).                                          |
| `nudge`              | Die Auswahl mit den Pfeiltasten verschieben (nur deaktivierbar; nicht neu belegbar). |
| `prevSlide`          | Vorherige Folie (ArrowLeft ohne Auswahl).                                            |
| `nextSlide`          | Nächste Folie (ArrowRight ohne Auswahl).                                             |
| `escape`             | Escape: den aktuellen Modus verlassen (nur deaktivierbar; nicht neu belegbar).       |
| `find`               | Suchen (Strg/Cmd+F).                                                                 |
| `findReplace`        | Suchen und ersetzen (Strg/Cmd+H).                                                    |
| `toggleShortcuts`    | Übersicht der Tastenkürzel (?, Strg/Cmd+/).                                          |
| `alignLeft`          | Text linksbündig ausrichten (Strg/Cmd+L).                                            |
| `alignCenter`        | Text zentrieren (Strg/Cmd+E).                                                        |
| `alignRight`         | Text rechtsbündig ausrichten (Strg/Cmd+R).                                           |
| `alignJustify`       | Text im Blocksatz ausrichten (Strg/Cmd+J).                                           |
| `increaseFontSize`   | Schriftgrad vergrößern (Strg/Cmd+Umschalt+>).                                        |
| `decreaseFontSize`   | Schriftgrad verkleinern (Strg/Cmd+Umschalt+<).                                       |
| `copyFormat`         | Formatierung kopieren (Strg/Cmd+Umschalt+C).                                         |
| `pasteFormat`        | Formatierung einfügen (Strg/Cmd+Umschalt+V).                                         |
| `newSlide`           | Neue Folie (Strg/Cmd+M).                                                             |
| `hyperlink`          | Einen Hyperlink einfügen oder bearbeiten (Strg/Cmd+K).                               |
| `clearFormatting`    | Zeichenformatierung löschen (Strg/Cmd+Leertaste).                                    |
| `cycleSelectionNext` | Das nächste Element auswählen (Tab, innerhalb der Folie).                            |
| `cycleSelectionPrev` | Das vorherige Element auswählen (Umschalt+Tab, innerhalb der Folie).                 |
| `editText`           | Den Text des ausgewählten Objekts bearbeiten (Eingabetaste, innerhalb der Folie).    |
| `pasteSpecial`       | Inhalte einfügen (Strg/Cmd+Alt+V).                                                   |

### Bereiche (`hiddenPanels`) {#panels-hiddenpanels}

| Id                   | Bereich                                                                                                              |
| -------------------- | -------------------------------------------------------------------------------------------------------------------- |
| `statusBar`          | Die Statusleiste unter der Zeichenfläche (Folienzähler, Zoom, Ansichtsschaltflächen).                                |
| `slidesPane`         | Die Leiste mit den Folienminiaturen links.                                                                           |
| `inspector`          | Der Format-/Eigenschaften-Inspektor rechts.                                                                          |
| `notes`              | Der Sprechernotizen-Bereich unter der Zeichenfläche.                                                                 |
| `quickAccessToolbar` | Die Schnellzugriffsleiste in der Titelleiste (Speichern, Rückgängig, Wiederholen, ...).                              |
| `titleBar`           | Die Titelleiste über dem Menüband (Dateiname, Schnellzugriff, Konto).                                                |
| `primaryToolbar`     | Die Zeile über den Menübandregistern (Umschalter für Folien und Inspektor, Präsentieren, Einstellungen, Mehr).       |
| `selectionPane`      | Der Auswahlbereich und Ansicht > Auswahlbereich.                                                                     |
| `findReplace`        | Der Bereich Suchen und Ersetzen, Start > Suchen / Ersetzen und ihre Tastenkürzel.                                    |
| `accessibilityPane`  | Der Bereich der Barrierefreiheitsprüfung, Überprüfen > Barrierefreiheit prüfen und Hilfe > Barrierefreiheitsprüfung sowie das Ergebnis der Prüfung in der Statusleiste. |
| `comparePane`        | Der Bereich Vergleichen und Überprüfen > Vergleichen.                                                                |

### Funktionen (`disabledFeatures`) {#features-disabledfeatures}

| Id              | Was es abschaltet                                                                                                    |
| --------------- | -------------------------------------------------------------------------------------------------------------------- |
| `ai`            | Der KI-Assistent: Umschalter der Symbolleiste, Chat-Bereich, KI-Einträge im Kontextmenü, die Optionsseite KI.        |
| `collaboration` | Zusammenarbeit in Echtzeit: Schaltflächen Freigeben und Übertragen, Dialoge und Dateiseiten.                         |
| `comments`      | Kommentieren: der Kontextmenü-Eintrag Kommentar hinzufügen und die Gruppen Kommentare unter Einfügen und Überprüfen. |
| `presentMode`   | Einstiegspunkte der Bildschirmpräsentation: die Menüband-Registerkarte Bildschirmpräsentation.                       |
| `editPoints`    | Punkte bearbeiten: der Kontextmenü-Eintrag Punkte bearbeiten und der Punktbearbeitungsmodus, den er öffnet.          |

### Dialoge (`hiddenDialogs`) {#dialogs-hiddendialogs}

| Id                   | Was es entfernt                                                                                    |
| -------------------- | -------------------------------------------------------------------------------------------------- |
| `options`            | Datei > Optionen (der Einstellungsdialog) und der Eintrag der Registerkarte Datei, der ihn öffnet. |
| `share`              | Der Dialog Freigeben, seine Symbolleisten-Schaltfläche, die Seite Datei > Freigeben und die Karte. |
| `broadcast`          | Der Dialog Übertragen und seine Schaltfläche.                                                      |
| `print`              | Der Dialog Drucken, die Seite Datei > Drucken und die Karte.                                       |
| `export`             | Die Seite Datei > Exportieren, ihre Karten und die Schaltfläche Exportieren.                       |
| `hyperlink`          | Der Dialog Hyperlink einfügen: Einfügen > Link, der Menüeintrag Link und sein Tastenkürzel.        |
| `equation`           | Der Formeleditor und Einfügen > Formel.                                                            |
| `pasteSpecial`       | Der Dialog Inhalte einfügen und sein Tastenkürzel.                                                 |
| `slideTemplates`     | Der Katalog der Folienvorlagen und sein Eintrag am Ende des Menüs Start > Neue Folie.              |
| `passwordProtection` | Der Dialog zum Kennwortschutz und die Karte Schützen unter Datei > Informationen.                  |
| `signatures`         | Der Dialog für digitale Signaturen und die Karte Signaturen unter Datei > Informationen.           |

### Exportformate (`hiddenExportFormats`) {#export-formats-hiddenexportformats}

| Id          | Format                                                      |
| ----------- | ----------------------------------------------------------- |
| `pdf`       | Als PDF exportieren.                                        |
| `png`       | Die aktuelle Folie als PNG exportieren.                     |
| `video`     | Die Präsentation als Video exportieren.                     |
| `gif`       | Die Präsentation als animiertes GIF exportieren.            |
| `json`      | Die geparste Präsentation als JSON exportieren.             |
| `copyImage` | Die aktuelle Folie als Bild in die Zwischenablage kopieren. |

### Fähigkeiten (`capabilities`) {#capabilities-capabilities}

| Id        | Was `false` entfernt                                                                                          |
| --------- | ------------------------------------------------------------------------------------------------------------- |
| `edit`    | Bearbeiten. `false` öffnet die Präsentation schreibgeschützt, was auch immer die Edit-Prop sagt.              |
| `export`  | Exportieren: dasselbe wie das Ausblenden des Dialogs `export`.                                                |
| `print`   | Drucken: dasselbe wie das Ausblenden des Dialogs `print`.                                                     |
| `share`   | Freigeben: blendet die Dialoge `share` und `broadcast` aus.                                                   |
| `copy`    | Inhalt herauskopieren: Kopieren, Ausschneiden, Als Grafik speichern, ihre Tastenkürzel und Als Bild kopieren. |
| `present` | Präsentieren: dasselbe wie das Deaktivieren der Funktion `presentMode`.                                       |
| `comment` | Kommentieren: dasselbe wie das Deaktivieren der Funktion `comments`.                                          |

### Ersetzbare Bereiche (`regions`) {#replaceable-regions-regions}

| Id                  | Bereich                                                                                                               |
| ------------------- | --------------------------------------------------------------------------------------------------------------------- |
| `inspector`         | Die rechte Inspektor-Spalte (der Bereich, nicht sein Zustand geöffnet/geschlossen).                                   |
| `slidesPane`        | Die Leiste mit den Folienminiaturen links.                                                                            |
| `notes`             | Der Sprechernotizen-Bereich unter der Zeichenfläche.                                                                  |
| `statusBar`         | Die Statusleiste unter der Zeichenfläche.                                                                             |
| `dialog.options`    | Der Inhalt von Datei > Optionen (dem Einstellungsdialog). Der Kontext ergänzt `options`, `setOption`, `resetOptions`. |
| `dialog.share`      | Der Inhalt des Dialogs Freigeben.                                                                                     |
| `dialog.broadcast`  | Der Inhalt des Dialogs Übertragen.                                                                                    |
| `dialog.print`      | Der Inhalt des Dialogs Drucken.                                                                                       |
| `backstage.home`    | Der Inhalt von Datei > Start.                                                                                         |
| `backstage.new`     | Der Inhalt von Datei > Neu.                                                                                           |
| `backstage.open`    | Der Inhalt von Datei > Öffnen.                                                                                        |
| `backstage.info`    | Der Inhalt von Datei > Informationen.                                                                                 |
| `backstage.save`    | Der Inhalt von Datei > Speichern.                                                                                     |
| `backstage.saveAs`  | Der Inhalt von Datei > Speichern unter.                                                                               |
| `backstage.print`   | Der Inhalt von Datei > Drucken.                                                                                       |
| `backstage.share`   | Der Inhalt von Datei > Freigeben.                                                                                     |
| `backstage.export`  | Der Inhalt von Datei > Exportieren.                                                                                   |
| `backstage.close`   | Der Inhalt von Datei > Schließen.                                                                                     |
| `backstage.account` | Der Inhalt von Datei > Konto.                                                                                         |
| `backstage.options` | Der Inhalt von Datei > Optionen.                                                                                      |

### Zeichenwerkzeuge (`hiddenDrawingTools`) {#drawing-tools-hiddendrawingtools}

| Id              | Werkzeug           |
| --------------- | ------------------ |
| `freeformShape` | Freihandform: Form |
| `curve`         | Kurve              |

<!-- customization-reference:end -->
