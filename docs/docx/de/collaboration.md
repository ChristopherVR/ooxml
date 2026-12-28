# Protokoll zur Zusammenarbeit

Die Web Component unterstützt zwei sich gegenseitig ausschließende Modi der Zusammenarbeit: durch eine Autorität geordnete ProseMirror-Schritte und das optionale Zusammenführen mit Yjs über eine von der Anwendung verwaltete `CollabSession`. Beide verwenden denselben Editor und dieselben sechs Framework-Adapter. Der Host ist für Transport, Authentifizierung, Persistenz und den Zeitpunkt des Exports zuständig.

## Live-Demo: zwei Fenster, beliebiges Framework

Eine Sitzung ist nur ein Name. Die beiden Bereiche unten sind getrennte Demo-Apps, die aus verschiedenen Framework-Adaptern (React und Vue) gebaut wurden und der Sitzung `docs-collab` beitreten: Der erste Bereich öffnet das Beispieldokument und hostet die Sitzung, der zweite tritt über den Namen bei und erhält das Dokument, jede Änderung und den Cursor der anderen Person. Tippen Sie in einem der beiden Bereiche.

<iframe
	src="/ooxml/docx/demo/?sample=1&room=docs-collab&name=Ada"
	title="docx-viewer-Sitzungshost (React)"
	loading="lazy"
	style="width: 100%; height: 640px; border: 1px solid var(--vp-c-divider); border-radius: 8px"
></iframe>

<iframe
	src="/ooxml/docx/demo-vue/?room=docs-collab&name=Grace"
	title="docx-viewer-Sitzungsgast (Vue)"
	loading="lazy"
	style="width: 100%; height: 640px; border: 1px solid var(--vp-c-divider); border-radius: 8px; margin-top: 1rem"
></iframe>

### Beliebige zwei Frameworks kombinieren

Jede Demo akzeptiert `?room=<session>`. Das Fenster, das zusätzlich `sample=1` angibt, hostet die Sitzung; jedes andere Fenster mit demselben `room` tritt ihr bei, in welchem Framework es auch gebaut wurde. Die [Live-Demo](/de/#live-demo) auf der Startseite bietet für jedes Fenster eine Framework-Auswahl, und in zwei Tabs können Sie zum Beispiel `/demo-angular/?sample=1&room=my-room` und `/demo-svelte/?room=my-room` öffnen.

### Wie die Demo das umsetzt und warum sie nur im selben Browser funktioniert

Das Protokoll des Editors ist transportneutral, daher liefert die Demo den Transport: einen `BroadcastChannel`, benannt nach der Sitzung. Das Hostfenster betreibt die Referenzautorität im Arbeitsspeicher (`createCollaborationAuthority`), ordnet die Schrittstapel aller Beteiligten und sendet die akzeptierten per Broadcast; ein Gast startet mit dem Ausgangsdokument des Hosts und spielt die akzeptierten Stapel nach, sodass das Framework des jeweiligen Fensters keine Rolle spielt. Ein `BroadcastChannel` verbindet Fenster, Tabs und Frames eines einzigen Browserprofils und sonst nichts; die Sitzung endet, wenn ihr Hostfenster geschlossen wird, und es wird nichts gespeichert. Für Personen auf verschiedenen Rechnern muss Ihre Anwendung Transport, Autorität, Identität und Speicherung bereitstellen (siehe unten).

Es gibt außerdem eine [Einzelseiten-Demo](/demo/collaboration.html){target="_self"} mit zwei Editoren auf einer Seite und einer Schaltfläche **Pause delivery**, um gleichzeitige Änderungen auszuprobieren; mit `?guest=vue` läuft ihr zweiter Editor in einem anderen Framework.

## Was unterstützt wird und was nicht

| Unterstützt                                                                                                 | Nicht unterstützt                                                                                                                   |
| ----------------------------------------------------------------------------------------------------------- | ----------------------------------------------------------------------------------------------------------------------------------- |
| Geordnete, validierte ProseMirror-Schrittstapel über eine Autorität                                         | Ein gehosteter Server, Netzwerk, Authentifizierung oder Persistenz (dafür ist der Host zuständig)                                   |
| Yjs-Zusammenführung von Text und Formatierung, relative Cursor, Kommentarfäden, lokales Rückgängigmachen    | Gleichzeitige Bearbeitung derselben Formatvorlage; Zusammenführen derselben Fußnote, Kopf- oder Fußzeile mit einer früheren Version |
| Notizen, Kopf- und Fußzeilen, Seiteneinrichtung, Abschnittsumbrüche und neue Listen, eines nach dem anderen | Verbinden, Teilen, Verschieben und Verteilen von Zellen; Serienbriefe, Designs und Verzeichnisse                                    |
| Eine Referenzautorität im Arbeitsspeicher für Tests und die lokale Demo                                     |                                                                                                                                     |

## Yjs-Modus {#yjs-mode}

Laden Sie in jedem Editor dasselbe DOCX-Quellpaket, einschließlich seiner Medien, Formatvorlagen, Kommentare, Notizen und opaken Teile. Der Host stellt eine stabile `documentId` für dieses Paket bereit und bestimmt genau einen Ersteller des Raums. Diese Kennung ist ein Vertrag des Hosts, kein Authentifizierungstoken und keine automatische Paketprüfsumme.

```ts
import { createCollabSession, transportProvider } from 'ooxml-core/collab';

const session = createCollabSession({
	roomId,
	provider: transportProvider({ transport }), // Application-owned transport
	user: { name: 'Ada', role: 'collaborator' },
});
if (!session.synced) {
	await new Promise<void>((resolve) => {
		const off = session.on('synced', (synced) => {
			if (synced) {
				off();
				resolve();
			}
		});
	});
}
editor.startYjsCollaboration(session, {
	documentId: sourcePackageId,
	initializeIfEmpty: designatedCreator,
});
editor.publishPresence({ name: 'Ada', color: '#2563eb' });
```

Warten Sie vor dem Beitritt auf die tatsächliche anfängliche Provider-Synchronisierung und nicht auf das Schreib-Gate der Karenzzeit. Der Ersteller befüllt einen leeren Raum; andere Teilnehmer übernehmen den vorhandenen Textkörper sowie die Seiten- und Abschnittsattribute, statt sie mit einem lokalen Snapshot zu überschreiben. Eine abweichende Dokument-ID oder ein abweichendes Raumformat lehnt den Beitritt ab.

Wirft der Beitritt aus diesem oder einem anderen Grund eine Ausnahme, ist der Editor in keinem Raum und hat das Dokument, das er vorher hatte, samt Verlauf zum Rückgängigmachen: Er kann erneut beitreten oder ein anderes Dokument öffnen. Der Raum ist dann wie zuvor, oder er hat das ganze Dokument seines Erstellers, dessen nächster Versuch diesem beitritt. Der Beitritt ersetzt das geöffnete Dokument. Wer es geändert hatte, wird in diesem Moment [darauf hingewiesen](#notices), aber der Editor behält die Änderungen nicht: Ein Host, der eine Kopie anbieten möchte, prüft vor dem Beitritt `dirty` und ruft `save()` auf. Was als Änderung zählt:

- Verglichen werden der Text und sein Aussehen, Bilder und Tabellen, Seiteneinrichtung und Seitenfarbe, Kopf- und Fußzeilen und Fußnoten, ob die Änderungsverfolgung aktiv ist, die Kommentare mit ihren Autoren und ihrem Auflösungsstatus sowie Listen nach ihren Ebenen, gleich welche Nummern sie haben.
- Nicht verglichen wird, was der Beitritt nicht ersetzt, etwa die Dokumenteigenschaften, der Serienbrief und der Formatvorlagenkatalog.
- Es wird nichts gemeldet, wenn das Dokument so ist, wie es geöffnet oder zuletzt gespeichert wurde, auch nach einer zurückgenommenen Änderung, oder wenn der Raum dasselbe enthält. Inhalt, den der Host oder der Assistent mit `replaceContent` einsetzt, ist eine Änderung.
- Bei einem verlassenen Raum zählt das Dokument so, wie es damals war, wenn der Raum alles hat, was bis dahin darin getippt und gelöscht wurde. Was außer Reichweite des Raums getippt oder gelöscht wurde und dort nie ankam, wird gemeldet, sofern das Dokument nicht nach dem Verlassen gespeichert wurde.
- Die Dokumente werden als Ganzes verglichen. Hat der Raum dieselbe Änderung und noch mehr, erscheint der Hinweis, obwohl nichts verloren geht. Ebenso, wenn beide dieselbe Änderung nachverfolgt haben, da jede ihren eigenen Autor und Zeitpunkt hat.

`stopCollaboration()` verlässt den Raum immer; kann dessen Inhalt nicht mehr gelesen werden, meldet ein `document-error` dies, und das angezeigte Dokument bleibt.
Eine Autoritätssitzung und eine Yjs-Sitzung können einen Editor nicht gleichzeitig steuern.

Das aktuelle gemeinsame Word-Schema initialisiert Räume vom Typ `word-yjs-v3`. Jede modellierte direkte Eigenschaft eines Bildes, eines Notizverweises, einer Feldmarkierung oder eines Umbruchs hat ein eigenes Attribut über ihrer importierten Eigenschaftsbasis. Gleichzeitige Änderungen verschiedener Eigenschaften werden zusammengeführt, einschließlich des Entfernens von Eigenschaften; das lokale Rückgängigmachen behält die Änderungen des anderen Autors bei. Konflikte bei derselben Eigenschaft folgen der Yjs-Reihenfolge. Der Formatierungsverlauf hat weiterhin einen vorherigen Snapshot und einen Autor pro Run; die vollständige gleichzeitige Zuordnung von Überarbeitungen bei mehreren Autoren ist noch nicht abgeschlossen.

Das ändert die Raumkompatibilität: Der aktualisierte Viewer lehnt Räume der Versionen v1 und v2 ab, und alte Clients lehnen v3-Räume ab. Core-Konsumenten mit älteren Schemas können weiterhin passende v1/v2-Räume verwenden, nur mit Textkommentaren. Um einen persistierten Raum zu aktualisieren, exportieren Sie sein aktuelles DOCX mit dem passenden alten Client, laden Sie dieses Paket in aktualisierten Clients und lassen Sie den bestimmten Ersteller einen neuen leeren v3-Raum initialisieren. Halten Sie alle Teilnehmer auf dem passenden Schema. Das Binding schreibt einen aktiven Raum nicht um und migriert die Provider-Persistenz nicht automatisch.

Der Yjs-Modus verwendet das stabile Yjs-13-Binding `y-prosemirror` 1.3.7. Attribute auf Dokumentebene haben eine eigene Zuordnung, weil das Binding sie nicht synchronisiert. Text, Formatierung und nachverfolgte Überarbeitungsmarkierungen werden über das Textkörper-Fragment übertragen. Neu eingefügte Bildteile in PNG, JPEG, GIF, BMP und SVG nutzen das gemeinsame Asset-Routing des Cores mit rohen binären Nutzdaten; Namen sind pro Client eindeutig und Teile sind unveränderlich. Bildbytes bleiben nach dem Beenden der Zusammenarbeit für Rückgängigmachen/Wiederholen und Exporte verfügbar. Vorhandene Paket-Assets verbleiben in der jeweiligen passend geladenen Quelle jedes Editors. Der Host steuert weiterhin die Exportsynchronisierung und die Raumpersistenz; dies koordiniert keine gleichzeitigen Speichervorgänge und belegt keinen verlustfreien Export.

Auch die Aufzeichnungseinstellung für die Änderungsverfolgung wird über Dokumenttransaktionen übertragen. Das Umschalten aktualisiert die anderen Teilnehmer, nimmt am lokalen Rückgängigmachen/Wiederholen teil und wird als `w:trackRevisions` exportiert. Beim Beitritt zu einem kompatiblen Raum ohne diese Einstellung bleibt der Wert des geladenen Pakets erhalten, bis ein Teilnehmer ihn ändert. Überarbeitungsmarkierungen behalten den Namen des bearbeitenden Autors und den UTC-Zeitstempel der aufzeichnenden Transaktion. Die anderen Teilnehmer behalten diese Werte, statt fremde Änderungen neu zuzuordnen; vom Client gelieferte Namen und Uhren authentifizieren weder Urheberschaft noch Zeit.

Strg/Cmd+Z und das Rückgängigmachen im Menüband nutzen den lokalen Yjs-Verlauf. Auch normales Bearbeiten hält Fadendatensätze und Anker in rückgängig machbaren Transaktionen; lokale Fadensnapshots sind von den Yjs-Dokumentattributen ausgenommen. Nach dem Beenden von Yjs werden seine aktuellen Fäden zum normalen Verlaufssnapshot. Der Verlauf übersteht das Lösen und erneute Einbinden des Editors; getrennte Ansichten übernehmen Änderungen beim erneuten Einbinden. Awareness verwendet relative Positionen für die Zuordnung von Cursor und Auswahl, mit der vorhandenen lokalisierten Cursor-Oberfläche. `publishPresence` aktualisiert das Awareness-Profil und liefert im Yjs-Modus `null`; `leavePresence` löscht den Cursor. Der Provider überträgt Awareness direkt, daher bleiben `presence-send` und `receivePresence` APIs des Autoritätsmodus.

`reconnectCollaboration()` startet den Yjs-Provider neu und behält dabei das gemeinsame Dokument. `resyncCollaboration()` fordert einen Zustandsaustausch an und liefert `false`, wenn der Provider dies nicht kann. Der Host kann außerdem `session.connect()`, `disconnect()`, `peers()`, Abonnements für Status/Synchronisierung/Fehler und `destroy()` verwenden. `stopCollaboration()` löst das Word-Binding und behält den aktuellen Inhalt sowie neue Bild-Assets, auch während der Editor nicht eingebunden ist; die vom Host verwaltete Sitzung wird dabei nicht zerstört. Zerstören Sie diese Sitzung, wenn der Host den Raum verlässt.

Schreibgeschützte Editoren und Betrachterrollen empfangen Remote-Aktualisierungen, blockieren aber lokale Dokumentschreibvorgänge. Client-Rollen sind nur beratend: Erzwingen Sie die Autorisierung zusätzlich im Server oder Provider. Ein vollständiger Paket-Bootstrap ist noch nicht abgeschlossen.

### Kopf- und Fußzeilen, Seiteneinrichtung und Tabellen {#headers-footers-page-setup-and-tables}

Beide Modi teilen Kopf- und Fußzeilen sowie die Seiteneinrichtung Eintrag für Eintrag: den Text jeder Kopf- oder Fußzeile, welche davon ein Abschnitt zeigt, jeden Abschnittsumbruch und jede Einstellung eines Abschnitts. Seitengröße und -ausrichtung zählen als eine Einstellung, ebenso die Zeilennummerierung. Änderungen an verschiedenen Einträgen bleiben alle erhalten. Von zwei gleichzeitigen Änderungen am selben Eintrag bleibt eine, für alle dieselbe, außer beim Text einer Kopfzeile, Fußzeile oder Notiz: Was mehrere gleichzeitig in eine davon schreiben, wird wie im Textkörper Buchstabe für Buchstabe zusammengesetzt, mit Formatierung und Tabellenzellen. Eine Kopfzeile, die mehrere Abschnitte verwenden, hat in allen denselben Text. Ein neuer Kopf- oder Fußzeilenteil erhält einen zufälligen Namen (`word/header1839201746.xml`), sodass gleichzeitig erstellte Teile getrennt bleiben. Rückgängig nimmt nur die eigenen Änderungen zurück: Bei einem neuen Absatz in einer Notiz oder Kopfzeile bleibt, was andere darin geschrieben haben. Ändert eine Person die Zeilen oder Spalten einer Tabelle in einer Kopfzeile, Fußzeile oder Notiz, während eine andere darin schreibt, bleibt beides erhalten; ändern zwei gleichzeitig die Zeilen, gilt die Anordnung einer Person, und der Text der neuen Zellen der anderen steht in der letzten Zelle. Eine geöffnete Kopfzeile, Fußzeile oder Notiz bleibt offen und zeigt, was ein Mitautor darin geändert hat.

In einer Tabelle ohne verbundene Zellen können Zeilen und Spalten hinzugefügt und gelöscht werden, während andere ebenfalls bearbeiten, auch an derselben Stelle gleichzeitig. Nur die eigenen Zellen werden eingefügt oder entfernt, sodass erhalten bleibt, was ein Mitautor in den anderen tippt. Eine Zeile, die eine Person hinzufügt, während eine andere eine Spalte hinzufügt oder löscht, erhält die fehlende Zelle oder verliert die überzählige leere: Darum kümmert sich der Editor der Person, die die Zeile hinzugefügt hat, sobald er beide Änderungen hat. Ist dieser Editor bis dahin weg, bleibt die Zeile um eine Zelle zu kurz oder zu lang, was die Datei abbilden kann. Was ein Mitautor in diesem Moment in eine Zeile, Spalte oder Tabelle tippt, die jemand löscht, wird mitgelöscht, wie in einem Absatz des Textkörpers, und das Rückgängigmachen der Löschung stellt wieder her, was die löschende Person gesehen hat. Das Rückgängigmachen einer hinzugefügten Zeile oder Spalte entfernt den Text, den andere darin getippt haben. Bei aktiver Änderungsverfolgung werden eine hinzugefügte oder gelöschte Zeile und eine hinzugefügte Spalte wie in einem Dokument mit einer Person aufgezeichnet. Löschen zwei Personen je eine der letzten beiden Spalten, hat die Tabelle keine Zelle mehr: Die Datei wird ohne sie gespeichert, und das Rückgängigmachen einer der Änderungen bringt die jeweilige Spalte zurück.

Verbinden, Teilen und Verschieben von Zellen bleiben mit Begründung deaktiviert, ebenso die Zeilen- und Spaltenbefehle einer Tabelle mit verbundenen Zellen. Beim Verbinden wandert Text von einer Zelle in eine andere, und was ein Mitautor inzwischen in die erste tippt, ginge verloren. Das Teilen hinterlässt Zellen unterschiedlicher Breite, deren Zeilen und Spalten nicht mehr passen, wenn zwei Personen sie gleichzeitig ändern.

Ein Editor einer früheren Version in derselben Sitzung hat jede Kopfzeile, Fußzeile und Notiz als Ganzes. Was dort geschrieben wird, während er in derselben schreibt, kann wie bisher nur eine Fassung behalten; was er schreibt, nachdem er den Text der anderen hat, bleibt erhalten, und alle sehen dasselbe.

### Listen {#lists}

In einem Yjs-Raum wird eine durch Einfügen, die Listenschaltflächen, das Tippen von `1. ` oder einen Baustein erstellte Liste mit ihrer Definition geteilt: Alle sehen ihre Nummern oder Aufzählungszeichen und können sie speichern. Jede solche Liste hat eine zufällig zwischen 2^30 und 2^31 - 1 gezogene ID (erneut gezogen, solange der Raum oder die geöffnete Datei sie bereits hat), sodass zwei Personen, die gleichzeitig Listen beginnen, zwei Listen erhalten. Die Liste behält diese ID, solange das Dokument geöffnet ist: im Text, in Notizen, Kopf- und Fußzeilen und Textfeldern, in nachverfolgter Formatierung, durch Rückgängigmachen hindurch und in dem, was innerhalb des Raums kopiert und eingefügt wird.

Eine Datei hat stattdessen kleine Nummern. Speichern, PDF-Export, `documentModel` und `document-change` geben diesen Listen die nächsten Nummern nach denen der geöffneten Datei, in der Reihenfolge ihrer IDs. So haben die Dateien aller, die dieselben Listen haben, dieselben Nummern. Eine Liste, die nicht geteilt werden konnte, steht nur in der Datei ihres Erstellers und verschiebt dort die Nummern; und wenn ein Raum mehr als 4.000 davon enthält (was Editoren nicht zulassen, außer sie waren getrennt), hängt es davon ab, was sie zuerst erreicht hat, wer welche hat. Eine Nummer kann in der nächsten Datei eine andere sein, wenn jemand dazwischen eine Liste hinzufügt. Eine Liste in einem solchen Modell nennt außerdem ihre ID als `roomId` in `numberingCatalog.nums`. Lassen Sie sie beim Ändern des Modells stehen und geben Sie sie nach der Sitzung mit `applyDocumentModel` zurück: Die Liste läuft dann als dieselbe weiter. Ein Host, der ein solches Modell selbst speichert, verwendet das `LoadedDocument`, das die Sitzung geöffnet hat, nicht das einer zwischenzeitlich gespeicherten Datei: Dort kann dieselbe Liste eine andere Nummer haben, und das Speichern lehnt ein Modell ab, das eine Definition seiner Datei ändert.

Alle in einem Raum öffnen dieselbe Datei oder erhalten dasselbe `documentModel`. Eine während der Sitzung gespeicherte Datei ist nicht dieselbe: Ihr fehlen die bis dahin gelöschten Bilder, und kommt eines durch Rückgängig zurück, kann, wer diese Datei zum Beitreten geöffnet hat, nicht speichern. Die Listen, die sie dann hat, werden nicht gesendet und behalten ihre Nummern. Eine Liste, die der Ersteller des Raums seitdem angelegt hat, geht an die anderen. Wer einem Raum beitritt, übernimmt dessen Listen: Eine vor dem Beitritt angelegte Liste, die nicht im geöffneten Dokument steht, entfällt, ebenso der Text, für den sie angelegt wurde. Ein aus solchem Text erstellter Baustein lässt seine Liste beim Einfügen weg, und der Editor meldet, dass etwas fehlt. Wer eine Liste anlegt, die nicht geteilt werden kann, weil der Raum die Höchstzahl an Listen erreicht hat oder die Liste zu groß ist, wird [darauf hingewiesen](#notices). Ebenso die anderen, die diese Absätze ohne Nummern oder Aufzählungszeichen sehen und in deren Dateien sie in keiner Liste stehen.

Dasselbe gilt für jeden Absatz, dessen Liste niemand definiert hat. Er wird mit der Nummer 0 gespeichert, also in keiner Liste, weil eine andere Liste seine Nummer in der Datei erhalten könnte. Nur was die geöffnete Datei selbst ohne Definition nennt, wird unverändert gespeichert, und keine Liste des Raums erhält diese Nummer. Einzige Ausnahme ist eine Datei, die Version 3.0.0 aus diesem Raum gespeichert hat: Was sie nennt, ist eine vom Raum definierte Liste und wird als solche angezeigt und gespeichert. Beim Einfügen von Text entfällt eine hier nicht definierte Liste, auch wenn er aus demselben Dokument ausgeschnitten wurde. Ein Absatz, der innerhalb des Textkörpers oder innerhalb einer Kopfzeile, Fußzeile oder Notiz gezogen wird, bleibt in seiner Liste.

Eine Definition ändert sich nicht mehr, sobald sie im Raum ist: Ein Eintrag der gemeinsamen Daten (`docx:lists`) enthält die ganze Definition in seinem Schlüssel. Das Löschen eines Eintrags, was kein Editor tut, ändert für diejenigen, die die Liste haben, nichts. Wer danach beitritt, sieht in diesen Absätzen keine Nummern oder Aufzählungszeichen und speichert sie als Absätze ohne Liste. Ein defekter oder böswilliger Editor kann eine zweite Definition für eine ID liefern, ebenso zwei Personen, die getrennt waren und dieselbe ID gezogen haben (Wahrscheinlichkeit eins zu einer Milliarde). Alle Editoren verwenden dann diejenige, deren Schlüssel zuerst sortiert, auch später beitretende, und kein Absatz wird geändert. Wird dieser Eintrag wieder gelöscht, behalten ihn die Anwesenden, und später Beitretende erhalten die andere.

Versionen von `ooxml-core` bis 3.0.0 kennen keine geteilten Listen, können aber im selben Raum sein. Wer eine solche Version nutzt, sieht die Listen der anderen als Absätze ohne Nummern oder Aufzählungszeichen. Eine gespeicherte Datei nennt diese Listen mit ihren langen IDs ohne Definition; die IDs passen in eine vorzeichenbehaftete 32-Bit-Ganzzahl. Eine dort angelegte Liste hat eine kleine Nummer und eine Definition nur in diesem Editor: Die anderen sehen dort keine Nummern oder Aufzählungszeichen und speichern die Absätze ohne Liste. Für Listen in einem Raum benötigen alle die aktuelle Version.

Jede Überschrift folgt für alle der zuletzt für sie gewählten Liste. Überschriften, die eine neue Liste nicht nummeriert, behalten die bisherige, sodass zwei Überschriften zwei Listen haben können. Wählen zwei Personen gleichzeitig Listen für dieselben Überschriften, setzt sich für alle eine der beiden durch. Eine Listenformatvorlage wie Listennummer behält die erste Liste, die sie erhalten hat.

Ein Bildaufzählungszeichen erreicht die anderen als das Zeichen daneben. Das Rückgängigmachen der Liste lässt ihre Definition im Raum. Eine Definition aus dem Editor eines Mitautors wird geprüft (bekannte Felder, innerhalb der Grenzen, höchstens 2.000 Listen) und weggelassen, wenn sie keine ist. Im Autoritätsschritt-Modus werden Definitionen nicht geteilt: Eine dort angelegte Liste zeigt ihr Zeichen nur im Editor, der sie erstellt hat. Die anderen speichern deren Absätze ohne Liste oder in einer eigenen Liste mit derselben Nummer.

### Verschobene Absätze {#moved-paragraphs}

Ein in einem Yjs-Raum gezogener Absatz wird wie beim Ausschneiden und Einfügen entfernt und neu eingesetzt. Was andere gleichzeitig in die umliegenden Absätze tippen, bleibt dort, wo sie es getippt haben. Was sie in den gezogenen Absatz selbst tippen, bevor die Verschiebung bei ihnen ankommt, geht verloren. Ein Absatz, den zwei Personen gleichzeitig verschieben, ist zweimal ganz vorhanden. Einer, den jemand verschiebt, während ein anderer ihn löscht, bleibt an seiner neuen Stelle. Beim Sortieren werden die meisten markierten Absätze neu platziert, das zählt also als Verschieben; das Verschieben einer Überschrift in der Gliederungsansicht nach oben oder unten bewegt von den beiden Teilen, die die Plätze tauschen, den mit weniger Absätzen. Eine Kopie lässt ihre Quelle unverändert, wohin auch immer sie gesetzt wird. In einer Tabellenzelle wird ein gezogener Absatz weiterhin als Änderung des Textes an seiner Stelle geschrieben, sodass zwei Personen, die das gleichzeitig tun, Buchstaben zweier Absätze vermischen können.

### Hinweise {#notices}

Wenn etwas in einem gemeinsamen Dokument nicht dem entspricht, was man erwarten würde, sagt der Editor dies in einer Leiste unter dem Menüband und löst `document-warning` aus. Das Ereignis ist abbrechbar: `event.preventDefault()` verhindert die Leiste, für Hosts, die den Text selbst anzeigen. Dies sind die Hinweise, nach den Konstanten, die `ooxml-core/collab` für ihren englischen Text exportiert:

| Konstante                   | Gerichtet an                                                                                          | Wann                                                                                                                 |
| --------------------------- | ----------------------------------------------------------------------------------------------------- | -------------------------------------------------------------------------------------------------------------------- |
| `LEFT_OUT_MESSAGE`          | Alle, deren Editor Inhalt eines Mitautors weggelassen hat                                             | Einmal pro Sitzung und noch einmal, wenn die Datei ohne ihn gespeichert wird                                         |
| `DRAWINGS_AS_TEXT_MESSAGE`  | Wer eine Datei speichert, die eine Zeichnung eines Mitautors nicht aufnehmen kann                     | Einmal pro Datei                                                                                                     |
| `LIST_NOT_SHARED_MESSAGE`   | Wer eine Liste angelegt hat, die nicht geteilt werden kann                                            | Einmal pro Sitzung                                                                                                   |
| `LIST_NOT_RECEIVED_MESSAGE` | Die anderen, die Absätze in einer Liste ohne deren Definition haben                                   | Einmal pro Sitzung, nach 10 bis 20 Sekunden in einem erreichbaren Raum. Eine verspätet eintreffende ist kein Hinweis |
| `CHANGES_REPLACED_MESSAGE`  | Wer mit Änderungen beitritt, die das Dokument des Raums nicht hat; was zählt, steht [oben](#yjs-mode) | Sofort beim Beitritt, auch wenn ein Ersteller es erneut versucht und dem Raum des ersten Versuchs beitritt           |

Das Detail des Ereignisses ist der Text in der Sprache des Editors; ein Speichern kann die ersten beiden in einem Ereignis melden. So reagieren Sie auf einen davon:

```ts
import { CHANGES_REPLACED_MESSAGE } from 'ooxml-core/collab';
import { translateCollabText } from 'ooxml-core/i18n';

editor.addEventListener('document-warning', (event) => {
	if (event.detail !== translateCollabText(CHANGES_REPLACED_MESSAGE, editor.locale)) return;
	event.preventDefault();
	offerEarlierVersion(event.detail); // Yours.
});
```

### Geprüfte Werte {#values-that-are-checked}

Was der Editor eines Mitautors sendet, wird geprüft, im Textkörper wie in Notizen, Kopf- und Fußzeilen oder der Seiteneinrichtung. Ein Wert, den das Dokument nicht aufnehmen kann, entfällt aus dem Modell und damit aus dem, was Sie speichern oder drucken, und der Editor [meldet es](#notices). Der Wert selbst bleibt im gemeinsamen Dokument. Designs, Formatvorlagen, Serienbriefeinstellungen und Seiteneinrichtung werden ebenso geprüft: Was keine Farbe, Schriftart, Formatierung oder Einstellung ist, bleibt wie zuvor im Dokument, ein Abschnittsumbruch, der bei einer Tabelle endet, entfällt, und ein Dokument behält immer einen Abschnitt. Eine Kopf- oder Fußzeile, deren Teil einen Namen hat, den kein Teil einer Datei haben kann oder den ein anderer Teil trägt, wird samt Text unter einem freien Namen gespeichert. Ein Bild, dessen Bilddaten nie ankommen, wird als sein Text gespeichert.

Auch die Form, das Textfeld und das Aussehen einer Zeichnung werden vor dem Zeichnen geprüft. Eine Zeichnung wird ohne Füllung, Linie, Effekt, Pfad oder Gruppenmitglied gezeichnet, die nicht gelesen werden können, ein Bild ohne Rahmen, Effekt, Zuschnitt, Kontur oder Drehung, die nicht gelesen werden können, und Legacy-WordArt ohne einen Text, der länger ist, als eine Datei aufnehmen kann. Eine Zeichnung, deren Form keine Form ist, wird weder gezeichnet noch gespeichert, ebenso wenig Freihand ohne Striche. Die Daten eines Diagramms und von SmartArt werden nicht Feld für Feld geprüft: Würde ein Speichern an ihnen scheitern, wird die Zeichnung als ihr Text geschrieben.

Editoren einer früheren Version können im Raum bleiben, kennen diese Listen aber nur als Ganzes. Was ein solcher Editor in einer davon ändert, ersetzt die ganze Liste in dem Stand, den er zuletzt gesehen hat: Eine gleichzeitige Änderung einer anderen Person an einem anderen Eintrag kann verloren gehen. Verwenden Sie in einem Raum eine einheitliche Version, um beides zu behalten.

Neue Yjs-Räume teilen außerdem Kommentaranker, Antworten, Auflösung und Löschung über den vorhandenen Überprüfungsbereich. Der Ersteller befüllt die geladenen Kommentare. Jeder Kommentar hat unabhängige Textattribute, elementrelative Bereiche und einen Datensatz; gleichzeitige Antworten behalten ihre eigenen IDs. Die Auflösung folgt der Konfliktreihenfolge von Yjs-Maps. Das Löschen eines Stammkommentars blendet seine Antworten aus, auch solche, die gleichzeitig offline geschrieben wurden. Rückgängigmachen stellt den Stamm und seinen Anker gemeinsam wieder her und macht überlebende Antworten sichtbar; das Rückgängigmachen jedes Autors behält die Operationen der anderen bei. Der Export erfasst die neuesten gemeinsamen Fäden, auch wenn der Editor gelöst ist.

V3-Räume führen in ihrer Word-Identitätszuordnung die Kommentarfähigkeit `inline-relative-v1` mit. Bilder, Umbrüche, Notizverweise und Feldmarkierungen behalten unabhängige Anker bei gleichzeitigem Hinzufügen, Löschen, benachbarten Textänderungen und lokalem Rückgängigmachen. Importierte Anker befüllen diese Bereiche, wenn ein neuer Raum erstellt wird. Das Kommentieren eines Ergebnisses oder einer Markierung eines ausgewogenen komplexen Feldes deckt das gesamte Feld ab, entsprechend dem aufgezeichneten nativen Word-Verhalten. Passende ältere Räume behalten ihre reine Textfähigkeit `independent-v1`. Kompatible Räume ohne sie behalten ihre geladenen Kommentare und deaktivieren das Bearbeiten von Kommentaren. Erstellen Sie zum Aktualisieren einen neuen Raum aus einem kanonischen gespeicherten Snapshot; ändern Sie die Fähigkeit nicht in einem aktiven Raum. Der Autoritätsschritt-Modus synchronisiert keine Kommentarmetadaten, daher bleibt dort das Bearbeiten von Kommentaren deaktiviert. Diese Client-Verhaltensweisen bieten keine serverseitige Autorisierung, keine dauerhafte Persistenz, keine Benachrichtigungen und keine Aufgabenzuweisungen. Eine Erwähnung (`customization.people`) ist der Name der Person im Kommentar, mit einem Link auf ihre E-Mail-Adresse, wo der Host eine angibt: Niemand wird benachrichtigt.

Probieren Sie die [Yjs-Demo mit zwei Peers](/demo/collaboration.html?mode=yjs){target="_self"}. Ihre Aktionen Pause delivery, Reconnect providers und Resync providers üben die Wiederherstellung im Arbeitsspeicher. Sie bietet weder Produktionsnetzwerk noch dauerhafte Speicherung.

## Die Eigenschaft `collaboration`

Für den Normalfall akzeptiert `<docx-editor>` denselben deklarativen Einbettungsvertrag wie die Editoren von Excel, PowerPoint und Visio (`CollaborationOptions` in `ooxml-core/collab`; die Word-Aliase sind `DocxCollaborationOptions` und `DocxCollaborationState`). Sie ist eine dünne Schicht über dem oben beschriebenen Yjs-Modus, sodass Sie weder eine Sitzung erstellen noch auf sie warten noch selbst eine `documentId` wählen müssen:

```ts
editor.collaboration = {
	roomId: 'q3-report',
	serverUrl: 'wss://example.com/collab',
	user: { name: 'Ada' },
	intent: 'create',
};
editor.addEventListener('collaboration-change', (event) => render(event.detail)); // { active, roomId, status, synced, people }
editor.collaboration = null; // or editor.stopCollaboration()
```

- Als Transport dient das erste von `session` (Ihre eigene, vom Editor nie zerstört), `provider`, `serverUrl`, sonst ein BroadcastChannel zwischen Tabs eines Browsers. Eine Sitzung, die der Editor selbst öffnet, wird beim Verlassen zerstört.
- `user.name` ist standardmäßig `reviewAuthor`; eine `user.role` von `viewer` blockiert lokale Änderungen (beratend, wie oben).
- `collaborationState` und `collaboration-change` melden jedes Yjs-Binding, auch eines, das mit `startYjsCollaboration` gestartet wurde. `reconnectCollaboration()` startet die Verbindung neu. Fehler kommen als `document-error`.
- `stopCollaboration()` ohne Argument setzt auch die Eigenschaft zurück. Das Argument `discardPending` des Autoritätsmodus bleibt unverändert.
- Beim Laden oder Ersetzen des Dokuments verlässt der Editor zuerst den Raum und tritt danach wieder bei (die imperative API wirft weiterhin "Stop collaboration before replacing the document."). Der Beitritt wartet, bis ein Dokument eingebunden und nicht im Ladevorgang ist.

Ehrliche Grenzen:

- Der Raumname ist die Word-`documentId`. Nichts prüft, ob jedes Fenster dasselbe Quellpaket geladen hat; das bleibt Ihr Vertrag.
- **Zwei Ersteller konkurrieren.** Mit dem Standard `intent: 'create'` befüllt ein Fenster einen leeren Raum. Öffnen mehrere Fenster einen leeren Raum gleichzeitig, befüllt ihn jedes, und der Raum enthält am Ende beide Textkörper. Geben Sie genau einem Fenster `create` und den übrigen `intent: 'join'`; dieses befüllt nie und meldet `document-error`, wenn der Raum nach der Synchronisierung noch leer ist.
- Ein Ersteller wartet auf den ersten Austausch mit dem Raum oder auf das Öffnen des Schreib-Gates (einige Sekunden), wenn er allein in einem serverlosen Mesh ist; im zweiten Fall befüllt er, ohne den Raum gesehen zu haben, sodass ein langsamer Server, dessen Inhalt später eintrifft, doppelt befüllt wird. Verwenden Sie in diesem Fall einen Server oder `join`.
- Nach dem Verlassen und erneuten Beitreten rund um ein Laden behält eine vom Host verwaltete `session` den früheren Inhalt des Raums, der Vorrang vor dem neu geladenen Dokument hat; eine vom Editor verwaltete Sitzung beginnt neu.
- Die Yjs-Schicht ergänzt weder Server-Autorisierung noch Persistenz.

## Zusammenarbeit erst beim Teilen eines Dokuments laden {#loading-collaboration-only-when-a-document-is-shared}

Zusammenarbeit benötigt Yjs, y-prosemirror, `prosemirror-collab` und `ooxml-core/collab`. `ooxml-ui/docx` lädt diese zusammen mit dem Editor, sodass `startCollaboration` und `startYjsCollaboration` sofort verfügbar sind. Wer sie erst beim Teilen laden möchte, importiert denselben `<docx-editor>` aus `ooxml-ui/docx/editor`.

```ts
import { prepareDocxCollaboration, registerDocxEditor } from 'ooxml-ui/docx/editor';

registerDocxEditor();
// ... später, beim Teilen:
await prepareDocxCollaboration();
editor.startYjsCollaboration(session, { documentId: sourcePackageId });
```

Die Eigenschaft `collaboration` lädt den Code selbst vor dem Beitritt. Das erste Ereignis `collaboration-change` folgt nach dem Laden. Ein Aufruf von `startCollaboration` oder `startYjsCollaboration` über den schlanken Einstieg vor Abschluss von `prepareDocxCollaboration()` löst einen Fehler aus. [`ooxml-core/collab/light`](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/collab.md) beschreibt die Funktionen, die ohne Yjs geladen werden.

## Protokoll

Die Web Component stellt `startCollaboration`, `getPendingCollaboration`, `receiveCollaboration` und `stopCollaboration` bereit. Hosts können mit `createCollaborationAuthority(model, options)` die Referenzautorität im Arbeitsspeicher mit demselben Schema und derselben Modellkonvertierung wie der Editor erzeugen.

## Ablauf bei Client und Host

Alle Teilnehmer, die dasselbe Dokument bearbeiten, verwenden dieselbe `sessionId`; jede Editor-Inkarnation verwendet eine eindeutige `clientId`. Die Wiederverwendung einer Client-ID kann dazu führen, dass Peers die Schritte der anderen fälschlich für Bestätigungen halten. Alle Teilnehmer müssen dasselbe Schema und dasselbe Ausgangsdokument verwenden. Um einer bestehenden Autorität beizutreten, initialisieren Sie den Client mit deren aktueller Version und dem kanonischen Dokument:

```ts
const client = new CollaborationClient({ sessionId, clientId, version: currentVersion });
const state = EditorState.create({ doc: canonicalDoc, plugins: [history(), client.plugin] });
```

Für das Custom Element rufen Sie `editor.startCollaboration({ sessionId, clientId, version })` auf, nachdem Sie den passenden Modell-Snapshot geladen haben. Halten Sie jeden Empfänger eingebunden, solange er teilnimmt: `receiveCollaboration` wirkt über die aktive Editoransicht. Hören Sie auf `collaboration-send`; reichen Sie jeden `StepBatch` bei der Autorität ein und liefern Sie den akzeptierten Stapel mit `receiveCollaboration(batch)` an jeden Editor aus. Ablehnungen wie `stale`, `out-of-order` oder `wrong-session` sollten eine Wiederherstellung auf Host-Ebene auslösen und nicht stillschweigend verworfen werden.

Rufen Sie nach lokalen Transaktionen `client.createPendingBatch(state)` auf. Es liefert `null`, wenn keine unbestätigten Schritte vorliegen, und sonst einen unveränderlichen Umschlag. Wiederholen Sie genau diesen Umschlag, bis die Autorität ihn akzeptiert; starten Sie keine weitere Anfrage, solange eine unterwegs ist. Die Methode liefert denselben Umschlag, bis der zugehörige akzeptierte Stapel empfangen wurde oder bis nichts davon mehr einen Platz im Dokument hat: Eine Autorität lehnt einen Stapel ab, dessen Text vollständig in von jemand anderem Gelöschtes getippt wurde (`rebase-conflict`), und sobald diese Löschung empfangen ist, macht der Client mit dem seither Getippten weiter. Von einem Stapel, der nur einen Teil verloren hat, übernimmt die Autorität den Rest.

Der Host reicht den Umschlag bei seiner Autorität ein und leitet den akzeptierten `batch` an alle Teilnehmer weiter, einschließlich des Absenders. Die `version` eines akzeptierten Stapels ist die Version der Autorität unmittelbar vor den Schritten des Stapels. Teilnehmer übergeben den Umschlag an `client.receive(state, batch)`. Bei `applied` senden Sie die zurückgegebene Transaktion über den üblichen Statusaktualisierungspfad des Editors ab. So laufen gewöhnliche Modellaktualisierungen, Statusereignisse und das Speicherverhalten auch bei Remote-Änderungen. Das Anwenden von Remote-Stapeln berücksichtigt die Schreibschutzeinstellung der Ansicht nicht; diese Einstellung blockiert nur lokale Änderungen.

Leiten Sie jeden Schritt unverändert weiter. Ein Schritt, der Kommentare, Notizen, Kopf- oder Fußzeilen setzt, enthält die ganze Liste, ein Feld `own`, das die geänderten Einträge nennt, und ein Feld `from` mit dem Text, den diese Notizen, Kopf- und Fußzeilen vorher hatten. Editoren brauchen `own`, um wiederherzustellen, was die gleichzeitig geschriebene Liste eines anderen Autors weggelassen hat, und `from`, um zusammenzusetzen, was zwei Autoren in einen Text geschrieben haben. Eine Autorität, die Schritte neu aufbaut, sollte beide behalten (`CollaborationAuthority` tut das). Ohne sie können sich kreuzende Änderungen weiterhin verloren gehen.

Das Protokoll akzeptiert höchstens 500 Schritte und 1.000.000 serialisierte JSON-Zeichen pro Stapel. `createPendingBatch` sendet mehr als das, nach langer Zeit ohne Verbindung, als mehrere Stapel nacheinander; ein einzelner Schritt, der allein länger ist, kann nicht gesendet werden. Die Referenz-`CollaborationAuthority` ist eine Ordnungs- und Rebase-Implementierung im Arbeitsspeicher. Sie akzeptiert Anfragen der aktuellen Version und bildet veraltete Anfragen über zwischenzeitlich akzeptierte Schritte ab. Ihr Standardverlauf behält 2.000 Schritte, und sie puffert 5.000 Anfragebestätigungen für Wiederholungen. Eine veraltete Anfrage, die älter als der behaltene Verlauf ist, wird abgelehnt; eine zukünftige Version wird als `out-of-order` abgelehnt. Der Client merkt sich die zuletzt empfangenen 1.000 Stapel-IDs, um Duplikate zu ignorieren. Hosts sollten nach einer Lücke, einer abgelaufenen Version oder einem abgelehnten überdimensionierten Stapel einen Abgleich oder ein Neuladen aus ihrem kanonischen Snapshot anbieten.

## Präsenz

`PresenceClient` bietet einen getrennten flüchtigen Kanal für Namen, Farben, Cursor und Auswahlen von Peers. Er verwendet den Schrittstrom des Dokuments weder noch verändert er ihn. Fügen Sie sein `.plugin` neben dem Plugin der Zusammenarbeit hinzu. `publish(state, { name, color })` liefert eine Nachricht für den Host-Transport oder `null`, solange lokale Dokumentschritte noch auf Bestätigung warten. `leave(state)` liefert eine Entfernungsnachricht. Nach dem Empfang einer Nachricht senden Sie die Transaktion aus `receive(state, message)` ab, wenn ihr Status `applied` ist; ignorieren Sie `duplicate` und beheben Sie `stale`, `out-of-order` oder `wrong-session` gemäß der Richtlinie des Hosts.

Präsenznachrichten tragen die gemeinsame Sitzungs-ID, die Client-ID des Absenders, die bestätigte Version der Zusammenarbeit und eine pro Absender monoton steigende Sequenznummer. Leiten Sie Nachrichten in Reihenfolge weiter und veröffentlichen Sie nach der Bestätigung einer Änderung erneut; Positionen sind relativ zur bestätigten Version der Nachricht definiert. Das Plugin bildet vorhandene Cursor und Auswahlen über nachfolgende Dokumenttransaktionen ab, auch über Änderungen, die im schreibgeschützten Zustand des Editors empfangen werden. Es akzeptiert Namen mit bis zu 80 druckbaren Zeichen, Farben aus `PRESENCE_PALETTE` und höchstens 100 sichtbare Peers. Hosts sollten in ihrer Transportschicht Raten begrenzen und getrennte Peers ablaufen lassen. Präsenz wird weder gespeichert noch authentifiziert noch in den DOCX-Export aufgenommen.

## Stabile Identitäten

Für das gemeinsame Custom Element wird die Präsenz durch `startCollaboration` aktiviert:

```ts
import { PRESENCE_PALETTE } from 'docx-vanilla-viewer';

editor.addEventListener('presence-send', (event) => {
	transport.sendPresence(event.detail); // Application-owned transport
});
editor.publishPresence({ name: 'Ada', color: PRESENCE_PALETTE[0] });
// Incoming messages: editor.receivePresence(message)
// Explicit departure: editor.leavePresence()
```

Das Element veröffentlicht sein gespeichertes Profil nach Auswahländerungen und Bestätigungen von Änderungen erneut. Für eingehende Auswahlpositionen liefert es `out-of-order`, solange lokale Änderungen ausstehen; der Host kann nach der Synchronisierung neue Präsenz anfordern. Abmeldenachrichten enthalten keine Positionen und können einen Peer bei einer anderen Dokumentversion entfernen, wobei die Prüfungen von Sitzung und Absender-Sequenz weiterhin gelten.

Absatz- und Tabellen-IDs sind Dokumentinhalt und werden in ProseMirror-Schritten übertragen. Verwenden Sie für lokale Transaktionen `repairCollaborativeDocumentIds(state, clientId, idGenerator)` statt der Hilfsfunktion zur ID-Reparatur ohne Zusammenarbeit. Erzeugen Sie `idGenerator` einmal mit `createCollaborationIdGenerator(clientId)` und verwenden Sie ihn für die Lebensdauer dieses Editors weiter; das verhindert die Wiederverwendung von IDs nach dem Löschen und versieht lokal eingefügte Tabellen-, Zellen- und Absatz-IDs mit einem Namensraum. Der Host muss jeder aktiven Editor-Inkarnation eine eigene Client-ID zuweisen; Sitzungs-ID und Client-ID sind Protokollkennungen, keine Zugangsdaten.

`stopCollaboration()` setzt voraus, dass ausstehende Änderungen bestätigt wurden. Verwirft der Host sie absichtlich, rufen Sie `stopCollaboration(true)` auf, um die lokale Transportwarteschlange ausdrücklich zu verwerfen. Eine Trennung oder das Entfernen des Editors sollte nicht als Bestätigung gelten; behalten Sie den kanonischen Snapshot samt Version und setzen Sie die Arbeit gemäß der Transportrichtlinie des Hosts fort oder stellen Sie sie wieder her.

## Zuständigkeiten und Grenzen der Autorität

Der Anwendungshost ist zuständig für Transport, Authentifizierung und Autorisierung, dauerhafte Speicherung, Verteilung von Snapshots, Client-Identität, Wiederverbindungsrichtlinie und den Zeitpunkt des Exports. Die Autorität im Arbeitsspeicher eignet sich für Tests und eine lokale Demo, nicht als Mehrprozess- oder Produktionsserver. Der DOCX-Export sollte ein kanonisches, ausreichend synchronisiertes Modell verwenden, wenn die Anwendung Semantik für gemeinsames Speichern braucht; diese Bibliothek koordiniert keine Dateisperren und keine gleichzeitigen Exporte. Ein Host, der ein selbst aus `CollaborationAuthority.doc` oder `WordYjsCollaboration` gebautes Modell speichert, führt es zuerst wie der Editor durch `withOwnMarkup(model, ownMarkup(startingModel))` aus `ooxml-core/docx/ui`: Markup, das beim Speichern unverändert kopiert wird, bleibt nur dort, wo das Ausgangsdokument es hatte. Wer also einem Dokument beitritt, das sein Host mit Vergleichen erstellt hat, speichert die durch den Vergleich hereingekommenen SmartArt- und unbekannten Objekte als deren Text, und eine Gleichung, die mehr als eine Formel enthält, etwa einen Link, als ihren Text; die Datei des Hosts behält sie. Remote-Peers erhalten nur vom Schema unterstützte ProseMirror-Schritte, und die Autorität validiert diese Schritte, bevor sie sie akzeptiert. Von den strukturellen Tabellenbefehlen funktioniert während der Zusammenarbeit nur das Hinzufügen einer Zeile, weil die anderen die Tabelle als Ganzes ersetzen; vor einer sicheren Aktivierung sind granulare Transaktionen auf Zellebene nötig.

Unterstützte Verknüpfungen von Inline-Bildern, Umbrüchen und Notizen werden über Run-Attribute getragen, sodass Import oder Bearbeitung nicht von Element-Marks abhängen, die Yjs verwirft. Der Dialog „Link“ liest und bearbeitet diese Ziele über dieselben Core-Befehle wie gewöhnliche Textlinks. Das Ändern des Ziels und das Entfernen werden synchronisiert und unterstützen das lokale Rückgängigmachen durch den Autor; gemeinsame Bildmedien bleiben in DOCX-Exporten verfügbar. Gleichungslinks und die Zuordnung von Hyperlink-Überarbeitungen sind von dieser Unterstützung ausgenommen.
