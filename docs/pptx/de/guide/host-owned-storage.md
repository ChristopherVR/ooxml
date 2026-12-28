# Vom Host verwalteter Speicher

Für einen Microsoft-Graph-Provider für vorhandene Dateien mit einer Demo ohne eigene Anmeldung siehe
[OneDrive-Integration](/de/guide/onedrive) und [OneDrive testen](/de/guide/onedrive-testing).

Jedes Binding nimmt eine Prop `storage` entgegen (Angular: Input, Vanilla: Option). Damit übergibt der Host die Datei-Ein- und -Ausgabe des Viewers an sich selbst. Es ist der Vertrag `DocumentStorage` aus `ooxml-core/embedding`, den auch die Editoren für Word, Excel und Visio akzeptieren. Er wird von `ooxml-ui/pptx` als Typ re-exportiert.

```ts
import type { DocumentStorage } from 'ooxml-ui/pptx';

const storage: DocumentStorage = {
	// Required: File > Save and Save As.
	async save(bytes, { fileName, mimeType, reason }) {
		await uploadToMyServer(fileName, bytes, mimeType);
		// Optional: report the name the document now has.
		return { fileName };
	},
	// Optional, all three together: AutoRecover copies.
	readRecovery: (id) => myRecovery.get(id),
	writeRecovery: (entry) => myRecovery.put(entry),
	clearRecovery: (id) => myRecovery.delete(id),
	// Optional: lets Version History list the kept copies.
	listRecovery: () => myRecovery.list(),
};
```

## Speichern und Speichern unter {#save-and-save-as}

Ohne `storage` lädt der Viewer die gespeicherte Datei herunter. Mit `storage` rufen Speichern und jedes Format von Speichern unter (`.pptx`, `.ppsx`, `.pptm`, `.ppt`) stattdessen `storage.save(bytes, meta)` auf:

- `meta.fileName` besteht aus dem Stamm des Quellnamens und der Endung des geschriebenen Formats (`savedPresentationFileName`). Daher wird `report.ppt` als `report.pptx` gespeichert.
- `meta.mimeType` richtet sich nach dem Format (`.ppt` hat den OLE2-Typ, `.ppsx` und `.pptm` haben jeweils eigene Typen).
- `meta.reason` ist der ausgeführte Befehl: `'save'` für File > Save (die Titelleiste, der Eintrag Speichern im Backstage, die mobile Werkzeugleiste und `downloadPptx()` bei Vanilla und Svelte) und `'saveAs'` für jeden Eintrag von Speichern unter, einschließlich Speichern unter > PowerPoint-Präsentation (.pptx).
- Die Antwort von `save` bestimmt, wohin das nächste Speichern geht. Lehnen Sie ab, wenn der Benutzer abbricht. Erfüllen Sie mit `{ keepOriginal: true }`, wenn Sie eine separate Kopie gespeichert haben: Die geöffnete Präsentation bleibt, was sie war. Jeder andere Erfolg bedeutet, dass die Präsentation nun die gespeicherte Datei ist, unter dem zurückgegebenen `fileName` oder sonst unter dem übergebenen Namen, und ein späteres `'save'` meint diese Datei.

Eine mit File > New begonnene Präsentation gehört zu keiner Datei. Ihre Speichervorgänge kommen als `'saveAs'` mit dem Namen `presentation.pptx` an, egal welcher Befehl ausgeführt wurde; schreiben Sie sie also nicht über die geöffnete Datei. Rückgängig führt nicht von ihr zur Präsentation einer Datei zurück. Ihre Wiederherstellungskopie hat einen eigenen Schlüssel. Ein Snapshot von ihr (`getSaveSnapshot()`) trägt aus demselben Grund `keepOriginal: true`.

- Ein erfolgreiches Speichern gibt ihr eine Datei: Der Viewer zeigt den Namen an, und spätere Speichervorgänge kommen als `'save'` unter diesem Namen an. Übergeben Sie diesen Namen selbst als `fileName`, gelten Ihr `fileName` und `filePath` wieder.
- Nach einer separaten Kopie oder einem abgelehnten Speichern hat sie weiterhin keine Datei. Ein anderer `fileName` oder `filePath` allein gibt ihr keine, da Sie vielleicht nur die ersetzte Datei umbenennen.
- Speichern Sie selbst einen Snapshot, teilt `acknowledgeSave(revision)` mit, dass er gespeichert ist: Die Präsentation ist dann eine Datei namens `presentation.pptx`, und spätere Snapshots tragen kein `keepOriginal`.
- Ist der Inhalt eine Prop, ist das Zurückgeben der vom Viewer erhaltenen Bytes (`onContentChange={setContent}`) kein anderes Dokument. In Vanilla öffnet `loadFile(bytes)` immer ein anderes Dokument.
- `getContent()`, das Ereignis zur Inhaltsänderung und das Autosave-Ereignis liefern die angezeigten Folien, nach New also die der neuen Präsentation, und ihre Nutzdaten sagen das nicht. Schreiben Sie sie nicht über die geöffnete Datei; verwenden Sie `storage` oder `getSaveSnapshot()`, die beides unterscheiden.
- Ein Host, der New selbst öffnet (`onNewFile`), ist von alldem nicht betroffen.
- In einer Kollaborationssitzung zeigt New nur einen Hinweis an, weil die neuen Folien die aller Beteiligten ersetzen würden.

Ein fehlgeschlagenes Speichern (das `save()` des Hosts wurde abgelehnt oder die Serialisierung ist gescheitert) wird in allen fünf Bindings gleich gemeldet. Das Ereignis `error` des Bindings (`onError`, `@error`, `(error)`, `onerror`) erhält `Save failed: <reason>`. Der Benutzer sieht die Meldung „Save failed“ im Benachrichtigungsstapel des Viewers, und die Kopie für AutoRecover bleibt erhalten. Sie wird nur verworfen, nachdem ein Speichern erfolgreich war und Optionen > Speichern sie anfordert. Die Speichermethoden werden aufgelöst und nicht abgelehnt.

Die Bytes sind dieselben, die `getContent()` zurückgibt. Eine passwortgeschützte Präsentation wird daher verschlüsselt übergeben.

## Wiederherstellungskopien {#recovery-copies}

Die Wiederherstellung per Autosave (die Props `autosave` und `autosaveIntervalMs`, indiziert nach `filePath`) schreibt normalerweise in die eigene IndexedDB-Datenbank der Bibliothek. Wenn `storage` `readRecovery`, `writeRecovery` und `clearRecovery` bereitstellt, verwendet jeder Wiederherstellungspfad stattdessen diese Methoden. Dazu gehören der Autosave-Writer, die Wiederherstellungsabfrage beim Laden (und deren Schaltfläche Verwerfen), die Bereinigung nach einem erfolgreichen Speichern, Versionsverlauf, File > Open > Recent (Datei > Öffnen > Zuletzt verwendet), Konto > Speicher und Datenschutz sowie `restoreSessionDeck(storage)`. Die Eintrags-ID ist der Schlüssel `filePath`, und `savedAt` ist ein Zeitstempel in Millisekunden. Ein Speicher, der nur einige der drei Methoden bereitstellt, wird für die Wiederherstellung ignoriert, und IndexedDB bleibt in Gebrauch.

Zum Auflisten (Zuletzt verwendet, Speichernutzung im Konto, Versionsverlauf) wird `listRecovery` benötigt. Ohne diese Methode sind die Listen leer. Die Aufräumfunktionen unter Optionen > Speichern („Delete cached files“, „clear cache on close“ und das Bereinigen nach der „cache retention“) entfernen die Kopien des Hosts nur, wenn `listRecovery` bereitgestellt wird. Ohne sie lässt der Viewer die Kopien des Hosts unberührt, und die Aufbewahrung ist Aufgabe des Hosts.

## Live-Änderungen {#live-changes}

Ein Speicher mit `live` teilt dem Viewer mit, wenn jemand anderes die geöffnete Datei gespeichert hat. Der OneDrive-Provider bietet das mit `createOneDriveFileProvider({ live: true })`; Ihr eigener Speicher kann `DocumentStorage.live` implementieren. Ohne `live` ändert sich nichts an dem, was auf dieser Seite steht.

- Was andere speichern, erscheint als Änderungen auf den Folien: Auswahl, angezeigte Folie, Zoom und Rückgängig-Schritte bleiben erhalten, und Rückgängig nimmt nie zurück, was andere geschrieben haben. Nichts ändert sich, während ein Textfeld bearbeitet, ein Bild zugeschnitten, etwas gezogen wird oder ein Menü oder Dialog geöffnet ist.
- Eine Bildschirmpräsentation läuft weiter, während sich die Folien ändern. Die Einstellung dafür ist **Keep Slides Updated** (Registerkarte Slide Show, Set Up Slide Show und Referentenansicht): Ist sie aktiv, erscheint eine Änderung, sobald kein Effekt oder Übergang läuft. Ist sie nicht aktiv, sowie bei einer Änderung, die die angezeigte Folie entfernen, ihre Effekte ändern oder ihre Medien anhalten würde, bieten die Symbolleiste und die Referentenansicht Update Slides an. Das Publikumsfenster folgt der vortragenden Person. Die Einstellung heißt `advanced.slideShowKeepUpdated` und ist standardmäßig aktiv; ein Wert dafür in `customization.options.defaults` oder `customization.options.locked` entscheidet für Ihre Benutzer.
- Die im Viewer vorgenommenen Änderungen werden von selbst über `storage.save()` mit `meta.isAutomatic: true` gespeichert. Ein solches Speichern fragt nie nach. Haben Sie und jemand anderes dasselbe geändert, weist eine Leiste unter dem Menüband darauf hin, und File > Save lässt den Benutzer wählen. Ist die Datei gesperrt, bleiben die Änderungen ungespeichert im Viewer und werden später gespeichert.
- Eine schreibgeschützte, eine signierte und eine Präsentation, die in einem anderen Format gespeichert würde (`.ppt`), zeigen die Änderungen anderer, werden aber nicht von selbst gespeichert. Eine passwortgeschützte oder eine geteilte Präsentation (eine Kollaborationssitzung) hat keine Live-Änderungen.
- Ihr `storage` enthält die übergebene Präsentation. Eine neue und eine, die der Benutzer mit File > Open vom Gerät oder aus Recent auswählt, ist eine andere Präsentation: Sie hat keine Live-Änderungen und wird nie von selbst gespeichert, bis das eigene File > Save des Benutzers sie in Ihren Speicher gelegt hat. Auch eine Wiederherstellungskopie hat keine; File > Save speichert sie als separate Kopie.
- Setzen Sie den Speicher der nächsten Datei zusammen mit deren Inhalt. Ein Speicher, der bei geöffneter Präsentation einen anderen ersetzt, wird nicht verfolgt, und nichts wird von selbst darin gespeichert, bis sein Inhalt geladen ist oder File > Save die Präsentation dort gespeichert hat. Wird der frühere Speicher erneut gesetzt, laufen seine Live-Änderungen weiter.
- Der AutoSave-Schalter der Titelleiste schaltet sie zusammen mit den Wiederherstellungskopien ein und aus. Er ist eine Benutzereinstellung und standardmäßig aktiv. `autosave: false` verbietet nur Wiederherstellungskopien: Live-Änderungen laufen weiter, und der Schalter funktioniert weiterhin. `setLiveEnabled(isEnabled)` am Viewer bewirkt dasselbe wie der Schalter.
- Das Live-Status-Ereignis (`onLiveStatus`, `@live-status`, `(liveStatus)`, `onlivestatus`) erhält bei jeder Zustandsänderung einen `LiveStatus`. Der Typ wird von jedem Paket exportiert.

## Kein Ereignis `file-command` {#no-file-command-event}

Die Elemente für Word, Excel und Visio kündigen vor Speichern, Öffnen und Neu ein abbrechbares Ereignis `file-command` an. Die PowerPoint-Bindings haben kein solches Ereignis. Um das Speichern zu übernehmen, übergeben Sie `storage`. Um File > Open und File > New zu übernehmen, verwenden Sie `onOpenFile` und `onNewFile` (bei Vue und Angular: die gleichnamigen Inputs; Svelte: `onopenfile` und `onnewfile`). `onNewFile` erhält die ID der gewählten Vorlage, und `backstagePresentationBytes(id)` aus `ooxml-ui/pptx` erzeugt deren Präsentation, die Sie als eigenes Dokument öffnen. Die geöffnete Präsentation bleibt unberührt.
