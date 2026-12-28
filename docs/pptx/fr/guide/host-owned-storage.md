# Stockage géré par l'hôte

Pour un fournisseur Microsoft Graph de fichiers existants avec une démonstration sans enregistrement d'application, voir [Intégration OneDrive](/fr/guide/onedrive) et [tester OneDrive](/fr/guide/onedrive-testing).

Chaque binding accepte une prop `storage` (Angular : entrée ; Vanilla : option) qui confie les entrées-sorties de fichiers de la visionneuse à l'hôte. Il s'agit du contrat `DocumentStorage` de `ooxml-core/embedding`, le même qu'acceptent les éditeurs Word, Excel et Visio, et il est réexporté comme type depuis `ooxml-ui/pptx`.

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

## Enregistrer et Enregistrer sous {#save-and-save-as}

Sans `storage`, la visionneuse télécharge le fichier enregistré. Avec `storage`, Enregistrer et chaque format d'Enregistrer sous (`.pptx`, `.ppsx`, `.pptm`, `.ppt`) appellent `storage.save(bytes, meta)` à la place :

- `meta.fileName` est le nom de base de la source suivi de l'extension du format écrit (`savedPresentationFileName`) : `report.ppt` est donc enregistré sous `report.pptx`.
- `meta.mimeType` suit le format (`.ppt` est du type OLE2, `.ppsx` et `.pptm` ont chacun leur propre type).
- `meta.reason` est la commande exécutée : `'save'` pour Fichier > Enregistrer (la barre de titre, l'élément Enregistrer de la vue Backstage, la barre d'outils mobile et `downloadPptx()` de Vanilla/Svelte), `'saveAs'` pour chaque entrée d'Enregistrer sous, y compris Enregistrer sous > Présentation PowerPoint (.pptx).
- La réponse de `save` décide où ira le prochain Enregistrer. Rejetez lorsque l'utilisateur annule. Résolvez avec `{ keepOriginal: true }` si vous avez stocké une copie séparée : la présentation ouverte reste ce qu'elle était. Tout autre succès signifie que la présentation est désormais le fichier que vous avez stocké, sous le `fileName` renvoyé ou, à défaut, sous le nom reçu, et un `'save'` ultérieur désigne ce fichier.

Une présentation commencée avec Fichier > Nouveau n'appartient à aucun fichier. Ses enregistrements arrivent comme `'saveAs'` avec le nom `presentation.pptx`, quelle que soit la commande exécutée : ne les écrivez donc pas par-dessus le fichier ouvert. L'annulation ne permet pas de revenir d'elle à la présentation d'un fichier. Sa copie de récupération a sa propre clé. Un instantané de celle-ci (`getSaveSnapshot()`) porte `keepOriginal: true` pour la même raison.

- Un enregistrement réussi lui donne un fichier : la visionneuse affiche le nom et les enregistrements suivants arrivent comme `'save'` sous ce nom. Si vous passez vous-même ce nom comme `fileName`, vos `fileName` et `filePath` s'appliquent de nouveau.
- Après une copie séparée ou un enregistrement rejeté, elle n'a toujours pas de fichier. Un autre `fileName` ou `filePath` à lui seul ne lui en donne pas un, car vous ne faites peut-être que renommer le fichier qu'elle a remplacé.
- Si vous stockez vous-même un instantané, `acknowledgeSave(revision)` indique qu'il est stocké : la présentation est alors un fichier nommé `presentation.pptx`, et les instantanés suivants ne portent pas `keepOriginal`.
- Lorsque le contenu est une prop, redonner les octets reçus de la visionneuse (`onContentChange={setContent}`) ne constitue pas un autre document. En Vanilla, `loadFile(bytes)` ouvre toujours un autre document.
- `getContent()`, l'événement de changement de contenu et l'événement d'enregistrement automatique fournissent les diapositives à l'écran, après Nouveau celles de la nouvelle présentation, et leurs données ne le signalent pas. Ne les écrivez pas par-dessus le fichier ouvert ; utilisez `storage` ou `getSaveSnapshot()`, qui distinguent les deux.
- Un hôte qui ouvre Nouveau lui-même (`onNewFile`) n'est concerné par rien de tout cela.
- Dans une session de collaboration, Nouveau se contente d'afficher un avis, car les nouvelles diapositives remplaceraient celles de tout le monde.

Un échec d'enregistrement (la méthode `save()` de l'hôte a rejeté la promesse, ou la sérialisation a échoué) est signalé de la même façon dans les cinq bindings : l'événement `error` du binding (`onError`, `@error`, `(error)`, `onerror`) reçoit `Save failed: <reason>`, l'utilisateur voit la notification « Save failed » dans la pile de notifications de la visionneuse, et la copie de récupération automatique est conservée (elle n'est supprimée qu'après un enregistrement réussi et si Options > Enregistrer le demande). Les méthodes d'enregistrement résolvent la promesse au lieu de la rejeter.

Les octets sont les mêmes que ceux que renvoie `getContent()`, donc une présentation protégée par mot de passe est transmise chiffrée.

## Copies de récupération {#recovery-copies}

L'enregistrement automatique de récupération (les props `autosave` et `autosaveIntervalMs`, indexées par `filePath`) écrit normalement dans la base IndexedDB propre à la bibliothèque. Lorsque `storage` fournit `readRecovery`, `writeRecovery` et `clearRecovery`, chaque chemin de récupération les utilise à la place : l'écrivain de sauvegarde automatique, l'invite de récupération affichée au chargement (et son bouton Abandonner), le nettoyage après un enregistrement réussi, l'Historique des versions, Fichier > Ouvrir > Récents, Compte > Stockage et confidentialité et `restoreSessionDeck(storage)`. L'identifiant d'entrée est la clé `filePath` ; `savedAt` est un horodatage en millisecondes. Un stockage qui ne fournit qu'une partie des trois méthodes est ignoré pour la récupération, et IndexedDB reste utilisé.

La liste (Récents, utilisation du compte, Historique des versions) nécessite `listRecovery` ; sans elle, ces listes sont vides. Les opérations de maintenance d'Options > Enregistrer (« Supprimer les fichiers en cache », « vider le cache à la fermeture » et le balayage de « durée de conservation du cache ») ne suppriment les copies de l'hôte que si celui-ci fournit `listRecovery`. Sans elle, la visionneuse laisse les copies de l'hôte intactes, et la conservation relève du travail de l'hôte.

## Modifications en direct {#live-changes}

Un stockage doté de `live` avertit la visionneuse lorsque quelqu'un d'autre a enregistré le fichier ouvert. Le fournisseur OneDrive le propose avec `createOneDriveFileProvider({ live: true })` ; votre propre stockage peut implémenter `DocumentStorage.live`. Sans lui, rien de ce que décrit cette page ne change.

- Ce que les autres enregistrent apparaît sur les diapositives sous forme de modifications : la sélection, la diapositive à l'écran, le zoom et les étapes d'annulation sont conservés, et l'annulation ne reprend jamais ce que d'autres ont écrit. Rien ne change pendant qu'une zone de texte est modifiée, qu'une image est rognée, que quelque chose est déplacé ou qu'un menu ou une boîte de dialogue est ouvert.
- Un diaporama se poursuit pendant que les diapositives changent. **Keep Slides Updated** (onglet Slide Show, Set Up Slide Show et mode Présentateur) est le réglage : activé, une modification apparaît dès qu'aucun effet ni transition ne s'exécute. Désactivé, et pour une modification qui retirerait la diapositive à l'écran, changerait ses effets ou arrêterait ses médias, la barre d'outils et le mode Présentateur proposent Update Slides. La fenêtre du public suit le présentateur. Le réglage est `advanced.slideShowKeepUpdated`, activé par défaut ; une valeur dans `customization.options.defaults` ou `customization.options.locked` choisit pour vos utilisateurs.
- Les modifications faites dans la visionneuse sont enregistrées d'elles-mêmes par `storage.save()`, avec `meta.isAutomatic: true`. Un tel enregistrement ne demande jamais rien. Lorsque vous et une autre personne avez modifié la même chose, une barre sous le ruban le signale et Fichier > Enregistrer laisse l'utilisateur choisir. Lorsque le fichier est verrouillé, les modifications restent dans la visionneuse, non enregistrées, et sont stockées plus tard.
- Une présentation en lecture seule, une présentation signée et une présentation qui serait enregistrée dans un autre format (`.ppt`) affichent les modifications des autres mais ne sont pas enregistrées d'elles-mêmes. Une présentation protégée par mot de passe ou partagée (une session de collaboration) n'a pas de modifications en direct.
- Votre `storage` contient la présentation que vous avez passée. Une nouvelle, et une que l'utilisateur choisit avec Fichier > Ouvrir depuis l'appareil ou depuis Récents, est une autre présentation : elle n'a pas de modifications en direct et n'est jamais enregistrée d'elle-même tant que le Fichier > Enregistrer de l'utilisateur ne l'a pas placée dans votre stockage. Une copie de récupération n'en a pas non plus ; Fichier > Enregistrer la stocke comme copie séparée.
- Définissez le stockage du fichier suivant en même temps que son contenu. Un stockage qui en remplace un autre pendant qu'une présentation est ouverte n'est pas suivi, et rien n'y est enregistré de soi-même, tant que son contenu n'est pas chargé ou que Fichier > Enregistrer n'y a pas stocké la présentation. Redéfinir l'ancien stockage reprend ses modifications en direct.
- L'interrupteur AutoSave de la barre de titre les active et les désactive avec les copies de récupération. C'est une préférence unique de l'utilisateur, activée par défaut. `autosave: false` interdit seulement les copies de récupération : les modifications en direct continuent et l'interrupteur fonctionne toujours. `setLiveEnabled(isEnabled)` sur la visionneuse fait la même chose que l'interrupteur.
- L'événement d'état en direct (`onLiveStatus`, `@live-status`, `(liveStatus)`, `onlivestatus`) reçoit un `LiveStatus` à chaque changement d'état. Chaque package exporte le type.

## Pas d'événement `file-command` {#no-file-command-event}

Les éléments Word, Excel et Visio annoncent un événement `file-command` annulable avant Enregistrer, Ouvrir et Nouveau. Les bindings PowerPoint n'ont pas un tel événement : pour prendre en charge l'enregistrement, passez `storage` ; pour prendre en charge Fichier > Ouvrir et Fichier > Nouveau, utilisez `onOpenFile` et `onNewFile` (Vue et Angular : les entrées de ces noms ; Svelte : `onopenfile` et `onnewfile`). `onNewFile` reçoit l'identifiant du modèle choisi, et `backstagePresentationBytes(id)` de `ooxml-ui/pptx` crée sa présentation, que vous ouvrez comme un document à part. La présentation ouverte n'est pas touchée.
