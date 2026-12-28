# Intégration OneDrive

Pour une configuration pas à pas (inscription Microsoft Entra, connexion et exemple complet), commencez par
le [démarrage rapide OneDrive](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-quickstart.md).

## Fichier > Ouvrir > OneDrive {#file-open-onedrive}

Passez un fournisseur comme `fileProviders` et Fichier > Ouvrir affiche un emplacement OneDrive à côté de « Cet appareil » :

```ts
import { createOneDriveFileProvider } from 'ooxml-core/embedding/onedrive';
import { mergeWorkbookSnapshots } from 'ooxml-core/xlsx/collab';

editor.fileProviders = [
	createOneDriveFileProvider({
		getAccessToken, // your sign-in owns the token
		signIn,
		canWrite: async (file) => file.driveId === (await myDriveId()),
		mergers: {
			xlsx: ({ base, local, remote, choices }) =>
				mergeWorkbookSnapshots(base.bytes, local, remote.bytes, { choices }),
		},
	}),
];
```

L’emplacement affiche les fichiers récents et Mes fichiers, effectue des recherches et ouvre un lien de partage. Un classeur choisi
se charge comme n’importe quel autre, s’enregistre dans le même élément avec Enregistrer (une copie avec Enregistrer sous), et n’est
marqué comme enregistré qu’une fois le téléversement terminé ; un téléversement échoué le laisse non enregistré. Un fichier que `canWrite` refuse
(autre lecteur, fichier partagé) s’ouvre en lecture seule. `fileProviders` est une prop de chaque
liaison de framework (`fileProviders` dans React, Vue, Solid, Svelte, Angular et Vanilla). L’application de démonstration
(`demos/xlsx`) transmet par défaut le fournisseur OneDrive de démonstration ; configurez-le avec
`VITE_ONEDRIVE_CLIENT_ID` dans `demos/xlsx/demo-vanilla/.env.local`, ou collez un jeton de Graph Explorer dans sa boîte de dialogue de connexion. Le
branchement `storage` de plus bas niveau ci-dessous s’adresse aux hôtes qui construisent leur propre interface d’ouverture.

Le même contrat de stockage prend aussi en charge des fournisseurs personnalisés. Consultez
[la configuration du stockage et de la fusion indépendante des fournisseurs](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/storage-integrations.md)
pour `createStorageSession`, les remplacements de fusion par format et les paramètres d’amorçage de la suite.
Utilisez ces points d’extension avec chaque paquet de framework Excel.

Excel utilise la connexion commune `ooxml-core/embedding/onedrive`. Résolvez le lien de partage dans
l’hôte, vérifiez les autorisations propres à l’élément et donnez à l’éditeur existant les octets XLSX téléchargés :

```ts
// opened and session come from createOneDriveClient / createOneDriveSession.
editor.storage = session.storage;
editor.readOnly = opened.file.access !== 'write';
await editor.load(opened.bytes, opened.file.name);
```

L’élément et les poignées des frameworks exposent `saveBytes('xlsx')`, `load(bytes, fileName?)` et
`markClean()`. Un enregistrement personnalisé de l’hôte appelle `session.save(await editor.saveBytes('xlsx'))` ; ne marquez
comme enregistré qu’une fois la persistance réussie et sans modifications plus récentes. Utilisez le chemin d’enregistrement normal de l’éditeur pour valider
une modification de cellule active. Le CSV est un export distinct et ne doit jamais remplacer l’élément XLSX connecté.
L’enregistrement natif passe par `storage`, sauf si l’hôte annule l’événement `file-command` annulable.

Le même contrat `storage` et `readOnly` s’applique à `@christophervr/xlsx-react-viewer`,
`xlsx-vue-viewer`, `xlsx-angular-viewer`, `xlsx-svelte-viewer`, `xlsx-solid-viewer` et
`xlsx-vanilla-viewer`, ainsi qu’à l’élément simple `ooxml-ui/xlsx`. `@christophervr/xlsx-core`
est une façade du modèle, et non un service d’authentification.

Consultez la [référence du paquet OneDrive Office](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-integration.md#excel-xlsx)
pour l’authentification, le partage et la récupération qui conserve à la fois les versions locale et distante. Le
[guide de test](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-integration.md#testing) explique les jeux de tests sans identifiants et la
validation sur un compte réel ; aucune interface ni aucun service de simulation n’est livré.

Enregistrez `mergeWorkbookSnapshots` de `ooxml-core/xlsx/collab` comme rappel `merge` de la session
pour combiner, lors de l’enregistrement, les modifications indépendantes et prises en charge d’un classeur. La suite l’active
automatiquement ; là où des modifications se chevauchent, elle demande quelle version conserver. Cela ne connecte pas
les sessions de collaboration sur classeur à la coédition de Microsoft Excel, n’actualise pas les données externes et ne modifie pas les
[limites fonctionnelles](/fr/features).

## Compte > Services connectés {#account-connected-services}

Les mêmes `fileProviders` remplissent aussi la page **Compte** de la vue Fichier avec une liste
« Services connectés » (le `<office-ui-connected-services>` partagé) : une ligne par fournisseur avec le compte connecté et
Se connecter ou Se déconnecter, qui appellent les `signIn` et `signOut` propres au fournisseur. Un fournisseur sans
`signOut` indique que la session est gérée par l’hôte. La liste suit le `subscribe` des fournisseurs, si bien que
la connexion depuis Fichier > Ouvrir la met à jour, et ses textes proviennent des dictionnaires Excel dans toutes les
langues. Sans `fileProviders`, il n’existe pas de page Compte.

## Ouvrir un fichier cloud depuis votre propre interface {#open-a-cloud-file-from-your-own-ui}

Fichier > Ouvrir n’est accessible qu’une fois un document ouvert. Pour ouvrir un fichier depuis une page d’accueil ou votre propre
sélecteur, obtenez un `CloudOpenedFile` depuis n’importe quel `CloudFileProvider` (le navigateur partagé `<office-ui-cloud-files>`
l’émet dans `office-cloud-file-open`) et passez-le à `editor.openCloudFile(file)` sur `<xlsx-editor>` (la poignée de chaque liaison l’expose aussi). Il suit le
même chemin que Fichier > Ouvrir > OneDrive : le nom du fichier, la lecture seule lorsque `canEdit` vaut false, et Enregistrer
dirigé vers le stockage propre au fichier jusqu’au chargement d’un autre document.

## Modifications en direct

Avec `live` activé, le classeur ouvert affiche ce que d’autres enregistrent dans le fichier, et enregistre vos modifications automatiquement : voir [modifications en direct](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-integration.md#live-changes).

- Un classeur choisi ou déposé depuis cet appareil n’est pas suivi et n’est pas enregistré automatiquement. Il l’est une fois que vous l’enregistrez vous-même dans le stockage.
- Un classeur signé n’est pas enregistré automatiquement, car cela supprimerait la signature. Il reste non enregistré jusqu’à ce que vous l’enregistriez.
- Lorsque quelqu’un insère ou supprime des lignes ou des colonnes entre des lignes qui se ressemblent (comme des lignes vides), personne ne peut savoir lesquelles ont été déplacées. Les étapes d’annulation qui les concernent, et celles qui les précèdent, sont alors abandonnées. Les cellules elles-mêmes sont correctes.
- Ces lignes n’ont pas non plus d’identité propre pour votre sélection : elle peut se retrouver à côté de l’endroit où elle se trouvait.

## Lorsqu'une autre personne a modifié le fichier {#save-conflicts}

À l'enregistrement, l'éditeur lit la version la plus récente et combine les deux séries de modifications avec le fusionneur propre à Excel ; il n'est pas nécessaire d'en enregistrer un pour un fichier ouvert depuis un emplacement ni pour `session.storage`. L'éditeur affiche ensuite le fichier combiné, avec un nouvel historique d'annulation, et le signale. Si les deux versions ont modifié la même chose, rien n'est encore enregistré et une boîte de dialogue propose : **Choisir pour chaque modification**, **Enregistrer une copie**, **Ignorer mes modifications et ouvrir la dernière version** (votre version est d'abord téléchargée), le téléchargement des versions entières ou **Continuer les modifications**, qui laisse le fichier non enregistré.

Passez vos propres `mergers` ou `merge` pour remplacer le fusionneur (transmettez-lui `choices`, sinon un choix ne peut pas s'appliquer), ou `merge: false` pour toujours demander. Voir [la boîte de dialogue de conflit](https://github.com/ChristopherVR/ooxml/blob/main/docs/suite/onedrive-integration.md#the-conflict-dialog).
