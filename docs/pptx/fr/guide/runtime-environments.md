---
title: Environnements d'exécution
description: Où s'exécute pptx-viewer (navigateur, Node.js, Web Worker) et le comportement propre à la plateforme qui découle de l'exécution dans le bac à sable d'un navigateur.
---

# Environnements d'exécution

`pptx-viewer` se divise en un moteur principal sans DOM et en liaisons d'interface réservées au navigateur. Cette page décrit où s'exécute chaque partie, ainsi que le comportement qui découle directement du bac à sable du navigateur plutôt que d'une fonctionnalité absente.

## Où il s'exécute {#where-it-runs}

| Environnement           | Fonctionne  | Restrictions                                                                                                                                                                                                                      |
| ----------------------- | ----------- | --------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| Navigateur              | Oui         | L'ensemble complet des fonctions : analyse, rendu, édition, export, collaboration.                                                                                                                                                |
| Node.js (et serverless) | Moteur seul | `pptx-viewer-core` (chargement, édition, enregistrement, conversion Markdown/SVG, chiffrement) est sans DOM. Les liaisons d'interface, l'export raster (`html2canvas`) et la conversion EMF/WMF sont des fonctions du navigateur. |
| Web Worker              | Moteur seul | Même périmètre que Node.js : le moteur ne dépend d'aucun DOM.                                                                                                                                                                     |

## Remarques sur la plateforme {#platform-notes}

Ce ne sont pas des lacunes à combler : elles découlent directement de l'exécution dans le bac à sable de sécurité d'un navigateur, qui ne peut pas faire ce que peut faire l'application de bureau.

### Polices {#fonts}

Un navigateur n'a pas de catalogue de polices propre sur lequel s'appuyer, contrairement à l'application de bureau. `pptx-viewer` résout donc chaque police de la présentation en trois étapes : l'utiliser telle quelle lorsqu'elle est installée sur la machine du lecteur ; sinon, télécharger son clone vérifié à métriques compatibles depuis Google Fonts avant la mise en page (Calibri devient Carlito, Cambria devient Caladea, Arial devient Arimo, Times New Roman devient Tinos, Courier New devient Cousine, Georgia devient Gelasio, de sorte que les sauts de ligne et les dimensions du texte restent conformes à PowerPoint) ; et seulement si aucune des deux n'existe, revenir par la classification PANOSE vers une police générique de même classe, ce qui peut modifier les métriques.

Pendant le chargement d'une présentation, la visionneuse attend brièvement (150 ms) les polices Google Fonts utilisées par ses diapositives, afin que les polices déjà en cache n'apparaissent jamais dans une version de remplacement au premier affichage. Un premier téléchargement sur un réseau lent ne retient pas la présentation : après 150 ms, ou immédiatement si la requête échoue (hors ligne, bloquée), la présentation s'affiche avec des substituts à métriques compatibles, la barre d'état indique « Téléchargement des polices (1 sur 2) » pendant le téléchargement, et une police arrivée en retard est remise en page à son arrivée. Les polices installées et intégrées n'imposent aucune attente.

La liste déroulante des polices de l'onglet Accueil, dans les cinq liaisons, propose aussi les graisses prises en charge des Google Fonts, par exemple `DM Sans Light`, `DM Sans Medium` et `DM Sans SemiBold`. La graisse Regular conserve le nom de famille simple ; choisir une graisse conserve ce nom à l'enregistrement. Les métadonnées livrées n'inventent aucune police pour les polices inconnues, intégrées ou personnalisées. Un hôte peut choisir les mêmes variantes `{ family, weight }` avec `buildFontCatalog({ includeWeightVariants: true })` depuis `ooxml-ui/pptx/render/font-catalog`, sans importer l'éditeur. La sortie du catalogue par défaut est inchangée. Voir la [table de l'API du sélecteur de police](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/font-loading.md#font-picker-weights).

Un hôte qui dispose de la licence des polices d'une présentation peut remettre les fichiers au visualiseur avec l'option `fonts`, dans chaque liaison : sources URL (`blob:`, `data:` en base64 ou `http(s):`), octets de police (`{ family, data: Uint8Array, bold?, italic? }`) ou objets `FontFace`. Elles sont enregistrées dans le jeu de polices de la page avant qu'une présentation chargée ne s'affiche, si bien que sa première mise en page les utilise déjà, et une famille qu'elles fournissent compte comme installée : aucune requête Google Fonts n'est faite pour elle. Elles figurent en tête du sélecteur de police de l'onglet Accueil et servent aux contours WordArt, aux exports d'images de diapositives et à l'impression comme à l'écran ; l'export PDF incorpore les octets et les sources `data:` et `blob:`. Changer l'option enregistre les nouvelles polices, retire les anciennes (contours WordArt compris) et mesure à nouveau le texte ; démonter le visualiseur les retire toutes. Rien n'est conservé, et rien n'est téléchargé hormis une source `http(s):` indiquée par l'hôte.

### Polices et confidentialité {#fonts-and-privacy}

Récupérer un clone depuis Google Fonts signifie que le navigateur du lecteur contacte `fonts.googleapis.com` et `fonts.gstatic.com`, ce qui révèle l'adresse IP du lecteur à Google. Par défaut, c'est le lecteur qui décide avec l'option « Télécharger les polices non installées ni intégrées (Google Fonts) » du menu Fichier > Options > Trust Center (Centre de gestion de la confidentialité), qui est activée. La désactiver s'applique immédiatement à la présentation ouverte (la visionneuse supprime sa feuille de style de polices web) et à chaque chargement ultérieur, et le choix est enregistré avec les autres options. Un hôte peut décider à la place avec l'option `googleFonts`, disponible sur toutes les liaisons :

- non défini (par défaut) : l'option du Trust Center décide ; lorsqu'elle est activée, les clones sont chargés depuis Google Fonts comme décrit ci-dessus ;
- `googleFonts: false` : aucune requête ne part vers Google ; le texte utilise les polices installées, les polices intégrées à la présentation, ou le repli PANOSE, de sorte que les sauts de ligne peuvent différer de PowerPoint. L'option du Trust Center apparaît désactivée et en lecture seule ;
- `googleFonts: { baseUrl: 'https://fonts.example.com/css2' }` : la même requête CSS2 part vers un miroir auto-hébergé à la place, et l'option du Trust Center apparaît activée et en lecture seule. Le miroir doit répondre au format de requête CSS2 de Google Fonts (`?family=...&display=swap`) avec un CSS `@font-face` compatible, et ses fichiers de polices doivent aussi être auto-hébergés pour qu'aucune requête n'atteigne Google. Un `baseUrl` qui n'est pas une URL `http(s)` absolue désactive le repli (l'option apparaît alors désactivée et en lecture seule) et journalise un avertissement.

L'option gouverne aussi la récupération des contours de glyphes de WordArt et les polices web intégrées aux exports d'images de diapositives, puisque les deux réutilisent l'URL de feuille de style résolue par la visionneuse. Les deux lisent le CSS et les fichiers de polices avec `fetch()`, donc un miroir doit envoyer des en-têtes CORS (`Access-Control-Allow-Origin`) pour fonctionner, comme le font les serveurs de Google.

La manière dont la visionneuse choisit une police pour chaque segment et attend les téléchargements est décrite dans le [chargement des polices](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/font-loading.md). Chaque requête que les packages peuvent émettre est listée dans [PRIVACY.md](https://github.com/ChristopherVR/ooxml/blob/main/PRIVACY.md).

### Contenu externe et confidentialité {#external-content-and-privacy}

Une présentation peut lier des images (y compris les remplissages et les puces en image), des vidéos, des audios, des images d'affiche de cadre vidéo et les sons des animations, des transitions et des liens hypertexte vers d'autres serveurs (relations `TargetMode="External"`) au lieu de les intégrer. Les récupérer révèle à l'exploitant du serveur l'adresse IP du lecteur et le fait que la présentation a été ouverte. Comme Microsoft PowerPoint, la visionneuse n'en récupère aucun à l'ouverture : une barre de sécurité sous le ruban indique « Les références à des images et à d'autres médias externes ont été bloquées » et propose **Activer le contenu**, qui l'affiche alors. Rien n'est rouvert : les modifications enregistrées et non enregistrées, la diapositive affichée et l'historique d'annulation sont conservés. Ce choix dure jusqu'à l'ouverture d'une autre présentation et n'est pas enregistré. [Le réglage par défaut de PowerPoint](https://github.com/ChristopherVR/ooxml/blob/main/docs/shared/external-content.md) recense les sources. L'option « Autoriser le contenu externe » du Trust Center (désactivée par défaut) récupère sans demander. Un hôte peut décider à la place avec l'option `allowExternalContent`, disponible sur toutes les liaisons :

- non défini (par défaut) : bloqué, avec la barre de sécurité, sauf si le lecteur a activé l'option du Trust Center ;
- `allowExternalContent: false` : aucun contenu lié n'est récupéré et aucune barre n'est affichée, de sorte que les diapositives n'affichent que le contenu intégré, et l'option du Trust Center apparaît désactivée et en lecture seule ;
- `allowExternalContent: true` : le contenu lié est récupéré sans demander, et l'option apparaît activée et en lecture seule.

La valeur s'applique à chaque présentation ouverte par la visionneuse, y compris celles ouvertes pour la Comparaison et les diapositives réutilisées depuis un autre fichier ; un changement prend effet immédiatement, sans recharger la présentation. Les liens hypertexte ne sont pas concernés : ils ne s'ouvrent que lorsque le lecteur les suit. Les polices sont distinctes : les polices de la présentation qui ne sont ni installées ni intégrées se chargent depuis Google Fonts, sauf si l'option du Trust Center « Télécharger les polices non installées ni intégrées » ou l'option `googleFonts` les désactive (voir [Polices et confidentialité](#fonts-and-privacy)).

Dans une session de collaboration, les adresses liées font partie de la présentation partagée, mais la visionneuse de chaque participant décide elle-même de ce qu'elle récupère : chaque participant voit la barre de sécurité et choisit **Activer le contenu** pour lui-même, et le choix d'un participant ne fait jamais contacter le serveur lié par le navigateur d'un autre. `allowExternalContent` s'applique de la même façon à chaque visionneuse.

### Limites de chargement {#load-limits}

Un hôte qui ouvre des présentations qu'il ne juge pas fiables (envois publics, pièces jointes) peut borner le travail qu'une présentation peut provoquer avec l'option `limits`, disponible sur toutes les liaisons et transmise telle quelle à `PptxHandler.load` :

| Champ                  | Valeur par défaut | Bornes                                                                                                                               |
| ---------------------- | ----------------- | ------------------------------------------------------------------------------------------------------------------------------------ |
| `maxInputBytes`        | aucune limite     | Le fichier tel que donné à la visionneuse, vérifié avant son ouverture.                                                              |
| `maxUncompressedBytes` | 500 MiB           | L'archive une fois décompressée, vérifiée d'après les tailles déclarées puis de nouveau pendant la lecture de chaque partie.         |
| `maxEntries`           | 65,536            | Les parties (entrées ZIP) de l'archive ; 65,536 est aussi la valeur la plus élevée acceptée.                                         |
| `maxSlides`            | aucune limite     | Les diapositives listées dans `ppt/presentation.xml`, vérifiées avant l'analyse de la moindre diapositive.                           |
| `maxShapes`            | aucune limite     | Les éléments créés sur les diapositives (membres de groupes compris), comptés au fur et à mesure de l'analyse de chaque diapositive. |

Si l'option est absente ou si un champ est omis, la valeur par défaut est conservée : une visionneuse sans `limits` se comporte comme auparavant. Une présentation qui dépasse une limite cesse de se charger à cette vérification, et la visionneuse affiche son écran d'erreur de chargement avec un message localisé qui nomme la limite et la valeur de la présentation, par exemple « Cette présentation compte 120 diapositives, au-delà des 100 acceptées par cette visionneuse. » Une valeur qui n'est pas un nombre positif fini est rejetée comme erreur au lieu d'être ignorée. Les limites s'appliquent à la présentation ouverte par la visionneuse (les `content` / `source` et Fichier > Ouvrir), et non à un fichier que l'utilisateur choisit pour la Comparaison ou la Réutilisation de diapositives ; un changement prend effet au chargement suivant. Sans la visionneuse, passez le même objet sous la forme `handler.load(buffer, { limits })` (voir [Options de chargement](/core/loading#load-options)).

### Cadres en bac à sable et fenêtre du public {#sandboxed-audience-window}

Un hôte qui affiche des présentations non fiables peut placer la visionneuse dans un `<iframe sandbox="allow-scripts allow-popups">` sans `allow-same-origin`. Le cadre a alors une origine opaque : il n'a ni IndexedDB ni interlocuteur `BroadcastChannel`, et son adresse peut être `about:srcdoc` ou une URL `blob:`. La commande Ouvrir la fenêtre du public de la Vue Présentateur utilise les trois par défaut (elle stocke la présentation dans IndexedDB, synchronise le public via un `BroadcastChannel` et ouvre la fenêtre du public à l'adresse même de la page), si bien que dans un tel cadre elle ne peut pas fonctionner seule. Lorsque le transfert échoue, la visionneuse ferme la fenêtre du public vide et le signale par son rappel d'erreur (`onError`, `@error`, `(error)`, `onerror`) avec « La fenêtre du public n'a pas pu recevoir la présentation ; elle a été fermée. » ; elle n'échoue jamais en silence.

L'option `presenterSession`, disponible dans tous les bindings (React, Vue, Angular, Svelte et vanilla), permet à l'hôte de prendre en charge lui-même le transfert. Chaque hook omis conserve son comportement par défaut.

| Hook                                   | Côté         | Remplace                                                                                                                                                                                                                                                                                 |
| -------------------------------------- | ------------ | ---------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------- |
| `audienceUrl(sessionId)`               | présentateur | La page qu'ouvre la fenêtre du public (l'adresse de cette page). Doit être en HTTP(S) sans identifiants ; la visionneuse ajoute `#pptx-audience&nonce=<sessionId>`.                                                                                                                      |
| `storeDeck(sessionId, bytes, context)` | présentateur | Le stockage IndexedDB. `context.audienceWindow` est le `Window` renvoyé par `window.open()`, encore vide : répondez à la demande de la page du public une fois chargée plutôt que d'envoyer la présentation immédiatement.                                                               |
| `loadDeck(sessionId)`                  | public       | La relecture de la présentation. Une visionneuse du public sans présentation propre l'appelle une fois au montage (la visionneuse vanilla lit aussi la copie IndexedDB sans le hook ; les bindings de framework laissent à l'hôte le chargement par défaut du public, comme auparavant). |
| `channel`                              | les deux     | Le `BroadcastChannel` des instantanés (diapositive, pointeur, écran noir, encre, sous-titres). L'hôte en est propriétaire : la visionneuse s'y abonne et s'en désabonne, mais ne le ferme jamais. `createChannel()` en ouvre à la place un par session, que la visionneuse ferme.        |
| `clearDeck(sessionId)`                 | les deux     | La suppression de la présentation stockée à la fin de la session. Rendez-la idempotente.                                                                                                                                                                                                 |

Transmettez la même option à la visionneuse du présentateur et à celle de la page du public. Dans React, Vue, Angular et Svelte, l'option est lue au montage de la visionneuse (Vue : le diaporama) ; le public Angular se connecte après son premier rendu, une fois ses entrées définies.

**Traitez le transfert comme un transfert de données privé.** Il comprend toute la présentation et
les notes du présentateur. Les instantanés peuvent aussi contenir des sous-titres et de l'encre.
La visionneuse ne choisit pas de transport réseau ; l'hôte doit vérifier le destinataire avant de
partager ces données. L'identifiant de session sert à corréler les messages ; il n'authentifie
pas un destinataire.

- **Avec `window.postMessage` et un destinataire non opaque :** configurez l'origine attendue, avec
  son schéma, son hôte et son port. Utilisez exactement ce `targetOrigin` pour envoyer des données
  privées. À la réception, vérifiez l'`event.origin` et l'`event.source` attendus de l'expéditeur,
  puis contrôlez l'identifiant de session et la forme du message avant de l'accepter. Une référence
  de fenêtre identifie la fenêtre, pas le document qui y est actuellement chargé.
  Voir [les conseils de MDN pour l'envoi de messages entre fenêtres](https://developer.mozilla.org/en-US/docs/Web/API/Window/postMessage#security_concerns).
- **Lorsqu'un participant est opaque :** la chaîne `"null"` n'identifie pas une origine fiable.
  Ne transmettez ni les octets de la présentation ni les instantanés dans des messages de fenêtre
  avec joker. Faites établir par l'hôte de confiance un canal privé et vérifié entre les deux
  participants avant tout transfert, par exemple en fournissant un port par session via un pont
  d'hôte déjà authentifié. Si l'hôte ne peut pas vérifier le transfert, refusez-le au lieu de
  réessayer avec un joker.

Branchez le transport vérifié de l'hôte dans la visionneuse des deux côtés :

```ts
// Host-provided PptxPresenterSessionOptions for the presenter and audience roles.
createPptxViewer(frameRoot, { source, presenterSession: presenterOptions });
createPptxViewer(audienceRoot, { presenterSession: audienceOptions });
```

Le mode `?hostAudience=1` des démonstrations (`demos/pptx/shared/demo-presenter-session.ts`) ne
montre que le cas non opaque : les deux fenêtres sont la page même de la démonstration, qui envoie
donc chaque message à l'origine de cette page et n'en accepte un que de la fenêtre attendue à cette
origine. Ce n'est pas un modèle pour un cadre opaque.

Le cadre a toujours besoin de `allow-popups` pour ouvrir une fenêtre du public. L'option ne modifie
aucun indicateur du bac à sable ; la fenêtre contextuelle peut hériter des restrictions du cadre
et avoir une origine opaque même si son adresse est en HTTP(S). Ne relâchez pas le bac à sable
uniquement pour faire fonctionner cette fonctionnalité. Supprimez la présentation stockée et
démontez les écouteurs ou ports gérés par l'hôte lorsqu'une session se termine ou que le transfert
vérifié échoue. Voir [Confidentialité](../../../../PRIVACY.md) pour ce que la visionneuse partage.

### Ce qu'affiche la fenêtre du public {#audience-window-chrome}

La fenêtre du public ne fait que refléter le présentateur, comme dans PowerPoint. Dans toutes les liaisons, elle affiche les diapositives et ce que le présentateur partage avec elle (laser, encre, écran noir, sous-titres), mais aucun élément qui reçoit une saisie : ni barre d'outils du diaporama, ni commandes tactiles, ni menu contextuel, et un clic ou un balayage sur la diapositive ne fait rien (les touches étaient déjà ignorées). Lorsque le présentateur termine le diaporama et que le navigateur refuse de fermer la fenêtre, l'écran de fin noir affiche « Fin du diaporama. » sans « cliquez pour quitter ». Le `slideShowChrome()` partagé dans `ooxml-ui/pptx` prend cette décision pour toutes les liaisons.

Le présentateur dessine avec le stylo, le surligneur, la gomme et le laser de la barre d'outils de la Vue du présentateur, sur la diapositive courante de la console, dans toutes les liaisons. Sur téléphone (une fenêtre d'affichage de moins de 768px de large, ou un écran tactile de moins de 500px de haut et de moins de 1024px de large, soit un téléphone tenu à l'horizontale), chaque liaison affiche une console sur une seule colonne à la place de la console en écran partagé, et les mêmes quatre outils se placent au-dessus de la diapositive courante et dessinent dessus de la même manière. Cette console adapte la diapositive courante à l'écran selon le format de la présentation : à la largeur lorsque le téléphone est en portrait, et à gauche à côté des notes, dans la hauteur également, lorsqu'il est tourné en paysage (la fonction partagée `mobilePresenterLayout()`). Sous la diapositive viennent la diapositive suivante, les notes du présentateur, puis Précédent et Suivant. Lorsqu'on tourne le téléphone ou qu'on redimensionne la fenêtre en franchissant cette largeur, la console est remplacée pendant le diaporama. La console en écran partagé adapte sa diapositive à son volet dans toutes les liaisons et la réadapte chaque fois que la taille du volet change. La fenêtre du public dessine cette encre et le point laser par-dessus la diapositive elle-même, et non par-dessus toute la fenêtre : lorsque la forme de la fenêtre diffère de celle de la diapositive et que la diapositive est encadrée de bandes noires, le point et les tracés restent sur le contenu que le présentateur a annoté. L'écran noir et les sous-titres couvrent toujours toute la fenêtre. Les fonctions `presenterInkMirror()` et `createPresenterInkInput()` partagées dans `ooxml-ui/pptx` décident de la géométrie et de la saisie pour toutes les liaisons.

Pour styliser la fenêtre du public, ciblez la classe `pptx-audience` ou l'attribut `data-pptx-audience`. La visionneuse en JavaScript natif, React et Svelte posent les deux sur la racine de la visionneuse, Vue et Angular sur la superposition du diaporama (Vue la téléporte dans `<body>`) ; la visionneuse en JavaScript natif pose aussi `pptxv-audience`.

```css
[data-pptx-audience] {
	cursor: none;
}
```

### Exécuter des actions de programme (`ppaction://program`) {#run-program-actions-ppaction-program}

L'action « Exécuter un programme » de PowerPoint est analysée et réécrite sans perte (le chemin ou la commande de programme saisi survit au chargement et à l'enregistrement sans modification), et la boîte de dialogue Paramètres de l'action permet de la consulter et de la modifier comme toute autre action pendant l'édition. Ce qu'un navigateur ne peut pas faire, c'est ce que PowerPoint fait lui-même lorsque l'action se déclenche pendant un diaporama : lancer un exécutable local. Aucune API de plateforme web n'existe pour cela, par conception (une page capable de lancer des programmes locaux arbitraires serait une faille de sécurité critique).

À la place, un clic sur une forme Exécuter un programme pendant un diaporama affiche une notification non bloquante qui nomme la commande résolue exacte (le chemin et les arguments que l'auteur a saisis ; OOXML les stocke comme une seule chaîne opaque, il n'y a rien à découper), avec un bouton Copier en un clic. Le présentateur voit ainsi ce que PowerPoint aurait exécuté et peut le lancer lui-même en dehors du navigateur, s'il le souhaite. Le clic compte toujours comme traité (le diaporama n'avance pas en plus), comme pour tous les autres types d'action. Cela est implémenté une seule fois dans une fonction de décision partagée (l'intention `runProgram` de `src/ui/src/pptx/render/presentation-action.ts`, ainsi que `src/ui/src/pptx/render/run-program-notice.ts`), utilisée à l'identique par les cinq liaisons, et `e2e/pptx/run-program-notice.spec.ts` teste la notification, le bouton Copier et la consommation du clic sur les cinq démonstrations.

Deux vrais bogues sont apparus et ont été corrigés pendant ce travail : React affichait initialement la notification comme frère de l'élément sur lequel le diaporama appelle `requestFullscreen()`, et la couche supérieure d'un élément en plein écran réel du système s'affiche au-dessus de tout ce qui est hors de lui, quel que soit le `z-index` CSS, de sorte que le bouton Copier était visible mais non cliquable ; elle s'affiche maintenant par l'emplacement de superposition de la scène du diaporama, aux côtés des autres éléments d'interface réservés au diaporama. Par ailleurs, une cible qui n'a pas la forme d'une URI (un chemin saisi comme `notepad.exe C:\temp\notes.txt`) n'était pas reconnue comme cible de relation externe à l'enregistrement, de sorte que le paquet écrit échouait la validation `TargetMode="External"` pour `ppaction://program`, `hlinkfile` et `hlinkpres` ; le chemin d'enregistrement force maintenant `External` pour les trois.

### Lecture des médias {#media-playback}

La lecture audio et vidéo dépend de la prise en charge des codecs par le navigateur lui-même : les WMV et autres codecs anciens peuvent ne pas se lire, et les médias protégés par DRM ne se liront pas. C'est un fait de la plateforme, non une fonctionnalité absente : `pptx-viewer` confie la lecture à l'élément multimédia natif du navigateur, et un navigateur ne décode que ce pour quoi il embarque un codec.

## Lectures associées {#related-reading}

- [Limitations](/fr/guide/limitations) - lacunes ouvertes et non résolues.
- [Fidélité des effets visuels](/fr/guide/visual-effects) - approximations CSS/SVG des effets et les preuves qui les appuient.
