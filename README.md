# ArduinoDeck

Application de bureau **Windows / macOS** qui transforme 12 boutons physiques reliés à un Arduino Micro (clavier USB HID) en un Stream Deck logiciel.

Chaque bouton envoie une touche **F13 → F24**. ArduinoDeck écoute ces touches globalement, même en arrière-plan, et exécute l'action configurée : audio, volume, microphone, raccourci clavier, application ou site web.

> **Version 2.0** — réécriture complète en Electron + React. L'ancienne application Python/PyQt5 (jusqu'à la v1.7) est conservée telle quelle dans [`legacy/python/`](legacy/README.md), et l'historique de la v1 reste accessible via les tags `1.x`.

---

## 1. Ce qui est livré

| Élément | Emplacement |
| --- | --- |
| Installateur Windows (NSIS, 64 bits) | `release/ArduinoDeck-2.0.0-x64.exe` |
| Version portable Windows | `release/ArduinoDeck-2.0.0-portable.exe` |
| Application décompressée (test) | `release/win-unpacked/ArduinoDeck.exe` |
| Code source complet (version Electron) | racine du projet |
| Ancienne version Python/PyQt5 (archive) | `legacy/python/` |
| Notes et description de la release 2.0.0 | [`docs/RELEASE-2.0.0.md`](docs/RELEASE-2.0.0.md) |
| Tests automatisés | `tests/` (`npm test`) |
| Choix techniques détaillés | [`docs/TECHNICAL-DECISIONS.md`](docs/TECHNICAL-DECISIONS.md) |

La version macOS se construit depuis les sources sur un Mac (voir §10). Elle n'a pas pu être exécutée dans cet environnement Windows ; les limites sont documentées au §11.

---

## 2. Démarrage rapide

```bash
npm install
npm run dev        # Vite + Electron avec rechargement du renderer
npm test           # 44 tests unitaires
npm run build      # dist/ + dist-electron/
npm start          # lance le build puis Electron
npm run dist:win   # installateur + portable Windows
```

> Si Electron ne démarre pas après un `npm install` (scripts d'installation bloqués par une politique npm stricte), exécuter une fois :
> `node node_modules/electron/install.js`
> `uiohook-napi` embarque déjà ses binaires N-API précompilés dans `node_modules/uiohook-napi/prebuilds`.

---

## 3. Technologies choisies

- **Electron 45** (Chromium + Node.js) pour la fenêtre, le tray, les fenêtres OSD transparentes et l'API système multiplateforme.
- **React 19 + TypeScript 5.9** pour l'interface, avec **Vite 8**.
- **uiohook-napi** (libuiohook, N-API) pour le hook clavier bas niveau global Windows/macOS.
- **electron-builder 26** pour NSIS/portable et DMG/ZIP, avec signature et notarisation optionnelles.
- **Système natif par OS**, sans simulation :
  - Windows : worker PowerShell persistant + interop **CoreAudio** (volume, mute, micro) et `keybd_event` (raccourcis, touches média).
  - macOS : **AppleScript/System Events** (volume, raccourcis), helper **Swift** `NX_SYSDEFINED` pour les touches média, `osascript` pour le micro.
- **Vitest** pour les tests de la logique pure.
- Emojis : base **emojibase** française embarquée (1 958 emojis, recherche hors ligne) et police emoji native.
- Icônes : **lucide-react**.

Le comparatif complet (Tauri, .NET, Flutter, Qt, Python) et les raisons du choix sont dans [`docs/TECHNICAL-DECISIONS.md`](docs/TECHNICAL-DECISIONS.md).

---

## 4. Fonctionnalités implémentées

### Interface
- Fenêtre sombre sans bordure, contrôles de fenêtre adaptés à Windows (à droite) et macOS (feux tricolores à gauche).
- Grille **4 × 3** de 12 cartes carrées : icône, nom, touche, LED d'état.
- États : normal, survol, sélectionné, action en cours, désactivé.
- Glisser-déposer pour réorganiser les cartes.
- Panneau latéral : nom, type d'action, paramètres, icône, couleur de fond, activation, notifications, test, suppression.
- **Bibliothèque d'actions** : toutes les commandes disponibles dans un panneau latéral, à glisser sur n'importe quelle carte.
- Sélecteur d'icônes : bibliothèque vectorielle, **sélecteur d'emojis avec recherche et catégories**, import d'image.
- Fenêtre Paramètres : Général / Matériel / Configuration.
- OSD discret 1,5 s (volume, micro, raccourcis, erreurs), positionné selon l'OS, désactivable globalement ou bouton par bouton.
- Barre système / zone de notification, menu profils, réouverture, quitter.

### Actions
| Catégorie | Détail |
| --- | --- |
| Audio | Lecture/Pause, piste suivante/précédente (touches média système) |
| Volume | +5 %, −5 %, mute / unmute avec retour OSD du niveau |
| Microphone | Bascule du micro par défaut + état relu automatiquement toutes les 5 s quand la fenêtre est visible |
| Raccourci | Capture en direct, presets, adaptation automatique Ctrl ↔ Cmd |
| Application | Sélecteur d'applications illustré (recherche, icônes réelles) ou fichier `.exe`/`.app`/`.lnk`, logo appliqué au bouton, arguments, lancement détaché |
| Site web | Validation http(s) avant enregistrement, ouverture navigateur |

### Configuration
- 12 boutons persistés avec nom, icône, couleur, action, état, préférence de notification. Aucune action n'est préremplie sur une configuration neuve.
- Profils : créer, renommer, dupliquer, supprimer, changer (profil actif conservé au redémarrage).
- Mapping touches F13–F24 ↔ boutons (permutation automatique pour éviter les doublons).
- Export / import JSON, réinitialisation, restauration d'usine.
- Sauvegarde atomique : fichier temporaire + renommage, copie `config.backup.json`, quarantaine des fichiers corrompus.
- Auto-sauvegarde différée, vidage sur fermeture.
- Démarrage au login, démarrage en arrière-plan, réduction à la fermeture, notifications activables.
- Instance unique, journaux rotatifs, gestion centralisée des exceptions.

---

## 5. Matériel Arduino

L'Arduino Micro doit être flashé en **clavier HID** et envoyer :

| Bouton | Touche | Bouton | Touche |
| --- | --- | --- | --- |
| 1 | F13 | 7 | F19 |
| 2 | F14 | 8 | F20 |
| 3 | F15 | 9 | F21 |
| 4 | F16 | 10 | F22 |
| 5 | F17 | 11 | F23 |
| 6 | F18 | 12 | F24 |

Aucun port série, aucun pilote : le Micro est vu comme un clavier USB. Exemple avec la bibliothèque `Keyboard` :

```cpp
Keyboard.press(KEY_F13);  // bouton 1
delay(5);
Keyboard.release(KEY_F13);
```

Dans **Paramètres → Matériel**, activez « Tester les touches » pour vérifier chaque bouton sans exécuter d'action.

---

## 6. Utilisation

1. Brancher l'Arduino, lancer ArduinoDeck.
2. Cliquer une carte, choisir le type d'action et renseigner ses paramètres.
3. « Tester l'action » pour valider immédiatement.
4. Double-cliquer une carte teste aussi l'action ; la glisser la déplace.
5. Fermer la fenêtre : l'application reste dans la barre système et continue d'écouter (le réglage « Réduire à la fermeture » contrôle si la fenêtre est masquée ou détruite, l'écoute reste active dans les deux cas).
6. Quitter complètement via le menu de l'icône de la barre système.

---

## 7. Architecture

```
shared/                  Types, validation/réparation de config, clés, profils (pur, testé)
electron/
  main.ts                Cycle de vie, instance unique, menu macOS
  runtime.ts             Orchestrateur : état, profils, tray, OSD, exécution, audio
  ipc.ts                 Surface IPC typée et validée
  preload.ts             contextBridge (isolation des contextes)
  windows.ts             Fenêtre principale sans bordure + fenêtre OSD
  store/config-store.ts  Persistance atomique, backup, import/export
  shortcuts/listener.ts  Hook global uiohook, F13–F24, mode test
  actions/               Registre + handlers média, volume, micro, raccourci, app, URL
  system/                Adaptateurs Windows / macOS (interop native)
  osd.ts, logger.ts, autostart.ts
src/                     React : App, grille, panneau, sélecteurs, paramètres, OSD
resources/               Icône, worker PowerShell CoreAudio + touches
native/macos/            Helper Swift touches média
scripts/                 Build esbuild/Vite, dev, helper macOS
tests/                   Vitest (config, clés, profils, arguments, actions)
legacy/python/           Ancienne application Python/PyQt5 (v1.7), archivée
```

La logique métier (validation, profils, mapping clavier) est séparée de l'interface et des spécificités OS. Ajouter une action = enregistrer un `ActionHandler` dans `electron/actions/index.ts` et exposer son formulaire dans le panneau.

---

## 8. Données et sauvegarde

| OS | Emplacement |
| --- | --- |
| Windows | `%APPDATA%\ArduinoDeck\config.json` (+ `config.backup.json`, `logs\arduinodeck.log`) |
| macOS | `~/Library/Application Support/ArduinoDeck/config.json` |

- Schéma versionné (`version: 1`), validation et réparation à chaque chargement/import.
- Une configuration illisible n'empêche jamais le démarrage : quarantaine puis valeurs par défaut.
- Les images importées sont stockées en data URL (1,1 Mo max).

---

## 9. Autorisations macOS

1. **Réglages Système → Confidentialité et sécurité → Accessibilité** : indispensable pour l'écoute globale (`CGEventTap`) et l'envoi de raccourcis.
2. **Surveillance de l'entrée** : peut être demandée selon la version de macOS.
3. **Automatisation** : macOS demande l'autorisation de piloter « System Events » au premier raccourci.
4. Après modification d'une autorisation, relancer ArduinoDeck.

L'application propose les boutons « Demander l'accès », « Accessibilité » et « Surveillance de l'entrée » dans **Paramètres → Matériel**. Windows ne requiert aucune autorisation.

---

## 10. Compilation et distribution

### Windows

```bash
npm ci
npm run dist:win
```

Produit `release/ArduinoDeck-2.0.0-x64.exe` (installateur, choix du dossier, raccourci bureau) et `release/ArduinoDeck-2.0.0-portable.exe`. Icône incluse, aucun terminal visible, configuration conservée dans `%APPDATA%` lors des mises à jour.

Signature (optionnelle) :

```bash
set CSC_LINK=file://C:/chemin/certificat.pfx
set CSC_KEY_PASSWORD=motdepasse
```

### macOS

Sur un Mac avec Xcode Command Line Tools :

```bash
npm ci
npm run build:mac-helper   # compile le helper Swift des touches média
npm run dist:mac           # DMG + ZIP, arm64 et x64
```

`build:mac-helper` est aussi exécuté automatiquement par `npm run build`. Sans helper, les touches média basculent sur un repli AppleScript (Music/Spotify).

Signature et notarisation :

```bash
export CSC_LINK=file:///chemin/certificat.p12
export CSC_KEY_PASSWORD=...
export APPLE_ID=...
export APPLE_APP_SPECIFIC_PASSWORD=...
export APPLE_TEAM_ID=...
npm run dist:mac
```

Sans ces variables, l'application est produite non signée : Gatekeeper exigera un clic droit → Ouvrir (ou `xattr -dr com.apple.quarantine`).

---

## 11. Limites techniques réelles

| Sujet | Limite / comportement |
| --- | --- |
| macOS non testé ici | Le code macOS (adaptateur Darwin, helper Swift, permissions) est complet mais n'a pas pu être exécuté sous Windows. Les builds macOS sont configurés (`dmg`, `zip`, arm64 + x64). |
| Micro macOS | macOS n'expose pas de « mute micro » système : l'application met le **volume d'entrée à 0** puis le restaure. Les périphériques sans gain logiciel (certains USB/Bluetooth, AirPods) renvoient `missing value` et l'action signale l'échec ; le mute matériel n'existe pas via API publique. |
| Micro Windows | Utilise `IAudioEndpointVolume.SetMute` sur l'endpoint de capture par défaut. Fiable sur la majorité des pilotes ; certains pilotes exposent un endpoint sans mute. |
| Touches média macOS | Nécessite le helper Swift compilé (`npm run build:mac-helper`). Repli : pilotage de Music/Spotify par AppleScript, donc pas de contrôle d'une autre application média. |
| Touches média Windows | Envoi des touches multimédia système (`VK_MEDIA_*`) : l'application média active doit les prendre en charge. |
| Raccourcis macOS | Envoyés via System Events : autorisation Accessibilité + Automatisation requise. Les touches F21–F24 n'ont pas de keycode Carbon, l'envoi est refusé avec un message explicite (la réception, elle, fonctionne). |
| Volume | Toujours l'endpoint de sortie **par défaut** ; pas de volume par application. Pas de réglage absolu par bouton (pas +/−5 %). |
| Applications élevées (Windows) | Un processus non élevé ne peut pas recevoir les frappes destinées à une fenêtre élevée (UIPI). Si vous utilisez des logiciels « Exécuter en administrateur », lancez ArduinoDeck également en administrateur. |
| Conflits clavier | F13–F24 sont des touches réelles : un autre logiciel peut les intercepter. Aucun « grab » exclusif n'est possible sans pilote noyau. |
| Hook global | Certains antivirus/EDR peuvent bloquer les hooks bas niveau ; le statut « Écoute inactive » et le journal permettent de le diagnostiquer. |
| OSD | Affiché sur l'écran principal uniquement, durée fixe de 1,5 s, désactivable. |
| Images | Limitées à 1,1 Mo et stockées en base64 dans la configuration (pas de dossier média séparé). |
| i18n | Interface en français uniquement. |
| Taille | Application Electron : ~116 Mo (portable), ~120–200 Mo de RAM. Ce coût est le prix de l'API système uniforme et de l'interface riche. |
| Démarrage auto | N'est appliqué qu'en version packagée (`app.isPackaged`), pas en développement. |
| Linux | Hors périmètre : les actions système sont désactivées avec un message explicite. |

---

## 12. Tests et vérifications effectuées

### Automatisés — `npm test` : 44 tests, 5 fichiers

- Validation d'URL (http/https, domaines nus, refus des protocoles dangereux).
- Assainissement des actions, icônes, couleurs, raccourcis.
- Réparation de configuration (boutons manquants, ids dupliqués, profil actif inconnu, actions corrompues).
- Mapping clavier Windows/macOS, libellés Ctrl/Cmd, glyphes.
- Profils (création, noms uniques, duplication, identifiants).
- Analyse des arguments de lancement (guillemets, échappements).
- Exécution des six types d'action avec un adaptateur simulé, y compris erreurs et URL invalides.
- `npm run typecheck` (TypeScript strict) et `npm run build` passent.

### Vérifications réelles sous Windows

- Build packagé lancé : écoute active, 12 cartes rendues, pont preload présent, aucune erreur renderer.
- Interop CoreAudio : volume lu à 10 %, monté à 15 %, redescendu à 10 % ; état micro lu.
- **F13 envoyée globalement** : action du bouton 1 exécutée, y compris quand une autre application (console Freebuff) était au premier plan, dans le build packagé.
- Persistance : `%APPDATA%\ArduinoDeck\config.json` créé, relu après redémarrages.
- Interface : sélection d'une carte, renommage (clavier + synchronisation externe), ouverture des paramètres (4 interrupteurs Général, 12 sélecteurs de touches Matériel), réorganisation par l'API `moveButton` puis restauration.
- OSD : fenêtre `#osd` créée lors des actions.

### Non vérifié / à valider sur matériel

- Les 11 autres touches F14–F24 avec un vrai Arduino (même chemin de code que F13, mapping couvert par les tests).
- macOS : compilation, permissions, volume, micro, touches média, DMG (environnement Windows uniquement).
- Boîtes de dialogue natives d'export/import et de sélection d'application (non automatisées).
- Test du micro Windows en bascule réelle (volontairement non exécuté pour ne pas couper le micro de la machine de test) ; la lecture d'état et l'API CoreAudio sont vérifiées.
- Gestes de glisser-déposer natifs (la logique de déplacement est testée via l'API).

---

## 13. Dépannage

| Symptôme | Cause / solution |
| --- | --- |
| « Écoute inactive » | macOS : autoriser Accessibilité puis redémarrer. Windows : antivirus/EDR bloquant le hook. |
| Les boutons ne font rien | Vérifier le mode test matériel (actions désactivées), le mapping F13–F24, le profil actif, l'état « Bouton actif ». |
| Volume/micro sans effet | Vérifier le périphérique par défaut Windows ; sur macOS, tester avec le micro interne. |
| Touches média sans effet (macOS) | `npm run build:mac-helper`, relancer, ou utiliser le repli Music/Spotify. |
| Raccourcis refusés (macOS) | Autoriser Accessibilité **et** Automatisation (System Events). |
| Aucune notification | Réglage global « Notifications à l'écran » désactivé, ou notification coupée sur le bouton concerné. |
| L'icône n'apparaît pas (macOS) | La barre de menus peut masquer les icônes ; réduire le nombre d'éléments ou utiliser une barre tierce. |
| Configuration perdue | Restaurer `config.backup.json` ou importer un export. Un fichier corrompu est conservé sous `config.corrupt-*.json`. |

Journal : `%APPDATA%\ArduinoDeck\logs\arduinodeck.log` (Windows) ou `~/Library/Application Support/ArduinoDeck/logs/arduinodeck.log` (macOS), rotation à 2 Mo.

---

## 14. Licence

MIT.
