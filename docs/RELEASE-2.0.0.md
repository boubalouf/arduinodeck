# Release 2.0.0

Fichier prêt à copier dans GitHub → *Releases* → *Draft a new release*.
Tag suggéré : `2.0.0` (même style que les tags `1.0.0` → `1.7`).

## Titre

```
ArduinoDeck 2.0.0 — réécriture complète en Electron (Windows / macOS)
```

## Description

```markdown
Réécriture complète d'ArduinoDeck : l'application Python/PyQt5 laisse place à une
application **Electron + React**, pour Windows et macOS. L'ancien projet reste
consultable dans [`legacy/python/`](https://github.com/boubalouf/arduinodeck/tree/main/legacy/python)
et l'historique de la v1 reste accessible via les tags `1.x`.

## Nouveautés

- **Bibliothèque d'actions** façon Stream Deck : 15 commandes prêtes à glisser
  (média, volume, micro, raccourcis, applications et sites) sur n'importe quelle carte.
- **Sélecteur d'applications** avec recherche, icônes réelles des logiciels installés
  et bouton « Parcourir… » ; le logo choisi devient l'icône du bouton.
- **Notifications par bouton** : l'OSD de succès se coupe au cas par cas, les erreurs
  restent toujours visibles.
- **Suppression et réinitialisation complètes** d'une carte : action, icône, nom,
  couleur et notifications sont effacés.
- **Confirmation avant réinitialisation** d'une carte déjà configurée (y compris via
  « Aucune action ») ; une carte vierge se réinitialise directement.
- **Configuration neuve vide** : les 12 cartes démarrent sans action ni icône.
- Fenêtre sombre sans bordure, grille 4 × 3, réorganisation par glisser-déposer,
  profils, export/import JSON, OSD, icône de barre système, démarrage automatique.

## Actions disponibles

| Catégorie | Commandes |
| --- | --- |
| Média | Lecture/Pause, piste suivante, piste précédente |
| Volume | +5 %, −5 %, couper/rétablir le son |
| Microphone | Bascule du micro par défaut |
| Raccourcis | Capture en direct, adaptation Ctrl ↔ Cmd selon l'OS |
| Applications | Lancement d'un `.exe` / `.app` / `.lnk` ou d'une application installée |
| Sites | Ouverture d'une URL http(s) validée |

## Téléchargements Windows

| Fichier | Taille | Description |
| --- | --- | --- |
| `ArduinoDeck-2.0.0-x64.exe` | 124 Mo | Installateur (NSIS, 64 bits) : choix du dossier, raccourci bureau et menu Démarrer |
| `ArduinoDeck-2.0.0-portable.exe` | 112 Mo | Version portable, sans installation |

## Téléchargements macOS

Les builds macOS (`ArduinoDeck-2.0.0-arm64.dmg`, `ArduinoDeck-2.0.0-x64.dmg`,
`ArduinoDeck-2.0.0-arm64.zip`, `ArduinoDeck-2.0.0-x64.zip`) doivent être produits sur un
Mac : ils ne peuvent pas être compilés depuis Windows. Voir
[la procédure](https://github.com/boubalouf/arduinodeck#10-compilation-et-distribution).

## Installation

1. Télécharger l'installateur ou la version portable.
2. Lancer le fichier ; l'application n'est pas signée, Windows SmartScreen affiche
   donc « Informations supplémentaires » → « Exécuter quand même ».
3. Brancher l'Arduino (clavier HID, touches F13 → F24), puis configurer les cartes
   par glisser-déposer depuis la bibliothèque d'actions.

La configuration est conservée dans `%APPDATA%\ArduinoDeck` lors des mises à jour.
macOS : autoriser l'Accessibilité et la Surveillance de l'entrée au premier lancement.

## Vérifications

- `npm run typecheck` : OK
- `npm test` : 44 tests / 5 fichiers
- `npm run dist:win` : OK, installateur et portable générés
- Test réel sous Windows : écoute globale F13 confirmée avec l'application en
  arrière-plan, persistance de la configuration, interop CoreAudio

## Limites connues

- Exécutables non signés (aucun certificat configuré).
- Version macOS non compilée ni testée dans cet environnement Windows.
- Les touches F14–F24 n'ont pas été testées avec un Arduino physique (même chemin de
  code que F13).

## Empreintes SHA-256 (Windows)

```
f444a131f757a4bd493656ddcbf7d246fff7a2d5556c5b54cb73dcdc7dec5da5  ArduinoDeck-2.0.0-x64.exe
f579a23ec999d2c7d4238d32cb10cdf74b1e402dfab956c7ed6f11551a4da30c  ArduinoDeck-2.0.0-portable.exe
```
```

## Où se trouvent les exécutables (poste de développement)

Tous les fichiers sont dans `release/` à la racine du projet
(`C:\Users\tbisc\Desktop\Nouveau dossier\release\`) :

| Système | Fichier | Taille | SHA-256 |
| --- | --- | --- | --- |
| Windows | `release/ArduinoDeck-2.0.0-x64.exe` (installateur) | 124 Mo | `f444a131…c5da5` |
| Windows | `release/ArduinoDeck-2.0.0-portable.exe` | 112 Mo | `f579a23e…da30c` |
| Windows | `release/win-unpacked/ArduinoDeck.exe` (build de test, dossier complet obligatoire) | 240 Mo de dossier | `65d94dc1…cf331` |
| macOS | — | — | aucun fichier produit |

Fichiers annexes de `release/` : `latest.yml`, `ArduinoDeck-2.0.0-x64.exe.blockmap`,
`builder-debug.yml` (métadonnées de publication, pas des applications).

`release/` est ignoré par git : ces fichiers ne sont pas sur GitHub, il faut les
joindre manuellement à la release (ou lancer `gh release upload`).

## Construire la version macOS

Sur un Mac avec Xcode Command Line Tools :

```bash
npm ci
npm run build:mac-helper   # helper Swift touches média (inclus dans npm run build)
npm run dist:mac
```

Produit dans `release/` : `ArduinoDeck-2.0.0-arm64.dmg`, `ArduinoDeck-2.0.0-x64.dmg`,
`ArduinoDeck-2.0.0-arm64.zip`, `ArduinoDeck-2.0.0-x64.zip`.
Pour signer et notariser, exporter `CSC_LINK`, `CSC_KEY_PASSWORD`, `APPLE_ID`,
`APPLE_APP_SPECIFIC_PASSWORD` et `APPLE_TEAM_ID` avant la commande.
