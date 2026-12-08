# ArduinoDeck — choix techniques et architecture

## 1. Contraintes du cahier des charges

- Application de bureau **Windows 10/11 x64** et **macOS récent (Apple Silicon + Intel)**.
- Écoute **globale** du clavier (F13–F24) hors focus, y compris fenêtre fermée.
- Contrôle **audio/volume/micro**, envoi de raccourcis, lancement d'applications, ouverture d'URL.
- Tray/menu bar, démarrage automatique, instance unique, OSD transparent.
- Interface sombre moderne, grille 4 × 3, glisser-déposer, sélecteur d'emojis.
- Distribution installable, sans terminal au démarrage.
- Tests et maintenance durable.

## 2. Comparatif des options

| Technologie | Windows | macOS | Hook clavier global | Audio / micro | Tray / OSD | Poids & maintenance | Verdict |
| --- | --- | --- | --- | --- | --- | --- | --- |
| **Electron + React + TS** | Excellent | Excellent | `uiohook-napi` (N-API, binaires précompilés) | API système via adaptateurs par OS | Tray natif + fenêtre transparente | ~116 Mo, UI très rapide à faire évoluer | **Choisi** |
| Tauri 2 + Rust | Excellent | Excellent | Plugins/FFI à écrire | FFI CoreAudio/WASAPI ou crates | Tray natif, OSD par fenêtre | Binaire léger, mais beaucoup de code Rust bas niveau et outillage de cross-compilation plus lourd | Rejeté pour ce projet |
| .NET MAUI / WPF / WinUI | Bon | Mauvaise (WPF/WinUI) ou jeune (MAUI) | Interop par OS | Interop par OS | Bon sur Windows | Duplication multiplateforme, UI moins fluide | Rejeté |
| Avalonia (C#) | Bon | Bon | Interop par OS | Interop par OS | Bon | Écosystème plus restreint, hooks/audio à écrire | Envisageable, mais moins direct |
| Flutter desktop | Bon | Bon | Plugins natifs à maintenir | Plugins limités (mute micro système absent) | Plugins tray | UI excellente, mais chaque capacité système devient un plugin | Rejeté |
| Qt/C++ | Excellent | Excellent | Interop par OS | Interop par OS | Excellent | Coût de développement et de recrutement élevé | Rejeté |
| Python (PySide) | Moyen | Moyen | Bibliothèques fragiles | Fragile | Moyen | Packaging lourd, latence, signatures complexes ; explicitement déconseillé | Rejeté |
| Deux apps natives (Swift + WinUI) | Excellent | Excellent | Natif | Natif | Natif | Deux UI, deux logiques, deux maintenances | Rejeté |

## 3. Pourquoi Electron

1. **Un seul code d'interface** pour les deux OS, avec des contrôles de fenêtre adaptés.
2. **Accès direct au système** depuis le processus principal Node.js : processus enfants, fichiers, tray, `systemPreferences`.
3. **Hooks clavier globaux matures** : `uiohook-napi` embarque libuiohook en N-API précompilé (Windows x64/arm64, macOS x64/arm64), pas de recompilation pour Electron.
4. **OSD** : fenêtre transparente, toujours au-dessus, cliquable à travers, sans dépendance native.
5. **Distribution** : electron-builder gère NSIS, portable, DMG, ZIP, icônes, asar et modules natifs.
6. **Maintenabilité** : TypeScript strict, React, tests Vitest, séparation logique/UI/OS.

Contrepartie assumée : taille et mémoire d'Electron. Pour une application de bureau toujours active qui pilote du matériel, la stabilité et la couverture fonctionnelle priment sur quelques dizaines de Mo.

## 4. Couche système : pas de simulation

### Windows

- **Volume/mute/micro** : interop **CoreAudio** (`IMMDeviceEnumerator`, `IAudioEndpointVolume`) compilée en C# au démarrage du worker, avec `SetMasterVolumeLevelScalar` et `SetMute` sur l'endpoint de capture pour le micro.
- **Touches média/raccourcis** : `keybd_event` (Win32) dans le même worker.
- **Performance** : un unique processus PowerShell persistant, piloté en JSON ligne par ligne. L'interop est compilée une fois (≈ 1 s au premier lancement), puis chaque commande coûte quelques millisecondes au lieu de relancer PowerShell.
- **Applications** : `spawn` détaché pour les `.exe`, `shell.openPath` pour les `.lnk`.
- **Aucune autorisation** nécessaire pour le hook clavier.

### macOS

- **Volume / mute / micro** : AppleScript (`osascript`), scripts multi-lignes renvoyant volume, mute et volume d'entrée en une seule exécution.
- **Touches média** : helper **Swift** (`native/macos/mediakey.swift`) qui poste des événements `NX_SYSDEFINED` (play/pause, suivant, précédent). Compilé par `npm run build:mac-helper`. Repli AppleScript Music/Spotify si absent.
- **Raccourcis** : System Events (`keystroke` / `key code`) avec autorisation Accessibilité et Automatisation.
- **Hook** : `CGEventTap` via libuiohook → autorisation Accessibilité / Surveillance de l'entrée.
- **Applications** : `open -a` pour les bundles `.app`, `spawn` pour les binaires.
- **Tray** : icône dans la barre de menus ; le Dock est masqué quand aucune fenêtre n'est visible.

## 5. Architecture logicielle

```
Renderer React (sandboxé, contextIsolation)
        │  window.arduinodeck (preload typé, IPC invoke/on)
        ▼
Runtime (electron/runtime.ts)
  ├─ ConfigStore ............ validation, réparation, écriture atomique, profils
  ├─ KeyboardListener ....... uiohook, mapping F13–F24, anti-répétition
  ├─ ActionRegistry ......... handlers indépendants, timeout, erreurs isolées
  ├─ SystemAdapter .......... Windows / macOS / non supporté
  ├─ OsdManager ............. fenêtre transparente réutilisée
  └─ Tray + fenêtres ........ fermeture en arrière-plan, instance unique
```

- Le renderer n'a **aucun accès Node.js** ; toutes les opérations passent par une API typée et validée côté main.
- Les actions sont des modules : `{ type, execute(action, ctx) }`. Une action en erreur ou trop lente n'arrête jamais l'application (timeout 15 s, OSD d'erreur, journal).
- La configuration est validée et **réparée** à chaque lecture (`repairConfig`) : aucune donnée externe n'est utilisée telle quelle.
- Écriture atomique : `.tmp` → `rename`, copie de secours, quarantaine `config.corrupt-*.json`.
- L'écoute démarre même si une action ou l'audio échoue ; les erreurs sont visibles dans le statut et les paramètres.

## 6. Cycle de vie et arrière-plan

- `requestSingleInstanceLock` : une deuxième instance refocalise la première.
- La fermeture de fenêtre ne coupe jamais le hook : hide (ou destroy si l'utilisateur désactive « Réduire à la fermeture »), le processus et le tray restent actifs.
- `before-quit` : arrêt du hook, du worker PowerShell, de l'OSD, flush de la configuration.
- Démarrage auto : `app.setLoginItemSettings` (Windows avec `--hidden`), uniquement en version packagée.
- Menus : Quitter / Ouvrir / sélection de profil dans le tray ; menu applicatif standard sur macOS (Cmd+Q).

## 7. Différences d'interface Windows / macOS

| Élément | Windows | macOS |
| --- | --- | --- |
| Contrôles de fenêtre | À droite, boutons − / × | Feux tricolores à gauche, style natif |
| Fermeture | Réduction dans la zone de notification | Masquage + retrait du Dock |
| Barre système | Tray (clic gauche = ouvrir, menu contextuel) | Icône de barre de menus (clic = menu) |
| OSD | Bas-droite | Bas-centre, au-dessus du Dock |
| Raccourcis | Ctrl | Cmd automatiquement pour `primary` |
| Autorisations | Aucune | Accessibilité / Surveillance de l'entrée / Automatisation |

## 8. Choix de persistance

Un fichier JSON lisible (`config.json`) plutôt qu'une base : configuration humaine, exportable, facile à sauvegarder, à versionner et à réparer. Les besoins (12 boutons, quelques profils) ne justifient pas SQLite. Le schéma versionné et la fonction `repairConfig` servent de mécanisme de migration : les futures versions pourront transformer les anciennes structures sans perte.

## 9. Risques et parades

| Risque | Parade |
| --- | --- |
| Hook bloqué (antivirus, permissions) | Statut explicite, bouton d'autorisation, journal, application fonctionnelle sans hook |
| Action lente/bloquée | Timeout 15 s et exécution asynchrone hors UI |
| Fichier de config corrompu | Écriture atomique, backup, quarantaine, réparation, export/import |
| Conflit de touches | Mapping configurable, permutation automatique, mode test |
| API audio indisponible | Erreur OSD explicite, aucune interruption de l'écoute |
| Panne du worker PowerShell | File de requêtes, redémarrage automatique au prochain appel, timeouts |
| Double instance | Verrou d'instance unique |
| Mise à jour de l'app | Configuration dans `userData`, préservée entre versions |

## 10. Pistes d'évolution

- Mises à jour automatiques signées (electron-updater).
- Prise en charge de plusieurs endpoints audio / applications.
- Import/export de profils communautaires.
- Traduction anglaise.
- Firmware Arduino fourni avec un schéma de câblage.
