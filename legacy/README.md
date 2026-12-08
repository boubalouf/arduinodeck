# Ancienne application (v1) — Python / PyQt5

ArduinoDeck a été réécrit en **Electron + React** (v2). Le code actif se trouve à la racine du dépôt (voir le [README principal](../README.md)).

Ce dossier conserve l'implémentation d'origine, jusqu'à la version 1.7, à titre d'archive. Elle n'est plus maintenue : aucune correction ni évolution n'y sera apportée, et les nouvelles fonctionnalités (bibliothèque d'actions, sélecteur d'applications avec logos, notifications par bouton, profils, OSD) n'existent que dans la version Electron.

| Fichier | Rôle |
| --- | --- |
| `python/streamdeck.py` | Application complète PyQt5 : interface 3×4, écoute F13–F24, actions, OSD, profils |
| `python/config_streamdeck.json` | Configuration d'exemple |
| `python/ArduinoDeckSetupconfigfile.iss` | Script Inno Setup de l'installateur Windows |
| `python/streamdeck.spec` | Spécification PyInstaller |
| `python/icon.ico` | Icône de l'ancienne application |
| `python/README-v1.md` | Documentation d'origine |

## Lancer l'ancienne version

Prérequis : Windows, Python 3.10+.

```bash
pip install PyQt5 pynput keyboard requests emoji pycaw
python legacy/python/streamdeck.py
```

## Historique

Les versions 1.0.0 à 1.7 restent accessibles via les tags git :

```bash
git tag --list '1*'
git checkout 1.7
```

Le développement se poursuit dorénavant sur `main`, en version 2.x.
