# MacCare 0.1

Maintenance prudente pour macOS 13 ou plus récent (SwiftUI).

> **État : testé en partie.** Compilation, tests et ouverture de la fenêtre vérifiés sur un Mac Intel de GitHub (macOS 15). Pas encore validé sur Apple Silicon ni à la main.

## Construire

1. Installez les outils Apple : `xcode-select --install` (Xcode complet nécessaire pour `swift test`).
2. Dans le Terminal, depuis ce dossier : `sh build-app.sh`
3. Ouvrez `MacCare.app`.

La **Simulation** est activée par défaut. Aucun mot de passe administrateur n'est demandé.
Les nettoyages déplacent les fichiers dans la Corbeille : videz-la vous-même après vérification.
macOS peut demander l'accès à certains dossiers (Bureau, Documents, Téléchargements).
La signature est locale : l'application n'est pas notariée pour être distribuée.
