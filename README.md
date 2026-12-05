# LinuxCare 2.0

Maintenance prudente pour Ubuntu, Debian et dérivés (Python 3 et GTK 3).

## Installer

    git clone -b linuxcare-2.0 https://github.com/davbeny/WinProCare LinuxCare
    cd LinuxCare
    sh packaging/build-deb.sh
    sudo apt install ./dist/linuxcare_2.0.0_all.deb

Puis lancez **LinuxCare** depuis le menu, ou `linuxcare` dans un terminal. Ne le lancez pas avec `sudo` :
le mot de passe est demandé uniquement pour les actions qui en ont besoin.

## Ce que fait l'application

- **Accueil** : « Analyser mon ordinateur » ne modifie rien et propose au plus cinq actions, avec gain et risque.
  Les contrôles impossibles sont listés comme non vérifiés. Les nettoyages peuvent être appliqués ensemble.
- **Applications** : paquets APT ayant une icône au menu, Flatpak et Snap. La désinstallation APT est d'abord
  simulée et refusée si elle retire un élément important du système. Lancements de session désactivables, sans mot de passe.
- **Disque** : carte des dossiers (un seul système de fichiers à la fois), doublons, mise à la corbeille de vos
  fichiers personnels visibles. La dernière copie d'un doublon est refusée.
- **Historique** : le cache personnel nettoyé est mis de côté et restaurable 7 jours. La place est libérée ensuite
  (au premier lancement après ce délai) ou sur demande. Les autres actions ne sont pas annulables ici.
- **Outils avancés** : toutes les tâches, avec simulation activée par défaut.

## Ligne de commande

    linuxcare --analyze                          # recommandations
    linuxcare --task health,updates              # simulation
    linuxcare --task caches --apply              # exécution, sans confirmation
    linuxcare --history
    linuxcare --restore <identifiant>

## Limites

- Les restes d'une application désinstallée ne sont pas recherchés.
- Testé automatiquement (Ubuntu 22.04, 24.04, 26.04, Debian 12 et 13, et une machine Ubuntu 24.04 complète avec
  Snap et Flatpak), mais pas encore à la main sur un ordinateur personnel.
- Les services système ne sont pas gérés dans les lancements automatiques.

## Développer

    python3 -m unittest discover -s tests -v
    PYTHONPATH=. xvfb-run -a python3 tests/gui_smoke.py captures
    sh packaging/build-deb.sh
