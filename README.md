# LinuxCare 0.1

Maintenance prudente pour Ubuntu, Debian et dérivés (Python 3 et GTK 3).

## Installer

    sudo apt install ./linuxcare_0.1.0_all.deb

Puis lancez **LinuxCare** depuis le menu, ou `linuxcare` dans un terminal. Ne le lancez pas avec `sudo` :
le mot de passe est demandé uniquement pour les tâches qui en ont besoin.

    linuxcare --cli                              # liste des tâches
    linuxcare --task health,updates              # simulation
    linuxcare --task caches --apply              # exécution, sans confirmation

## Prudence

- La simulation est activée par défaut.
- Le cache personnel va dans la corbeille. Le cache APT, les journaux et les paquets retirés sont supprimés définitivement.
- Une opération administrateur en cours n'est jamais interrompue.

## Développer

    python3 -m unittest discover -s tests -v
    sh packaging/build-deb.sh
