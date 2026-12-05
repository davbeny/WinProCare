# WinProCare 3.0

Maintenance Windows prudente et transparente, en PowerShell (français / anglais).

> **État : testé en partie.** Les tests automatiques passent sur Windows Server 2025 (GitHub Actions). Pas encore validé sur Windows 10 ou 11 : commencez par une simulation.

## Démarrage

1. Windows 10 ou 11, Windows PowerShell 5.1.
2. Avant d'extraire l'archive : clic droit > Propriétés > **Débloquer**.
3. Double-cliquez sur `Start-WinProCare.cmd`.

**Accueil** : « Analyser mon PC » ne modifie rien et propose au plus cinq actions, avec gain et risque. Les contrôles impossibles sont listés comme non vérifiés.

**Nettoyage groupé** : depuis l'accueil, cochez les nettoyages à appliquer ensemble. Seuls les temporaires et le cache des navigateurs sont cochés d'office.

**Applications** : programmes classés par taille, avec lancement de leur désinstalleur (les restes ne sont pas recherchés) ; programmes au démarrage activables et désactivables, comme dans le Gestionnaire des tâches (hors tâches planifiées et applications du Store).

**Disque** : exploration visuelle et recherche de doublons. La seule modification possible est la mise à la corbeille, demandée élément par élément, limitée à vos fichiers personnels ; la dernière copie d'un doublon est refusée.

**Historique** : les fichiers temporaires nettoyés **sans droits administrateur** sont mis de côté et restaurables 7 jours. Ils occupent encore la place jusqu'à « Libérer l'espace maintenant » ou la purge au premier démarrage après ce délai. Avec les droits administrateur, et pour les autres actions, rien n'est annulable depuis WinProCare. La restauration est refusée en mode administrateur, pour éviter qu'un autre programme détourne les fichiers mis de côté.

Dans **Outils avancés**, la **simulation** est cochée par défaut. Décochez-la pour appliquer les changements (une confirmation est demandée).

En ligne de commande :

    .\WinProCare.ps1 -Cli                                  # liste des tâches
    .\WinProCare.ps1 -Cli -Analyze                         # recommandations
    .\WinProCare.ps1 -Cli -History                         # opérations passées
    .\WinProCare.ps1 -Cli -Task CleanTemp,BrowserCache     # simulation
    .\WinProCare.ps1 -Cli -Task CleanTemp -Apply           # exécution

Rapports HTML : `%LOCALAPPDATA%\WinProCare\Reports`.

## Compiler en .exe

    Install-Module ps2exe -Scope CurrentUser
    powershell -ExecutionPolicy RemoteSigned -File .\Build-Exe.ps1

`WinProCare.exe` est un lanceur : gardez-le avec `WinProCare.ps1`, `src` et `assets`. Ajoutez `-RequireAdmin` pour demander l'élévation au démarrage.

## Nouveautés 2.1

Bilan de santé, mises à jour d'applications (WinGet), diagnostic réseau, liste de démarrage, rapports d'erreurs, corbeille, profils, cartes d'état et historique.

La corbeille vidée est irrécupérable. En ligne de commande, `-Apply` ne demande pas de confirmation.

## Antivirus

N'ajoutez **aucune exclusion** dans votre antivirus. WinProCare n'en a pas besoin ; si une alerte apparaît, ne passez pas outre sans l'avoir comprise.

## Limites connues

- La simulation ne détaille pas à l'avance le résultat de DISM/SFC, Defender ou l'optimisation des lecteurs.
- Annuler prend effet entre deux étapes ; DISM, SFC, une analyse ou une installation en cours se terminent d'abord.
- Si l'élévation utilise un autre compte, le nettoyage utilisateur vise le profil de ce compte.
- Le nettoyage de `Windows\Temp` ignore les liens, mais ne protège pas contre un programme local hostile qui modifierait l'arborescence pendant l'opération.
- L'analyse du disque système peut prendre plusieurs minutes et beaucoup de mémoire. Les tailles sont logiques : les liens physiques de Windows sont comptés plusieurs fois.
- Si le point de restauration est coché et échoue (par exemple sans droits administrateur), les tâches modifiantes sont ignorées.
- Les scripts ne sont pas signés.

## Tests

    Install-Module Pester -MinimumVersion 5.0 -Scope CurrentUser -SkipPublisherCheck
    Invoke-Pester .\tests

## Organisation

    WinProCare.ps1        point d'entrée
    src/WinProCare.psm1   moteur, sécurité des suppressions, rapport
    src/Tasks/            tâches
    src/UI/               interface WPF
    src/lang/             traductions
    tests/                tests Pester
