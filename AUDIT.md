# Audit de l'ancienne version (lecture du code)

| Problème | Conséquence | Correction |
|---|---|---|
| « Security Updates » appelle `Get-WindowsUpdate -Install -AcceptAll -AutoReboot` sans filtre | Installe toutes les mises à jour et peut redémarrer en pleine exécution | Filtre sécurité/critiques/définitions, aucun redémarrage |
| Navigateurs tués de force ; cookies et historique visés | Travail perdu, déconnexions, historique effacé | Cache seul, navigateur ouvert ignoré |
| « Delete Selected » supprime sans confirmation | Perte définitive de dossiers entiers | Analyse en lecture seule |
| `Remove-Item -Recurse` sur les dossiers temporaires | Supprime aussi les fichiers récents ; risque avec les jonctions sous PowerShell 5.1 | Âge minimal 24 h, liens ignorés |
| Vérification des services : `return` dans la boucle | Un seul service vérifié sur la liste | Tous vérifiés |
| `Get-FileSystemFragmentation` n'est pas une commande Windows standard | La défragmentation échoue | `Optimize-Volume` |
| Seuil mémoire `200MB * 1MB` ; CPU cumulé en secondes comparé à un pourcentage | Résultats faux | Mesure par différence |
| Surveillance de 10 min sur le fil de l'interface | Fenêtre figée | Exécution en arrière-plan, annulation |
| `Win32_Product` | Lent, déclenche des réparations MSI | Lecture du registre |
| « Programmes inutilisés » déduits de dates de dossiers | Suggestions non fiables | Inventaire sans jugement |
| Codes de retour de SFC et Defender ignorés | « Terminé » même en cas d'échec | Statuts réels |
| Échec du point de restauration sans effet | Modifications sans filet | Modifications bloquées |
| `hero2.png` et icônes en chemins relatifs, présents seulement dans le zip | Le script du dépôt échoue au chargement | Chemins basés sur le script |
| Tables de hachage non ordonnées | Ordre des tâches imprévisible | Catalogue ordonné |
| `Enable-CloudProtection` n'existe pas | Code mort | Supprimé |
| Documentation conseillant des exclusions antivirus | Affaiblit la protection des utilisateurs | Conseil retiré |

## Le fichier WinCare.exe

L'exécutable de `WinProCare.zip` n'a pas été lancé. Les chaînes qu'il contient montrent un script PowerShell empaqueté (type PS2EXE), avec des commentaires en français, donc différent au moins sur ce point du `.ps1` publié. Ce n'est pas une analyse de sécurité. Je recommande de le retirer du dépôt ou de le reconstruire depuis les sources et de le signer.
