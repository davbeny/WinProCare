# MacCare 2.0

Maintenance prudente pour macOS 13 ou plus récent (SwiftUI, Intel et Apple Silicon).

## Construire

1. Installez les outils Apple : `xcode-select --install` (Xcode complet nécessaire pour `swift test`).
2. Dans le Terminal, depuis ce dossier : `sh build-app.sh` (`UNIVERSAL=1` pour les deux architectures).
3. Ouvrez `MacCare.app`.

La signature est locale : l'application n'est pas notariée. Au premier lancement d'une version téléchargée,
macOS la bloque ; autorisez-la dans Réglages Système > Confidentialité et sécurité.

## Ce que fait l'application

- **Accueil** : « Analyser mon Mac » ne modifie rien et propose au plus cinq actions, avec gain et risque.
  Les contrôles impossibles sont listés comme non vérifiés. Les nettoyages peuvent être appliqués ensemble.
- **Applications** : désinstallation vers la Corbeille, avec en option les données portant exactement
  l'identifiant de l'application. Les applications d'Apple sont protégées. Vos agents de lancement se
  désactivent de façon réversible.
- **Disque** : carte des dossiers, doublons, mise à la Corbeille de vos fichiers personnels visibles.
  La dernière copie d'un doublon est refusée. L'intérieur des photothèques et autres paquets n'est pas touché.
- **Historique** : les caches, journaux et données Xcode nettoyés sont mis de côté et restaurables 7 jours.
  La place est libérée ensuite (au premier lancement après ce délai) ou sur demande.
- **Outils avancés** : toutes les tâches, avec simulation activée par défaut.

Aucun mot de passe administrateur n'est demandé. macOS peut demander l'accès à certains dossiers
(Bureau, Documents, Téléchargements) ; la Corbeille demande « Accès complet au disque » pour être mesurée.

## Limites

- Les « éléments d'ouverture » de Réglages Système ne sont pas gérés ici.
- Les applications installées par l'App Store peuvent demander un retrait depuis le Finder.
- L'application n'a pas été validée à la main sur un Mac personnel.
