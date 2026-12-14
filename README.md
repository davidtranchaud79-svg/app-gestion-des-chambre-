# Gestion des chambres — Cayenne de Paris

Application existante Google Apps Script, reliée au classeur d'origine. Le dossier `docs/` contient les raccourcis publics ; `src/` contient exactement le code envoyé à Google.

## Réparation du 3 décembre 2026

- Colonnes du registre réalignées sur les en-têtes existants : T début d'occupation, U fin d'occupation, V actif aujourd'hui, W mouvement, X exploitation, Y chevauchement.
- Les dates de création que l'ancien code avait écrites en Y sont conservées dans une colonne d'archive avant le recalcul des indicateurs.
- Les données de réservation A:S, les demandes publiques et les journaux existants sont conservés.
- Saisie des résidents dès la ligne 6, sans remplacer un ancien séjour sur le seul critère du nom. Les dates réelles d'entrée/sortie et les encaissements sont préservés.
- Ajout du fichier manquant `ResidentSidebar.html` au module existant.
- Contrôles de dates et de montants, protection contre les formules injectées, prévention des demandes et validations répétées.
- Session administrateur limitée à six heures, révoquée côté serveur à la déconnexion ; limitation des tentatives de PIN.
- Fonctions de maintenance privées, handlers conservés pour les déclencheurs déjà installés. Les anciens handlers manquants `dailyMaintenance` et `onEditRouter` sont pris en charge.
- Affichage mobile via le viewport Apps Script, stockage navigateur tolérant les restrictions de Safari, annulation des boîtes de décision respectée.
- Les notifications mobiles sans configuration ne créent plus une erreur par minute dans le journal. Aucune ancienne ligne n'est supprimée.

## Synchronisation GitHub → Apps Script

Un changement sur `main` dans `src/`, `tests/` ou le workflow déclenche :

1. Les tests de non-régression, sans connexion à un vrai classeur et sans envoi d'email.
2. Le contrôle de l'ID exact du projet et de la présence des dix fichiers nécessaires.
3. La création d'une version immuable du code actuellement présent chez Google.
4. L'envoi des sources testées sans transformation de logos ou de code.
5. La mise à jour du déploiement existant, avec conservation de son URL.

Secrets déjà utilisés par le workflow : `CLASP_SCRIPT_ID` et `CLASP_CREDENTIALS`. Les autorisations Google du compte de déploiement et l'activation de l'API Apps Script doivent rester valides. Une erreur de configuration fait échouer le workflow explicitement.

Les codes d'accès physiques, le PIN, l'email de réception et les clés OneSignal sont lus dans les propriétés du script ; aucune valeur secrète ne doit être ajoutée au dépôt. Les valeurs d'accès précédemment publiées restent dans l'historique Git : leur rotation doit être effectuée par le responsable des accès.

## Vérification dans le projet existant

- Depuis le classeur : menu « Gestion chambres » > « Actualiser couleurs + planning » pour recalculer les colonnes dérivées et les vues.
- Rouvrir le classeur pour retrouver le menu « Gestion chambres » et le panneau de saisie des résidents.
- Les déclencheurs installés par un autre compte restent attachés à leur propriétaire ; ne pas créer de doublons sous un autre compte.
- Les tests locaux : `TZ=Europe/Paris node --test tests/regression.test.cjs`.

## Limites d'accès à conserver à l'esprit

Le propriétaire a demandé de conserver le partage général actuel du classeur. La protection de l'interface administrateur ne restreint donc pas l'accès direct au Sheet par son lien.

La demande publique de réservation est séparée des fonctions d’administration. À la demande du responsable, le manifeste indique désormais `webapp.access=ANYONE_ANONYMOUS` et `webapp.executeAs=USER_DEPLOYING`, afin de permettre l’ouverture du formulaire sans compte Google, avec conservation du même lien. La réservation crée une **demande à valider**, elle n’accorde aucun droit de gestion, d’encaissement ou d’accès aux fiches des résidents. L’administrateur doit toujours se connecter avec son PIN avant les lectures et écritures protégées par une session serveur. Les tableurs ne deviennent pas publics du fait du changement de manifeste. Les fonctions publiques de soumission doivent être surveillées contre le spam, et le PIN doit rester robuste.

Après publication, contrôler dans une vraie session privée **sans compte Google** : ouverture du formulaire public, affichage de disponibilité et impossibilité d’obtenir les données du Bureau sans PIN. Ne pas créer de réservation fictive en production. La publication CI seule ne démontre pas à elle seule une ouverture anonyme réussie.

OneSignal utilise l'App ID de la page `docs/notifications/`. Si `ONESIGNAL_APP_ID` est absent des propriétés du script, les envois restent inactifs ; la clé REST seule ne suffit pas. Ne pas activer un envoi de rattrapage sans vérifier les destinataires et l'ancienneté des demandes.
