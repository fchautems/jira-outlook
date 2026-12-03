# Jira · Outlook — interface locale

## Démarrer

Sur Windows avec Outlook classique et Python 3.10+, double-cliquer sur `Ouvrir_Jira_Outlook.bat`. Le lanceur vérifie les modules et ouvre l’interface dans le navigateur. Fermer la fenêtre noire arrête le programme.

Au premier lancement, l’application prend `jira_api.env` et `jira_outlook_config.json` à côté du programme s’ils existent. Sinon, elle propose de choisir les fichiers existants ou de saisir l’adresse HTTPS, la clé API Jira et le dossier Outlook. Le sous-dossier « À traiter » est vérifié. La clé reste dans `jira_api.env` et n’est pas incluse dans l’archive. L’icône **⚙** en haut à droite ouvre les paramètres : le nom @ actuellement utilisé est affiché, ainsi que l’état configuré ou non configuré de la clé. La clé n’est jamais affichée ; laisser son champ vide la conserve. Si un fichier Jira existant possède une adresse valide mais aucune clé, l’application affiche un message et permet de la saisir dans ce menu.

## Utilisation

- L’ouverture de l’interface lance la vue globale. **Un Jira précis** dans cette vue ajoute ou actualise une seule ligne ; l’icône de rafraîchissement, tout à droite de chaque ligne, relit seulement ce ticket Jira et ses notifications Outlook. Les autres lignes et les totaux globaux restent à leur valeur précédente. **Nouvelle analyse** rafraîchit l’ensemble.
- Chaque ligne présente le titre et le lien Jira, puis **Composant**, catégorie, statut Jira, assignation, mention @, version ciblée, nombres de mails non lus et action proposée. Le composant, la catégorie, le statut, l’assignation, la mention et la version ont leurs filtres. La recherche parcourt toutes les données affichées. Cliquer sur un en-tête trie ; glisser un en-tête déplace sa colonne. L’ordre, les filtres, le tri et la sélection sont gardés dans l’onglet pendant l’analyse en cours.
- **Tout sélectionner** choisit les lignes actuellement affichées après filtrage et remplace les anciens choix. **Tout désélectionner** efface tous les choix, y compris les lignes masquées. Les actions automatiques disponibles sont cochées au départ. Tous les boutons d’action sont au-dessus du tableau.
- **Vérifier les actions proposées** montre les opérations avant confirmation. « Lire N » désigne le nombre de notifications qui seraient marquées lues. Un ticket fermé marque ses notifications non lues dans les deux dossiers comme lues. Un ticket ouvert assigné ou mentionné déplace la dernière notification de Jira vers À traiter et marque ses notifications Jira plus anciennes comme lues. Si le ticket ouvert a déjà un mail dans À traiter, aucune lecture automatique n’est proposée. Une notification lue dans À traiter classe le ticket comme **Traité** lorsqu’aucune notification de ce ticket n’y reste non lue.
- **Marquer comme lu · vérifier** ne fait qu’un marquage lu des notifications non lues dans le dossier Jira, après confirmation. Les mails du dossier À traiter ne sont jamais marqués par cette commande et aucun déplacement n’est effectué. Un ticket ouvert avec des notifications non lues dans À traiter reste exclu ; si toutes ses notifications À traiter sont lues, ses notifications Jira peuvent être marquées lues manuellement, même si une ancienne mention @ ou une assignation subsiste.
- **Annuler la dernière action** restaure les mails modifiés par la dernière confirmation, après vérification de leur état. Si un mail a été modifié ailleurs, l’annulation est refusée sans modifier les autres. Une interruption durant l’annulation peut nécessiter un contrôle manuel d’Outlook.
- **Retour au tableau** conserve l’analyse sans nouvelle lecture Jira. Après une action, les lignes traitées sont désactivées et leurs compteurs restent ceux du précédent aperçu ; utiliser l’icône de mise à jour ou **Nouvelle analyse** pour actualiser. L’application n’effectue aucune surveillance en arrière-plan.

La catégorie **Sans action automatique** signifie que le ticket n’est ni fermé selon la règle de l’outil, ni actuellement à traiter selon l’assignation, la mention active ou la présence dans À traiter. « Résolue » et « Vérifiée » sont des statuts Jira distincts de « Fermée ».

Une mention @ ancienne n’entraîne pas un nouveau déplacement si un mail du ticket dans Jira a été lu après cette mention ; sans date fiable pour le commentaire, un mail Jira déjà lu bloque aussi le déplacement automatique. Cette heuristique n’est pas une preuve de traitement historique. Un mail lu dans À traiter constitue le signal explicite de traitement pour le tableau.

Le statut, l’assignation, les composants, les commentaires et la version ciblée proviennent de Jira. Seul le numéro du ticket est extrait de l’objet des mails Outlook. Une réponse Jira indisponible ou un changement depuis l’aperçu arrête l’opération concernée.

## Onglet Spécifications

Colle jusqu’à 200 numéros ou liens Jira (espaces, virgules ou retours à la ligne), puis clique sur **Rechercher les liens Alfresco**. L’outil lit toutes les pages de commentaires accessibles avec la clé Jira déjà configurée. Il regroupe les liens trouvés par ticket, sans doublon dans un même ticket, et indique les tickets sans résultat ou en erreur.

Un lien ouvre le document dans ton navigateur, avec tes droits Alfresco habituels. **Voir le commentaire** renvoie au commentaire source lorsque Jira fournit son identifiant. Pour les liens compatibles (partage rapide, Digital Workspace partagé, fiche avec identifiant de document), **Télécharger** demande directement le fichier au serveur Alfresco depuis ton navigateur. L’outil n’envoie pas le jeton Jira à Alfresco et ne modifie ni Jira ni Outlook. Le lien d’origine reste disponible si ton serveur n’expose pas l’API de téléchargement sur la même adresse ou si une connexion est requise. Il reconnaît les liens contenant Alfresco dans le nom d’hôte ou les chemins habituels /alfresco et /share/page, ainsi que les liens de partage rapide /share/s/ et Digital Workspace #/preview/s/. Les liens directs hérités de forme `…/wcservice/api/node/content/workspace/SpacesStore/<UUID>/<fichier>` sont également détectés, même si le nom du serveur ne contient pas « Alfresco ». Les liens directs avec des paramètres restent réservés au navigateur.

### Télécharger et classer les documents

1. Colle la liste des tickets puis lance la recherche. Le tableau affiche le titre, la description, le champ Projet, la release et les liens. Par défaut le classement est **Par projet puis par ticket**. Tu peux aussi choisir **Par projet** ou **Par ticket**. La dernière liste et ce choix sont mémorisés sur ce PC, sans copies des commentaires ni de la description.
2. Vérifie les releases affichées. L’application lit **Version cible** en priorité, puis **Versions corrigées** ; elle n’utilise pas les versions affectées. Si Jira indique plusieurs versions, le document est classé dans chacune. Si la version est absente ou illisible, il va dans **Sans release Jira**.
3. Clique sur **Télécharger et classer le lot**. Si plusieurs serveurs sont détectés, choisis celui à utiliser. Ensuite **Rechercher et télécharger** lance les deux étapes en un clic pour le serveur mémorisé. **Rechercher les liens Alfresco** reste disponible sans téléchargement. Le classement se fait sur ce PC dans le dossier **Spécifications**, à côté du lanceur : `Spécifications / <release> / <nom du champ Projet> / <ticket> / <fichier>`. Aucun document n’est ouvert automatiquement. Si le champ **Projet** n’est pas renseigné ou est ambigu, le sous-dossier s’appelle **Sans projet**.

Le lot (40 fichiers uniques max. par serveur, 64 Mio max. par fichier) utilise les liens directs HTTPS sans redirection, sans transmettre la clé Jira ni reprendre la session du navigateur. Pour un document qui exige cette session, télécharge-le avec le bouton **Télécharger** ou le lien d’origine, puis utilise **Classer un fichier déjà téléchargé** sur la ligne correspondante.

Un lien direct équivalent n’est téléchargé qu’une fois par lot. Le contenu des fichiers est comparé par SHA-256 dans chaque release. L’**Index des spécifications.json** conserve le chemin de l’exemplaire enregistré et tous les tickets/commentaires associés, même entre regroupements ou relances. Pour les autres dossiers concernés, un petit fichier de renvoi indique où retrouver le document sans le dupliquer. Les fichiers déjà classés ne sont pas déplacés. Les fichiers différents portant le même nom restent séparés, avec un suffixe. Le dossier est exclu de Git.


## Vérifications

Exécuter `python -m unittest discover -s .` dans le dossier. Les tests simulent Jira et Outlook ; un contrôle sur le poste professionnel reste nécessaire pour leur intégration réelle.
