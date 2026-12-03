# Intégration Firefox, code de l’extension

Cette extension facultative lance les téléchargements groupés à partir des résultats Jira Outlook ouverts dans le Firefox de bureau déjà connecté au portail. Elle ne demande pas le droit de lire les cookies et n’utilise pas le profil Edge. Elle utilise la session Firefox normale (pas les conteneurs ni la navigation privée) et les liens directs `wcservice` détectés par l’application. Les autres liens restent disponibles dans le tableau.

L’extension n’accède qu’à l’onglet actif sélectionné via son icône, et à la fonction de téléchargement de Firefox. Elle n’envoie rien à un service externe hormis la demande de téléchargement au portail choisi. Les fichiers téléchargés arrivent d’abord dans un sous-dossier temporaire du dossier de téléchargements ; l’application locale les classe, puis l’extension demande à Firefox de retirer ses propres fichiers temporaires uniquement après confirmation.

## Distribution permanente

Cette version source n’est pas signée. Firefox de bureau standard exige une signature Mozilla pour une installation permanente. Une distribution non listée permet d’installer le fichier signé sans ajouter une fiche publique. Vérifier d’abord que les extensions sont autorisées sur le poste géré. Ne pas modifier les protections de Firefox ni la politique du poste.

## Parcours après installation autorisée

1. Sous Windows, lancer `Ouvrir_Jira_Outlook_Firefox.bat` pour ouvrir directement l’onglet Spécifications dans Firefox, puis faire la recherche.
2. Dans la barre de Firefox, ouvrir le menu **Extensions** (la pièce de puzzle), sélectionner **Jira Outlook – Télécharger le lot** et lancer le lot depuis son panneau. Les boutons des autres modes, dont Edge, ne sont pas utilisés.
3. Laisser l’onglet Jira Outlook ouvert jusqu’au bilan. Les documents se classent dans le dossier Spécifications déjà configuré.
