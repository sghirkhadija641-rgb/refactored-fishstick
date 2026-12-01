# Script de présentation — Réclamations Ré-Use

Durée : environ 15 minutes, démonstration comprise. Les passages entre crochets [ ] sont à compléter.

## Diapositive 1 — Réclamations Ré-Use sur téléphone

Bonjour à tous. Je vais vous présenter le nouvel outil de réclamations de la gérance Ré-Use. En deux mots : un formulaire sur téléphone pour enregistrer les réclamations sur le terrain, un second pour saisir leur traitement après l’intervention, et un fichier Excel unique où tout arrive automatiquement. La présentation dure une quinzaine de minutes, avec une démonstration à la fin.

## Diapositive 2 — Chaque réclamation doit être localisée, suivie et retrouvée

Pourquoi cet outil ? Jusqu’ici, les réclamations Ré-Use passaient par des appels, des notes ou WebSIGID, sans position précise, sans photo, et leur suivi était dispersé. Nous avions trois objectifs. Premièrement, localiser : savoir exactement où se trouve le problème, avec l’adresse, la position GPS et une photo. Deuxièmement, suivre : relier chaque réclamation à ce qui a été fait sur le terrain. Troisièmement, centraliser : tout retrouver dans un seul fichier, sans que les agents puissent consulter les réclamations de leurs collègues.

## Diapositive 3 — Deux formulaires, un seul fichier

Voici le fonctionnement général. Il y a deux formulaires et un seul fichier. Le formulaire de saisie sert à enregistrer une nouvelle réclamation ; à l’envoi, l’agent reçoit un code de suivi. Le formulaire de traitement est rempli après l’intervention, avec ce code. Les deux écrivent dans le même fichier Google Sheets, qui se télécharge en Excel : une feuille pour les réclamations, une feuille pour les traitements, reliées entre elles. Point important : les agents peuvent envoyer, mais ils ne voient jamais ce qui est enregistré.

## Diapositive 4 — Une rubrique par cadre, de l’agent à la photo

Le premier formulaire, la saisie. Il est découpé en cadres, un par rubrique : l’agent, la réception, le réclamant, la localisation GPS, l’adresse, la nature de la réclamation, et enfin la photo et les observations. Les champs obligatoires sont marqués d’une étoile ; le formulaire refuse l’envoi tant qu’ils ne sont pas remplis. Plusieurs choses sont automatiques : la date et l’heure sont pré-remplies, la position GPS s’enregistre en un appui sur place, la photo est réduite pour partir vite en 4G, et si le réseau coupe, la réclamation est gardée sur le téléphone et repart toute seule. Le nom et le matricule de l’agent sont mémorisés, il ne les tape qu’une fois.

## Diapositive 5 — Neuf natures, chacune avec ses précisions

Les natures reprennent celles de WebSIGID pour la gérance Ré-Use. Quand l’agent choisit une nature, le formulaire affiche seulement les précisions utiles pour cette nature. Par exemple, pour une fuite d’eau, il indique où se trouve la fuite et son importance ; pour une demande de coupure, le CIL et la date souhaitée ; pour un appel d’information, la raison de l’appel. Les précisions obligatoires sont contrôlées avant l’envoi. On obtient ainsi des données homogènes, faciles à trier dans Excel.

## Diapositive 6 — Le code de suivi

Le cœur du système, c’est le code de suivi. Dès que l’agent envoie une réclamation, un code comme celui-ci s’affiche à l’écran, avec un bouton pour le copier. Il le transmet à la personne qui fera l’intervention. Dans le formulaire de traitement, dès que ce code est tapé, le formulaire retrouve la réclamation et affiche automatiquement sa nature et son adresse, sans que l’agent ait à les retaper. Un code inconnu ou mal tapé est refusé, ce qui évite les traitements orphelins. Le code est créé sur le téléphone : il s’affiche même sans réseau.

## Diapositive 7 — Après l’intervention, en quatre cadres

Le second formulaire est rempli par l’agent terrain après l’intervention. Il reprend les champs de l’écran WebSIGID, en quatre cadres. L’agent tape le code de suivi : la nature et l’adresse de la réclamation s’affichent automatiquement, en lecture seule. Il choisit l’état de la réclamation parmi les quatre états WebSIGID, complète les informations client, le nombre de rappels, et peut joindre jusqu’à cinq photos. Une réclamation peut être traitée plusieurs fois, par exemple transmise puis résolue : chaque traitement est conservé.

## Diapositive 8 — Deux feuilles reliées, mises à jour en direct

Tout arrive dans un fichier Google Sheets du compte Veolia du responsable, avec deux feuilles. La feuille Réclamations contient une ligne par réclamation : le code de suivi, les dates, l’agent, le réclamant, l’adresse avec un lien vers la carte, la nature, un aperçu de la photo et l’état. Le responsable y saisit le N° de réclamation WebSIGID. La feuille Traitements contient une ligne par traitement ; le N° de réclamation y est repris automatiquement grâce au code de suivi. Pour obtenir un fichier Excel, il suffit de passer par Fichier, Télécharger, Microsoft Excel.

## Diapositive 9 — Les agents envoient, seul le responsable consulte

La confidentialité était une exigence de départ. Les formulaires ne s’ouvrent qu’avec un compte Veolia. Les agents peuvent envoyer, mais ne peuvent rien consulter : ni leurs propres réclamations, ni celles des autres. Dans le traitement, seules la nature et l’adresse de la réclamation sont affichées, pas le nom ni le téléphone du client. Les données restent dans le Google Drive Veolia du responsable. Enfin, chaque envoi garde la trace de l’agent, de son matricule et de son compte. Ce traitement de données clients doit être validé selon les règles internes et la loi 09-08.

## Diapositive 10 — Deux liens, deux icônes sur l’écran d’accueil

Pour y accéder, il y a deux liens courts : un pour la saisie, un pour le traitement. Ils sont réunis sur une fiche PDF cliquable que l’on envoie aux agents. Une seconde fiche explique comment ajouter chaque formulaire sur l’écran d’accueil du téléphone : sur iPhone avec Partager puis Sur l’écran d’accueil, sur Android avec le menu puis Ajouter à l’écran d’accueil. L’agent obtient ainsi une icône qui s’ouvre comme une application.

## Diapositive 11 — Quatre étapes pour démarrer

Pour démarrer, je propose quatre étapes. D’abord une démonstration en direct : je saisis une réclamation sur mon téléphone, puis je la traite avec le code de suivi, et on regarde ensemble le résultat dans le fichier Excel. Ensuite, on envoie aux agents la fiche des liens et la fiche d’installation. Puis une phase de test avec quelques agents, pour recueillir leurs retours. Enfin, la validation par le responsable et le service informatique, notamment pour le traitement des données clients. Les dates et les noms sont à compléter.

## Diapositive 12 — Merci. Vos questions ?

Merci de votre attention. Je rappelle les deux liens : un pour la saisie, un pour le traitement. Je suis disponible pour vos questions, et pour aider chacun à installer les icônes sur son téléphone après la réunion.
