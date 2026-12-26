# Guide de dépôt et d’accès aux preuves

Livrable 2 · AQUA, Projet 4, Domaine I · Groupe n° ____ · version du 26 décembre 2026

Ce guide accompagne [Registre_preuves.xlsx](Registre_preuves.xlsx). Il explique où déposer une pièce, comment la nommer, comment la décrire et qui peut la lire. Déposer un fichier n’est pas obligatoire : l’enseignant accepte aussi une indication précise sur l’existence d’une preuve.

## Situation actuelle

| Ce que l’on compte | Codes |
|---|---|
| Codes de preuve attendus | 73 |
| Codes notés par l’équipe | 73 |
| Codes avec existence attestée par un écrit | 0 |
| Codes avec consultation documentée | 0 |
| Codes avec absence documentée | 0 |
| Codes justifiés (consultation ou absence documentée) | 0 |

Les 73 codes de preuve ont été notés. Le dossier transmis ne permet pas de déterminer quelles pièces primaires les auditeurs ont consultées. Aucune pièce primaire n’est jointe au dossier examiné. Un dossier de dépôt prévu n’indique pas où se trouve la pièce aujourd’hui. Tant qu’un service n’a pas répondu, le registre affiche « Lieu non communiqué » et « Disponibilité à vérifier ».

## Ajouter une preuve en cinq étapes

1. Repérer le code dans la feuille Registre, par exemple I5227.
2. Si la pièce peut être copiée, la déposer dans le dossier de son critère : `Pieces/I5/I52/I522/`.
3. Remplir une ligne de la feuille Pièces avec les informations exigées par le tableau ci-dessous.
4. Enregistrer et fermer le classeur, puis lancer la production ([REGENERER.md](../../../90_Technique/REGENERER.md)). Le script vérifie que le fichier cité existe.
5. Contrôler la colonne « État de l’entrée ». Une ligne incomplète ou contradictoire dit ce qui manque et ne compte pas.

**Le critère I512 se range dans `Pieces/I5/I52/I512/`.** La grille de l’enseignant rattache I512 à la référence I52, malgré son numéro.

## Informations exigées

Un code et un niveau ne suffisent jamais. Chaque état demande un minimum d’informations.

| État obtenu | Saisie | Informations à remplir | Effet |
|---|---|---|---|
| Existence signalée | Pièce, niveau 0 | Code, type, intitulé. | Rien : l’indication est conservée, sans effet sur les compteurs de preuve. |
| Existence attestée | Pièce, niveau 1 | En plus : détenteur confirmé, référence de l’écrit qui atteste l’existence, vérificateur, date de vérification. | Compte dans « existence attestée ». Ne vaut pas consultation. |
| Consultation documentée | Pièce, niveau 2 | En plus : nature réelle, support, disponibilité « Déposée » ou « Consultable sur place », lieu réel ou conditions d’accès, fichier déposé et contrôlé ou référence du compte rendu de lecture. | Compte dans « pièce consultée » et justifie le code. |
| Consultation et contrôles documentés | Pièce, niveau 3 | En plus : date du document, périmètre contrôlé, validité contrôlée. | Compte dans « pièce consultée » et justifie le code. |
| Absence documentée | Constat d’absence | Code, type, intitulé de la pièce recherchée, référence du constat, authentification (signée, message daté de son auteur ou visa), auteur du constat, date. Aucun niveau. | Justifie le code sans jamais compter comme pièce consultée. |

- **Chemin du fichier.** L’écrire à partir du dossier du registre, par exemple `Pieces/I5/I52/I522/I5227_rapport-extincteurs-batiment-a_2026-11-12_v1.pdf`. Un chemin complet du type `C:/…`, un chemin qui sort du dossier ou un fichier absent est refusé.
- **Pièce lue sur place.** Laisser le chemin vide. Écrire le lieu exact et la référence du compte rendu de lecture.
- **Mentions vagues.** « à compléter », « inconnu », « n/a » ou « test » ne valent pas une information.
- **Absence.** Un fichier introuvable, un refus d’accès ou un lieu inconnu ne prouvent pas une absence. Il faut un constat séparé, daté, attribué et signé, ou un message daté de son auteur. Une absence ne compte jamais comme une pièce consultée.
- **Limite.** Le classeur vérifie que les informations sont présentes et cohérentes. Il ne lit pas la pièce et n’authentifie pas une signature : la personne nommée dans « Vérifié par » en répond.

## Plusieurs pièces pour un même code

Chaque pièce occupe une ligne. Le registre retient la ligne recevable la plus solide et reprend toutes ses informations, sans les mélanger avec celles d’une autre ligne. À égalité, la vérification la plus récente l’emporte. Le code ne compte qu’une fois et son poids ne change pas. Si une pièce et un constat d’absence se contredisent, le registre affiche « Contradiction à trancher » et ne compte pas le code.

## Corriger ou retirer une entrée

- Pour retirer une ligne, écrire « Oui » dans « Entrée retirée ». La ligne reste lisible et ne compte plus.
- Après une correction, la vérification est à refaire : lire de nouveau la pièce, puis mettre à jour « Vérifié par » et « Date de vérification ». Si la nouvelle vérification a lieu le même jour, par la même personne, vider aussi les trois cellules grises en fin de ligne.
- Un fichier modifié après sa vérification redevient « à refaire ».

## Convention de nommage

`CODE_objet-court_AAAA-MM-JJ_vN.ext`

| Élément | Règle | Exemple |
|---|---|---|
| CODE | Code de preuve, toujours en premier | `I5227` |
| objet-court | Mots simples, sans accent ni espace, séparés par des tirets | `rapport-extincteurs-batiment-a` |
| AAAA-MM-JJ | Date du document, pas celle du dépôt | `2026-11-12` |
| vN | Version déposée | `v1` |

Exemple fictif : `I5227_rapport-extincteurs-batiment-a_2026-11-12_v1.pdf`. Si la date est inconnue, écrire `sans-date`.

## Gestion des versions

- Ne jamais remplacer un fichier : déposer `v2` à côté de `v1`.
- Ajouter une ligne pour la nouvelle version et noter dans Remarque la version qu’elle remplace.
- Conserver une pièce expirée ; indiquer son échéance dans la colonne « Version ou échéance ».
- Saisir une correction de note dans [Scoring_RNAQES.xlsx](../L1_Diagnostic/Scoring_RNAQES.xlsx), feuille Corrections, avec sa justification.

## Droits d’accès

| Confidentialité | Contenu | Lecture | Dépôt |
|---|---|---|---|
| Public | Règlements affichés, plans d’évacuation | Les deux équipes et l’enseignant | Équipe |
| Interne | Rapports, inventaires, conventions | Les deux équipes et l’enseignant | Membre chargé du champ |
| Restreint | Plans de sécurité, données de santé, contrats | Personnes désignées par le service détenteur | Aucun dépôt sans accord écrit |

Aucun partage du dossier de preuves n’est ouvert. Avant de l’ouvrir : choisir un espace fourni par l’établissement, limiter l’accès aux personnes citées et refuser les liens publics.

## Données sensibles

- Ne pas déposer de dossier médical, de liste nominative ni de coordonnées personnelles.
- Masquer les noms dans les extraits du registre des demandes et dans les réponses d’enquête.
- Garder sur place les plans qui révèlent des accès ou des systèmes de sécurité ; n’en noter que la référence.
- Prendre une photo seulement avec l’accord du service, sans personne identifiable.
- En cas de doute, demander l’avis du service détenteur avant toute copie.

## Qui demander

Le registre distingue deux colonnes : le service à interroger, proposé par l’équipe, et le détenteur confirmé, à remplir après sa réponse. Les questions à poser figurent dans [Guide_entretiens_et_verifications.xlsx](../../../02_Consolidation/03_Enquete_et_validation/Guide_entretiens_et_verifications.xlsx).
