# Guide de reprise pour l’équipe

Projet 4 · Domaine I, Infrastructures · remise commune au plus tard le **15 janvier 2027**

## En bref

Tous les documents demandés existent et les calculs sont vérifiés. Le dossier n’est **pas encore prêt à être remis** : il manque des informations que seules des personnes peuvent donner. Les documents les affichent comme « en attente ».

Notre audit donne **57,86 %** pour le domaine I, avec une cible de 70 %. Il n’existe pas encore de score commun.

## Commencer par lire

1. Le [rapport commun](03_Remise_commune_L3/Rapport_commun_Infrastructures.pdf) et la [présentation commune](03_Remise_commune_L3/Presentation_commune_Infrastructures.pptx) : ce sont les deux fichiers à remettre.
2. Les [points à confirmer](04_Pilotage/Points_a_confirmer.md) : la liste complète, avec la trace attendue pour chaque point. Les numéros ci-dessous y renvoient.

## Ce qui bloque la remise

| À faire | Qui | Où |
|---|---|---|
| Obtenir l’audit de l’équipe partenaire (point 1) | Mohamed Wassim, avec l’équipe partenaire | Lui envoyer une copie du [modèle de contribution](02_Consolidation/03_Enquete_et_validation/Contributions_partenaire/Modele_contribution_partenaire.xlsx) |
| Décider ensemble la note des 73 codes, puis la lecture des 22 critères (point 2) | Les deux équipes | [Classeur de confrontation](02_Consolidation/01_Seance_1/Confrontation_et_matrice_globale.xlsx) |
| Faire examiner le processus et garder une trace d’accord signée ou écrite (point 3) | Responsable des infrastructures, secrétaire général, services concernés | [Formulaire de revue](02_Consolidation/03_Enquete_et_validation/Revue_du_processus_et_PV.docx) |
| Demander le numéro du groupe (point 6) | Mohamed Wassim | Ligne `numero_groupe` de [parametres.yaml](90_Technique/donnees/parametres.yaml) |

## Ce que chacun doit vérifier

Pour chaque preuve, chercher la pièce, son détenteur et son lieu de conservation. Les dates de relance sont proposées.

| Membre | Preuves à éclaircir d’abord | Relance |
|---|---|---|
| Bouba Yacine (I1) | Enquête de satisfaction des PATS (I1122) | 5 janvier |
| | Attestations des bâtiments (I1111) | 7 janvier |
| Bohoum Mohamed Anes (I2) | Onduleur et climatisation de la salle serveurs (I2312) | 5 janvier |
| | Saturation des salles (I2112) | 7 janvier |
| Bohoum Adlen (I3) | Espaces d’incubation et de start-up (I321, I322) ; certificats des laboratoires (I3121) | 7 janvier |
| Belloul Wassim (I4) | Accessibilité des terrains de sport : question à l’enseignant | 4 janvier |
| | Garderie et lieu de culte (I431, I432) | 7 janvier |
| Belguenbour Mohamed Wassim (I5) | Lettre de mission : question à l’enseignant | 4 janvier |
| | Issues et extincteurs (I5222, I5227) ; programme préventif et suivi des pannes (I5113, I5114) | 5 janvier |
| | Ratio de personnes par sanitaire (I5126) | 7 janvier |

Chaque membre qui a échangé avec Chalal Rachid ou Lotamani note aussi la date, le lieu et les réponses dans le [guide d’entretiens](02_Consolidation/03_Enquete_et_validation/Guide_entretiens_et_verifications.xlsx).

## Comment remplir

- Écrire seulement dans les **cellules jaunes** des classeurs, puis enregistrer et fermer.
- Une pièce trouvée va dans la feuille Pièces du [registre des preuves](01_Travail_equipe/01_Premiere_remise/L2_Repertoire_preuves/Registre_preuves.xlsx). Une copie n’est pas obligatoire : indiquer où la pièce se trouve et qui l’a consultée suffit. Voir le [guide de dépôt](01_Travail_equipe/01_Premiere_remise/L2_Repertoire_preuves/Guide_depot_et_acces.md).
- Si une pièce change une note, remplir la feuille Corrections du [classeur de scoring](01_Travail_equipe/01_Premiere_remise/L1_Diagnostic/Scoring_RNAQES.xlsx). Ne pas modifier la note de départ.
- Une information inconnue reste vide. Ne rien inventer : un refus ou une absence de réponse ne prouve pas qu’une pièce n’existe pas.
- Ne pas remplir le même classeur à deux en même temps : Git ne sait pas fusionner deux versions d’un fichier Excel.
- Ne pas déposer de pièce confidentielle ni de compte rendu signé sur GitHub.

## Mettre les documents à jour

Une seule personne le fait, après chaque série de saisies. Il faut Windows, Microsoft Office et Python 3.12. Les commandes sont dans [REGENERER.md](90_Technique/REGENERER.md). Les scores, tableaux et graphiques suivent les saisies ; les analyses sont à relire.

## Avant l’envoi

- [ ] Les quatre points bloquants sont réglés, ou leur absence est clairement annoncée à l’enseignant.
- [ ] Le rapport et la présentation ont été mis à jour, puis relus par toute l’équipe.
- [ ] La date et la durée de l’oral ont été demandées à l’enseignant.
- [ ] Les deux fichiers de `03_Remise_commune_L3` sont envoyés. Aucun envoi n’a été fait à ce jour.
