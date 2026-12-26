# Guide de reprise pour l’équipe

Projet 4 · Domaine I, Infrastructures · remise commune au plus tard le **15 janvier 2027**

## En bref

Tous les documents demandés existent et les calculs sont vérifiés. Le dossier n’est **pas encore prêt à être remis** : il manque des informations que seules des personnes peuvent donner. Les documents les affichent comme « en attente ».

Notre audit donne **57,86 %** pour le domaine I, avec une cible de 70 %. Il n’existe pas encore de score commun.

## Commencer par lire

1. Le [rapport commun](03_Remise_commune_L3/Rapport_commun_Infrastructures.pdf) et la [présentation commune](03_Remise_commune_L3/Presentation_commune_Infrastructures.pptx) : ce sont les deux fichiers à remettre.
2. Les [points à confirmer](04_Pilotage/Points_a_confirmer.md) : la liste complète, avec la trace attendue pour chaque point. Les numéros ci-dessous y renvoient.

## Ce qui bloque la remise

**Les trois premières lignes sont obligatoires avant la remise finale.** L’enseignant demande un seul processus, consolidé par les deux équipes, puis examiné et validé par les acteurs concernés. Annoncer qu’une étape manque ne la remplace pas. Si une étape risque de ne pas être finie à temps, prévenir l’enseignant avant le 15 janvier et suivre sa réponse.

| À faire | Qui | Où |
|---|---|---|
| Obtenir l’audit de l’équipe partenaire (point 1) | Mohamed Wassim, avec l’équipe partenaire | Lui envoyer une copie du [modèle de contribution](02_Consolidation/03_Enquete_et_validation/Contributions_partenaire/Modele_contribution_partenaire.xlsx) |
| Décider ensemble la note des 73 codes, puis la lecture des 22 critères (point 2) | Les deux équipes | [Classeur de confrontation](02_Consolidation/01_Seance_1/Confrontation_et_matrice_globale.xlsx) |
| Faire examiner le processus et garder une trace d’accord signée ou écrite (point 3) | Responsable des infrastructures, secrétaire général, services concernés | [Formulaire de revue](02_Consolidation/03_Enquete_et_validation/Revue_du_processus_et_PV.docx) |
| Demander le numéro du groupe (point 6) | Mohamed Wassim | Ligne `numero_groupe` de [parametres.yaml](90_Technique/donnees/parametres.yaml) |

Suivre cet ordre : comparer d’abord le processus avec l’équipe partenaire, puis faire valider la version commune. Si le processus change après l’accord des acteurs, il faut une nouvelle revue. Les étapes d’enregistrement sont dans [REGENERER.md](90_Technique/REGENERER.md), parties 3 à 5.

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

## Comment remplir

- Écrire seulement dans les **cellules jaunes** des classeurs, puis enregistrer et fermer.
- Si une pièce change une note, remplir la feuille Corrections du [classeur de scoring](01_Travail_equipe/01_Premiere_remise/L1_Diagnostic/Scoring_RNAQES.xlsx) : code, objet, nouvelle valeur, justification, pièce ou source, auteur, date, statut « Acceptée ». Ne pas modifier la note de départ.
- Une information inconnue reste vide. Ne rien inventer : un refus ou une absence de réponse ne prouve pas qu’une pièce n’existe pas.
- Ne pas remplir le même classeur à deux en même temps : Git ne sait pas fusionner deux versions d’un fichier Excel.
- Ne pas déposer de pièce confidentielle ni de compte rendu signé sur GitHub.

## Enregistrer une preuve

Ouvrir la feuille Pièces du [registre des preuves](01_Travail_equipe/01_Premiere_remise/L2_Repertoire_preuves/Registre_preuves.xlsx) et remplir une ligne par pièce. Toute ligne demande le code de preuve, le type d’entrée et l’intitulé. Ajouter ensuite :

| Situation | Champs obligatoires en plus | Le code est justifié ? |
|---|---|---|
| Quelqu’un mentionne la pièce | Niveau 0 | Non |
| Le détenteur confirme par écrit qu’elle existe | Niveau 1, détenteur confirmé, référence de la trace (cet écrit), vérifié par, date de vérification | Non |
| **Pièce lue sur place** | Niveau 2, nature réelle, support, disponibilité « Consultable sur place », détenteur confirmé, lieu réel de conservation ou conditions d’accès, référence de la trace (le compte rendu de lecture), vérifié par, date de vérification | Oui |
| Pièce copiée dans le dossier | Comme sur place, avec la disponibilité « Déposée dans le dossier » et le chemin du fichier à la place de la référence de la trace | Oui, après le contrôle du fichier par le script |
| Pièce lue et contrôlée | Niveau 3 : les champs du niveau 2, plus la date du document, le périmètre contrôlé et la validité contrôlée | Oui |
| La pièce n’existe pas | Type « Constat d’absence », niveau vide, référence de la trace (le constat), authentification de la trace (signée, message daté de son auteur ou visa sur place), vérifié par, date de vérification | Oui, sans compter comme pièce consultée |

**Pour une lecture sur place :** rédiger un court compte rendu daté (pièce lue, lieu, lecteur, ce qui a été vérifié), lui donner une référence, par exemple `CR-I5227-01`, et la reporter dans « Référence de la trace ». Laisser vide le chemin du fichier.

La colonne « État de l’entrée » indique le premier champ manquant. La ligne est acceptée quand elle affiche « Consultation documentée », « Consultation et contrôles documentés » ou « Absence documentée ». Des mots comme « à compléter » ou « inconnu » sont refusés. Les règles complètes sont dans le [guide de dépôt](01_Travail_equipe/01_Premiere_remise/L2_Repertoire_preuves/Guide_depot_et_acces.md).

## Enregistrer un entretien

Chaque membre qui a échangé avec Chalal Rachid ou Lotamani, ou avec une autre personne, remplit le [guide d’entretiens](02_Consolidation/03_Enquete_et_validation/Guide_entretiens_et_verifications.xlsx) :

1. **Feuille Journal_entretiens**, une ligne par échange réel : numéro, date, lieu ou canal, interlocuteur, fonction, enquêteurs, critères abordés, ce que la personne déclare, ce que l’enquêteur a vu, pièces, suite à donner, compte rendu relu par la personne.
2. **Feuille Suivi_acteurs**, pour les sept associations déjà déclarées : date de l’échange, réponse, pièce obtenue.
3. **Registre des preuves**, si une pièce a été vue ou localisée. Un entretien seul ne justifie pas un code.

Ne citer une personne que si elle a relu le compte rendu.

## Mettre les documents à jour

Une seule personne le fait. Il faut Windows, Microsoft Office et Python 3.12. L’installation est décrite dans [REGENERER.md](90_Technique/REGENERER.md). Les commandes se lancent dans PowerShell, depuis le dossier `90_Technique`.

**1. Mise à jour automatique.** Quand toutes les saisies sont finies et les fichiers fermés :

```powershell
.\.venv\Scripts\python.exe scripts\generer_tout.py
```

Les scores, compteurs, tableaux, graphiques et états de validation suivent les saisies.

**2. Corrections à la main.** Les entretiens restent dans leur classeur : ils n’arrivent **pas** dans le rapport ni dans la présentation. Les constats et les causes ne changent pas non plus quand une pièce les contredit. À corriger en dernier :

| Fichier | À reprendre |
|---|---|
| [Rapport commun, version Word](02_Consolidation/04_Source_rapport_commun/Rapport_commun_Infrastructures.docx) | 2.1 Démarche d’investigation, ligne « Échanger avec des acteurs » ; 2.2 Échanges avec les acteurs ; Difficultés et limites, ligne « Échanges peu tracés » ; constats et causes concernés |
| [Présentation commune](03_Remise_commune_L3/Presentation_commune_Infrastructures.pptx) | Diapositive 3 : carte « Démarche documentée » et notes de l’orateur ; autres diapositives dont le constat a changé |
| [Rapport de diagnostic, version Word](01_Travail_equipe/01_Premiere_remise/L1_Diagnostic/Rapport_diagnostic_ecarts.docx) | Partie « Acteurs questionnés » |

Écrire seulement ce qui figure dans le journal ou le registre : dates, lieux, fonctions, réponses, pièces vues.

**3. Refaire les PDF et contrôler.** Enregistrer, fermer, puis lancer :

```powershell
.\.venv\Scripts\python.exe scripts\generer_tout.py --exporter
.\.venv\Scripts\python.exe scripts\controler.py
```

Ne pas modifier le PDF directement. Après une correction à la main, `generer_tout.py` ne met plus ce document à jour : la nouvelle version va dans `90_Technique/versions/<date>/nouvelle_version/`, et il faut y reporter les corrections. Ne pas utiliser `--remplacer`, qui remplace le document corrigé.

## Avant l’envoi

- [ ] **Obligatoire :** la contribution partenaire est importée et relue, et les 73 codes et 22 critères sont décidés par les deux équipes.
- [ ] **Obligatoire :** les acteurs ont validé la version commune du processus, et la trace datée de leur accord est conservée.
- [ ] Le numéro du groupe est renseigné.
- [ ] Les entretiens et les constats corrigés figurent dans le rapport et la présentation, et les PDF ont été refaits.
- [ ] Les deux équipes ont relu le rapport et la présentation.
- [ ] La date et la durée de l’oral ont été demandées à l’enseignant.
- [ ] Les deux fichiers de `03_Remise_commune_L3` sont envoyés. Aucun envoi n’a été fait à ce jour.
