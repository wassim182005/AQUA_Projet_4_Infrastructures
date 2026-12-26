# Régénérer les documents

Les documents se lisent sans ce guide ni aucun script. Ces commandes servent à les mettre à jour après une saisie.

## Ce qu’il faut

- Windows, Microsoft Office (Word, Excel, PowerPoint) et Python 3.12.
- Les fichiers du projet fermés dans Office.
- Une ouverture de PowerShell dans le dossier `90_Technique`.

## Première installation

```powershell
py -3.12 -m venv .venv
.\.venv\Scripts\python.exe -m pip install -r requirements.txt
```

L’installation télécharge les bibliothèques depuis Internet. Le reste fonctionne en local.

## Après un clonage du dépôt

Git ne conserve pas les dossiers vides et le dépôt n’inclut ni les sources ni les saisies privées. Lancer une fois :

```powershell
.\.venv\Scripts\python.exe scripts\initialiser.py
```

La commande crée les 22 dossiers de dépôt des preuves, sans aucun fichier, puis indique ce qui manque.

| Élément privé, absent du dépôt | Sert à | Sans lui |
|---|---|---|
| `Suggested_Work/`, à placer à côté du dossier du projet | Comparer les empreintes des 30 sources | La production fonctionne ; ces contrôles sont notés « non exécutés » |
| `donnees/saisies.json` | Copie de sécurité des cellules jaunes | Le fichier est recréé à partir des classeurs |
| `donnees/historique_partenaire/` et contributions remplies | Versions reçues de l’équipe partenaire | Les importer de nouveau |
| Pièces déposées dans `Pieces/` | Vérifier les fichiers cités dans le registre | Les entrées concernées redeviennent « fichier introuvable » |

## La commande principale

```powershell
.\.venv\Scripts\python.exe scripts\generer_tout.py
```

Elle relit les saisies des classeurs, recalcule les scores, produit tous les documents, puis lance les contrôles. Le résultat figure dans [Controles.md](Controles.md).

Si une saisie contient un identifiant en double, inconnu ou manquant, la commande s’arrête avant d’écrire. Si une production échoue en cours de route, les fichiers précédents sont remis en place et la cause s’affiche.

| Option | Effet |
|---|---|
| `--exporter` | Refait seulement les PDF à partir des fichiers Word et PowerPoint en place, avec leurs retouches manuelles |
| `--remplacer` | Remplace aussi les documents retouchés à la main, après en avoir archivé une copie |

## 1. Changer le numéro du groupe

1. Ouvrir `donnees/parametres.yaml` et écrire par exemple `numero_groupe: "7"`.
2. Lancer la commande principale.

## 2. Ajouter des preuves

1. Déposer la pièce dans le dossier de son critère, selon [Guide_depot_et_acces.md](../01_Travail_equipe/01_Premiere_remise/L2_Repertoire_preuves/Guide_depot_et_acces.md).
2. Remplir une ligne de la feuille Pièces du classeur Registre_preuves.xlsx avec les informations exigées, puis enregistrer et fermer.
3. Si la pièce change une note, remplir la feuille Corrections du classeur Scoring_RNAQES.xlsx avec le statut « Acceptée ».
4. Lancer la commande principale. Le script contrôle le fichier déposé ; les compteurs, K03, les tableaux, les graphiques et les phrases qui citent un score suivent.
5. Relire les analyses : une note changée peut demander une nouvelle interprétation, que le script n’écrit pas.

La base initiale du 27 octobre 2026 ne change jamais. Les corrections s’ajoutent à côté.

## 3. Intégrer l’équipe partenaire

1. Lui remettre une copie de [Modele_contribution_partenaire.xlsx](../02_Consolidation/03_Enquete_et_validation/Contributions_partenaire/Modele_contribution_partenaire.xlsx), qu’elle remplit et renomme.
2. Placer le fichier rempli dans `02_Consolidation/03_Enquete_et_validation/Contributions_partenaire/`.
3. Lancer l’import, en remplaçant le nom du fichier :

```powershell
.\.venv\Scripts\python.exe scripts\integrer_partenaire.py "Contribution_equipe_partenaire.xlsx"
```

   Une contribution avec un code en double, inconnu ou manquant, une date ou une note non valide est refusée. Aucun fichier n’est alors modifié. Une nouvelle version remplace l’ancienne ; les valeurs précédentes sont gardées dans `donnees/historique_partenaire/` et les décisions concernées sont à reprendre.

4. Relire les lignes importées dans Confrontation_et_matrice_globale.xlsx et la synthèse créée à côté de la contribution.
5. Après cette relecture réelle, inscrire le nom de la personne qui l’a faite, puis lancer la commande principale :

```powershell
.\.venv\Scripts\python.exe scripts\integrer_partenaire.py --confirmer "Nom Prénom"
.\.venv\Scripts\python.exe scripts\generer_tout.py
```

La confirmation atteste une relecture. Elle ne crée aucun accord et ne masque pas un manque : une contribution partielle reste affichée comme partielle.

## 4. Enregistrer les arbitrages

- **Entre les deux équipes.** Dans la feuille Confrontation, remplir pour chaque code : décision motivée, autorité, date, note partenaire examinée, note retenue et, si les catégories diffèrent, catégorie retenue. Une décision n’est recevable que si la ligne partenaire est complète et relue. Deux notes égales ne valent pas décision. Le score commun apparaît quand les 73 décisions sont recevables.
- **Après un changement.** Si une note, une catégorie, un constat ou la version change, la décision affiche « à reprendre ». Vérifier de nouveau, puis mettre à jour sa date.
- **Lecture des critères, processus et points à arbitrer.** Remplir les cellules jaunes des feuilles Matrice_globale, Processus_partenaire et Points_à_arbitrer.
- **Contradiction levée par une pièce.** Saisir la correction dans Scoring_RNAQES.xlsx, puis passer le statut de l’arbitrage à « Tranché » dans `donnees/arbitrages.yaml`.

Enregistrer, fermer les classeurs et lancer la commande principale.

## 5. Enregistrer la validation du processus

À faire seulement après la revue réelle et avec une trace d’accord.

1. Ranger le compte rendu signé dans `02_Consolidation/03_Enquete_et_validation/`, sous un autre nom que le modèle vide.
2. Dans `donnees/parametres.yaml`, bloc `validation_processus`, remplir `version_examinee`, `empreinte_examinee`, `date` (AAAA-MM-JJ), `signataires` et `trace_accord` (chemin du fichier depuis le dossier du projet).
3. Reprendre la version et l’empreinte imprimées sur le compte rendu. Le processus actuel porte la version « V2 — 26 décembre 2026 » et l’empreinte `51c80e03b03c`.
4. Lancer la commande principale.

La mention « validation des acteurs en attente » reste affichée si un champ manque, si la version ou l’empreinte ne correspond plus, ou si la pièce est absente. Toute modification de `donnees/processus.yaml` demande une nouvelle version, une ligne dans la table des révisions et une nouvelle revue.

## 6. Fixer la date du plan d’actions

Saisir T0 dans la feuille Paramètres de PAC_equipe.xlsx et de PAC_global.xlsx, ou dans `date_approbation_pac` de `donnees/parametres.yaml`. Les dates du plan se calculent.

## Ce qui est conservé

- Les cellules jaunes de tous les classeurs sont relues avant chaque production, puis replacées. Elles sont aussi gardées dans `donnees/saisies.json`.
- Un document Word, PowerPoint ou Markdown modifié à la main reste en place. La nouvelle version est rangée dans `versions/<date>/nouvelle_version/`.
- Un classeur modifié est copié dans `versions/<date>/modifie_a_la_main/` avant sa mise à jour. Une retouche hors des cellules jaunes se retrouve dans cette copie.
- Le dossier `Pieces` n’est jamais vidé et `Suggested_Work` n’est jamais modifié.

## Contrôler sans régénérer

```powershell
.\.venv\Scripts\python.exe scripts\controler.py
```

Après une nouvelle production, relire les pages et les diapositives, puis enregistrer cette relecture :

```powershell
.\.venv\Scripts\python.exe scripts\controler.py --inspecte "Nom Prénom"
```

## Lancer les essais de non-régression

```powershell
.\.venv\Scripts\python.exe tests\tout.py
```

Les essais utilisent des données fictives sur des copies jetables. Ils ouvrent Excel, Word et PowerPoint en arrière-plan, sans toucher aux documents du projet. [Controles.md](Controles.md) reprend leur dernier résultat et signale un résultat périmé.

| Fichier | Ce qu’il vérifie |
|---|---|
| `test_registre.py` | Entrées de preuves : code et niveau seuls, lignes incomplètes, fichier absent, lecture sur place, absences, doublons, contradictions, retrait |
| `test_confrontation.py` | Décisions communes : contribution absente, partielle, 72 et 73 codes, zéro, désaccords, changement après accord |
| `test_import.py` | Import partenaire : doublons, versions, cellules vidées, refus sans écriture |
| `test_validation.py` | Accord des acteurs : version, empreinte, pièce, signataires, date |
| `test_mesures.py` | Indicateurs et plan d’actions : dépendances, valeurs connues, ND, zéro, saisie manquante |
| `test_scoring.py` | Hiérarchie et scores recalculés depuis la grille de l’enseignant ; essais dans Excel |
| `test_parcours.py` | Deux productions complètes, une note manquante, un domaine au-dessus de la cible, une production interrompue |

## En cas de problème

| Message | Solution |
|---|---|
| Fichier ouvert dans Office | Fermer le fichier cité, puis relancer |
| Une fenêtre Office attend une réponse | Ouvrir l’application seule, répondre au message, la fermer, puis relancer |
| Données incohérentes | Corriger la ligne citée dans `donnees/`, puis relancer |
| Saisie refusée | Corriger l’identifiant cité dans le classeur, enregistrer, fermer, puis relancer |
| Production interrompue | Lire la cause affichée ; les fichiers précédents ont été remis en place |

## Organisation du dossier technique

| Dossier | Contenu |
|---|---|
| `donnees/` | Données maîtresses : grille, notes, écarts, risques, indicateurs, actions, processus, exigences |
| `scripts/` | Programmes de calcul, de production et de contrôle |
| `tests/` | Essais de non-régression sur des copies jetables |
| `sources_pdf/` | Versions Word des deux PDF des livrables 4 et 5 |
| `versions/` | Copies de sauvegarde, créées seulement en cas de conflit |
