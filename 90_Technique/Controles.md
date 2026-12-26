# Contrôles de qualité

Exécution du 26/12/2026 à 12:12 · 22 secondes · version du 26 décembre 2026

**63 contrôles réussis, 0 échec, 0 contrôle non exécuté.**

Ces contrôles portent sur les fichiers. Ils ne valident ni les notes, ni les preuves, ni le processus.

## Avant et après les corrections

| Défaut reproduit dans Excel | Avant | Après |
|---|---|---|
| Registre_preuves.xlsx : seuls Pièces!A6 (I1111) et G6 (2) sont remplis | Compteurs!G11 et G14 passent de 0 à 1 ; Registre!V6 passe à « Oui » | Les deux compteurs restent à 0 ; l’entrée affiche ce qui manque |
| Confrontation_et_matrice_globale.xlsx : aucune donnée partenaire, Q7:T79 remplis avec nos notes | Bilan!B12 = 0 note partenaire, mais Bilan!E36 = 57,86 % comme résultat commun | 0 décision recevable ; score commun indéterminé ; score de notre équipe conservé |
| PAC : PAC-15 et PAC-19 commencent avant la fin de l’action dont elles dépendent | Débuts à J30 et J60 | Débuts à J45 et J90 ; graphe des dépendances contrôlé à chaque production |

## Contrôles réussis

### 1. Sources et livrables

| Contrôle | Résultat |
|---|---|
| Sources inchangées | 30 fichiers, empreintes SHA-256 identiques à l’inventaire initial |
| Exigences et destinations | 36 exigences, chaque passage ou feuille cité a été retrouvé |
| Livrables présents et lisibles | 30 fichiers ouverts et relus |
| Aucune page blanche dans les PDF | Chaque page porte un contenu entre l’en-tête et le pied |
| Dossiers de dépôt des preuves | 22 dossiers sur 22, un par critère |
| Pièces citées dans le registre | Aucune pièce déposée : le registre n’en cite aucune |

### 2. Codes, notes et noms

| Contrôle | Résultat |
|---|---|
| 73 codes appariés | 73 codes uniques, identiques dans le scoring, le registre, la confrontation et l’annexe B du rapport |
| Hiérarchie et effectifs | 5 champs, 12 références, 22 critères ; preuves par champ : 13, 14, 13, 14, 19 |
| Notes reçues conservées | 73 notes et catégories de la feuille Base_initiale identiques à la base du 27 octobre 2026, dont l’empreinte est inchangée |
| Acteurs déclarés | 7 associations entre acteur, critère et preuve reprises de l’état d’avancement |
| Noms de l’équipe | 5 noms présents dans les diagnostics, le rapport et la présentation |
| Anciens auteurs absents | 6 noms relevés sur l’ancien rapport ; aucun dans les livrables |

### 3. Méthode de calcul

| Contrôle | Résultat |
|---|---|
| Poids normalisés | Total de 100 % pour chacun des 22 critères ; écart maximal 0.0e+00 |
| Classeur et second calcul | 40 scores comparés à un calcul exact indépendant ; écart maximal 1.1e-16 |
| Repères du sujet | Base initiale : domaine 57,86 % ; champs 65,09, 60,00, 60,00, 40,00 et 64,19 % |
| Exemple du modèle de scoring | Résultat du classeur : 66,1538 % |
| Seuils exacts | Bornes 0, 20, 45, 70, 88 et 100 % vérifiées de part et d’autre ; 58 contrôles internes du classeur réussis |
| Signe et unité des écarts | Écart = score − 70 %, exprimé en points ; signe vérifié sur les 40 lignes et dans le rapport commun |

### 4. Classeurs recalculés dans Excel

| Contrôle | Résultat |
|---|---|
| Formules et liens | 12300 formules dans 8 classeurs : aucune erreur, aucune référence cassée, aucun lien externe |
| Essai : note de I1122 portée à 5 | Sur une copie : I112 74,55 %, I11 67,27 %, I1 66,91 %, domaine 58,22 % ; I2 à I5 inchangés |
| Essai : note de I1122 à zéro | Le zéro est compté comme une note : I112 38,18 %, I11 49,09 %, I1 57,82 %, domaine 56,40 % |
| Essai : note de I1122 vide | I112, I11, I1 et le domaine affichent « Incomplet » ; les autres champs restent calculés |
| Essai : code et niveau seuls dans le registre | Seuls un code et un niveau 2 sont saisis : 0 consultation et 0 code justifié. Avant correction : 1 et 1. |
| Essai : pièce lue sur place et absence documentée | Une lecture sur place complète compte ; un constat d’absence signé justifie le code sans augmenter les consultations |
| Essai : décisions sans équipe partenaire | 73 décisions remplies par une seule équipe : 0 décision recevable, score commun « Indéterminé (0/73) », score de notre équipe inchangé. Avant correction : 57,86 % affiché comme résultat commun. |
| Essai : indicateurs | 14 taux calculés depuis le journal ; zéro mesuré affiché 0 ; dénominateur nul affiché ND ; médiane des délais et part des traces exactes |
| Classeurs intacts après les essais | Empreintes identiques avant et après : les essais portent sur des copies, supprimées ensuite |

### 5. Cohérence entre les documents

| Contrôle | Résultat |
|---|---|
| Mêmes scores partout | Scores du domaine, des champs et des 22 critères identiques dans les diagnostics, le rapport, la présentation et l’index |
| Anciens chiffres écartés | Présents seulement dans le journal de rapprochement |
| Codes de renvoi | 3137 renvois à un écart, un risque, une recommandation, une action, un indicateur ou un arbitrage : tous existent |
| Chaîne de l’écart à la preuve de clôture | 15 écarts, 13 risques, 9 recommandations, 20 actions et 20 indicateurs reliés sans rupture |
| Plans d’actions identiques | 20 actions : intitulés, responsables proposés, délais, résultats et preuves de clôture repris dans les deux classeurs, la synthèse et le rapport |
| Indicateurs inconnus | 4 indicateurs calculés, 16 affichés ND ; aucune donnée inconnue remplacée par zéro |
| Cotation des risques | 13 criticités du classeur égales à probabilité × gravité et reprises dans le rapport |
| Statuts réels affichés | Projet de consolidation — contribution de l’équipe partenaire attendue ; Processus proposé — validation des acteurs en attente |
| Compteurs de preuves | 73 codes attendus, 73 notés ; information : 14 existences signalées, 18 absences signalées, 5 informations indirectes, 36 notes seules ; 0 consultations documentées, 0 codes justifiés |
| K03 identique partout | 0 sur 73 dans le registre, le tableau de bord, la feuille Preuves_K03 et la mesure de PAC-18 |
| Mesure de réalisation des actions | 20 actions, chacune avec un numérateur, un dénominateur, une cible et une source ; états du classeur égaux au second calcul |
| Formulations trop affirmatives | Aucune affirmation sur des consultations, des entretiens ou une validation que le dossier n’établit pas |
| Échéance de la remise | 15 janvier 2027 dans l’index, les points à confirmer et la présentation |
| Liens et renvois internes | 355 liens relatifs, signets et entrées de table des matières vérifiés |
| Aucun chemin local ni adresse personnelle | Textes, propriétés et liens de tous les fichiers examinés |

### 6. Mise en page et rendus

| Contrôle | Résultat |
|---|---|
| Notes orales | Chaque diapositive a une note orale : Cartographie_processus 9, Cartographie_consolidee 7, Presentation_commune_Infrastructures 16 |
| SIPOC sur une page | 1 page A4 |
| Pages des PDF | Aucune page vide, aucun texte hors page. Nombre de pages : Rapport_diagnostic_ecarts 23, Fiche_SIPOC 1, Cartographie_processus 9, Carte_risques_et_tableau_de_bord 6, Plan_actions_propose 8, Diagnostic_global_domaine 11, Cartographie_consolidee 7, Fiches_processus 9, Rapport_commun_Infrastructures 44 |
| PDF à jour | Le texte de 7 PDF correspond à celui de leur fichier source |
| Zones imprimables des classeurs | 70 feuilles : largeur ajustée, en-têtes répétés sur les tableaux longs |
| Relecture visuelle page par page | 11 documents relus à l’écran, sens des flèches compris (Claude Code, 26/12/2026) |
| Textes des diapositives | 405 zones de texte mesurées dans PowerPoint : aucune ne déborde de sa forme ou de la diapositive |

### 7. Remise commune

| Contrôle | Résultat |
|---|---|
| Contenu du dossier de remise | Presentation_commune_Infrastructures.pptx ; Rapport_commun_Infrastructures.pdf |
| Couvertures | Statut réel et « Groupe n° ____ » sur la couverture des deux supports |
| Lecture autonome | Aucun renvoi à un fichier technique ; méthode, processus, preuves et plan inclus dans les deux supports |
| Source rangée à part | Rapport_commun_Infrastructures.docx |

### 8. Essais de non-régression

| Contrôle | Résultat |
|---|---|
| test_parcours.py deux | 26 vérifications réussies, 0 en échec (26/12/2026 à 12:11) |
| test_parcours.py refus | 10 vérifications réussies, 0 en échec (26/12/2026 à 12:11) |
| test_parcours.py manquante | 21 vérifications réussies, 0 en échec (26/12/2026 à 12:11) |
| test_parcours.py dessus | 20 vérifications réussies, 0 en échec (26/12/2026 à 12:11) |
| test_confrontation.py | 333 vérifications réussies, 0 en échec (26/12/2026 à 12:11) |
| test_registre.py | 222 vérifications réussies, 0 en échec (26/12/2026 à 12:11) |
| test_mesures.py | 60 vérifications réussies, 0 en échec (26/12/2026 à 12:11) |
| test_import.py | 28 vérifications réussies, 0 en échec (26/12/2026 à 12:11) |
| test_scoring.py | 115 vérifications réussies, 0 en échec (26/12/2026 à 12:11) |
| test_validation.py | 14 vérifications réussies, 0 en échec (26/12/2026 à 12:11) |

## Contrôles impossibles à exécuter

| Contrôle | Raison |
|---|---|
| Comparaison réelle des deux audits | Projet de consolidation — contribution de l’équipe partenaire attendue. Le mécanisme a été essayé avec des valeurs fictives, sur des copies. |
| Vérification du contenu des preuves | 0 code justifié sur 73. Aucune pièce primaire n’est jointe au dossier examiné. Aucun contrôle ne porte sur le contenu d’une pièce. |
| Affichage dans d’autres logiciels | Les fichiers ont été ouverts dans Microsoft Office pour Windows. L’affichage dans une autre suite ou sur un autre appareil n’a pas été essayé. |

## Confirmations humaines requises

- Numéro du groupe : à saisir, puis à reporter par une nouvelle production.
- Équipe partenaire : identité, notes, sources et décisions communes.
- Processus : revue par les acteurs, trace d’accord liée à la version examinée.
- Preuves : existence, contenu, date, détenteur et lieu de conservation de chaque pièce.
- Contradictions et questions : 10 sujets à lever avec une pièce ; 2 questions à l’enseignant, plus la confirmation des 73 preuves.
- Plan d’actions : responsables, délais et moyens, à accepter par les services.
- Risques et cibles des indicateurs : cotations et valeurs proposées par l’équipe, à valider.

Le détail et les personnes à interroger figurent dans [Points_a_confirmer.md](../04_Pilotage/Points_a_confirmer.md). Pour relancer les contrôles, voir [REGENERER.md](REGENERER.md).
