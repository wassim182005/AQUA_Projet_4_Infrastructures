# -*- coding: utf-8 -*-
"""Fichiers Markdown : index, guide de dépôt, points à confirmer, guide de régénération."""
from __future__ import annotations

import os
from pathlib import Path
from urllib.parse import quote

import blocs as b
import partenaire as pt
import pieces as pc
import textes
from commun import FICHIERS, MODELE_PARTENAIRE, PIECES, REMISE, TECH, date_fr, pct
from modele import CHAMPS, Modele


def lien(depuis: Path, vers: Path, texte: str | None = None) -> str:
    """Lien relatif, lisible hors de cette machine."""
    return f"[{texte or vers.name}]({quote(os.path.relpath(vers, depuis.parent).replace(os.sep, '/'))})"


def attentes(m: Modele) -> list[str]:
    """Ce qui manque encore à la remise commune et ne peut venir que d'une personne."""
    out = {"attendue": ["contribution partenaire attendue"], "a_relire": ["contribution partenaire à vérifier"], "partielle": [f"contribution partenaire partielle ({m.part['relues']} codes sur {len(m.codes)})"],
           "en_cours": [f"décisions communes à terminer ({m.part['decidees']} codes sur {len(m.codes)})"]}.get(m.part["cle"], [])
    return out + ([] if m.valide else ["validation des acteurs en attente"]) + ([] if str(m.par.get("numero_groupe") or "").strip() else ["numéro de groupe à saisir"])


def index(m: Modele, s) -> str:
    f, par, k = FICHIERS["index"], m.par, m.cpt
    L = lambda x, t=None: lien(f, FICHIERS[x], t)
    att = attentes(m)
    st = "Version de travail ; " + " ; ".join(att) if att else "Prête après relecture par l’équipe"
    score = lambda x: "indéterminé" if m.score(x) is None else pct(m.score(x))
    lig = "\n".join(f"| {x} · {m.titre(x)} | {score(x)} | {b.ecart(m.score(x))} |" for x in CHAMPS)
    reste = "\n".join(f"{i}. **{x['point']}** {x['trace']} ({x['qui']})" for i, x in enumerate(ouverts(m, f)[:6], 1))
    return f"""# AQUA · Projet 4 · Domaine I, Infrastructures et maintenance

**{par.groupe}** · version du {date_fr(str(par['date_version']))}

{chr(10).join('> **' + x + '**' + chr(10) + '>' for x in m.statuts_communs()).rstrip('>').rstrip()}

## Où en est le projet

| Question | Réponse |
|---|---|
| Les fichiers sont-ils contrôlés ? | Le résultat daté des contrôles et des essais figure dans {L('controles')}. |
| Le travail peut-il être remis comme version finale ? | {'Non. Il manque encore : ' + ' ; '.join(att) + '.' if att else 'Oui, après une dernière relecture par l’équipe.'} |

Un contrôle réussi porte sur les fichiers et les calculs. Il ne valide ni les notes, ni les preuves, ni le processus.

## Par où commencer

1. Lire la remise commune : {L('rapport_pdf', 'rapport commun (PDF)')} et {L('presentation', 'présentation commune (PowerPoint)')}.
2. Parcourir les {L('points', 'points à confirmer')} et se répartir les actions.
3. Consulter le {L('l1_docx', 'diagnostic de l’équipe')} et le {L('scoring', 'classeur de scoring')} pour défendre un chiffre.

## Statut des remises

| Remise | Date limite | État |
|---|---|---|
| Première remise : diagnostic (L1) et répertoire des preuves (L2) | Non indiquée dans les documents reçus | Documents complets ; pièces à réunir{'' if str(par.get('numero_groupe') or '').strip() else ' et numéro de groupe à saisir'} |
| Remise commune : un rapport et une présentation | **15 janvier 2027** | {st} |
| Oral | À communiquer par l’enseignant | Présentation et notes orales préparées |

Aucun document n’a été transmis à l’enseignant ni à l’équipe partenaire. L’envoi revient à l’équipe.

## Résultats de notre équipe

| Champ | Score | Écart à la cible de {pct(par['cible'], 0)} |
|---|---|---|
{lig}
| **Domaine I** | **{score('I')}** | **{b.ecart(m.score('I'))}** |

Score commun : {b.score_commun(m.part).lower()}. {textes.consultation(k)} {textes.jointes(k)} À ce jour : {textes.justification(k)}. Les notes reçues sont conservées, même lorsqu’une trace les contredit.

## Où trouver chaque livrable

### Travail de l’équipe

| Livrable | Fichiers |
|---|---|
| L1 · Diagnostic des écarts | {L('l1_docx')} · {L('l1_pdf', 'PDF')} · {L('scoring')} |
| L2 · Répertoire des preuves | {L('registre')} · {L('guide_depot')} · dossier `Pieces/`, 22 sous-dossiers créés par [initialiser.py](90_Technique/scripts/initialiser.py) |
| L3 · Processus et SIPOC | {L('sipoc_docx')} · {L('sipoc_pdf', 'PDF')} · {L('carto_pptx')} · {L('carto_pdf', 'PDF')} |
| L4 · Risques et indicateurs | {L('risques')} · {L('risques_pdf')} |
| L5 · Plan d’actions | {L('pac')} · {L('pac_pdf')} |

### Consolidation des deux équipes

| Étape | Fichiers |
|---|---|
| Séance 1 · Confrontation et diagnostic global | {L('confrontation')} · {L('global_docx')} · {L('global_pdf', 'PDF')} |
| Séance 2 · Cartographie, fiches et plan global | {L('carto_c_pptx')} · {L('carto_c_pdf', 'PDF')} · {L('fiches_docx')} · {L('fiches_pdf', 'PDF')} · {L('pac_global')} |
| Enquête et validation | {L('guide')} · {L('pv')} · {lien(f, MODELE_PARTENAIRE, 'modèle pour l’équipe partenaire')} |
| Source du rapport commun | {L('rapport_docx')} |

### Pilotage

{L('pilotage')} relie chaque consigne de l’enseignant au fichier qui y répond. {L('points')} liste ce qui dépend d’une personne. {L('regenerer')} explique comment mettre les documents à jour.

## Ce que l’équipe doit encore faire

{reste}

La liste complète, avec les traces attendues et les effets, figure dans {L('points')}. Après cela, relire les deux supports de {lien(f, REMISE, 'la remise commune')} et les envoyer avant le 15 janvier 2027.

Les originaux du dossier `Suggested_Work` n’ont pas été modifiés.
"""


def guide_depot(m: Modele, s) -> str:
    f, k = FICHIERS["guide_depot"], m.cpt
    minima = "\n".join(f"| {a} | {t} | {c} | {e} |" for a, t, c, e in pc.MINIMA)
    return f"""# Guide de dépôt et d’accès aux preuves

Livrable 2 · AQUA, Projet 4, Domaine I · {m.par.groupe} · version du {date_fr(str(m.par['date_version']))}

Ce guide accompagne {lien(f, FICHIERS['registre'])}. Il explique où déposer une pièce, comment la nommer, comment la décrire et qui peut la lire. Déposer un fichier n’est pas obligatoire : l’enseignant accepte aussi une indication précise sur l’existence d’une preuve.

## Situation actuelle

| Ce que l’on compte | Codes |
|---|---|
| Codes de preuve attendus | {k['attendus']} |
| Codes notés par l’équipe | {k['notes']} |
| Codes avec existence attestée par un écrit | {k['attestes']} |
| Codes avec consultation documentée | {k['consultes']} |
| Codes avec absence documentée | {k['absences']} |
| Codes justifiés (consultation ou absence documentée) | {k['justifies']} |

{textes.consultation(k)} {textes.jointes(k)} Un dossier de dépôt prévu n’indique pas où se trouve la pièce aujourd’hui. Tant qu’un service n’a pas répondu, le registre affiche « Lieu non communiqué » et « Disponibilité à vérifier ».

## Ajouter une preuve en cinq étapes

1. Repérer le code dans la feuille Registre, par exemple I5227.
2. Si la pièce peut être copiée, la déposer dans le dossier de son critère : `Pieces/I5/I52/I522/`.
3. Remplir une ligne de la feuille Pièces avec les informations exigées par le tableau ci-dessous.
4. Enregistrer et fermer le classeur, puis lancer la production ({lien(f, FICHIERS['regenerer'])}). Le script vérifie que le fichier cité existe.
5. Contrôler la colonne « État de l’entrée ». Une ligne incomplète ou contradictoire dit ce qui manque et ne compte pas.

**Le critère I512 se range dans `Pieces/I5/I52/I512/`.** La grille de l’enseignant rattache I512 à la référence I52, malgré son numéro.

## Informations exigées

Un code et un niveau ne suffisent jamais. Chaque état demande un minimum d’informations.

| État obtenu | Saisie | Informations à remplir | Effet |
|---|---|---|---|
{minima}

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
- Saisir une correction de note dans {lien(f, FICHIERS['scoring'])}, feuille Corrections, avec sa justification.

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

Le registre distingue deux colonnes : le service à interroger, proposé par l’équipe, et le détenteur confirmé, à remplir après sa réponse. Les questions à poser figurent dans {lien(f, FICHIERS['guide'])}.
"""


def ouverts(m: Modele, f: Path) -> list[dict]:
    """Points encore ouverts, du plus urgent au moins urgent : qui, trace attendue, lieu de saisie, effet."""
    L = lambda k: lien(f, FICHIERS[k])
    c, k, n = m.part, m.cpt, len(m.codes)
    par = lien(f, TECH / "donnees" / "parametres.yaml", "parametres.yaml")
    chef = m.nom_membre("I5")
    arb = {a["id"]: a for a in m.arbitrages if a["statut"] == "En attente de pièce"}
    out = []

    def pt_(prio, point, qui, trace, ou, effet):
        out.append({"prio": prio, "point": point, "qui": qui, "trace": trace, "ou": ou, "effet": effet})
    if c["cle"] in ("attendue", "partielle"):
        deja = "" if c["cle"] == "attendue" else f" {c['relues']} codes sur {n} sont déjà relus."
        pt_("P1", "Audit de l’équipe partenaire.", f"{chef}, avec l’équipe partenaire", f"Modèle de contribution rempli : identité, version, notes, constats et sources.{deja}", f"{lien(f, MODELE_PARTENAIRE)}, puis import décrit dans {L('regenerer')}",
            "La mention « contribution attendue » disparaît et la comparaison code par code s’affiche. Aucun score commun n’apparaît encore.")
    if c["cle"] == "a_relire":
        pt_("P1", "Relecture de la contribution partenaire.", chef, f"Contrôle à terminer : {c['motif']}.", f"{L('confrontation')}, feuille Équipe_partenaire", "Les notes partenaires deviennent comparables aux nôtres.")
    if not c["consolidee"]:
        pt_("P1", "Décisions communes.", "Les deux équipes", f"Pour chaque code : motif, autorité, date, note et catégorie retenues. Avancement : {c['decidees']} sur {n} pour les codes, {c['communes']} sur {len(m.criteres)} pour les critères.", f"{L('confrontation')}, feuilles Confrontation et Matrice_globale",
            "Le score commun du domaine se calcule lorsque les 73 codes sont tranchés.")
    if not m.valide:
        pt_("P1", "Revue du processus par les acteurs.", "Responsable des infrastructures, secrétaire général et services concernés", "Compte rendu signé ou message d’accord, daté, qui cite la version et l’empreinte du processus.", f"{L('pv')}, puis {par}, bloc `validation_processus`",
            "La mention « validation des acteurs en attente » disparaît pour cette version seulement.")
    for i in ("ARB-10", "ARB-13"):
        if i in arb:
            a = arb[i]
            pt_("P1", a["sujet"] + ".", f"{a['qui']} ; suivi : {a['suivi']}, relance le {b.jour(a['relance'])}", a["verification"], f"{L('registre')}, feuille Pièces ; {L('scoring')}, feuille Corrections si la note change", a["a_decider"])
    if not str(m.par.get("numero_groupe") or "").strip():
        pt_("P1", "Numéro du groupe.", f"Enseignant ou liste des groupes ; suivi : {chef}", "Numéro communiqué par l’enseignant.", f"{par}, ligne `numero_groupe`", "« Groupe n° ____ » est rempli dans tous les documents à la production suivante.")
    for i, a in arb.items():
        if i not in ("ARB-10", "ARB-13"):
            pt_("P2", a["sujet"] + ".", f"{a['qui']} ; suivi : {a['suivi']}, relance le {b.jour(a['relance'])}", a["verification"], f"{L('registre')}, feuille Pièces ; {L('scoring')}, feuille Corrections si la note change", a["a_decider"])
    if k["justifies"] < k["attendus"]:
        pt_("P2", "Autres preuves à localiser.", "Services détenteurs ; membre chargé du champ", f"Lieu, détenteur et disponibilité de chaque pièce, ou constat d’absence daté. {textes.justification(k)}.", f"{L('registre')}, feuille Pièces", "Les compteurs du registre, l’indicateur K03 et les rapports se mettent à jour.")
    for a in m.arbitrages:
        if a["statut"] == "À poser à l’enseignant":
            pt_("P2", a["sujet"] + ".", f"Enseignant ; suivi : {a['suivi']}, relance le {b.jour(a['relance'])}", a["verification"], "`donnees/arbitrages.yaml`, statut du point", a["a_decider"])
    pt_("P2", "73 ou 74 preuves (ARB-02).", f"Enseignant ; suivi : {chef}", "Confirmation de la grille : la séance 4 annonce 74 preuves, la grille en contient 73.", "`donnees/arbitrages.yaml`", "Rien ne change si la grille de 73 codes est confirmée.")
    pt_("P2", "Échanges avec les acteurs.", "Membre ayant mené chaque échange", "Date, lieu, questions, réponses et pièces vues pour les sept associations de l’état d’avancement. Prénom de Lotamani absent de la source.", f"{L('guide')}, feuilles Suivi_acteurs et Journal_entretiens", "Les constats rapportés peuvent être datés et attribués.")
    if not m.par.get("date_approbation_pac"):
        pt_("P3", "Approbation du plan d’actions.", "Direction de l’établissement", "Décision datée, avec les responsables et les moyens acceptés.", f"{L('pac')} et {L('pac_global')}, feuille Paramètres (T0)", "Les délais deviennent des dates. T0 est indépendant de la remise du 15 janvier 2027.")
    pt_("P3", "Mesures des indicateurs.", "Services proposés dans le dictionnaire des indicateurs", f"Numérateur, dénominateur, date et pièce source. Indicateurs déjà mesurés : {m.mesures_connues} sur {len(m.kpi)}.", f"{L('risques')}, feuille Journal_mesures ; {L('pac')}, feuille Mesures_de_réalisation", "Le tableau de bord remplace « ND » par la valeur mesurée.")
    pt_("P3", "Date et durée de l’oral.", "Enseignant", "Annonce de l’enseignant.", f"{par}, ligne `date_oral`", "L’équipe adapte la durée de la présentation.")
    return sorted(out, key=lambda x: x["prio"])


def points(m: Modele, s) -> str:
    f, par, k, c = FICHIERS["points"], m.par, m.cpt, m.part
    t = lambda l: "\n".join("| " + " | ".join(str(x).replace(chr(10), " ") for x in y) + " |" for y in l)
    o = ouverts(m, f)
    bloc_ = lambda p: "| N° | Point | Qui peut le régler | Trace attendue | Où la saisir | Ce qui change ensuite, ou décision à prendre |\n|---|---|---|---|---|---|\n" + t([(i, f"**{x['point']}**", x["qui"], x["trace"], x["ou"], x["effet"]) for i, x in enumerate(o, 1) if x["prio"] == p])
    arb = [a for a in m.arbitrages if a["statut"] == "En attente de pièce"]
    return f"""# Points à confirmer avant la remise

{par.groupe} · version du {date_fr(str(par['date_version']))} · remise commune au plus tard le **15 janvier 2027**

Les documents sont produits. Les points ci-dessous dépendent d’une personne ; aucun n’est supposé réglé. L’audit présenté est celui de notre équipe. Les dates de relance sont proposées.

| Validation | État actuel |
|---|---|
| Équipe partenaire | {c['libelle']} |
| Processus | {'Validé : ' + m.motif_validation if m.valide else 'Processus proposé — validation des acteurs en attente (' + m.motif_validation + ')'} |
| Preuves | {textes.justification(k)}. {textes.jointes(k)} |
| Plan d’actions | {'T0 fixé au ' + date_fr(str(par['date_approbation_pac'])) if par.get('date_approbation_pac') else 'Proposé, non approuvé ; T0 non fixé'} |

## Priorité 1 : avant la remise commune

{bloc_('P1')}

## Priorité 2 : pour défendre les notes

{bloc_('P2')}

## Priorité 3 : après l’approbation du plan ou avant l’oral

{bloc_('P3')}

## Enjeu des contradictions

Les notes reçues sont conservées. La simulation ramène à 0 les notes citées pour montrer l’enjeu maximal ; elle n’est pas une décision.

| N° | Sujet | Constat | Effet simulé |
|---|---|---|---|
{t([(a['id'], a['sujet'], a['constat'], m.incidence(a)) for a in arb])}

## Décisions à prendre sur le processus

| N° | Étape | Décision | Proposition de l’équipe | Autorité proposée |
|---|---|---|---|---|
{t([(x['id'], x['etape'], x['sujet'], x['proposition'], x['qui']) for x in m.proc['decisions_en_suspens']])}

Ces décisions se saisissent dans {lien(f, FICHIERS['pac_global'])}, feuille Décisions_en_suspens. Les personnes et services cités sont proposés : leur accord reste à demander.

## Avant l’envoi

- [ ] Relire le {lien(f, FICHIERS['rapport_pdf'], 'rapport commun')} et la {lien(f, FICHIERS['presentation'], 'présentation commune')}.
- [ ] Vérifier que les statuts affichés correspondent à la réalité du jour.
- [ ] Envoyer les deux fichiers à l’enseignant. Aucun envoi n’a été fait.
"""


def regenerer(m: Modele, s) -> str:
    f = FICHIERS["regenerer"]
    return f"""# Régénérer les documents

Les documents se lisent sans ce guide ni aucun script. Ces commandes servent à les mettre à jour après une saisie.

## Ce qu’il faut

- Windows, Microsoft Office (Word, Excel, PowerPoint) et Python 3.12.
- Les fichiers du projet fermés dans Office.
- Une ouverture de PowerShell dans le dossier `90_Technique`.

## Première installation

```powershell
py -3.12 -m venv .venv
.\\.venv\\Scripts\\python.exe -m pip install -r requirements.txt
```

L’installation télécharge les bibliothèques depuis Internet. Le reste fonctionne en local.

## Après un clonage du dépôt

Git ne conserve pas les dossiers vides et le dépôt n’inclut ni les sources ni les saisies privées. Lancer une fois :

```powershell
.\\.venv\\Scripts\\python.exe scripts\\initialiser.py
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
.\\.venv\\Scripts\\python.exe scripts\\generer_tout.py
```

Elle relit les saisies des classeurs, recalcule les scores, produit tous les documents, puis lance les contrôles. Le résultat figure dans {lien(f, FICHIERS['controles'])}.

Si une saisie contient un identifiant en double, inconnu ou manquant, la commande s’arrête avant d’écrire. Si une production échoue en cours de route, les fichiers précédents sont remis en place et la cause s’affiche.

| Option | Effet |
|---|---|
| `--exporter` | Refait seulement les PDF à partir des fichiers Word et PowerPoint en place, avec leurs retouches manuelles |
| `--remplacer` | Remplace aussi les documents retouchés à la main, après en avoir archivé une copie |

## 1. Changer le numéro du groupe

1. Ouvrir `donnees/parametres.yaml` et écrire par exemple `numero_groupe: "7"`.
2. Lancer la commande principale.

## 2. Ajouter des preuves

1. Déposer la pièce dans le dossier de son critère, selon {lien(f, FICHIERS['guide_depot'])}.
2. Remplir une ligne de la feuille Pièces du classeur Registre_preuves.xlsx avec les informations exigées, puis enregistrer et fermer.
3. Si la pièce change une note, remplir la feuille Corrections du classeur Scoring_RNAQES.xlsx avec le statut « Acceptée ».
4. Lancer la commande principale. Le script contrôle le fichier déposé ; les compteurs, K03, les tableaux, les graphiques et les phrases qui citent un score suivent.
5. Relire les analyses : une note changée peut demander une nouvelle interprétation, que le script n’écrit pas.

La base initiale du 27 octobre 2026 ne change jamais. Les corrections s’ajoutent à côté.

## 3. Intégrer l’équipe partenaire

1. Lui remettre une copie de {lien(f, MODELE_PARTENAIRE)}, qu’elle remplit et renomme.
2. Placer le fichier rempli dans `02_Consolidation/03_Enquete_et_validation/Contributions_partenaire/`.
3. Lancer l’import, en remplaçant le nom du fichier :

```powershell
.\\.venv\\Scripts\\python.exe scripts\\integrer_partenaire.py "Contribution_equipe_partenaire.xlsx"
```

   Une contribution avec un code en double, inconnu ou manquant, une date ou une note non valide est refusée. Aucun fichier n’est alors modifié. Une nouvelle version remplace l’ancienne ; les valeurs précédentes sont gardées dans `donnees/historique_partenaire/` et les décisions concernées sont à reprendre.

4. Relire les lignes importées dans Confrontation_et_matrice_globale.xlsx et la synthèse créée à côté de la contribution.
5. Après cette relecture réelle, inscrire le nom de la personne qui l’a faite, puis lancer la commande principale :

```powershell
.\\.venv\\Scripts\\python.exe scripts\\integrer_partenaire.py --confirmer "Nom Prénom"
.\\.venv\\Scripts\\python.exe scripts\\generer_tout.py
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
3. Reprendre la version et l’empreinte imprimées sur le compte rendu. Le processus actuel porte la version « {m.proc['identite']['version']} » et l’empreinte `{pt.empreinte_processus()}`.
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
.\\.venv\\Scripts\\python.exe scripts\\controler.py
```

Après une nouvelle production, relire les pages et les diapositives, puis enregistrer cette relecture :

```powershell
.\\.venv\\Scripts\\python.exe scripts\\controler.py --inspecte "Nom Prénom"
```

## Lancer les essais de non-régression

```powershell
.\\.venv\\Scripts\\python.exe tests\\tout.py
```

Les essais utilisent des données fictives sur des copies jetables. Ils ouvrent Excel, Word et PowerPoint en arrière-plan, sans toucher aux documents du projet. {lien(f, FICHIERS['controles'])} reprend leur dernier résultat et signale un résultat périmé.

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
"""


MD = {"index": index, "guide_depot": guide_depot, "points": points, "regenerer": regenerer}

if __name__ == "__main__":
    from commun import fr
    from saisies import Saisies
    m, s = Modele(), Saisies()
    for k, g in MD.items():
        FICHIERS[k].parent.mkdir(parents=True, exist_ok=True)
        FICHIERS[k].write_text(g(m, s), encoding="utf-8", newline="\n")
        print("écrit :", FICHIERS[k].name)
