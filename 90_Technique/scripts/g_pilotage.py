# -*- coding: utf-8 -*-
"""Sources_exigences_et_arbitrages.xlsx : sources et empreintes, exigences et destinations, arbitrages, rapprochement des scores, cours."""
from __future__ import annotations

import os
import re
from datetime import datetime

import xl
from commun import DONNEES, FICHIERS, SOURCES, lire_json, nb
from modele import CHAMPS, Modele

F = "pilotage"
ANCIENS = {"I1": 64.87, "I2": 60.00, "I3": 58.70, "I4": 41.18, "I5": 65.00, "I": 57.95}  # brouillon L1 du 27 octobre 2026, § 2


def empreintes(nom: str) -> dict[str, str]:
    p = DONNEES / nom
    if not p.exists():
        return {}
    lignes = (re.split(r"\s+\*?", l.strip(), maxsplit=1) for l in p.read_text(encoding="utf-8").splitlines() if l.strip() and not l.startswith("#"))
    return {x[1]: x[0] for x in lignes if len(x) == 2}


def generer(m: Modele, s):
    s.reinitialiser(F)
    wb = xl.classeur("Sources, exigences et arbitrages — Domaine I", "Pilotage du projet")
    ctl = lire_json(DONNEES / "resultats_controles.json", {}) or {}
    ini, fin = empreintes("empreintes_sources_initiales.sha256"), empreintes("empreintes_sources_finales.sha256")
    base = FICHIERS[F].parent

    def cle_empreinte(d, chemin):
        return d.get(chemin) or d.get("Suggested_Work/" + chemin) or next((v for k, v in d.items() if k.endswith(chemin)), "")

    # ------------------------------------------------------------------ sources
    src, r = xl.feuille(wb, "Sources", "Registre des 30 sources",
                        ["Chemins relatifs au dossier Suggested_Work. Les fichiers ont été lus sans être modifiés ; leur empreinte SHA-256 est comparée avant et après le travail.",
                         "Autorité : document de l’enseignant. Déclaration et document de travail : productions de l’équipe. Historique : exemple d’une autre promotion, sans valeur de preuve."],
                        [5, 52, 26, 14, 40, 22, 44, 12, 34, 22], "petrole", 9)
    etat = lambda x: ("Identique" if cle_empreinte(fin, x["chemin"]) == cle_empreinte(ini, x["chemin"]) else "MODIFIÉE") if fin else "Contrôle final à lancer"
    num = {x["chemin"]: k for k, x in enumerate(m.sources, 1)}
    taille = lambda x: round((SOURCES / x["chemin"]).stat().st_size / 1024) if SOURCES and (SOURCES / x["chemin"]).exists() else "—"
    xl.tableau(src, r, [("N°", lambda x, _: num[x["chemin"]], {"centre": True, "fmt": "0"}), ("Fichier", "chemin", {"gras": True, "brut": True}), ("Page, feuille ou plage", "plage"), ("Date connue", "date"), ("Rôle dans le projet", "role"), ("Fiabilité", "fiabilite", {"gras": True}),
                        ("Réserve", "reserve"), ("Taille (Ko)", lambda x, _: taille(x), {"centre": True, "fmt": "#,##0"}), ("Empreinte SHA-256 initiale", lambda x, _: cle_empreinte(ini, x["chemin"]), {"taille": 8, "couleur": "gris"}), ("Contrôle final", lambda x, _: etat(x), {"centre": True, "gras": True})], m.sources)
    xl.regle(src, f"J{r + 1}:J{r + 30}", f'J{r + 1}="Identique"', "DDEFD9")
    xl.regle(src, f"J{r + 1}:J{r + 30}", f'J{r + 1}="MODIFIÉE"', "F3B7B2")
    xl.finir(src, r, 2, f"A{r}:J{r + 30}")

    # ------------------------------------------------------------------ exigences
    exi, r = xl.feuille(wb, "Exigences", "Exigences de l’enseignant et leur destination",
                        ["Chaque exigence renvoie au fichier et à la section qui y répondent. La vérification recherche automatiquement le repère cité dans le fichier livré.",
                         "« Préparé, action humaine attendue » : le document est complet, mais une contribution, une validation ou un envoi reste à faire."],
                        [8, 60, 30, 30, 46, 36, 24, 26], "petrole", 8)
    ver = ctl.get("reperes", {})

    def dest(x, _):
        return "\n".join(f"{FICHIERS[k].name} — {lib}" for k, _t, lib in x["reperes"])

    def chemin(x, _):
        return "\n".join(os.path.relpath(FICHIERS[k], FICHIERS["index"].parent).replace("\\", "/") for k in dict.fromkeys(k for k, _t, _l in x["reperes"]))

    def verif(x, _):
        v = ver.get(x["id"])
        return "À contrôler" if v is None else ("Repères retrouvés" if v["ok"] else "Repère introuvable")

    xl.tableau(exi, r, [("N°", "id", {"gras": True}), ("Exigence", "exigence", {"gras": True}), ("Source", "source", {"brut": True}), ("Emplacement", "lieu"), ("Fichier et section qui y répondent", dest), ("Chemin", chemin, {"brut": True, "couleur": "gris", "taille": 9}),
                        ("État", "statut", {"gras": True}), ("Vérification", verif, {"centre": True, "gras": True})], m.exigences)
    n = len(m.exigences)
    xl.regle(exi, f"G{r + 1}:G{r + n}", f'G{r + 1}="Produit"', "DDEFD9")
    xl.regle(exi, f"G{r + 1}:G{r + n}", f'LEFT(G{r + 1},7)="Préparé"', "FFF0C2")
    xl.regle(exi, f"H{r + 1}:H{r + n}", f'H{r + 1}="Repères retrouvés"', "DDEFD9")
    xl.regle(exi, f"H{r + 1}:H{r + n}", f'H{r + 1}="Repère introuvable"', "F3B7B2")
    xl.finir(exi, r, 1, f"A{r}:H{r + n}")

    # ------------------------------------------------------------------ arbitrages
    arb, r = xl.feuille(wb, "Arbitrages", "Journal des arbitrages",
                        ["Les notes reçues restent dans la version de départ, même en cas de contradiction. Une révision passe par la feuille Corrections du classeur de scoring.",
                         "Les simulations montrent l’effet d’une note ramenée à 0. Elles aident à mesurer l’enjeu et n’ont pas valeur de décision."],
                        [9, 30, 18, 44, 46, 42, 28, 36, 22, 14, 46, 34, 46, 18], "petrole", 8)
    xl.tableau(arb, r, [("N°", "id", {"gras": True}), ("Sujet", "sujet", {"gras": True}), ("Codes", lambda a, _: a["codes"] or "—"), ("Sources", "sources"), ("Constat prudent", "constat"), ("Vérification à mener", "verification"), ("Qui peut répondre", "qui"), ("Décision attendue", lambda a, _: a.get("a_decider") or "—"), ("Suivi par", lambda a, _: a.get("suivi") or "—"), ("Relance prévue le", lambda a, _: datetime.strptime(a["relance"], "%Y-%m-%d") if a.get("relance") else "—", {"fmt": xl.DATE, "centre": True}),
                        ("Incidence possible sur le score", lambda a, _: m.incidence(a)), ("Incidence sur le plan d’actions", "incidence_pac"), ("Position retenue", "decision"), ("Statut", "statut", {"gras": True, "centre": True})], m.arbitrages)
    n = len(m.arbitrages)
    for t, c in (("Tranché", "DDEFD9"), ("En attente de pièce", "FFF0C2"), ("À poser à l’enseignant", "FAD7B5")):
        xl.regle(arb, f"N{r + 1}:N{r + n}", f'N{r + 1}="{t}"', c)
    xl.finir(arb, r, 2, f"A{r}:N{r + n}", pages_large=3, col_repetees="A:B")

    # ------------------------------------------------------------------ rapprochement des scores
    rap, r = xl.feuille(wb, "Rapprochement_scores", "Rapprochement des anciens scores et du recalcul",
                        ["Seul document où figurent les scores du brouillon d’octobre. Ils sont remplacés partout ailleurs.",
                         "Motif : les valeurs du brouillon ne se retrouvent pas à partir des 73 notes et des poids. Le classeur de l’équipe, l’état d’avancement et le second calcul concordent."],
                        [10, 48, 18, 18, 18, 18, 40], "gris", 7)
    xl.tableau(rap, r, [("Code", lambda c, _: c, {"gras": True}), ("Intitulé", lambda c, _: "Domaine I — Infrastructures" if c == "I" else m.titre(c)), ("Brouillon du 27 octobre 2026", lambda c, _: ANCIENS[c] / 100, {"fmt": xl.PCT, "centre": True}),
                        ("Recalcul de la version reçue", lambda c, _: float(m.score(c, True)), {"fmt": xl.PCT, "centre": True, "gras": True}), ("Différence (points)", lambda c, i: f"=(D{i}-C{i})*100", {"fmt": xl.PTS, "centre": True}),
                        ("Valeur retenue", lambda c, i: "Recalcul", {"centre": True}), ("Observation", lambda c, _: {"I2": "Même valeur dans les deux documents", "I": "Valeur aussi citée dans l’état d’avancement du 30 novembre 2026"}.get(c, "Valeur du brouillon non reproductible"))], [*CHAMPS, "I"])
    q = r + 9
    xl.entete(rap, q, ["N°", "Autres écarts réconciliés", "Ancienne lecture", "Lecture retenue", "Motif", "", ""])
    rap.merge_cells(start_row=q, start_column=5, end_row=q, end_column=7)
    autres = [("Étiquettes « Conforme / Acceptable / Critique »", "Brouillon, § 2", "Cinq niveaux de maturité", "Document « Seuils de maturité » transmis par l’enseignant"),
              ("Exemple du modèle de scoring", "66,14 %", f"{nb(100 * 258 / 390, 4)} %", "Le PDF tronque les résultats intermédiaires"), ("Nombre de preuves du domaine", "74 (séance 4, diapositive 6)", "73", "Grille actuelle de l’enseignant"),
              ("Rattachement de I512", "I51, si l’on se fie au préfixe", "I52", "Colonnes de la grille, ligne 60"), ("Nombre de questions historiques", "45 lignes occupées", "37 questions", "Comptage ligne par ligne du questionnaire")]
    for i, (a, b, c, d) in enumerate(autres, q + 1):
        for j, x in enumerate((i - q, a, b, c, d, "", ""), 1):
            xl.ecrire(rap, i, j, x, gras=j == 4, centre=j == 1)
        rap.merge_cells(start_row=i, start_column=5, end_row=i, end_column=7)
    xl.finir(rap, r)
    xl.ajuster(rap, r, q + len(autres))

    # ------------------------------------------------------------------ cours
    cou, r = xl.feuille(wb, "Cours", "Outils du cours mobilisés", ["Seuls les outils qui éclairent une décision sont utilisés."], [38, 44, 20, 90], "gris", 4)
    xl.tableau(cou, r, [("Outil", "outil", {"gras": True}), ("Fichier", "source", {"brut": True}), ("Diapositives", "diapos"), ("Usage dans le projet", "usage")], m.cours)
    xl.finir(cou, r)

    wb._sheets = [wb[x] for x in ("Exigences", "Arbitrages", "Rapprochement_scores", "Sources", "Cours")]
    c = lambda t: sum(1 for a in m.arbitrages if a["statut"] == t)
    xl.lisez_moi(wb, "Sources, exigences et arbitrages", "Montrer d’où vient chaque information, où chaque consigne est traitée et comment chaque contradiction a été tranchée.",
                 [f"{len(m.arbitrages)} arbitrages : {c('Tranché')} tranchés, {c('En attente de pièce')} en attente de pièce, {c('À poser à l’enseignant')} à poser à l’enseignant."],
                 [("Exigences", f"{len(m.exigences)} consignes de l’enseignant, avec le fichier et la section qui y répondent."), ("Arbitrages", "Contradictions et ambiguïtés : constat, vérification, suivi, relance, incidence, position retenue."), ("Rapprochement_scores", "Écarts entre le brouillon d’octobre et le recalcul."),
                  ("Sources", "30 fichiers : rôle, fiabilité, réserve et empreinte."), ("Cours", "Outils du module et diapositives utilisées.")],
                 ["Consultez Exigences avant chaque remise pour vérifier qu’aucune consigne n’est oubliée.", "Pour lever un arbitrage « En attente de pièce », consultez la pièce, puis enregistrez la correction dans Scoring_RNAQES.xlsx."],
                 legende=[("blanc", "Document de référence : aucune cellule à remplir.")])
    return wb


if __name__ == "__main__":
    from saisies import Saisies
    s, m = Saisies(), Modele()
    xl.enregistrer(generer(m, s), FICHIERS[F])
    print("écrit :", FICHIERS[F])
