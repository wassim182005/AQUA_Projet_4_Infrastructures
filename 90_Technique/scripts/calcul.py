# -*- coding: utf-8 -*-
"""Second calcul du scoring RNAQES, en fractions exactes, indépendant des formules Excel.

Méthode : ModeleScoring.pdf, p. 1-2.
  Wi = wi / somme des wi du critère ; Ci = Wi x (Ni / 5) ; Sc = somme des Ci
  Sr, Sf, Sd = moyennes simples des enfants directs. Aucun arrondi intermédiaire.
Une note absente rend le critère et tous ses parents incomplets. Un zéro est une note valide.
"""
from __future__ import annotations

from fractions import Fraction as F

from commun import lire_csv, lire_yaml, parametres

SEUILS = [
    (F(0), F(20, 100), 1, "Initial", "Moins de 20 % des preuves attendues retrouvées ; forte incohérence documentaire."),
    (F(20, 100), F(45, 100), 2, "Géré ou Émergent", "Preuves existantes au niveau local mais hétérogènes d’une structure à l’autre."),
    (F(45, 100), F(70, 100), 3, "Défini ou Formalisé", "Procédures institutionnelles formelles validées et preuves d’application traçables sur la majorité des critères."),
    (F(70, 100), F(88, 100), 4, "Maîtrisé ou Déployé", "Présence systématique de bilans chiffrés, d’indicateurs suivis dans le temps et de revues de direction."),
    (F(88, 100), F(1), 5, "Optimisé ou Pérennisé", "Boucle d’amélioration continue démontrée ; preuves d’impact mesuré sur plusieurs cycles."),
]


def niveau(score) -> tuple[int, str, str] | None:
    """Niveau indicatif sur le score non arrondi ; bornes basses incluses, 100 % inclus."""
    if score is None:
        return None
    s = F(score)
    if not 0 <= s <= 1:
        raise ValueError(f"Score hors de [0 ; 1] : {score}")
    for bas, haut, n, nom, cond in SEUILS:
        if bas <= s < haut or (n == 5 and s == 1):
            return n, nom, cond
    raise AssertionError


def note_valide(n):
    """Renvoie la note en fraction, None si absente, ou lève une erreur si elle est hors échelle."""
    if n is None or (isinstance(n, str) and n.strip() in ("", "ND")):  # ND : note suspendue par une correction
        return None
    v = F(str(n).replace(",", "."))
    if not 0 <= v <= 5:
        raise ValueError(f"Note hors de [0 ; 5] : {n}")
    return v


def calculer(preuves: list[dict], poids: dict[str, int]) -> dict:
    """preuves : code_preuve, code_critere, code_reference, code_champ, categorie, note."""
    crit: dict[str, list[dict]] = {}
    parents: dict[str, str] = {}
    for p in preuves:
        if p["categorie"] not in poids:
            raise KeyError(f"Catégorie inconnue pour {p['code_preuve']} : {p['categorie']!r}")
        crit.setdefault(p["code_critere"], []).append(p)
        parents[p["code_critere"]] = p["code_reference"]
        parents[p["code_reference"]] = p["code_champ"]
        parents[p["code_champ"]] = "I"
    res = {"preuves": {}, "criteres": {}, "references": {}, "champs": {}, "parents": parents}
    for c, liste in crit.items():
        total = sum(F(poids[p["categorie"]]) for p in liste)
        if total <= 0:
            raise ZeroDivisionError(f"Somme des poids nulle pour {c}")
        somme, manquantes = F(0), 0
        for p in liste:
            W, N = F(poids[p["categorie"]]) / total, note_valide(p["note"])
            Ci = None if N is None else W * N / 5
            if Ci is None:
                manquantes += 1
            else:
                somme += Ci
            res["preuves"][p["code_preuve"]] = {"w": poids[p["categorie"]], "W": W, "N": N, "C": Ci}
        res["criteres"][c] = {"score": None if manquantes else somme, "n": len(liste),
                              "couverture": F(len(liste) - manquantes, len(liste))}

    def agreger(source: str, cible: str) -> None:
        groupes: dict[str, list[str]] = {}
        for k in res[source]:
            groupes.setdefault(parents[k], []).append(k)
        for g, enfants in groupes.items():
            v = [res[source][e]["score"] for e in enfants]
            nb_p = sum(res[source][e]["n"] for e in enfants)
            notees = sum(res[source][e]["couverture"] * res[source][e]["n"] for e in enfants)
            res[cible][g] = {"score": None if None in v else sum(v) / len(v), "n": nb_p,
                             "couverture": F(notees) / nb_p, "enfants": enfants}

    agreger("criteres", "references")
    agreger("references", "champs")
    sf = [c["score"] for c in res["champs"].values()]
    nb_p = sum(c["n"] for c in res["champs"].values())
    res["domaine"] = {"score": None if None in sf else sum(sf) / len(sf), "n": nb_p,
                      "couverture": sum(c["couverture"] * c["n"] for c in res["champs"].values()) / nb_p}
    return res


def partiel(preuves: list[dict], poids: dict[str, int]) -> dict:
    """Même calcul, note absente admise : un groupe n'a de score que si tous ses codes en ont un."""
    r = calculer(preuves, poids)
    return {**{c: x["score"] for g in ("criteres", "references", "champs") for c, x in r[g].items()}, "I": r["domaine"]["score"]}


def poids_categories() -> dict[str, int]:
    return {c["intitule"]: c["poids"] for c in lire_yaml("categories.yaml")}


def preuves_initiales() -> list[dict]:
    base = {b["code_preuve"]: b for b in lire_csv("base_initiale.csv")}
    out = []
    for r in lire_csv("referentiel_73_preuves.csv"):
        b = base[r["code_preuve"]]
        out.append({**r, "categorie": b["categorie"], "note": int(b["note"])})
    return out


def corrections_acceptees() -> list[dict]:
    """Corrections documentées dont le statut est « Acceptée » (table séparée de la base)."""
    return [c for c in lire_csv("corrections_documentees.csv") if (c.get("statut") or "").strip() == "Acceptée"]


def preuves_retenues() -> list[dict]:
    preuves = preuves_initiales()
    idx = {p["code_preuve"]: p for p in preuves}
    for c in corrections_acceptees():
        p = idx[c["code_preuve"].strip()]
        if c["objet"].strip() == "Note":
            p["note"] = c["nouvelle_valeur"]
        elif c["objet"].strip() == "Catégorie":
            p["categorie"] = c["nouvelle_valeur"].strip()
        else:
            raise ValueError(f"Objet de correction inconnu : {c['objet']}")
    return preuves


def resultats(initial: bool = False) -> dict:
    return calculer(preuves_initiales() if initial else preuves_retenues(), poids_categories())


def ecart(score) -> F | None:
    return None if score is None else F(score) - F(str(parametres()["cible"]))


if __name__ == "__main__":
    r = resultats(initial=True)
    for k in ("champs", "references", "criteres"):
        print(k, {c: round(float(100 * v["score"]), 2) for c, v in r[k].items()})
    d = r["domaine"]["score"]
    print("Domaine :", repr(float(d)), "| écart :", round(float(100 * ecart(d)), 2), "points | niveau", niveau(d)[0])
