# -*- coding: utf-8 -*-
"""Reconstruit la grille de l'enseignant et la base initiale de l'équipe à partir des originaux.

Les originaux sont ouverts en lecture seule. Les sorties sont écrites dans donnees/ :
  referentiel_73_preuves.csv  hiérarchie propagée, libellés d'origine
  base_initiale.csv           catégories et notes reçues, jamais modifiées ensuite
  base_initiale.sha256        empreinte de contrôle de la base
Usage : python extraire_sources.py [--verifier]   (--verifier compare sans réécrire)
"""
from __future__ import annotations

import sys
from collections import Counter

import openpyxl

from commun import DONNEES, SOURCES, ecrire_csv, lire_csv, lire_yaml, sha256

GRILLE = "Detailed_Work_By_Teacher/DetailInfrastructure.xlsx"
EQUIPE = "Suggested_First_Delivrable/DetailInfrastructure_Finalise (1).xlsx"
ATTENDU = {
    "I1": {"I11": ["I111", "I112"], "I12": ["I121", "I122", "I123"]},
    "I2": {"I21": ["I211", "I212"], "I22": ["I221"], "I23": ["I231", "I232"]},
    "I3": {"I31": ["I311", "I312"], "I32": ["I321", "I322"]},
    "I4": {"I41": ["I411"], "I42": ["I421", "I422"], "I43": ["I431", "I432"]},
    "I5": {"I51": ["I511"], "I52": ["I512", "I522"]},
}
NB_PREUVES = {"I1": 13, "I2": 14, "I3": 13, "I4": 14, "I5": 19}
NIVEAUX = ["domaine", "champ", "reference", "critere"]


def lire_hierarchie(ws, premiere: int, derniere: int) -> list[dict]:
    """Propage les parents ; un parent qui change réinitialise ses descendants."""
    courant = {n: (None, None) for n in NIVEAUX}
    lignes = []
    for r in range(premiere, derniere + 1):
        v = [ws.cell(r, c).value for c in range(1, 11)]
        for k, niveau in enumerate(NIVEAUX):
            code, lib = v[2 * k], v[2 * k + 1]
            if code:
                courant[niveau] = (str(code).strip(), str(lib))
                for sous in NIVEAUX[k + 1:]:
                    courant[sous] = (None, None)
        code_p, lib_p = v[8], v[9]
        if not code_p:
            raise ValueError(f"Ligne {r} sans code de preuve : un code de preuve ne se propage pas.")
        if any(courant[n][0] is None for n in NIVEAUX):
            raise ValueError(f"Ligne {r} : parent manquant pour {code_p}.")
        l = {"ligne_source": r}
        for n in NIVEAUX:
            l[f"code_{n}"], l[f"libelle_{n}"] = courant[n]
        l["code_preuve"], l["libelle_preuve"] = str(code_p).strip(), str(lib_p)
        lignes.append(l)
    return lignes


def controler_structure(lignes: list[dict]) -> None:
    codes = [l["code_preuve"] for l in lignes]
    doublons = [c for c, n in Counter(codes).items() if n > 1]
    assert not doublons, f"Codes en double : {doublons}"
    arbre: dict = {}
    for l in lignes:
        arbre.setdefault(l["code_champ"], {}).setdefault(l["code_reference"], [])
        if l["code_critere"] not in arbre[l["code_champ"]][l["code_reference"]]:
            arbre[l["code_champ"]][l["code_reference"]].append(l["code_critere"])
    assert arbre == ATTENDU, f"Hiérarchie inattendue : {arbre}"
    assert dict(Counter(l["code_champ"] for l in lignes)) == NB_PREUVES
    assert len({l["code_domaine"] for l in lignes}) == 1
    assert len({l["code_champ"] for l in lignes}) == 5
    assert len({l["code_reference"] for l in lignes}) == 12
    assert len({l["code_critere"] for l in lignes}) == 22
    assert len(codes) == 73


def extraire() -> tuple[list[dict], list[dict]]:
    grille = openpyxl.load_workbook(SOURCES / GRILLE, read_only=False)["projet4"]
    ref = lire_hierarchie(grille, 1, 73)
    controler_structure(ref)

    ws = openpyxl.load_workbook(SOURCES / EQUIPE)["projet4"]
    eq = lire_hierarchie(ws, 2, 74)
    controler_structure(eq)
    par_code = {l["code_preuve"]: l for l in eq}
    non_apparies = {l["code_preuve"] for l in ref} ^ set(par_code)
    assert not non_apparies, f"Codes non appariés : {non_apparies}"
    ecarts = []
    for l in ref:
        for k in [c for c in l if c != "ligne_source"]:
            if l[k] != par_code[l["code_preuve"]][k]:
                ecarts.append((l["code_preuve"], k, l[k], par_code[l["code_preuve"]][k]))
    assert not ecarts, f"Colonnes A à J différentes : {ecarts}"

    variantes = {}
    for c in lire_yaml("categories.yaml"):
        for v in [c["intitule"], *c["variantes"]]:
            variantes[v] = c
    base = []
    for l in ref:
        r = par_code[l["code_preuve"]]["ligne_source"]
        cat, note = ws.cell(r, 11).value, ws.cell(r, 14).value
        if cat not in variantes:
            raise ValueError(f"Catégorie inconnue pour {l['code_preuve']} : {cat!r}")
        if not isinstance(note, (int, float)) or not 0 <= note <= 5:
            raise ValueError(f"Note invalide pour {l['code_preuve']} : {note!r}")
        base.append({
            "code_preuve": l["code_preuve"], "ligne_classeur_equipe": r,
            "categorie_recue": cat, "categorie": variantes[cat]["intitule"],
            "note": note,
        })
    return ref, base


CH_REF = ["code_preuve", "libelle_preuve", "code_critere", "libelle_critere", "code_reference",
          "libelle_reference", "code_champ", "libelle_champ", "code_domaine", "libelle_domaine", "ligne_source"]
CH_BASE = ["code_preuve", "categorie_recue", "categorie", "note", "ligne_classeur_equipe"]


def main() -> int:
    ref, base = extraire()
    if "--verifier" in sys.argv:
        a = [{k: str(v) for k, v in l.items()} for l in ref]
        b = [{k: str(v) for k, v in l.items()} for l in base]
        ok = (sorted(a, key=lambda l: l["code_preuve"]) == sorted(lire_csv("referentiel_73_preuves.csv"),
                                                                  key=lambda l: l["code_preuve"])
              and sorted(b, key=lambda l: l["code_preuve"]) == sorted(lire_csv("base_initiale.csv"),
                                                                      key=lambda l: l["code_preuve"])
              and (DONNEES / "base_initiale.sha256").read_text().split()[0] == sha256(DONNEES / "base_initiale.csv"))
        print("Base initiale conforme aux originaux." if ok else "ÉCART entre la base et les originaux.")
        return 0 if ok else 1
    if (DONNEES / "base_initiale.csv").exists() and "--forcer" not in sys.argv:
        print("La base initiale existe déjà et reste inchangée (utiliser --verifier).")
        return 0
    ecrire_csv("referentiel_73_preuves.csv", ref, CH_REF)
    p = ecrire_csv("base_initiale.csv", base, CH_BASE)
    (DONNEES / "base_initiale.sha256").write_text(f"{sha256(p)}  base_initiale.csv\n", encoding="utf-8")
    print(len(ref), "preuves ;", Counter(b["categorie"] for b in base).most_common())
    print("Notes :", sorted(Counter(b["note"] for b in base).items()))
    return 0


if __name__ == "__main__":
    sys.exit(main())
