# -*- coding: utf-8 -*-
"""À lancer une fois après un clonage : crée les 22 dossiers de dépôt des preuves et dit ce qui manque.

Usage : python scripts/initialiser.py

Aucun document n'est modifié, aucun fichier n'est ajouté dans les dossiers créés.
"""
from __future__ import annotations

import importlib.util
import sys

from commun import CONTRIB, DONNEES, FICHIERS, MODELE_PARTENAIRE, PIECES, PROJET, SOURCES, TRAVAIL, VERSIONS, lire_csv


def dossiers() -> tuple[int, int]:
    """(dossiers attendus, dossiers créés maintenant)."""
    att = sorted({(x["code_champ"], x["code_reference"], x["code_critere"]) for x in lire_csv("referentiel_73_preuves.csv")})
    neufs = 0
    for x in att:
        d = PIECES.joinpath(*x)
        neufs += not d.is_dir()
        d.mkdir(parents=True, exist_ok=True)
    for d in (CONTRIB, TRAVAIL, VERSIONS):
        d.mkdir(parents=True, exist_ok=True)
    return len(att), neufs


def manques() -> list[str]:
    out = [f"livrable absent : {p.relative_to(PROJET).as_posix()}" for p in (*FICHIERS.values(), MODELE_PARTENAIRE) if not p.is_file()]
    if sys.version_info[:2] != (3, 12):
        out.append(f"Python 3.12 attendu, version utilisée : {sys.version_info.major}.{sys.version_info.minor}")
    out += [f"bibliothèque absente : {n} (installer requirements.txt)" for n in ("openpyxl", "docx", "pptx", "pymupdf", "matplotlib", "yaml", "win32com") if importlib.util.find_spec(n) is None]
    if SOURCES is None:
        out.append("Suggested_Work absent : la production fonctionne, mais la comparaison des sources ne sera pas exécutée")
    if not (DONNEES / "saisies.json").exists():
        out.append("donnees/saisies.json absent : il sera recréé à partir des cellules jaunes des classeurs")
    return out


if __name__ == "__main__":
    n, neufs = dossiers()
    print(f"{n} dossiers de dépôt présents, dont {neufs} créés maintenant.")
    for x in manques():
        print("  À savoir :", x)
