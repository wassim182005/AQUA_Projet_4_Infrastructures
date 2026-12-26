# -*- coding: utf-8 -*-
"""Socle partagé : chemins, paramètres, chargement des données, mise en forme française."""
from __future__ import annotations

import csv
import hashlib
import json
import re
from datetime import date, datetime
from pathlib import Path

import yaml

# --------------------------------------------------------------------------- chemins
SCRIPTS = Path(__file__).resolve().parent
TECH = SCRIPTS.parent
PROJET = TECH.parent
DONNEES = TECH / "donnees"
TRAVAIL = TECH / "_travail"
VERSIONS = TECH / "versions"


def trouver_racine(depart: Path = PROJET) -> Path | None:
    """Remonte jusqu'au répertoire qui contient Suggested_Work (None s'il est absent)."""
    for p in [depart, *depart.parents]:
        if (p / "Suggested_Work").is_dir():
            return p
    return None


RACINE = trouver_racine()
SOURCES = (RACINE / "Suggested_Work") if RACINE else None

# --------------------------------------------------------------------------- arborescence livrée
L1 = PROJET / "01_Travail_equipe" / "01_Premiere_remise" / "L1_Diagnostic"
L2 = PROJET / "01_Travail_equipe" / "01_Premiere_remise" / "L2_Repertoire_preuves"
PIECES = L2 / "Pieces"
L3 = PROJET / "01_Travail_equipe" / "02_L3_Processus"
L4 = PROJET / "01_Travail_equipe" / "03_L4_Risques_et_KPI"
L5 = PROJET / "01_Travail_equipe" / "04_L5_Actions"
S1 = PROJET / "02_Consolidation" / "01_Seance_1"
S2 = PROJET / "02_Consolidation" / "02_Seance_2"
ENQ = PROJET / "02_Consolidation" / "03_Enquete_et_validation"
CONTRIB = ENQ / "Contributions_partenaire"
SRC_COMMUN = PROJET / "02_Consolidation" / "04_Source_rapport_commun"
REMISE = PROJET / "03_Remise_commune_L3"
PILOTAGE = PROJET / "04_Pilotage"

FICHIERS = {
    "index": PROJET / "00_LIRE_EN_PREMIER.md",
    "l1_docx": L1 / "Rapport_diagnostic_ecarts.docx",
    "l1_pdf": L1 / "Rapport_diagnostic_ecarts.pdf",
    "scoring": L1 / "Scoring_RNAQES.xlsx",
    "registre": L2 / "Registre_preuves.xlsx",
    "guide_depot": L2 / "Guide_depot_et_acces.md",
    "sipoc_docx": L3 / "Fiche_SIPOC.docx",
    "sipoc_pdf": L3 / "Fiche_SIPOC.pdf",
    "carto_pptx": L3 / "Cartographie_processus.pptx",
    "carto_pdf": L3 / "Cartographie_processus.pdf",
    "risques": L4 / "Risques_et_indicateurs.xlsx",
    "risques_pdf": L4 / "Carte_risques_et_tableau_de_bord.pdf",
    "pac": L5 / "PAC_equipe.xlsx",
    "pac_pdf": L5 / "Plan_actions_propose.pdf",
    "confrontation": S1 / "Confrontation_et_matrice_globale.xlsx",
    "global_docx": S1 / "Diagnostic_global_domaine.docx",
    "global_pdf": S1 / "Diagnostic_global_domaine.pdf",
    "carto_c_pptx": S2 / "Cartographie_consolidee.pptx",
    "carto_c_pdf": S2 / "Cartographie_consolidee.pdf",
    "fiches_docx": S2 / "Fiches_processus.docx",
    "fiches_pdf": S2 / "Fiches_processus.pdf",
    "pac_global": S2 / "PAC_global.xlsx",
    "guide": ENQ / "Guide_entretiens_et_verifications.xlsx",
    "pv": ENQ / "Revue_du_processus_et_PV.docx",
    "rapport_docx": SRC_COMMUN / "Rapport_commun_Infrastructures.docx",
    "rapport_pdf": REMISE / "Rapport_commun_Infrastructures.pdf",
    "presentation": REMISE / "Presentation_commune_Infrastructures.pptx",
    "pilotage": PILOTAGE / "Sources_exigences_et_arbitrages.xlsx",
    "points": PILOTAGE / "Points_a_confirmer.md",
    "regenerer": TECH / "REGENERER.md",
    "controles": TECH / "Controles.md",
}
MODELE_PARTENAIRE = CONTRIB / "Modele_contribution_partenaire.xlsx"

# --------------------------------------------------------------------------- charte
COUL = {
    "encre": "17414F",      # titres, en-têtes de tableau
    "petrole": "2F7A8C",    # couleur principale des données
    "clair": "E6EFF2",      # fonds de bandeau
    "tres_clair": "F4F8F9",
    "accent": "C4651B",     # mise en avant, cible
    "accent_clair": "FBEDE1",
    "gris": "5A6670",       # texte secondaire
    "gris_clair": "C9D3D7",
    "filet": "D5DDE0",
    "texte": "1F2A30",
    "blanc": "FFFFFF",
    "saisie": "FFF9DB",     # cellules à remplir
}
# Statuts : la couleur accompagne toujours un libellé
STATUT_COUL = {
    "Faible": "DDEFD9", "Modéré": "FFF0C2", "Élevé": "FAD7B5", "Critique": "F3B7B2",
    "P1": "F3B7B2", "P2": "FFF0C2", "P3": "DDEFD9",
}
POLICE = "Calibri"

# --------------------------------------------------------------------------- lecture des données


def lire_yaml(nom: str):
    with open(DONNEES / nom, encoding="utf-8") as f:
        return yaml.safe_load(f)


def lire_csv(nom: str) -> list[dict]:
    with open(DONNEES / nom, encoding="utf-8-sig", newline="") as f:
        return list(csv.DictReader(f, delimiter=";"))


def ecrire_csv(nom: str, lignes: list[dict], champs: list[str]) -> Path:
    p = DONNEES / nom
    with open(p, "w", encoding="utf-8-sig", newline="") as f:
        w = csv.DictWriter(f, fieldnames=champs, delimiter=";")
        w.writeheader()
        w.writerows(lignes)
    return p


def lire_json(p: Path, defaut=None):
    if not p.exists():
        return defaut
    return json.loads(p.read_text(encoding="utf-8"))


def norme_cat(t: str) -> str:
    """Intitulé de catégorie réduit à ses lettres, sans accent : sert à rapprocher deux documents."""
    import unicodedata
    return "".join(c for c in unicodedata.normalize("NFD", str(t).lower()) if c.isalpha() and not unicodedata.combining(c))


def empreinte_code() -> str:
    """Empreinte des programmes, des essais et des données maîtresses : elle date un résultat d'essai."""
    l = [*SCRIPTS.glob("*.py"), *(TECH / "tests").glob("*.py"), *DONNEES.glob("*.yaml"), DONNEES / "base_initiale.csv", DONNEES / "referentiel_73_preuves.csv"]
    return hashlib.sha256("".join(f"{p.name}:{sha256(p)}" for p in sorted(l, key=lambda p: (p.parent.name, p.name))).encode("utf-8")).hexdigest()


def ecrire_json(p: Path, obj) -> None:
    p.parent.mkdir(parents=True, exist_ok=True)
    p.write_text(json.dumps(obj, ensure_ascii=False, indent=1, sort_keys=False), encoding="utf-8")


def sha256(p: Path) -> str:
    h = hashlib.sha256()
    with open(p, "rb") as f:
        for bloc in iter(lambda: f.read(1 << 20), b""):
            h.update(bloc)
    return h.hexdigest()


# --------------------------------------------------------------------------- mise en forme
NBSP = "\u00a0"
MOIS = ["janvier", "février", "mars", "avril", "mai", "juin", "juillet", "août",
        "septembre", "octobre", "novembre", "décembre"]


def fr(t: str) -> str:
    """Espaces insécables de la typographie française."""
    if not isinstance(t, str):
        return t
    t = re.sub(r" ([:;?!»%])", NBSP + r"\1", t)
    t = re.sub(r"« ", "«" + NBSP, t)
    t = re.sub(r"(\d) (points?|codes?|critères?|champs?|références?|pièces?|jours?|m²|preuves?|mois)\b",
               r"\1" + NBSP + r"\2", t)
    t = re.sub(r"\b(n°|p\.|Tableau|Figure|Annexe|T0) (\d|_|[A-F]\b)", r"\1" + NBSP + r"\2", t)
    return t


def nb(x: float, dec: int = 2) -> str:
    return f"{x:.{dec}f}".replace(".", ",")


def pct(x: float | None, dec: int = 2) -> str:
    """Fraction vers pourcentage français : 0.5786 -> 57,86 %"""
    return "Incomplet" if x is None else nb(100 * x, dec) + NBSP + "%"


def pts(x: float | None, dec: int = 2) -> str:
    """Écart signé en points de pourcentage (fraction en entrée)."""
    if x is None:
        return "ND"
    v = 100 * x
    s = "+" if v > 0 else ("−" if v < 0 else "")
    return s + nb(abs(v), dec)


def date_fr(d: date | str) -> str:
    if isinstance(d, str):
        d = datetime.strptime(d, "%Y-%m-%d").date()
    j = "1er" if d.day == 1 else str(d.day)
    return f"{j} {MOIS[d.month - 1]} {d.year}"


# --------------------------------------------------------------------------- paramètres du projet
class Parametres(dict):
    @property
    def groupe(self) -> str:
        n = str(self.get("numero_groupe") or "").strip()
        return f"Groupe n° {n}" if n else "Groupe n° ____"


def parametres() -> Parametres:
    return Parametres(lire_yaml("parametres.yaml"))
