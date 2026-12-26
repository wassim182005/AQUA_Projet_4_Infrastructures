# -*- coding: utf-8 -*-
"""Indicateurs et plan d'actions : dépendances, mesures connues, ND, zéro et saisie manquante. Python et Excel sont comparés."""
from __future__ import annotations

import copy
import shutil
import sys
import tempfile
from pathlib import Path

import openpyxl

from outils import Bilan, jour, seances

import g_pac
import g_risques
import mesures as me
import xl
from commun import TRAVAIL
from modele import Modele
from saisies import Saisies

T = Bilan("Indicateurs et actions")
s = Saisies()
s.valeurs = {}
m = Modele(s)
D1, D2 = jour(9), jour(3)


def python() -> None:
    # graphe des dépendances
    T("graphe livré", me.boucles(m.actions), [])
    A = {a["id"]: a for a in m.actions}
    T("PAC-15 après PAC-14", (A["PAC-14"]["fin"], A["PAC-15"]["debut"] >= A["PAC-14"]["fin"]), (45, True))
    T("PAC-19 après PAC-15", (A["PAC-15"]["fin"], A["PAC-19"]["debut"] >= A["PAC-15"]["fin"]), (90, True))

    def casse(i, **k):
        l = copy.deepcopy(m.actions)
        next(a for a in l if a["id"] == i).update(k)
        return me.boucles(l)
    T("ancien début de PAC-15 détecté", casse("PAC-15", debut=30), ["PAC-15 commence à J30, avant la fin de PAC-14 (J45)"])
    T("ancien début de PAC-19 détecté", casse("PAC-19", debut=60), ["PAC-19 commence à J60, avant la fin de PAC-15 (J90)"])
    T("prédécesseur inconnu", casse("PAC-19", dependances=["PAC-99"]), ["PAC-19 : prédécesseur inconnu PAC-99"])
    T("fin avant début", casse("PAC-01", fin=0)[0], "PAC-01 : la fin ne suit pas le début")
    T("circuit détecté", any("boucle" in x for x in casse("PAC-14", dependances=["PAC-19"])), True)
    # mesures
    for nom, n, d, v in (("ordinaire", 18, 20, 0.9), ("zéro mesuré", 0, 12, 0.0), ("dénominateur nul", 5, 0, None), ("dénominateur absent", 5, None, None), ("numérateur absent", None, 5, None), ("négatif", -1, 5, None), ("texte", "3", 5, None), ("booléen", True, 5, None)):
        T(f"rapport {nom}", me.rapport(n, d), v)
    T("toutes les actions ont une mesure", [a["id"] for a in m.actions if not (m.real[a["id"]]["libelle_num"] and m.real[a["id"]]["libelle_den"] and m.real[a["id"]]["cible"])], [])
    T("PAC-19 mesure les pièces localisées", (A["PAC-19"]["mesure"]["kpi"], "K19" in A["PAC-19"]["kpi"], "K14" in A["PAC-15"]["kpi"]), ("K19", True, True))
    T("PAC-12 mesure les décisions exécutées", (A["PAC-12"]["mesure"]["kpi"], m.kx["K20"]["denominateur"]), ("K20", "Décisions échues pendant la période"))
    T("indicateurs sans mesure : ND", [k["id"] for k in m.kpi if k["type"] != "calcul" and m.kval[k["id"]]["valeur"] is not None], [])
    T("K03 part du registre", (m.kval["K03"]["num"], m.kval["K03"]["den"], m.kval["K03"]["valeur"]), (0, 73, 0.0))


J = lambda x: {"date": x.strftime("%Y-%m-%d")}
MES = [k["id"] for k in m.kpi if k["type"] == "mesure"]


def saisie(journal: list, dem: list, pac: dict) -> dict:
    return {"risques": {"Journal_mesures": [{k: v for k, v in zip(("Indicateur", "Date de mesure", "Numérateur", "Dénominateur", "Pièce source"), l) if v is not None} for l in journal],
                        "Extrait_demandes": [{k: v for k, v in zip(("Date d’enregistrement", "Date de clôture", "Résultat noté", "Visa de contrôle"), l) if v is not None} for l in dem]},
            "pac": {me.FEUILLE: {i: {k: v for k, v in zip(me.C_MES, l) if v is not None} for i, l in pac.items()}}}


CAS = [
    ("aucune saisie", [], [], {}),
    ("valeurs connues", [(k, J(D1), 3, 4, "Source fictive") for k in MES], [(J(jour(30)), J(jour(28)), "Oui", "Oui"), (J(jour(30)), J(jour(25)), "Oui", "Non"), (J(jour(30)), J(jour(1)), "Oui", "Oui"), (J(jour(5)), None, None, None)],
     {"PAC-01": (12, 12, J(D2), "Tableau fictif"), "PAC-05": (6, 12, J(D2), "Tableau fictif")}),
    ("zéro et dénominateur nul", [("K19", J(D1), 0, 8, "Source fictive"), ("K20", J(D1), 0, 0, "Source fictive"), ("K14", J(D1), 9, 10, "Source fictive"), ("K14", J(D2), 5, 10, "Source fictive")], [],
     {"PAC-01": (0, 12, J(D2), "Tableau fictif"), "PAC-05": (0, 0, J(D2), "Tableau fictif")}),
    ("saisie incomplète ou factice", [("K19", J(D1), None, 8, "Source fictive"), ("K20", None, 4, 5, "Source fictive"), ("K14", J(D1), -2, 10, "Source fictive")], [],
     {"PAC-01": (12, 12, None, "Tableau fictif"), "PAC-05": (6, 12, J(D2), "à compléter")}),
]
LUS = {"aucune saisie": {"K19": None, "PAC-19": "ND", "PAC-01": "ND"}, "valeurs connues": {"K19": 0.75, "K15": 5, "K16": 2 / 3, "PAC-01": "Réalisée", "PAC-05": "En cours", "PAC-19": "En cours"},
       "zéro et dénominateur nul": {"K19": 0.0, "K20": None, "K14": 0.5, "PAC-01": "En cours", "PAC-05": "ND", "PAC-19": "En cours", "PAC-12": "ND"}, "saisie incomplète ou factice": {"K19": None, "K20": None, "K14": None, "PAC-01": "ND", "PAC-05": "ND"}}


def excel() -> None:
    dossier = Path(tempfile.mkdtemp(prefix="mesures_", dir=TRAVAIL.mkdir(parents=True, exist_ok=True) or TRAVAIL))
    for i, (nom, *x) in enumerate(CAS):
        s.valeurs = saisie(*x)
        m.lier(s)
        for k, v in LUS[nom].items():
            T(f"{nom}, {k}", m.kval[k]["valeur"] if k[0] == "K" else m.real[k]["etat"], v)
        for cle in ("risques", "pac"):
            xl.enregistrer(g_risques.generer(m, s) if cle == "risques" else g_pac.generer(m, s, "pac"), dossier / f"{cle}{i}.xlsx")
        w1, w2 = (openpyxl.load_workbook(dossier / f"{c}{i}.xlsx", data_only=True) for c in ("risques", "pac"))
        tb = {r[0].value: r[3].value for r in w1["Tableau_de_bord"].iter_rows(min_row=6) if r[0].value}
        T(f"Excel, {nom} : 20 indicateurs", [k for k, v in m.kval.items() if not (tb[k] == "ND" if v["valeur"] is None else abs(tb[k] - v["valeur"]) < 1e-9)], [])
        T(f"Excel, {nom} : compte des mesures", next(r[3].value for r in w1["Tableau_de_bord"].iter_rows() if r[1].value == "Indicateurs mesurés"), m.mesures_connues)
        ms = {r[0].value: r for r in w2[me.FEUILLE].iter_rows(min_row=7) if r[0].value}
        T(f"Excel, {nom} : 20 actions", [a for a, r in m.real.items() if ms[a][11].value != r["etat"] or not (ms[a][10].value == "ND" if r["valeur"] is None else abs(ms[a][10].value - r["valeur"]) < 1e-9)], [])
        # aller et retour des saisies
        avant = copy.deepcopy(s.valeurs)
        s.recolter("risques", dossier / f"risques{i}.xlsx")
        s.recolter("pac", dossier / f"pac{i}.xlsx")
        T(f"{nom} : saisies relues à l’identique", (s.valeurs["risques"]["Journal_mesures"], s.valeurs["risques"]["Extrait_demandes"], s.valeurs["pac"][me.FEUILLE]), (avant["risques"]["Journal_mesures"], avant["risques"]["Extrait_demandes"], avant["pac"][me.FEUILLE]))
    # calendrier : T0 saisi dans une copie
    pac = openpyxl.load_workbook(dossier / "pac0.xlsx", data_only=True)["PAC"]
    lig = {r[0].value: r[0].row for r in pac.iter_rows(min_row=7) if r[0].value}
    r = seances(dossier / "pac0.xlsx", [([("Paramètres", "B6", None)], [("PAC", f"S{lig['PAC-15']}")]), ([("Paramètres", "B6", jour(0))], [("PAC", f"S{lig['PAC-15']}"), ("PAC", f"T{lig['PAC-14']}"), ("Paramètres", "B6")])])
    T("sans T0, délai en jours", r[0][0], "T0 + 45 j")
    T("avec T0, PAC-15 commence à la fin de PAC-14", (r[1][0] == r[1][1], (r[1][0] - r[1][2]).days), (True, 45))
    shutil.rmtree(dossier, ignore_errors=True)


if __name__ == "__main__":
    python()
    excel()
    sys.exit(T.fin())
