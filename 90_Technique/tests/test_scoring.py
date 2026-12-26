# -*- coding: utf-8 -*-
"""Second calcul complet, reconstruit depuis la grille de l'enseignant et le classeur remis par l'équipe, sans utiliser calcul.py.

Compare les 73 contributions et les 40 scores du classeur livré, les quatre documents qui portent les 73 codes, puis refait les essais dans Excel.
"""
from __future__ import annotations

import re
import sys
from fractions import Fraction as F

import openpyxl
import pymupdf

from outils import Bilan, jour, seances

from commun import DONNEES, FICHIERS, SOURCES, norme_cat, sha256
from modele import Modele

T = Bilan("Scoring recalculé")
SCO, GRILLE = FICHIERS["scoring"], None
CH = ["I1", "I2", "I3", "I4", "I5"]


def hierarchie() -> dict[str, tuple]:
    """projet4!A1:J73, sans en-tête : une cellule vide reprend la valeur du dessus."""
    ws = openpyxl.load_workbook(SOURCES / "Detailed_Work_By_Teacher" / "DetailInfrastructure.xlsx", data_only=True)["projet4"]
    out, cour = {}, [None] * 4
    for l in ws.iter_rows(min_row=1, max_row=73, max_col=10, values_only=True):
        for j, k in enumerate((0, 2, 4, 6)):
            if l[k]:
                cour[j] = str(l[k]).strip()
                cour[j + 1:] = [None] * (3 - j)
        T(f"ligne complète {l[8]}", None not in cour and str(l[8]).strip() not in out)
        out[str(l[8]).strip()] = (*cour, str(l[9]).strip())
    return out


def poids() -> dict[str, int]:
    """Les douze poids, lus dans ModeleScoring.pdf, page 3."""
    with pymupdf.open(SOURCES / "Detailed_Work_By_Teacher" / "ModeleScoring.pdf") as d:
        t = d[2].get_text()
    return {norme_cat(b): int(c) for _, b, c in re.findall(r"^(\d{1,2}) ([^\d\n]+?) \n(\d{1,2}) ?$", t, re.M)}


def calcul(h: dict, w: dict, notes: dict) -> tuple[dict, dict]:
    """notes : code -> (note ou None, catégorie). Renvoie les contributions et les scores des quatre niveaux."""
    contrib, sc = {}, {}
    for k in dict.fromkeys(x[3] for x in h.values()):
        l = [c for c in h if h[c][3] == k]
        tot = sum(w[norme_cat(notes[c][1])] for c in l)
        for c in l:
            n = notes[c][0]
            contrib[c] = None if n is None else F(w[norme_cat(notes[c][1])], tot) * F(str(n)) / 5
        sc[k] = None if None in [contrib[c] for c in l] else sum(contrib[c] for c in l)
    for niv in (2, 1, 0):  # référence, champ, domaine
        for p in dict.fromkeys(x[niv] for x in h.values()):
            v = [sc[e] for e in dict.fromkeys(x[niv + 1] for x in h.values() if x[niv] == p)]
            sc[p] = None if None in v else sum(v, F(0)) / len(v)
    return contrib, sc


def feuille(k: str, nom: str, cle: str) -> dict[str, dict]:
    ws = openpyxl.load_workbook(FICHIERS[k], data_only=True)[nom]
    for r in range(1, 12):
        tete = [c.value for c in ws[r]]
        if cle in tete:
            j = tete.index(cle)
            return {str(l[j]).strip(): {**dict(zip(tete, l)), "_l": i} for i, l in enumerate(ws.iter_rows(min_row=r + 1, values_only=True), r + 1) if l[j]}
    raise ValueError(f"{nom} : {cle} introuvable")


proche = lambda a, b: isinstance(a, (int, float)) and b is not None and abs(a - float(b)) < 1e-8


def main() -> None:
    if SOURCES is None:
        T("Suggested_Work présent", False)
        return
    h, w = hierarchie(), poids()
    T("73 codes distincts", len(h), 73)
    T("domaine, champs, références, critères", tuple(len({x[j] for x in h.values()}) for j in range(4)), (1, 5, 12, 22))
    T("preuves par champ", [sum(x[1] == c for x in h.values()) for c in CH], [13, 14, 13, 14, 19])
    T("I512 sous I52", h["I5121"][2:4], ("I52", "I512"))
    T("I1112 unique", sum(c == "I1112" for c in h), 1)
    T("douze poids", len(w), 12)
    # classeur de l'équipe, apparié par code
    ws = openpyxl.load_workbook(SOURCES / "Suggested_First_Delivrable" / "DetailInfrastructure_Finalise (1).xlsx", data_only=True)["projet4"]
    eq = {str(l[8]).strip(): l for l in ws.iter_rows(min_row=2, max_row=74, values_only=True) if l[8]}
    T("mêmes codes dans le classeur de l’équipe", set(eq), set(h))
    alias = {"contrat": "contratconvention", "enquete": "enquetequestionnaire", "autre": "autredocument"}
    base = {c: (eq[c][13], next(k for k in w if k in (norme_cat(eq[c][10]), alias.get(norme_cat(eq[c][10]))))) for c in h}
    T("poids du classeur de l’équipe", [c for c in h if eq[c][11] != w[base[c][1]]], [])
    con, sc = calcul(h, w, base)
    T("40 scores", len(sc), 40)
    T("base : domaine", float(sc["I"]), 0.5785764907135875)
    T("base : champs", [round(100 * float(sc[c]), 2) for c in CH], [65.09, 60.0, 60.0, 40.0, 64.19])
    T("base : écart à 70 %", round(100 * float(sc["I"]) - 70, 2), -12.14)
    T("base : seul I522 atteint la cible", [k for k in sc if len(k) == 4 and sc[k] >= F(7, 10)], ["I522"])
    T("exemple de l’enseignant", F(8, 78) * F(1, 5) + F(30, 78) * F(3, 5) + F(40, 78) * F(4, 5), F(258, 390))
    T("base immuable", sha256(DONNEES / "base_initiale.csv"), (DONNEES / "base_initiale.sha256").read_text(encoding="utf-8").split()[0])

    # état livré : base et corrections acceptées
    m = Modele()
    T("base du projet identique au classeur reçu", [c for c in h if (m.base[c]["note"], norme_cat(m.base[c]["categorie"])) != base[c]], [])
    con2, sc2 = calcul(h, w, {c: (m.notre[c]["note"], m.notre[c]["categorie"]) for c in h})
    d, sy = feuille("scoring", "Détail_73_preuves", "Code"), feuille("scoring", "Synthèse", "Code")
    ci = next(k for k in next(iter(d.values())) if str(k).startswith("Contribution"))
    T("73 contributions du classeur à 1e-8", [c for c in h if not (proche(d[c][ci], con2[c]) or con2[c] is None and not isinstance(d[c][ci], (int, float)))], [])
    T("40 scores du classeur à 1e-8", [k for k in sc2 if not (proche(sy[k]["Score"], sc2[k]) or sc2[k] is None and not isinstance(sy[k]["Score"], (int, float)))], [])
    T("hiérarchie du classeur", [c for c in h if (d[c]["Champ"], d[c]["Référence"], d[c]["Critère"]) != h[c][1:4]], [])
    import calcul as cal
    for v, n in ((0, 1), (F(20, 100) - F(1, 10**9), 1), (F(20, 100), 2), (F(45, 100) - F(1, 10**9), 2), (F(45, 100), 3), (F(70, 100) - F(1, 10**9), 3), (F(70, 100), 4), (F(88, 100) - F(1, 10**9), 4), (F(88, 100), 5), (1, 5)):
        T(f"seuil {float(v)}", cal.niveau(v)[0], n)

    # les 73 lignes dans les quatre documents
    r, co = feuille("registre", "Registre", "Code de preuve"), feuille("confrontation", "Confrontation", "Code de preuve")
    T("codes du registre", set(r), set(h))
    T("codes de la confrontation", set(co), set(h))
    note = lambda x: next(v for k, v in x.items() if str(k).lower().startswith(("notre note", "note")))
    T("notes du registre et de la confrontation", [c for c in h if m.notre[c]["note"] not in (note(r[c]), None) or m.notre[c]["note"] not in (note(co[c]), None)], [])
    import docx
    doc = docx.Document(FICHIERS["rapport_docx"])
    vus = {}
    for t in doc.tables:
        for l in t.rows:
            cel = [re.sub(r"[\s\u00a0\u202f]+", " ", c.text).strip() for c in l.cells]
            k = re.match(r"I\d{4}\b", cel[0])
            if k:
                vus.setdefault(k[0], []).append(cel)
    T("annexe du rapport : 73 codes", set(vus) >= set(h), True)
    T("annexe du rapport : notes", [c for c in h if m.notre[c]["note"] is not None and not any(re.search(rf"(?<!\d){str(m.notre[c]['note']).replace('.', ',')}(?: ?/ ?5)?(?!\d)", " | ".join(l[1:])) for l in vus.get(c, []))], [])

    # Excel : I1122 portée à 5, puis à 0, puis vidée, sur la base sans correction
    wb = openpyxl.load_workbook(SCO)
    wc, w0 = wb["Corrections"], wb["Base_initiale"]
    lb = next(c for l in w0.iter_rows() for c in l if c.value == "I1122").row
    vider = [("Corrections", f"{c}7:{c}46", None) for c in ("B", "C", "E", "F", "G", "H", "I", "J")]
    corr = lambda n: vider + [("Corrections", f"{c}7", v) for c, v in (("B", "I1122"), ("C", "Note"), ("E", n), ("F", "essai fictif"), ("G", "essai fictif"), ("H", "Auteur Fictif"), ("I", jour(1)), ("J", "Acceptée"))]
    K = ["I112", "I11", *CH, "I"]
    lire = [("Synthèse", f"H{sy[k]['_l']}") for k in K]
    lus = seances(SCO, [(vider, lire), (corr(5), lire), (corr(0), lire), (vider + [("Base_initiale", f"D{lb}", None)], lire)])
    for nom, n, x in zip(("base", "note 5", "note 0", "note absente"), (4, 5, 0, None), lus):
        a = calcul(h, w, {**base, "I1122": (n, base["I1122"][1])})[1]
        T(f"Excel, {nom}", [k for k, v in zip(K, x) if not (proche(v, a[k]) if a[k] is not None else isinstance(v, str))], [])
    T("Excel, note 5 : valeurs annoncées", [round(100 * lus[1][i], 2) for i in (0, 1, 2, 7)], [74.55, 67.27, 66.91, 58.22])
    T("Excel, note 5 : I2 à I5 inchangés", lus[1][3:7], lus[0][3:7])
    T("Excel, note 0 : domaine", round(100 * lus[2][7], 2), 56.40)
    T("Excel, note absente : chaîne incomplète", [isinstance(v, str) for v in lus[3]], [True, True, True, False, False, False, False, True])
    print(f"  Second calcul de la base : domaine {float(sc['I'])!r} ; champs " + ", ".join(f"{c} {100 * float(sc[c]):.2f} %" for c in CH))


if __name__ == "__main__":
    main()
    sys.exit(T.fin())
