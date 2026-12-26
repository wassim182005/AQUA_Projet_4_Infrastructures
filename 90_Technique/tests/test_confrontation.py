# -*- coding: utf-8 -*-
"""Résultat commun : rien sans contribution partenaire recevable. Python et Excel sont comparés sur les mêmes cas."""
from __future__ import annotations

import copy
import shutil
import sys
import tempfile
from datetime import datetime
from fractions import Fraction
from pathlib import Path

from outils import Bilan, jour, seances

import g_confrontation
import partenaire as pt
import xl
from commun import TRAVAIL
from modele import Modele
from saisies import Saisies

T = Bilan("Confrontation")
s = Saisies()
s.valeurs = {}
m = Modele(s)
D0, D1, D2 = jour(10), jour(5), jour(2)
FIC = {pt.NOM: "Équipe fictive B", pt.MEMBRES: "Fictif Un ; Fictif Deux", pt.DATE_C: D0, pt.VERSION: "V1", pt.DEMARCHE: "Visite fictive", pt.RELU: "Relecteur Fictif", pt.DATE_R: D1}


def part(c: str, note=None, cat=None) -> dict:
    return {"Note partenaire": m.base[c]["note"] if note is None else note, "Catégorie partenaire": cat or m.base[c]["categorie"], "Constat partenaire": "Constat fictif", "Source partenaire": "Compte rendu fictif", pt.C_VERS: "V1"}


def dec(note, exam, cat=None) -> dict:
    return {"Décision motivée": "Motif fictif", "Autorité": "Les deux équipes fictives", "Date de décision": D2, "Note retenue": note, "Catégorie retenue": cat, pt.C_EXAM: exam}


def complet() -> dict:
    """Cas positif : notes différentes sur un code sur trois, zéros valides, catégories en désaccord tranchées."""
    v, cats = {}, list(m.poids)
    for i, c in enumerate(m.codes):
        n = m.base[c]["note"]
        p = 0 if i % 12 == 0 else (n + 1) % 6 if i % 3 == 0 else n
        cat = cats[(cats.index(m.base[c]["categorie"]) + 1) % 12] if i % 10 == 0 else m.base[c]["categorie"]
        r = 0 if i % 24 == 0 else p if i % 2 else n
        v[c] = {**part(c, p, cat), **dec(r, p, m.base[c]["categorie"] if i % 10 == 0 and i % 20 else cat if i % 10 == 0 else None)}
    return v


def attendu(v: dict) -> dict:
    """Second calcul, sans calcul.py : moyenne pondérée des notes retenues, puis moyennes simples."""
    w, crit = {c["intitule"]: c["poids"] for c in m.categories}, {}
    for r in m.ref:
        x = v[r["code_preuve"]]
        k = x["Catégorie retenue"] or m.base[r["code_preuve"]]["categorie"]
        crit.setdefault((r["code_champ"], r["code_reference"], r["code_critere"]), []).append((w[k], Fraction(str(x["Note retenue"]))))
    moy = lambda l: sum(l) / len(l)
    sc = {k: sum(a * n for a, n in l) / (5 * sum(a for a, _ in l)) for k, l in crit.items()}
    refs = {(a, b): moy([x for (f, g_, _), x in sc.items() if (f, g_) == (a, b)]) for a, b, _ in sc}
    ch = {a: moy([x for (f, _), x in refs.items() if f == a]) for a, _ in refs}
    return {**{k[2]: float(x) for k, x in sc.items()}, **{k[1]: float(x) for k, x in refs.items()}, **{k: float(x) for k, x in ch.items()}, "I": float(moy(list(ch.values())))}


def etat(fic: dict, con: dict, mat: dict | None = None, pro: dict | None = None) -> dict:
    j = lambda d: {k: {c: ({"date": y.strftime("%Y-%m-%d")} if isinstance(y, datetime) else y) for c, y in x.items() if y is not None} for k, x in d.items()}
    s.valeurs = {"confrontation": {"Équipe_partenaire": j({k: {"Valeur": v} for k, v in fic.items()}), "Confrontation": j(con), "Matrice_globale": j(mat or {}), "Processus_partenaire": j(pro or {})}}
    return pt.evaluer(m, s)


SEUL = {c: dec(m.base[c]["note"], None) for c in m.codes}
PLEIN = complet()
sans = lambda v, c, **k: {**v, c: {**v[c], **k}}
LIB = {"note": "Note partenaire", "cat": "Catégorie partenaire", "con": "Constat partenaire", "src": "Source partenaire", "ver": pt.C_VERS, "mot": "Décision motivée", "aut": "Autorité", "dat": "Date de décision", "ret": "Note retenue", "cre": "Catégorie retenue", "exa": pt.C_EXAM}
un = lambda c, **k: sans(PLEIN, c, **{LIB[a]: b for a, b in k.items()})
NR, NF = pt.NON_RECEVABLE, "Décision incomplète : "
X, Y = "I1111", "I1112"  # premier code : note 0 et catégorie en désaccord ; deuxième code : accord simple
LP = NR + "ligne partenaire à compléter ("
# nom, fiche, lignes, décisions recevables, (code observé, statut)
CAS = [
    ("aucune saisie", {}, {}, 0, (X, pt.ATTENDUE)),
    ("73 décisions, aucune contribution (cas de l’audit)", {}, SEUL, 0, (X, NR + "équipe partenaire non identifiée")),
    ("73 décisions, équipe nommée, aucune ligne", FIC, SEUL, 0, (X, NR + "aucune contribution sur ce code")),
    ("contribution non relue", {k: v for k, v in FIC.items() if k not in (pt.RELU, pt.DATE_R)}, PLEIN, 0, (X, NR + "contribution non relue")),
    ("version absente de la fiche", {**FIC, pt.VERSION: "  "}, PLEIN, 0, (X, NR + "version du document à préciser")),
    ("identité factice", {**FIC, pt.NOM: "à compléter"}, PLEIN, 0, (X, NR + "équipe partenaire non identifiée")),
    ("notre propre équipe", {**FIC, pt.NOM: "Notre équipe"}, PLEIN, 0, (X, NR + "équipe partenaire non identifiée")),
    ("relecture antérieure à la contribution", {**FIC, pt.DATE_R: jour(12)}, PLEIN, 0, (X, NR + "date de relecture à préciser")),
    ("contribution complète", FIC, PLEIN, 73, (X, pt.DECIDEE)),
    ("72 sur 73", FIC, {k: v for k, v in PLEIN.items() if k != "I5228"}, 72, ("I5228", pt.ATTENDUE)),
    ("contribution partielle, sans décision", FIC, {c: part(c) for c in m.codes[:13]}, 0, (X, pt.A_ARBITRER)),
    ("notes identiques, sans décision", FIC, {c: part(c) for c in m.codes}, 0, (X, pt.A_ARBITRER)),
    ("note partenaire manquante", FIC, un(Y, note=""), 72, (Y, LP + "note)")),
    ("note hors échelle", FIC, un(Y, note=7), 72, (Y, LP + "note)")),
    ("note écrite en texte", FIC, un(Y, note="quatre"), 72, (Y, LP + "note)")),
    ("catégorie partenaire inconnue", FIC, un(Y, cat="Photocopie"), 72, (Y, LP + "catégorie)")),
    ("constat vide", FIC, un(Y, con="   "), 72, (Y, LP + "constat)")),
    ("source factice", FIC, un(Y, src="???"), 72, (Y, LP + "source)")),
    ("autre version sur une ligne", FIC, un(Y, ver="V0"), 72, (Y, LP + "version)")),
    ("motif absent", FIC, un(Y, mot=None), 72, (Y, NF + "motif")),
    ("autorité factice", FIC, un(Y, aut="à compléter"), 72, (Y, NF + "autorité")),
    ("date future", FIC, un(Y, dat=jour(-3)), 72, (Y, NF + "date")),
    ("décision antérieure à la contribution", FIC, un(Y, dat=jour(20)), 72, (Y, NF + "date")),
    ("date en texte", FIC, un(Y, dat="demain"), 72, (Y, NF + "date")),
    ("note retenue hors échelle", FIC, un(Y, ret=-1), 72, (Y, NF + "note retenue")),
    ("note partenaire changée après la décision", FIC, un(Y, note=2), 72, (Y, NF + "note partenaire examinée")),
    ("désaccord de catégorie non tranché", FIC, un(X, cre=None), 72, (X, NF + "catégorie retenue")),
    ("catégorie retenue inconnue", FIC, un(Y, cre="Autre chose"), 72, (Y, NF + "catégorie retenue")),
    ("zéro retenu", FIC, un(Y, ret=0), 73, (Y, pt.DECIDEE)),
]


def python() -> None:
    for nom, fic, con, n, (c, st) in CAS:
        e = etat(fic, con)
        T(f"{nom} [recevables]", e["decidees"], n)
        T(f"{nom} [statut]", e["lignes"][c]["statut"], st)
        T(f"{nom} [domaine commun]", e["commun"]["I"] is not None, n == 73)
        T(f"{nom} [jamais déclaré consolidé]", e["consolidee"], False)
    e, a = etat(FIC, PLEIN), attendu(PLEIN)
    for k, x in a.items():
        T(f"cas positif, {k}", float(e["commun"][k]), x)
    T("score de notre équipe inchangé", float(m.score("I", True)), 0.5785764907135875)
    p = etat(FIC, {c: part(c) for c in m.codes[:13]})
    T("contribution partielle dite partielle", ("partielle" in p["libelle"], p["cle"], p["complete"]), (True, "partielle", False))
    T("score partenaire du seul champ couvert", (p["scores_partenaire"]["I1"] is not None, p["scores_partenaire"]["I2"], p["scores_partenaire"]["I"]), (True, None, None))

    # critères et processus : jamais communs sans la seconde équipe
    k = m.criteres[0]
    L = {"Lecture partenaire": "Partiel", "Lecture commune": "Partiel", "Décidée par": "Les deux équipes fictives", "Date": D2}
    T("lecture commune sans contribution", etat({}, {}, {k: L})["criteres"][k]["statut"], NR + "équipe partenaire non identifiée")
    T("lecture commune, lignes partenaire incomplètes", etat(FIC, {}, {k: L})["criteres"][k]["statut"], NR + "contribution partenaire incomplète")
    T("lecture commune recevable", etat(FIC, PLEIN, {k: L})["criteres"][k]["commune"], "Partiel")
    T("lecture commune hors liste", etat(FIC, PLEIN, {k: {**L, "Lecture commune": "Bon"}})["criteres"][k]["commune"], None)
    E = {pt.C_PRO[0]: "Observation fictive", pt.C_PRO[2]: "Réponse fictive", "Décidée par": "Les deux équipes fictives", "Date": D2}
    T("réponse commune sans contribution", etat({}, {}, None, {"E1": E})["etapes"]["E1"]["reponse"], None)
    T("réponse commune recevable", etat(FIC, {}, None, {"E1": E})["etapes"]["E1"]["reponse"], "Réponse fictive")

    # une donnée changée après enregistrement rend la décision caduque ; un nouveau passage ne la rétablit pas
    etat(FIC, PLEIN, {k: L}, {"E1": E})
    pt.enregistrer(m, s)
    T("après enregistrement", pt.evaluer(m, s)["decidees"], 73)
    ref = copy.deepcopy(s.valeurs)
    for nom, champ, val, st in (("constat", "Constat partenaire", "Autre constat fictif", LP + "nouvelle relecture)"), ("catégorie", "Catégorie partenaire", "Autre document", LP + "nouvelle relecture)")):
        s.valeurs = copy.deepcopy(ref)
        s.valeurs["confrontation"]["Confrontation"][Y][champ] = val
        pt.enregistrer(m, s)
        T(f"{nom} partenaire modifié", pt.evaluer(m, s)["lignes"][Y]["statut"], st)
        s.valeurs["confrontation"]["Équipe_partenaire"][pt.DATE_R]["Valeur"] = {"date": D2.strftime("%Y-%m-%d")}
        pt.enregistrer(m, s)
        T(f"{nom} partenaire modifié, puis relu", pt.evaluer(m, s)["lignes"][Y]["statut"], pt.PERIMEE if champ != "Catégorie partenaire" else NF + "catégorie retenue")
    s.valeurs = copy.deepcopy(ref)
    s.valeurs["confrontation"]["Confrontation"][Y]["Catégorie retenue"] = "Autre document"
    T("catégorie retenue changée : décision nouvelle, score recalculé", (pt.evaluer(m, s)["decidees"], pt.evaluer(m, s)["commun"]["I"] != e["commun"]["I"]), (73, True))
    base = m.notre[Y]["note"]
    m.notre[Y]["note"] = base - 0.5
    T("notre note corrigée après la décision", pt.evaluer(m, _avec(ref))["lignes"][Y]["statut"], pt.PERIMEE)
    m.notre[Y]["note"] = base
    r = copy.deepcopy(ref)
    r["confrontation"]["Matrice_globale"][k]["Lecture partenaire"] = "Manquant"
    r["confrontation"]["Processus_partenaire"]["E1"][pt.C_PRO[1]] = "Correction fictive ajoutée"
    q = pt.evaluer(m, _avec(r))
    T("lecture et réponse caduques", (q["criteres"][k]["statut"], q["etapes"]["E1"]["statut"]), (pt.PERIMEE, pt.PERIMEE))


def _avec(v: dict) -> Saisies:
    x = Saisies()
    x.valeurs = v
    return x


def excel() -> None:
    dossier = Path(tempfile.mkdtemp(prefix="confrontation_", dir=TRAVAIL.mkdir(parents=True, exist_ok=True) or TRAVAIL))
    p = dossier / "C.xlsx"
    s.valeurs = {}
    m.lier(s)
    wb = g_confrontation.generer(m, s)
    con, fic, bil, mat, pro = (wb[x] for x in ("Confrontation", "Équipe_partenaire", "Bilan", "Matrice_globale", "Processus_partenaire"))
    col = {c.value: c.column_letter for c in con[6]}
    ligne = {con.cell(r, 1).value: r for r in range(7, 80)}
    rub = {fic.cell(r, 1).value: r for r in range(1, 20)}
    niv = {bil.cell(r, 2).value: r for r in range(1, 60) if bil.cell(r, 2).value in {*m.references, *m.parents.values(), "I"}}
    b = next(r for r in range(1, 40) if bil.cell(r, 1).value == "Décisions communes recevables")
    xl.enregistrer(wb, p)
    T("cellules citées par l’audit", (col["Note partenaire"], col["Source partenaire"], col["Décision motivée"], col["Note retenue"], niv["I"]), ("I", "L", "Q", "T", 36))
    fin = col[pt.C_SCR[-1]]
    vider = [("Confrontation", "I7:L79", None), ("Confrontation", "Q7:U79", None), ("Confrontation", f"X7:{fin}79", None), ("Équipe_partenaire", f"B{rub[pt.FICHE[0]]}:B{rub[pt.DATE_R]}", None), ("Matrice_globale", "G6:J27", None)]

    def blocs(con_: dict, cols: list[str]) -> list:
        """Une plage par colonne : beaucoup plus rapide que cellule par cellule."""
        from outils import excel as x_
        return [("Confrontation", f"{col[c]}7:{col[c]}79", tuple((x_(con_.get(k, {}).get(c)),) for k in m.codes)) for c in cols]

    cols = [*pt.C_PART, *pt.C_DEC, pt.C_VERS, pt.C_EXAM]
    etapes = []
    for nom, f, c, n, (k, st) in CAS:
        w = vider + [("Équipe_partenaire", f"B{rub[a]}", v) for a, v in f.items()] + blocs(c, cols)
        etapes.append((w, [("Bilan", f"B{b}"), ("Confrontation", f"{col['Statut']}{ligne[k]}"), ("Bilan", f"E{niv['I']}"), ("Bilan", f"C{niv['I']}"), ("Bilan", f"B{b - 3}")]))
    crit = [("Matrice_globale", f"L{r}") for r in range(6, 28)]
    k_plein = next(i for i, x in enumerate(CAS) if x[0] == "contribution complète")
    etapes[k_plein][1].extend(crit + [("Bilan", f"E{r}") for r in niv.values()])
    # valeurs enregistrées par le script, puis constat modifié dans Excel
    etat(FIC, PLEIN)
    pt.enregistrer(m, s)
    sig = s.valeurs["confrontation"]["Confrontation"]
    w = vider + [("Équipe_partenaire", f"B{rub[a]}", v) for a, v in FIC.items()] + blocs(PLEIN, cols) + blocs(sig, pt.C_SCR)
    lire = [("Bilan", f"B{b}"), ("Confrontation", f"{col['Statut']}{ligne[Y]}"), ("Bilan", f"E{niv['I']}")]
    etapes += [(w, lire), ([("Confrontation", f"{col['Constat partenaire']}{ligne[Y]}", "Autre constat fictif")], lire), ([("Équipe_partenaire", f"B{rub[pt.DATE_R]}", D2)], lire),
               (vider + [("Matrice_globale", "G6", "Partiel"), ("Matrice_globale", "H6", "Partiel"), ("Matrice_globale", "I6", "Notre équipe seule"), ("Matrice_globale", "J6", D2), ("Points_à_arbitrer", "H6", "Accord fictif"), ("Points_à_arbitrer", "I6", "Notre équipe seule"), ("Points_à_arbitrer", "J6", D2)], [("Matrice_globale", "K6"), ("Points_à_arbitrer", "K6")])]
    R = seances(p, etapes)
    for (nom, f, c, n, (k, st)), r in zip(CAS, R):
        T(f"Excel, {nom}", (r[0], r[1]), (n, st))
        T(f"Excel, {nom} [domaine]", isinstance(r[2], float), n == 73)
        T(f"Excel, {nom} [notre score]", r[3], 0.5785764907135875)
        if n < 73:
            T(f"Excel, {nom} [progression affichée]", r[2], f"Indéterminé ({n}/73)")
    a, r = attendu(PLEIN), R[k_plein]
    T("Excel, cas positif, domaine", r[2], a["I"])
    for k, x in zip([*m.criteres, *niv], r[5:]):
        T(f"Excel, cas positif, {k}", x, a[k])
    T("Excel, décisions enregistrées", (R[-4][0], R[-4][1]), (73, pt.DECIDEE))
    T("Excel, constat modifié", (R[-3][0], R[-3][1], R[-3][2]), (72, LP + "nouvelle relecture)", "Indéterminé (72/73)"))
    T("Excel, constat modifié puis relu", (R[-2][0], R[-2][1], R[-2][2]), (72, pt.PERIMEE, "Indéterminé (72/73)"))
    T("Excel, une seule équipe ne décide ni critère ni point", R[-1], [NR + "équipe partenaire non identifiée"] * 2)
    shutil.rmtree(dossier, ignore_errors=True)


if __name__ == "__main__":
    python()
    excel()
    sys.exit(T.fin())
