# -*- coding: utf-8 -*-
"""Scoring_RNAQES.xlsx : base initiale, corrections, détail des 73 preuves, synthèse à quatre niveaux, contrôles."""
from __future__ import annotations

from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
from openpyxl.chart.shapes import GraphicalProperties
from openpyxl.chart.text import RichText
from openpyxl.drawing.line import LineProperties
from openpyxl.drawing.text import CharacterProperties, Paragraph, ParagraphProperties
from openpyxl.workbook.defined_name import DefinedName

import calcul
import pieces as pc
import xl
from blocs import appreciation_domaine
from commun import COUL, FICHIERS, lire_csv
from modele import EXISTENCE, Modele
from xl import L

F = "scoring"
NB_CORR = 40
CHAMPS_CORR = ["Code de preuve", "Objet", "Nouvelle valeur", "Justification", "Pièce ou source", "Auteur", "Date", "Statut"]
CSV_CORR = {"Code de preuve": "code_preuve", "Objet": "objet", "Nouvelle valeur": "nouvelle_valeur", "Justification": "justification",
            "Pièce ou source": "piece", "Auteur": "auteur", "Date": "date", "Statut": "statut"}


def generer(m: Modele, s) -> "openpyxl.Workbook":
    s.reinitialiser(F)
    wb = xl.classeur("Scoring RNAQES — Domaine I, Infrastructures", "Livrable 1 : calcul des scores")
    n = len(m.codes)
    # ------------------------------------------------------------------ positions fixes
    B0, D0, S0, C0 = 5, 6, 6, 6            # lignes d'en-tête : Base, Détail, Synthèse, Corrections
    b1, b2 = B0 + 1, B0 + n
    d1, d2 = D0 + 1, D0 + n
    c1, c2 = C0 + 1, C0 + NB_CORR

    def rng(f, col, a, b):
        return f"'{f}'!${col}${a}:${col}${b}"

    # ------------------------------------------------------------------ Synthèse (créée d'abord pour l'ordre des onglets)
    synt, _ = xl.feuille(wb, "Synthèse", "Synthèse des scores : domaine, champs, références et critères",
                         ["Scores calculés depuis la feuille « Détail_73_preuves », sans arrondi intermédiaire. L’écart est le score moins la cible de l’équipe (70 %), en points de pourcentage.",
                          "Le niveau indicatif découle du seul score. La condition qualitative du niveau exige des pièces : elle n’est pas démontrée à ce jour."],
                         [10, 7, 31, 8, 10, 9, 11, 10, 10, 9, 15, 22, 48], "petrole", 13)
    graph, _ = xl.feuille(wb, "Graphique", "Scores des cinq champs et cible de 70 %",
                          ["Source : feuille Synthèse. Une valeur « Incomplet » n’est pas tracée."], [12, 48, 14, 14], "petrole", 4)
    det, _ = xl.feuille(wb, "Détail_73_preuves", "Détail des 73 preuves et calcul des contributions",
                        ["Wi = wi / somme des poids du critère. Ci = Wi × (Ni / 5). Le score d’un critère est la somme de ses contributions Ci.",
                         "Les notes et catégories initiales viennent de la feuille « Base_initiale ». Une correction s’enregistre dans « Corrections » et remonte jusqu’au domaine."],
                        [8, 10, 9, 34, 9, 46, 21, 21, 8, 10, 12, 9, 10, 9, 12, 13, 24, 18, 11], "petrole", 19)
    corr, _ = xl.feuille(wb, "Corrections", "Corrections documentées",
                         ["Une ligne par correction. Elle n’est appliquée que si le statut est « Acceptée » et si la justification, l’auteur et la date sont remplis. La valeur initiale reste dans la base.",
                          "Objet « Note » : valeur de 0 à 5, ou ND pour suspendre une note qui ne peut pas être défendue. Objet « Catégorie » : intitulé exact de la feuille Paramètres."],
                         [6, 13, 12, 16, 22, 44, 30, 22, 13, 13, 30, 18], "accent", 12)
    par, _ = xl.feuille(wb, "Paramètres", "Paramètres du calcul",
                        ["Grille de poids : proposition de l’enseignant, non officielle (ModeleScoring.pdf, p. 3). Seuils : document « Seuils de maturité » du 10 décembre 2026, dits estimatifs."],
                        [32, 14, 34, 24, 70], "gris", 5)
    base, _ = xl.feuille(wb, "Base_initiale", "Base initiale reçue (27 octobre 2026)",
                         ["Notes et catégories du classeur de l’équipe, conservées sans modification. Feuille protégée sans mot de passe : toute évolution passe par la feuille « Corrections »."],
                         [13, 26, 30, 13, 26], "gris", 5)
    ctl, _ = xl.feuille(wb, "Contrôles", "Contrôles du calcul",
                        ["Comparaison des formules du classeur avec un second calcul indépendant, réalisé en fractions exactes par le script calcul.py. Tolérance : 0,00000001 en fraction."],
                        [6, 60, 20, 20, 14, 4, 12, 20, 20, 16], "gris", 10)

    # ------------------------------------------------------------------ Paramètres
    P0 = 5
    xl.entete(par, P0, ["Catégorie de preuve", "Poids wi", "Variante dans le classeur reçu", "Preuves de la base"])
    for i, c in enumerate(m.categories, P0 + 1):
        xl.ecrire(par, i, 1, c["intitule"], gras=True)
        xl.ecrire(par, i, 2, c["poids"], centre=True)
        xl.ecrire(par, i, 3, ", ".join(c["variantes"]) or "Identique")
        xl.ecrire(par, i, 4, f"=COUNTIF({rng('Base_initiale', 'C', b1, b2)},A{i})", centre=True)
    p1, p2 = P0 + 1, P0 + len(m.categories)
    r = p2 + 1
    xl.ecrire(par, r, 1, "Total", gras=True, remplissage="clair")
    xl.ecrire(par, r, 2, "", remplissage="clair")
    xl.ecrire(par, r, 3, "", remplissage="clair")
    xl.ecrire(par, r, 4, f"=SUM(D{p1}:D{p2})", centre=True, gras=True, remplissage="clair")
    rc = r + 2
    xl.ecrire(par, rc, 1, "Cible de l’équipe", gras=True)
    xl.ecrire(par, rc, 2, float(m.par["cible"]), xl.PCT, centre=True)
    xl.ecrire(par, rc, 3, "Fixée par l’équipe, non par l’enseignant")
    rs = rc + 2
    xl.entete(par, rs, ["Nom du niveau", "Niveau", "Borne basse incluse", "Borne haute", "Condition qualitative à examiner"])
    for i, (bas, haut, num, nom, cond) in enumerate(calcul.SEUILS, rs + 1):
        xl.ecrire(par, i, 1, nom, gras=True)
        xl.ecrire(par, i, 2, num, centre=True)
        xl.ecrire(par, i, 3, float(bas), xl.PCT0, centre=True)
        xl.ecrire(par, i, 4, float(haut), '0\\ %" exclu"' if num < 5 else '0\\ %" inclus"', centre=True)
        xl.ecrire(par, i, 5, cond)
    for nom, ref in {"cat_noms": rng("Paramètres", "A", p1, p2), "cat_poids": rng("Paramètres", "B", p1, p2), "cible": f"'Paramètres'!$B${rc}",
                     "seuil_bas": rng("Paramètres", "C", rs + 1, rs + 5), "seuil_nom": rng("Paramètres", "A", rs + 1, rs + 5),
                     "liste_codes": rng("Base_initiale", "A", b1, b2)}.items():
        wb.defined_names[nom] = DefinedName(nom, attr_text=ref)
    xl.finir(par)

    # ------------------------------------------------------------------ Base initiale
    recu = {x["code_preuve"]: x for x in lire_csv("base_initiale.csv")}
    xl.entete(base, B0, ["Code de preuve", "Catégorie reçue", "Catégorie, intitulé complet", "Note reçue sur 5", "Ligne du classeur reçu"])
    for i, c in enumerate(m.codes, b1):
        x = recu[c]
        xl.ecrire(base, i, 1, c, gras=True)
        xl.ecrire(base, i, 2, x["categorie_recue"])
        xl.ecrire(base, i, 3, x["categorie"])
        xl.ecrire(base, i, 4, int(x["note"]), "0", centre=True)
        xl.ecrire(base, i, 5, f"projet4, ligne {x['ligne_classeur_equipe']}")
    xl.liste(base, f"C{b1}:C{b2}", "=cat_noms", bloquant=True)
    xl.valider(base, f"D{b1}:D{b2}", "decimal", 0, 5, "Note de 0 à 5.")
    base.protection.sheet = True
    base.protection.autoFilter = base.protection.sort = base.protection.formatColumns = False
    xl.finir(base, B0, 1, f"A{B0}:E{b2}", paysage=False)

    # ------------------------------------------------------------------ Corrections
    xl.entete(corr, C0, ["N°", "Code de preuve", "Objet", "Valeur initiale", "Nouvelle valeur", "Justification", "Pièce ou source", "Auteur", "Date", "Statut", "Contrôle", "Clé technique"], 30)
    s.declarer(F, "Corrections", CHAMPS_CORR)
    existantes = lire_csv("corrections_documentees.csv")
    for k in range(NB_CORR):
        i = c1 + k
        v = existantes[k] if k < len(existantes) else {}
        xl.ecrire(corr, i, 1, k + 1, centre=True, couleur="gris")
        for col, nom in ((2, "Code de preuve"), (3, "Objet"), (5, "Nouvelle valeur"), (6, "Justification"), (7, "Pièce ou source"), (8, "Auteur"), (9, "Date"), (10, "Statut")):
            x = v.get(CSV_CORR[nom]) or None
            if nom == "Nouvelle valeur" and x and v.get("objet") == "Note" and x != "ND":
                x = float(str(x).replace(",", "."))
            if nom == "Date" and x:
                from datetime import datetime
                x = datetime.strptime(x, "%Y-%m-%d")
            xl.ecrire(corr, i, col, x, xl.DATE if nom == "Date" else None, saisie=True)
        xl.ecrire(corr, i, 4, f'=IF(OR(B{i}="",COUNTIF(liste_codes,B{i})=0),"",IF(C{i}="Note",INDEX({rng("Base_initiale", "D", b1, b2)},MATCH(B{i},liste_codes,0)),IF(C{i}="Catégorie",INDEX({rng("Base_initiale", "C", b1, b2)},MATCH(B{i},liste_codes,0)),"")))')
        ok = f'IF(OR(F{i}="",H{i}="",I{i}=""),"Justification, auteur ou date à compléter",IF(J{i}="Acceptée","Appliquée",IF(J{i}="Refusée","Refusée","En attente de décision")))'
        xl.ecrire(corr, i, 11, f'=IF(COUNTA(B{i}:C{i},E{i}:J{i})=0,"",IF(COUNTIF(liste_codes,B{i})=0,"Code inconnu",IF(AND(C{i}<>"Note",C{i}<>"Catégorie"),"Objet à choisir",IF(E{i}="","Nouvelle valeur manquante",IF(C{i}="Note",IF(E{i}="ND",{ok},IF(ISNUMBER(E{i}),IF(AND(E{i}>=0,E{i}<=5),{ok},"Note hors de 0 à 5"),"Note hors de 0 à 5")),IF(COUNTIF(cat_noms,E{i})=0,"Catégorie inconnue",{ok}))))))')
        xl.ecrire(corr, i, 12, f'=IF(K{i}="Appliquée",B{i}&"|"&C{i},"")', couleur="gris")
    xl.liste(corr, f"B{c1}:B{c2}", "=liste_codes", "Code de preuve de I1111 à I5228.")
    xl.liste(corr, f"C{c1}:C{c2}", ["Note", "Catégorie"])
    xl.valider(corr, f"I{c1}:I{c2}", "date", "DATE(2026,1,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    xl.liste(corr, f"J{c1}:J{c2}", ["Proposée", "Acceptée", "Refusée"], "Seul le statut « Acceptée » modifie le calcul.")
    xl.regle(corr, f"K{c1}:K{c2}", f'K{c1}="Appliquée"', "DDEFD9")
    xl.regle(corr, f"K{c1}:K{c2}", f'AND(K{c1}<>"",K{c1}<>"Appliquée",K{c1}<>"Refusée",K{c1}<>"En attente de décision")', "F3B7B2")
    xl.finir(corr, C0, 2, f"A{C0}:L{c2}")

    # ------------------------------------------------------------------ Détail
    xl.bandeau(det, D0 - 1, [("Référentiel", 1, 6), ("Catégorie et poids", 7, 11), ("Note", 12, 15), ("Résultat", 16, 16), ("Qualité de l’information", 17, 19)])
    xl.entete(det, D0, ["Champ", "Référence", "Critère", "Libellé du critère", "Code", "Libellé exact de la preuve", "Catégorie initiale", "Catégorie retenue", "Poids wi", "Somme des poids", "Poids normalisé Wi",
                        "Note initiale", "Note corrigée", "Note retenue Ni", "Appréciation Ni / 5", "Contribution Ci", "Existence de la preuve", "Contrôle de la ligne", "Arbitrage"], 44)
    arb = {}
    for a in m.arbitrages:
        for c in a["codes"]:
            if c in m.refx:
                arb.setdefault(c, []).append(a["id"])
    cle = rng("Corrections", "L", c1, c2)
    val = rng("Corrections", "E", c1, c2)
    for i, c in enumerate(m.codes, d1):
        x = m.refx[c]
        for col, v in ((1, x["code_champ"]), (2, x["code_reference"]), (3, x["code_critere"]), (4, x["libelle_critere"].strip()), (6, x["libelle_preuve"].strip())):
            xl.ecrire(det, i, col, v, brut=True)
        xl.ecrire(det, i, 5, c, gras=True)
        bi = f"MATCH($E{i},liste_codes,0)"
        xl.ecrire(det, i, 7, f"=INDEX({rng('Base_initiale', 'C', b1, b2)},{bi})")
        xl.ecrire(det, i, 8, f'=IFERROR(LOOKUP(2,1/({cle}=$E{i}&"|Catégorie"),{val}),G{i})')
        xl.ecrire(det, i, 9, f'=IFERROR(INDEX(cat_poids,MATCH(H{i},cat_noms,0)),"Inconnue")', "0", centre=True)
        xl.ecrire(det, i, 10, f"=SUMIFS($I${d1}:$I${d2},$C${d1}:$C${d2},$C{i})", "0", centre=True)
        xl.ecrire(det, i, 11, f'=IF(AND(ISNUMBER(I{i}),J{i}>0),I{i}/J{i},"ND")', xl.PCT, centre=True)
        bn = f"INDEX({rng('Base_initiale', 'D', b1, b2)},{bi})"
        xl.ecrire(det, i, 12, f'=IF({bn}="","",{bn})', "General", centre=True)
        xl.ecrire(det, i, 13, f'=IFERROR(LOOKUP(2,1/({cle}=$E{i}&"|Note"),{val}),"")', "General", centre=True)
        xl.ecrire(det, i, 14, f'=IF(M{i}="ND","",IF(M{i}<>"",M{i},L{i}))', "General", centre=True, gras=True)
        xl.ecrire(det, i, 15, f'=IF(ISNUMBER(N{i}),N{i}/5,"ND")', xl.PCT0, centre=True)
        xl.ecrire(det, i, 16, f'=IF(AND(ISNUMBER(N{i}),ISNUMBER(K{i})),K{i}*N{i}/5,"ND")', xl.PCT, centre=True, gras=True)
        xl.ecrire(det, i, 17, EXISTENCE[m.fiches[c]["existence"]])
        xl.ecrire(det, i, 18, f'=IF(NOT(ISNUMBER(I{i})),"Catégorie inconnue",IF(NOT(ISNUMBER(N{i})),"Note manquante",IF(OR(N{i}<0,N{i}>5),"Note hors échelle",IF(OR(M{i}<>"",H{i}<>G{i}),"Corrigée","Base initiale"))))')
        xl.ecrire(det, i, 19, ", ".join(arb.get(c, [])))
        xl.hauteur(det, i, [(x["libelle_critere"], 34), (x["libelle_preuve"], 46), (m.base[c]["categorie"], 20), (EXISTENCE[m.fiches[c]["existence"]], 23)])
    xl.regle(det, f"R{d1}:R{d2}", f'R{d1}="Corrigée"', "FFF0C2")
    xl.regle(det, f"R{d1}:R{d2}", f'OR(R{d1}="Catégorie inconnue",R{d1}="Note manquante",R{d1}="Note hors échelle")', "F3B7B2")
    xl.finir(det, D0, 5, f"A{D0}:S{d2}", pages_large=2, col_repetees="A:E")

    # ------------------------------------------------------------------ Synthèse
    xl.entete(synt, S0, ["Niveau", "Code", "Intitulé", "Parent", "Preuves attendues", "Preuves notées", "Couverture", "Score", "Écart (points)", "Niveau indicatif", "Nom du niveau", "Condition qualitative", "Appréciation de l’équipe"], 32)
    CH = ["I1", "I2", "I3", "I4", "I5"]
    rows = {"I": S0 + 1}
    rows.update({c: S0 + 2 + i for i, c in enumerate(CH)})
    rows.update({c: S0 + 7 + i for i, c in enumerate(m.references)})
    rows.update({c: S0 + 19 + i for i, c in enumerate(m.criteres)})
    ch1, ch2, rf1, rf2, cr1, cr2 = S0 + 2, S0 + 6, S0 + 7, S0 + 18, S0 + 19, S0 + 40
    S = {g: lambda col, a=a, b=b: f"${col}${a}:${col}${b}" for g, a, b in (("ch", ch1, ch2), ("rf", rf1, rf2), ("cr", cr1, cr2))}

    def ligne(code, niveau, parent, attendues, notees, score, appreciation, condition, fondc=None):
        i = rows[code]
        gras = niveau in ("Domaine", "Champ")
        for col, v, f in ((1, niveau, None), (2, code, None), (3, "Domaine I — Infrastructures" if code == "I" else m.titre(code), None), (4, parent, None),
                          (5, attendues, "0"), (6, notees, "0"), (7, f"=IF(E{i}>0,F{i}/E{i},0)", xl.PCT0), (8, score, xl.PCT),
                          (9, f'=IF(ISNUMBER(H{i}),(H{i}-cible)*100,"ND")', xl.PTS), (10, f'=IF(ISNUMBER(H{i}),MATCH(ROUND(H{i},12),seuil_bas,1),"ND")', "0"),
                          (11, f'=IF(ISNUMBER(J{i}),INDEX(seuil_nom,J{i}),"Score incomplet")', None), (12, condition, None), (13, appreciation, None)):
            xl.ecrire(synt, i, col, v, f, gras=gras or col in (2, 8), centre=col in (5, 6, 7, 8, 9, 10), remplissage=fondc)
        xl.hauteur(synt, i, [(appreciation, 48), (condition, 22), (m.titre(code) if code != "I" else "", 31)])

    sc = lambda enfants, code_i: f'=IF(COUNTIFS({S[enfants]("D")},B{code_i},{S[enfants]("H")},"Incomplet")>0,"Incomplet",AVERAGEIFS({S[enfants]("H")},{S[enfants]("D")},B{code_i}))'
    so = lambda enfants, col, code_i: f"=SUMIFS({S[enfants](col)},{S[enfants]('D')},B{code_i})"
    just = {c for c, x in pc.par_code(m.pieces, m).items() if x["justifie"]}

    def cond_haut(c):
        l = m.preuves_de(c)
        n = sum(x in just for x in l)
        return "Non vérifiable : consultation non documentée" if not n else f"À apprécier : {n} {'code justifié' if n < 2 else 'codes justifiés'} sur {len(l)}"
    ligne("I", "Domaine", "—", so("ch", "E", rows["I"]), so("ch", "F", rows["I"]), sc("ch", rows["I"]),
          appreciation_domaine(m), cond_haut("I"), "clair")
    for c in CH:
        i = rows[c]
        ligne(c, "Champ", "I", so("rf", "E", i), so("rf", "F", i), sc("rf", i), m.struct["champs"][c]["appreciation"], cond_haut(c), "tres_clair")
    for c in m.references:
        i = rows[c]
        ligne(c, "Référence", m.parents[c], so("cr", "E", i), so("cr", "F", i), sc("cr", i), m.struct["references"][c]["appreciation"], cond_haut(c))
    dC, dN, dP = rng("Détail_73_preuves", "C", d1, d2), rng("Détail_73_preuves", "N", d1, d2), rng("Détail_73_preuves", "P", d1, d2)
    for c in m.criteres:
        i = rows[c]
        ligne(c, "Critère", m.parents[c], f"=COUNTIF({dC},B{i})", f"=SUMPRODUCT(({dC}=B{i})*ISNUMBER({dN}))",
              f'=IF(F{i}<E{i},"Incomplet",SUMIFS({dP},{dC},B{i}))', m.struct["criteres"][c]["appreciation"], m.struct["criteres"][c]["condition"])
    xl.regle(synt, f"H{S0 + 1}:H{cr2}", f'H{S0 + 1}="Incomplet"', "F3B7B2")
    xl.regle(synt, f"I{S0 + 1}:I{cr2}", f"AND(ISNUMBER(I{S0 + 1}),ROUND(I{S0 + 1},10)>=0)", "DDEFD9")
    xl.finir(synt, S0, 3, f"A{S0}:M{cr2}")

    # ------------------------------------------------------------------ Graphique
    xl.entete(graph, 4, ["Champ", "Intitulé", "Score", "Cible"])
    for k, c in enumerate(CH, 5):
        xl.ecrire(graph, k, 1, c, gras=True)
        xl.ecrire(graph, k, 2, m.titre(c))
        xl.ecrire(graph, k, 3, f"=IF(ISNUMBER('Synthèse'!H{rows[c]}),'Synthèse'!H{rows[c]},NA())", xl.PCT, centre=True)
        xl.ecrire(graph, k, 4, "=cible", xl.PCT, centre=True)
    ch = BarChart()
    ch.type, ch.height, ch.width = "col", 9.5, 19
    xl.sans_bord(ch)
    ch.roundedCorners = False
    ch.add_data(Reference(graph, min_col=3, min_row=4, max_row=9), titles_from_data=True)
    ch.set_categories(Reference(graph, min_col=1, min_row=5, max_row=9))
    ch.gapWidth = 70
    se = ch.series[0]
    se.graphicalProperties = GraphicalProperties(solidFill=COUL["petrole"], ln=LineProperties(noFill=True))
    se.dLbls = DataLabelList()
    se.dLbls.showVal, se.dLbls.showSerName, se.dLbls.showCatName, se.dLbls.showLegendKey, se.dLbls.numFmt = True, False, False, False, xl.PCT
    se.dLbls.position = "inEnd"  # sous le sommet de la barre : l'étiquette ne croise pas la ligne de cible
    se.dLbls.txPr = RichText(p=[Paragraph(pPr=ParagraphProperties(defRPr=CharacterProperties(sz=1100, b=True, solidFill="FFFFFF")), endParaRPr=CharacterProperties())])
    ln = LineChart()
    ln.add_data(Reference(graph, min_col=4, min_row=4, max_row=9), titles_from_data=True)
    ln.series[0].graphicalProperties = GraphicalProperties(ln=LineProperties(solidFill=COUL["accent"], w=22000, prstDash="dash"))
    ln.series[0].marker.symbol = "none"
    ln.series[0].smooth = False
    ch += ln
    ch.y_axis.scaling.min, ch.y_axis.scaling.max, ch.y_axis.number_format, ch.y_axis.majorUnit = 0, 1, xl.PCT0, 0.2
    ch.x_axis.delete = ch.y_axis.delete = False
    ch.y_axis.majorGridlines.spPr = GraphicalProperties(ln=LineProperties(solidFill=COUL["filet"], w=6000))
    ch.title = None
    ch.legend.position, ch.legend.overlay = "b", False
    graph.add_chart(ch, "A11")
    xl.finir(graph, zone="A1:H32", pages_haut=1)

    # ------------------------------------------------------------------ Contrôles
    K0 = 4
    xl.entete(ctl, K0, ["N°", "Contrôle", "Valeur obtenue", "Valeur attendue", "Résultat"])
    dE, dK, dI, dA, dB = (rng("Détail_73_preuves", x, d1, d2) for x in "EKIAB")
    bD = rng("Base_initiale", "D", b1, b2)
    sB = f"'Synthèse'!$B${cr1}:$B${cr2}"
    tests = [
        ("Codes de preuve uniques", f"=SUMPRODUCT(1/COUNTIF({dE},{dE}))", 73, "0"),
        ("Critères distincts", f"=SUMPRODUCT(1/COUNTIF({dC},{dC}))", 22, "0"),
        ("Références distinctes", f"=SUMPRODUCT(1/COUNTIF({dB},{dB}))", 12, "0"),
        ("Champs distincts", f"=SUMPRODUCT(1/COUNTIF({dA},{dA}))", 5, "0"),
        ("Critères dont les poids normalisés totalisent 100 %", f"=SUMPRODUCT(--(ABS(SUMIF({dC},{sB},{dK})-1)<0.000000000001))", 22, "0"),
        ("Preuves dont la catégorie est reconnue", f"=SUMPRODUCT(--ISNUMBER({dI}))", 73, "0"),
        ("Notes initiales égales à 2", f"=COUNTIF({bD},2)", 14, "0"),
        ("Notes initiales égales à 3", f"=COUNTIF({bD},3)", 47, "0"),
        ("Notes initiales égales à 4", f"=COUNTIF({bD},4)", 12, "0"),
        ("Somme des notes initiales (détecte une base modifiée)", f"=SUM({bD})", sum(p["note"] for p in m.base.values()), "0"),
        ("Exemple du modèle : poids 8, 30, 40 et notes 1, 3, 4 (le PDF affiche 66,14 %)", "=(8*1+30*3+40*4)/((8+30+40)*5)", 258 / 390, "0.000000\\ %"),
        ("Seuil 0 % : niveau", "=MATCH(0,seuil_bas,1)", 1, "0"), ("Seuil 20 % : niveau", "=MATCH(0.2,seuil_bas,1)", 2, "0"),
        ("Seuil 45 % : niveau", "=MATCH(0.45,seuil_bas,1)", 3, "0"), ("Seuil 70 % : niveau", "=MATCH(0.7,seuil_bas,1)", 4, "0"),
        ("Seuil 88 % : niveau", "=MATCH(0.88,seuil_bas,1)", 5, "0"), ("Seuil 100 % : niveau", "=MATCH(1,seuil_bas,1)", 5, "0"),
    ]
    for k, (t, f, att, fmt) in enumerate(tests, 1):
        i = K0 + k
        xl.ecrire(ctl, i, 1, k, centre=True)
        xl.ecrire(ctl, i, 2, t)
        xl.ecrire(ctl, i, 3, f, fmt, centre=True)
        xl.ecrire(ctl, i, 4, att, fmt, centre=True)
        xl.ecrire(ctl, i, 5, f'=IF(ABS(C{i}-D{i})<0.00000001,"Réussi","Échec")', centre=True, gras=True)
        xl.hauteur(ctl, i, [(t, 60)])
    # comparaison au second calcul, 40 agrégats
    xl.entete(ctl, K0, ["Code", "Classeur", "Second calcul", "Résultat"], col=7)
    tous = ["I", *CH, *m.references, *m.criteres]
    for k, c in enumerate(tous, 1):
        i = K0 + k
        v = m.score(c)
        xl.ecrire(ctl, i, 7, c, gras=True)
        xl.ecrire(ctl, i, 8, f"='Synthèse'!H{rows[c]}", "0.000000\\ %", centre=True)
        xl.ecrire(ctl, i, 9, float(v) if v is not None else "Incomplet", "0.000000\\ %", centre=True)
        xl.ecrire(ctl, i, 10, f'=IF(AND(ISNUMBER(H{i}),ISNUMBER(I{i})),IF(ABS(H{i}-I{i})<0.00000001,"Réussi","À régénérer"),IF(H{i}=I{i},"Réussi","À régénérer"))', centre=True, gras=True)
    fin = K0 + len(tous)
    i = K0 + len(tests) + 2
    xl.ecrire(ctl, i, 2, "Bilan des contrôles", gras=True, remplissage="clair")
    xl.ecrire(ctl, i, 3, f'=COUNTIF(E{K0 + 1}:E{K0 + len(tests)},"Réussi")+COUNTIF(J{K0 + 1}:J{fin},"Réussi")', "0", centre=True, gras=True, remplissage="clair")
    xl.ecrire(ctl, i, 4, len(tests) + len(tous), "0", centre=True, gras=True, remplissage="clair")
    xl.ecrire(ctl, i, 5, f'=IF(C{i}=D{i},"Réussi","À examiner")', centre=True, gras=True, remplissage="clair")
    xl.ecrire(ctl, i + 1, 2, "« À régénérer » apparaît après une correction : relancez les scripts pour mettre à jour le second calcul et les documents.", bordure=False, couleur="gris", italique=True)
    ctl.row_dimensions[i + 1].height = 42
    for pl in (f"E{K0 + 1}:E{i}", f"J{K0 + 1}:J{fin}"):
        a = pl.split(":")[0]
        xl.regle(ctl, pl, f'{a}="Réussi"', "DDEFD9")
        xl.regle(ctl, pl, f'OR({a}="Échec",{a}="À régénérer",{a}="À examiner")', "F3B7B2")
    xl.finir(ctl, K0, pages_haut=1)

    xl.lisez_moi(wb, "Scoring RNAQES du domaine I", "Calculer les scores des 22 critères, 12 références, 5 champs et du domaine à partir des 73 preuves notées par l’équipe.",
                 ["Résultat de notre équipe. Le score commun aux deux équipes n’est pas établi."],
                 [("Synthèse", "Scores, écarts à la cible, niveaux indicatifs et appréciations aux quatre niveaux. Filtrez la colonne « Niveau »."),
                  ("Graphique", "Comparaison des cinq champs avec la cible de 70 %."),
                  ("Détail_73_preuves", "Poids, poids normalisé, note et contribution de chaque preuve."),
                  ("Corrections", "Seule feuille à remplir : une correction justifiée se propage jusqu’au domaine."),
                  ("Paramètres", "Douze catégories de preuve et leurs poids, cible, seuils de maturité."),
                  ("Base_initiale", "Notes et catégories reçues le 27 octobre 2026, non modifiables."),
                  ("Contrôles", "Vérifications automatiques et comparaison avec un second calcul indépendant.")],
                 ["Lisez la feuille Synthèse, puis filtrez Détail_73_preuves par critère pour comprendre un score.",
                  "Pour changer une note, ajoutez une ligne dans Corrections avec sa justification, son auteur, sa date et le statut « Acceptée ».",
                  "Une note manquante bloque le score du critère et de ses parents, qui affichent « Incomplet ». Un zéro est une note valide.",
                  "Relancez ensuite la génération pour mettre à jour les rapports (voir 90_Technique/REGENERER.md)."],
                 exemple=(["Code de preuve", "Objet", "Nouvelle valeur", "Justification", "Auteur", "Date", "Statut"],
                          ["I1122", "Note", "3", "Questionnaire consulté : il ne couvre qu’un service", "Nom Prénom", "05/01/2027", "Acceptée"]))
    return wb


def importer_corrections(s) -> int:
    """Reporte dans le CSV maître les corrections saisies dans le classeur."""
    from commun import ecrire_csv
    lignes = s.lignes(F, "Corrections")
    if not lignes and F not in s.valeurs:
        return 0
    base = {b["code_preuve"]: b for b in lire_csv("base_initiale.csv")}
    out = []
    for k, x in enumerate(lignes, 1):
        code, objet = str(x.get("Code de preuve", "")).strip(), str(x.get("Objet", "")).strip()
        b = base.get(code, {})
        d = x.get("Date")
        nv = x.get("Nouvelle valeur", "")
        nv = format(nv, "g") if isinstance(nv, (int, float)) else str(nv).strip()
        out.append({"numero": k, "code_preuve": code, "objet": objet, "ancienne_valeur": b.get("note" if objet == "Note" else "categorie", ""),
                    "nouvelle_valeur": nv, "justification": x.get("Justification", ""), "piece": x.get("Pièce ou source", ""), "auteur": x.get("Auteur", ""),
                    "date": d.strftime("%Y-%m-%d") if hasattr(d, "strftime") else (d or ""), "statut": x.get("Statut", "")})
    ecrire_csv("corrections_documentees.csv", out, ["numero", "code_preuve", "objet", "ancienne_valeur", "nouvelle_valeur", "justification", "piece", "auteur", "date", "statut"])
    return len(out)


if __name__ == "__main__":
    from saisies import Saisies
    s = Saisies()
    m = Modele()
    wb = generer(m, s)
    xl.enregistrer(wb, FICHIERS[F])
    print("écrit :", FICHIERS[F])
