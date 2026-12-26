# -*- coding: utf-8 -*-
"""Risques_et_indicateurs.xlsx : échelles, registre calculé, cartes 5 x 5, dictionnaire des KPI, saisie des mesures, tableau de bord."""
from __future__ import annotations

from datetime import datetime

from openpyxl.styles import Alignment

import pieces as pc
import xl
from blocs import lettres
from commun import FICHIERS, STATUT_COUL
from modele import CHAMPS, Modele
from xl import plage

F = "risques"
NB_MES, NB_DEM = 200, 200
C_COTE = ["Probabilité", "Gravité", "Probabilité résiduelle", "Gravité résiduelle"]
C_JOUR = ["Indicateur", "Période", "Date de mesure", "Numérateur", "Dénominateur", "Pièce source", "Saisi par", "Remarque"]
C_DEM = ["N° de demande", "Date d’enregistrement", "Lieu", "Nature", "Priorité", "Date de clôture", "Résultat noté", "Visa de contrôle"]
CALC = {"K01", "K02", "K03", "K04"}
ETATS_KPI = {"Cible atteinte": "DDEFD9", "À suivre": "FFF0C2", "Alerte": "F3B7B2", "Cible à fixer": "E6EFF2", "ND": "E3E8EA"}


def fmt_kpi(k):
    return {"pct": xl.PCT, "nb1": "0.0", "jours": "0.0"}[k["format"]]


def generer(m: Modele, s):
    s.reinitialiser(F)
    cpt = m.cpt
    wb = xl.classeur("Risques et indicateurs — Domaine I, Infrastructures", "Livrable 4 : cartographie des risques et tableau des indicateurs")
    date_v = datetime.strptime(str(m.par["date_version"]), "%Y-%m-%d")
    nr, nk = len(m.risques), len(m.kpi)
    cible = str(m.par["cible"])
    plage_ids = lambda t: ", ".join(k["id"] for k in m.kpi if k["type"] == t)

    # ------------------------------------------------------------------ échelles
    ech, r = xl.feuille(wb, "Échelles", "Échelles de cotation et seuils de traitement",
                        ["Méthode proposée par l’équipe : aucune méthode n’est imposée par les consignes. Criticité = probabilité × gravité, sur 25.",
                         "La probabilité ne se déduit pas du score RNAQES. Elle suit les facteurs signalés et l’état connu des barrières."], [16, 20, 74, 12, 12], "gris", 5)
    a, b = xl.tableau(ech, r, [("Probabilité", "n", {"centre": True, "gras": True}), ("Degré", "nom", {"gras": True}), ("Règle de cotation", "sens")], m.ech["echelle_probabilite"])
    r = b + 2
    a, b = xl.tableau(ech, r, [("Gravité", "n", {"centre": True, "gras": True}), ("Degré", "nom", {"gras": True}), ("Règle de cotation", "sens")], m.ech["echelle_gravite"])
    r = b + 2
    s1, s2 = xl.tableau(ech, r, [("Criticité minimale", "min", {"centre": True, "gras": True}), ("Niveau", "nom", {"gras": True}), ("Traitement", "traitement"), ("Criticité maximale", "max", {"centre": True})], m.ech["seuils"])
    for i in range(s1, s2 + 1):
        ech.cell(i, 2).fill = xl.fond(STATUT_COUL[ech.cell(i, 2).value])
    xl.ecrire(ech, s2 + 1, 1, "Règle", gras=True)
    xl.ecrire(ech, s2 + 1, 2, "Gravité 5", gras=True)
    xl.ecrire(ech, s2 + 1, 3, m.ech["regle_gravite5"])
    r = s2 + 3
    xl.tableau(ech, r, [("Solidité", lambda x, _: x[0], {"gras": True}), ("", lambda x, _: ""), ("Ce que recouvre le terme", lambda x, _: x[1])], list(m.ech["echelle_solidite"].items()))
    xl.finir(ech, pages_haut=1)
    xl.ajuster(ech, 5)
    smin, snom, strt = plage("Échelles", "A", s1, s2), plage("Échelles", "B", s1, s2), plage("Échelles", "C", s1, s2)
    nivf = lambda c: f'=IF(ISNUMBER({c}),INDEX({snom},MATCH({c},{smin},1)),"")'

    # ------------------------------------------------------------------ registre des risques
    R0 = 6
    ra, rb = R0 + 1, R0 + nr
    reg, _ = xl.feuille(wb, "Registre_risques", "Registre des risques",
                        ["Cotations provisoires, fondées sur des traces secondaires : à revoir avec les acteurs. Les quatre cotations sont modifiables, la criticité et la carte se recalculent.",
                         "L’exposition résiduelle est une projection après mesures. Elle ne vaut que si l’hypothèse indiquée est vérifiée."],
                        [7, 26, 8, 22, 12, 8, 32, 32, 30, 28, 14, 11, 9, 10, 11, 30, 30, 26, 24, 32, 12, 12, 11, 10, 10, 11, 34], "petrole", 10)
    xl.bandeau(reg, R0 - 1, [("Risque", 1, 11), ("Exposition actuelle (provisoire)", 12, 18), ("Traitement", 19, 22), ("Exposition résiduelle projetée", 23, 27)])
    s.declarer(F, "Registre_risques", C_COTE, "N°", {x["id"]: dict(zip(C_COTE, (x["p0"], x["g0"], x["p_res0"], x["g_res0"]))) for x in m.risques})
    cote = {"saisie": True, "centre": True, "fmt": "0"}
    cols = [("N°", "id", {"gras": True}), ("Risque", "intitule", {"gras": True}), ("Champ", "champ", {"centre": True}), ("Codes concernés", lambda x, _: x["codes"] or "Tous les codes"), ("Écarts", "ecarts"), ("Étape", "etape", {"centre": True}),
            ("Cause plausible", "cause"), ("Événement redouté", "evenement"), ("Impacts possibles", "impacts"), ("Contrôles connus", "controles"), ("Solidité des informations", "solidite"),
            ("Probabilité", "p", cote), ("Gravité", "g", cote), ("Criticité", lambda x, i: f'=IF(AND(ISNUMBER(L{i}),ISNUMBER(M{i})),L{i}*M{i},"ND")', {"centre": True, "gras": True, "fmt": "0"}),
            ("Niveau", lambda x, i: nivf(f"N{i}"), {"centre": True, "gras": True}), ("Justification de la probabilité", "just_p"), ("Justification de la gravité", "just_g"),
            ("Délai de traitement", lambda x, i: f'=IF(ISNUMBER(N{i}),INDEX({strt},MATCH(N{i},{smin},1))&IF(M{i}=5," Gravité 5 : vérification sous 15 jours.",""),"")'),
            ("Propriétaire proposé", "proprietaire"), ("Mesures", "mesure"), ("Indicateurs", "kpi"), ("Actions", "actions"),
            ("Probabilité résiduelle", "p_res", cote), ("Gravité résiduelle", "g_res", cote),
            ("Criticité résiduelle", lambda x, i: f'=IF(AND(ISNUMBER(W{i}),ISNUMBER(X{i})),W{i}*X{i},"ND")', {"centre": True, "gras": True, "fmt": "0"}), ("Niveau résiduel", lambda x, i: nivf(f"Y{i}"), {"centre": True, "gras": True}),
            ("Hypothèse de la projection", "hypothese")]
    xl.tableau(reg, R0, cols, m.risques, 44)
    for c in "LMWX":
        xl.valider(reg, f"{c}{ra}:{c}{rb}", "whole", 1, 5, "Degré entier de 1 à 5 (voir Échelles).")
    for c in "OZ":
        xl.couleurs_statut(reg, f"{c}{ra}:{c}{rb}", ["Faible", "Modéré", "Élevé", "Critique"])
    xl.finir(reg, R0, 2, f"A{R0}:{xl.L(len(cols))}{rb}", pages_large=3, col_repetees="A:B")

    # ------------------------------------------------------------------ cartes
    car, _ = xl.feuille(wb, "Carte", "Carte des risques : probabilité × gravité",
                        ["Chaque case affiche les risques du registre. Le niveau est écrit dans la case : la couleur ne porte pas seule l’information.",
                         "La position résiduelle est une projection, sous réserve des hypothèses du registre."], [20, 21, 21, 21, 21, 21], "accent", 6)

    def grille(r0, titre, cp, cg):
        xl.ecrire(car, r0, 1, titre, gras=True, bordure=False, taille=13, couleur="encre", retour=False)
        r0 += 1
        xl.entete(car, r0, ["Probabilité  \\  Gravité", *[f"{g['n']} — {g['nom']}" for g in m.ech["echelle_gravite"]]], 22)
        for k, p in enumerate((5, 4, 3, 2, 1), r0 + 1):
            nom = next(e["nom"] for e in m.ech["echelle_probabilite"] if e["n"] == p)
            c = xl.ecrire(car, k, 1, f"{p} — {nom}", gras=True, remplissage="clair")
            c.alignment = Alignment(vertical="center", wrap_text=True)
            for g in range(1, 6):
                niv = m.niveau_risque(p * g)
                ids = "&".join(f"IF(AND('Registre_risques'!${cp}${i}={p},'Registre_risques'!${cg}${i}={g}),\"{x['id']} \",\"\")" for i, x in enumerate(m.risques, ra))
                c = xl.ecrire(car, k, g + 1, f'="{niv} ({p * g})"&CHAR(10)&TRIM({ids})', remplissage=STATUT_COUL[niv], gras=True, taille=11)
                c.alignment = Alignment(wrap_text=True, vertical="top", horizontal="left")
            car.row_dimensions[k].height = 50
        return r0 + 6

    fin = grille(5, "Exposition actuelle, cotation provisoire", "L", "M")
    fin = grille(fin + 1, "Exposition résiduelle projetée après mesures", "W", "X")
    xl.ecrire(car, fin + 1, 1, "Risques cotés", gras=True)
    xl.ecrire(car, fin + 1, 2, f"=COUNT({plage('Registre_risques', 'N', ra, rb)})", "0", centre=True)
    xl.ecrire(car, fin + 1, 3, "Risques à instruire", gras=True)
    xl.ecrire(car, fin + 1, 4, len(m.a_instruire), "0", centre=True)
    xl.entete(car, fin + 3, ["Légende", "", "", "", "", ""], 18)
    for k, x in enumerate(m.risques):
        i, c = fin + 4 + k % 5, 1 + 2 * (k // 5)
        xl.ecrire(car, i, c, f"{x['id']} — {x['court']}")
        xl.ecrire(car, i, c + 1, "")
        car.merge_cells(start_row=i, start_column=c, end_row=i, end_column=c + 1)
    xl.finir(car, zone=f"A1:F{fin + 8}", pages_haut=1, paysage=False)

    # ------------------------------------------------------------------ risques à instruire
    ins, r = xl.feuille(wb, "À_instruire", "Risques impossibles à coter aujourd’hui",
                        ["Ces risques ne reçoivent aucune cotation : l’information nécessaire manque. Ils ne figurent pas sur la carte."], [8, 9, 20, 36, 38, 44, 30], "accent", 7)
    xl.tableau(ins, r, [("N°", "id", {"gras": True}), ("Champ", "champ", {"centre": True}), ("Codes", lambda x, _: x["codes"] or "Aucun code précis"), ("Risque pressenti", "intitule", {"gras": True}), ("Information manquante", "manque"),
                        ("Pièce ou réponse à obtenir", "demande"), ("Interlocuteur proposé", "interlocuteur")], m.a_instruire)
    xl.finir(ins, r, 1)

    # ------------------------------------------------------------------ scores des critères (base des KPI calculables)
    sco, _ = xl.feuille(wb, "Scores_critères", "Scores des 22 critères utilisés par les indicateurs K01, K02 et K04",
                        ["Valeurs reprises du classeur Scoring_RNAQES.xlsx lors de la génération. Les moyennes sont recalculées ici, sans arrondi."], [10, 34, 12, 12, 4, 12, 34, 12, 14], "gris", 9)
    S0 = 4
    sa, sb = xl.tableau(sco, S0, [("Critère", lambda x, _: x, {"gras": True}), ("Intitulé", lambda x, _: m.titre(x)), ("Référence", lambda x, _: m.parents[x], {"centre": True}),
                                  ("Score", lambda x, _: float(m.score(x)) if m.score(x) is not None else "Incomplet", {"fmt": xl.PCT, "centre": True})], m.criteres)
    xl.entete(sco, S0, ["Référence", "Intitulé", "Score", "Champ"], col=6)
    moy = lambda rgk, rgv, cle: f'=IF(COUNTIFS({rgk},{cle},{rgv},"Incomplet")>0,"Incomplet",AVERAGEIFS({rgv},{rgk},{cle}))'
    for i, c in enumerate(m.references, S0 + 1):
        xl.ecrire(sco, i, 6, c, gras=True)
        xl.ecrire(sco, i, 7, m.titre(c))
        xl.ecrire(sco, i, 8, moy(f"$C${sa}:$C${sb}", f"$D${sa}:$D${sb}", f"F{i}"), xl.PCT, centre=True)
        xl.ecrire(sco, i, 9, m.parents[c], centre=True)
    f0 = S0 + len(m.references) + 2
    xl.entete(sco, f0, ["Champ", "Intitulé", "Score"], col=6)
    for i, c in enumerate(CHAMPS, f0 + 1):
        xl.ecrire(sco, i, 6, c, gras=True)
        xl.ecrire(sco, i, 7, m.titre(c))
        xl.ecrire(sco, i, 8, moy(f"$I${S0 + 1}:$I${S0 + 12}", f"$H${S0 + 1}:$H${S0 + 12}", f"F{i}"), xl.PCT, centre=True)
    xl.ecrire(sco, f0 + 6, 6, "I", gras=True, remplissage="clair")
    xl.ecrire(sco, f0 + 6, 7, "Domaine I", gras=True, remplissage="clair")
    xl.ecrire(sco, f0 + 6, 8, f'=IF(COUNT(H{f0 + 1}:H{f0 + 5})<5,"Incomplet",AVERAGE(H{f0 + 1}:H{f0 + 5}))', xl.PCT, centre=True, gras=True, remplissage="clair")
    xl.finir(sco, S0)

    # ------------------------------------------------------------------ dictionnaire des indicateurs
    dic, r = xl.feuille(wb, "Dictionnaire_KPI", f"Dictionnaire des {lettres(nk)} indicateurs",
                        ["Une fiche par ligne. « Calculable » : la valeur vient du scoring ou du registre. « À collecter » : la mesure n’existe pas encore."],
                        [7, 28, 10, 20, 32, 30, 34, 30, 28, 14, 10, 16, 28, 22, 26, 22, 14, 34, 12, 14], "petrole", 9)
    typ = {"calcul": "Calculable", "mesure": "À collecter", "extrait": "À collecter (extrait)"}
    xl.tableau(dic, r, [("N°", "id", {"gras": True}), ("Indicateur", "nom", {"gras": True}), ("Champ", "champ"), ("Codes concernés", lambda k, _: k["codes"] or "Ensemble du domaine"), ("Objectif", "objectif"), ("Périmètre", "perimetre"), ("Formule", "formule"),
                        ("Numérateur", "numerateur"), ("Dénominateur", "denominateur"), ("Unité", lambda k, _: k.get("unite") or "%"), ("Sens souhaité", lambda k, _: {"hausse": "Hausse", "baisse": "Baisse"}[k["sens"]]),
                        ("Disponibilité", lambda k, _: typ[k["type"]], {"gras": True}), ("Source de vérification", "source"), ("Fréquence", "frequence"), ("Responsable proposé", "responsable"), ("Cible", "cible_txt"),
                        ("Seuil d’alerte", lambda k, _: k["alerte"] if k["alerte"] is not None else "À fixer", {"fmt": xl.PCT0, "centre": True}), ("Décision associée", "decision"), ("Risques", "risques"), ("Actions", "actions")], m.kpi, 32)
    xl.finir(dic, r, 2, f"A{r}:T{r + len(m.kpi)}", pages_large=3, col_repetees="A:B")

    # ------------------------------------------------------------------ journal des mesures
    jou, _ = xl.feuille(wb, "Journal_mesures", "Journal des mesures à collecter",
                        ["Une ligne par mesure datée. Le tableau de bord reprend la mesure la plus récente de chaque indicateur.",
                         "Un dénominateur nul ou absent affiche « ND ». N’inscrivez aucune valeur estimée sans pièce source."], [12, 20, 14, 14, 14, 36, 22, 34, 14, 28], "accent", 8)
    J0 = 5
    ja, jb = J0 + 1, J0 + NB_MES
    s.declarer(F, "Journal_mesures", C_JOUR)
    lig = s.lignes(F, "Journal_mesures")
    xl.entete(jou, J0, [*C_JOUR, "Valeur", "Contrôle"], 30)
    for k in range(NB_MES):
        x, i = (lig[k] if k < len(lig) else {}), ja + k
        for j, c in enumerate(C_JOUR, 1):
            xl.ecrire(jou, i, j, x.get(c), xl.DATE if c == "Date de mesure" else None, saisie=True, brut=True)
        xl.ecrire(jou, i, 9, f'=IF(A{i}="","",IF(AND(ISNUMBER(D{i}),ISNUMBER(E{i})),IF(AND(D{i}>=0,E{i}>0),D{i}/E{i},"ND"),"ND"))', "0.000", centre=True, gras=True)
        xl.ecrire(jou, i, 10, f'=IF(COUNTA(A{i}:H{i})=0,"",IF(A{i}="","Indicateur manquant",IF(NOT(ISNUMBER(C{i})),"Date manquante",IF(NOT(ISNUMBER(D{i})),"Numérateur manquant",IF(NOT(ISNUMBER(E{i})),"Dénominateur manquant",IF(OR(D{i}<0,E{i}<0),"Nombre négatif refusé",IF(E{i}=0,"Dénominateur nul",IF(TRIM(F{i})="","Pièce source à préciser","Complète"))))))))')
    xl.liste(jou, f"A{ja}:A{jb}", [k["id"] for k in m.kpi if k["type"] == "mesure"], f"À saisir ici : {plage_ids('mesure')}. Calculés depuis Extrait_demandes : {plage_ids('extrait')}.")
    xl.valider(jou, f"C{ja}:C{jb}", "date", "DATE(2026,1,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    xl.valider(jou, f"D{ja}:E{jb}", "decimal", 0, None, "Nombre positif ou nul.", "greaterThanOrEqual")
    xl.regle(jou, f"J{ja}:J{jb}", f'J{ja}="Complète"', "DDEFD9")
    xl.regle(jou, f"J{ja}:J{jb}", f'AND(J{ja}<>"",J{ja}<>"Complète")', "FAD7B5")
    xl.finir(jou, J0, 1, f"A{J0}:J{jb}", zone=f"A1:J{J0 + 30}")

    # ------------------------------------------------------------------ extrait des demandes
    dem, _ = xl.feuille(wb, "Extrait_demandes", "Extrait anonymisé des demandes d’intervention",
                        ["Collez ici un mois du registre des demandes, sans nom ni coordonnées. L’extrait alimente les indicateurs K15 et K16.",
                         "Une trace est complète si la demande close comporte une date, un résultat et un visa."], [14, 16, 26, 30, 18, 16, 14, 16, 14, 16], "accent", 8)
    D0 = 5
    da, db = D0 + 1, D0 + NB_DEM
    s.declarer(F, "Extrait_demandes", C_DEM)
    lig = s.lignes(F, "Extrait_demandes")
    xl.entete(dem, D0, [*C_DEM, "Délai (jours)", "Trace complète"], 30)
    for k in range(NB_DEM):
        x, i = (lig[k] if k < len(lig) else {}), da + k
        for j, c in enumerate(C_DEM, 1):
            xl.ecrire(dem, i, j, x.get(c), xl.DATE if c.startswith("Date") else None, saisie=True, brut=True)
        xl.ecrire(dem, i, 9, f'=IF(AND(ISNUMBER(B{i}),ISNUMBER(F{i})),IF(F{i}>=B{i},F{i}-B{i},"Dates à vérifier"),"")', "0", centre=True)
        xl.ecrire(dem, i, 10, f'=IF(ISNUMBER(F{i}),IF(AND(G{i}="Oui",H{i}="Oui"),"Oui","Non"),"")', centre=True)
    xl.liste(dem, f"E{da}:E{db}", ["Urgence", "Maintenance courante", "Besoin structurel"])
    xl.liste(dem, f"G{da}:H{db}", ["Oui", "Non"])
    for c in "BF":
        xl.valider(dem, f"{c}{da}:{c}{db}", "date", "DATE(2026,1,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    xl.finir(dem, D0, 1, f"A{D0}:J{db}", zone=f"A1:J{D0 + 30}")

    # ------------------------------------------------------------------ copie datée du compteur K03
    k03, _ = xl.feuille(wb, "Preuves_K03", "Indicateur K03 : codes de preuve justifiés",
                        ["Copie du compteur de Registre_preuves.xlsx, faite à chaque production. Aucun lien externe entre classeurs : la copie peut donc dater.",
                         "Un code compte une seule fois, même avec plusieurs pièces. Il compte si une pièce recevable a été consultée ou si un constat d’absence est documenté."], [34, 22, 78], "gris", 3)
    J = 5
    xl.entete(k03, J, ["Élément", "Valeur", "Explication"])
    sync = datetime.now().replace(microsecond=0)
    just = [c for c, x in pc.par_code(m.pieces, m).items() if x["justifie"]]
    for i, (t, v, x, fmt) in enumerate([("Numérateur : codes justifiés", cpt["justifies"], "Codes distincts dont la ligne retenue vaut une consultation recevable (niveau 2 ou 3) ou un constat d’absence documenté.", "0"),
                                        ("Dénominateur : codes attendus", cpt["attendus"], "Codes de la grille de l’enseignant, qu’ils soient notés ou non.", "0"),
                                        ("Valeur de K03", f"=IF(B{J + 2}>0,B{J + 1}/B{J + 2},\"ND\")", "Numérateur divisé par dénominateur.", xl.PCT),
                                        ("Dernière mise à jour réussie", sync, "Date et heure de la production qui a relu le registre.", "dd/mm/yyyy hh:mm"),
                                        ("Source", "Registre_preuves.xlsx", "Feuille Compteurs, ligne « Codes justifiés ».", None),
                                        ("Codes justifiés", ", ".join(just) or "Aucun", "Liste des codes comptés au numérateur.", None),
                                        ("Mettre à jour", "generer_tout.py", "Enregistrez et fermez Registre_preuves.xlsx, puis lancez scripts/generer_tout.py. Si la feuille Compteurs du registre affiche un autre nombre, cette copie est périmée.", None)], J + 1):
        xl.ecrire(k03, i, 1, t, gras=True)
        xl.ecrire(k03, i, 2, v, fmt, centre=True, gras=i == J + 3)
        xl.ecrire(k03, i, 3, x)
    xl.finir(k03, J, paysage=False)
    xl.ajuster(k03, J + 1)

    # ------------------------------------------------------------------ tableau de bord
    tdb, _ = xl.feuille(wb, "Tableau_de_bord", "Tableau de bord des indicateurs",
                        ["ND : aucune mesure disponible. Le motif est indiqué. Une valeur inconnue n’est jamais remplacée par zéro.",
                         "Les cibles sont proposées par l’équipe, sauf celle du score (70 %), déjà fixée dans l’état d’avancement."],
                        [7, 34, 10, 14, 13, 24, 13, 15, 30, 36, 22], "accent", 10)
    T0 = 5
    ta = T0 + 1
    jr = lambda c: plage("Journal_mesures", c, ja, jb)
    H = f"'Scores_critères'!$H${f0 + 1}:$H${f0 + 5}"
    crit = f"'Scores_critères'!$D${sa}:$D${sb}"
    val0 = {"K01": f"='Scores_critères'!H{f0 + 6}", "K02": f'=IF(COUNT({crit})<{len(m.criteres)},"ND",SUMPRODUCT(--(ROUND({crit},12)>={cible}))/{len(m.criteres)})', "K03": f"='Preuves_K03'!B{J + 3}",
            "K04": f'=IF(COUNT({H})<5,"ND",SUMPRODUCT(--(ROUND({H},12)>={cible}))/5)'}

    def valeur(k, i):
        if k["id"] in CALC:
            return val0[k["id"]]
        if k["id"] == "K15":
            return f'=IF(COUNT({plage("Extrait_demandes", "I", da, db)})=0,"ND",MEDIAN({plage("Extrait_demandes", "I", da, db)}))'
        if k["id"] == "K16":
            clos = f'COUNT({plage("Extrait_demandes", "F", da, db)})'
            return f'=IF({clos}=0,"ND",COUNTIF({plage("Extrait_demandes", "J", da, db)},"Oui")/{clos})'
        return f'=IFERROR(LOOKUP(2,1/(({jr("A")}=$A{i})*({jr("C")}=$E{i})*($E{i}<>"—")),{jr("I")}),"ND")'

    def quand(k, i):
        if k["id"] == "K03":
            return f"='Preuves_K03'!B{J + 4}"
        if k["id"] in CALC:
            return date_v
        if k["type"] == "extrait":
            return f'=IF(COUNT({plage("Extrait_demandes", "F", da, db)})=0,"—",MAX({plage("Extrait_demandes", "F", da, db)}))'
        return f'=IF(SUMPRODUCT(({jr("A")}=$A{i})*ISNUMBER({jr("C")}))=0,"—",SUMPRODUCT(MAX(({jr("A")}=$A{i})*{jr("C")})))'

    def motif(k, i):
        if k["id"] == "K03":
            return f"=\"Codes justifiés : \"&'Preuves_K03'!B{J + 1}&\" sur \"&'Preuves_K03'!B{J + 2}&\" ; voir Preuves_K03\""
        if k["id"] in CALC:
            return f'=IF(ISNUMBER(D{i}),"Calculé depuis le scoring","Une note manque dans le scoring")'
        manque = "Aucun extrait de demandes transmis" if k["type"] == "extrait" else "Aucune mesure transmise"
        if k["type"] == "extrait":
            return f'=IF(ISNUMBER(D{i}),"Calculé depuis l’extrait","{manque}")'
        return f'=IF(ISNUMBER(D{i}),"Dernière mesure du journal",IF(COUNTIF({jr("A")},$A{i})=0,"{manque}","Mesure incomplète ou dénominateur nul"))'

    def etat(k, i):
        if k["cible"] is None:
            return f'=IF(ISNUMBER(D{i}),"Cible à fixer","ND")'
        op, inv = (">=", "<") if k["sens"] == "hausse" else ("<=", ">")
        return f'=IF(NOT(ISNUMBER(D{i})),"ND",IF(ROUND(D{i},12){op}G{i},"Cible atteinte",IF(ROUND(D{i},12){inv}{"H" + str(i)},"Alerte","À suivre")))'

    xl.tableau(tdb, T0, [("N°", "id", {"gras": True}), ("Indicateur", "nom", {"gras": True}), ("Champ", "champ"), ("Valeur", valeur, {"centre": True, "gras": True}), ("Date", quand, {"centre": True, "fmt": xl.DATE}),
                         ("Origine ou motif", motif), ("Cible", lambda k, _: k["cible"] if k["cible"] is not None else "À fixer", {"centre": True}), ("Seuil d’alerte", lambda k, _: k["alerte"] if k["alerte"] is not None else "À fixer", {"centre": True}),
                         ("Cible et échéance", "cible_txt"), ("Décision associée", "decision"), ("État", etat, {"centre": True, "gras": True})], m.kpi, 30)
    for i, k in enumerate(m.kpi, ta):
        for c in "DGH":
            tdb[f"{c}{i}"].number_format = fmt_kpi(k) if c == "D" else (xl.PCT0 if k["format"] == "pct" else "0.0")
    te = T0 + len(m.kpi)
    for t, c in ETATS_KPI.items():
        xl.regle(tdb, f"K{ta}:K{te}", f'K{ta}="{t}"', c)
    xl.ecrire(tdb, te + 2, 2, "Indicateurs mesurés", gras=True)
    xl.ecrire(tdb, te + 2, 4, f"=COUNT(D{ta}:D{te})", "0", centre=True, gras=True)
    xl.ecrire(tdb, te + 3, 2, "Indicateurs à collecter", gras=True)
    xl.ecrire(tdb, te + 3, 4, f"=ROWS(D{ta}:D{te})-COUNT(D{ta}:D{te})", "0", centre=True, gras=True)
    xl.finir(tdb, T0, 2, f"A{T0}:K{te}")

    # ------------------------------------------------------------------ essais des formules
    tst, _ = xl.feuille(wb, "Tests_formules", "Essais des formules sur des valeurs fictives",
                        ["Ces lignes vérifient le comportement des formules. Les nombres sont inventés pour l’essai et n’alimentent aucun indicateur."], [8, 44, 14, 14, 16, 16, 12], "gris", 7)
    Q0 = 4
    cas = [("Taux ordinaire", 18, 20, 0.9), ("Numérateur nul, dénominateur valide", 0, 12, 0), ("Dénominateur nul", 5, 0, "ND"), ("Dénominateur absent", 5, None, "ND"), ("Numérateur négatif, refusé", -3, 12, "ND"), ("Numérateur absent", None, 8, "ND"), ("Ratio supérieur à 1 (locaux suroccupés)", 33, 30, 1.1)]
    xl.entete(tst, Q0, ["Cas", "Situation essayée (valeurs fictives)", "Numérateur", "Dénominateur", "Résultat attendu", "Résultat obtenu", "Conclusion"], 30)
    for k, (t, n, d, att) in enumerate(cas, 1):
        i = Q0 + k
        for j, v in enumerate((k, t, n, d, att), 1):
            xl.ecrire(tst, i, j, v, "0.00" if j == 5 else None, centre=j != 2)
        xl.ecrire(tst, i, 6, f'=IF(AND(ISNUMBER(C{i}),ISNUMBER(D{i})),IF(AND(C{i}>=0,D{i}>0),C{i}/D{i},"ND"),"ND")', "0.00", centre=True, gras=True)
        xl.ecrire(tst, i, 7, f'=IF(AND(ISNUMBER(E{i}),ISNUMBER(F{i})),IF(ABS(E{i}-F{i})<0.0000001,"Réussi","Échec"),IF(E{i}=F{i},"Réussi","Échec"))', centre=True, gras=True)
    q = Q0 + len(cas) + 2
    xl.entete(tst, q, ["Cas", "Délais fictifs, en jours", "Délai 1", "Délai 2", "Délai 3", "Médiane", "Conclusion"], 30)
    for k, (t, v, att) in enumerate([("Trois demandes closes", (2, 5, 30), 5), ("Aucune demande close", (None, None, None), "ND")], 1):
        i = q + k
        xl.ecrire(tst, i, 1, len(cas) + k, centre=True)
        xl.ecrire(tst, i, 2, f"{t} : résultat attendu {att}")
        for j, x in enumerate(v, 3):
            xl.ecrire(tst, i, j, x, centre=True)
        xl.ecrire(tst, i, 6, f'=IF(COUNT(C{i}:E{i})=0,"ND",MEDIAN(C{i}:E{i}))', "0.0", centre=True, gras=True)
        xl.ecrire(tst, i, 7, f'=IF(F{i}={att if isinstance(att, int) else chr(34) + att + chr(34)},"Réussi","Échec")', centre=True, gras=True)
    xl.regle(tst, f"G{Q0 + 1}:G{q + 2}", f'G{Q0 + 1}="Réussi"', "DDEFD9")
    xl.regle(tst, f"G{Q0 + 1}:G{q + 2}", f'G{Q0 + 1}="Échec"', "F3B7B2")
    xl.finir(tst, paysage=False)
    xl.ajuster(tst, Q0 + 1)

    # ------------------------------------------------------------------ traçabilité
    tracabilite(wb, m)

    wb._sheets = [wb[n] for n in ("Tableau_de_bord", "Carte", "Registre_risques", "À_instruire", "Dictionnaire_KPI", "Journal_mesures", "Extrait_demandes", "Preuves_K03", "Échelles", "Scores_critères", "Tests_formules", "Traçabilité")]
    xl.lisez_moi(wb, "Risques et indicateurs du domaine I", "Repérer les risques à traiter en premier et suivre l’effet des actions avec des mesures datées.",
                 ["Cotations provisoires et cibles proposées, à valider avec les acteurs."],
                 [("Tableau_de_bord", f"{nk} indicateurs : valeur, date, cible, état et décision associée."),
                  ("Carte", "Exposition actuelle et résiduelle, sur deux grilles 5 × 5 calculées."),
                  ("Registre_risques", f"{nr} risques cotés, avec cause, impacts, contrôles, mesures et justification."),
                  ("À_instruire", f"{len(m.a_instruire)} risques non cotés, faute d’information."),
                  ("Dictionnaire_KPI", "Définition complète de chaque indicateur."),
                  ("Journal_mesures", "À remplir : numérateur, dénominateur, date et pièce source."),
                  ("Extrait_demandes", "À remplir : un mois de demandes anonymisées."),
                  ("Preuves_K03", "Copie datée du compteur de preuves justifiées."),
                  ("Échelles", "Degrés de probabilité et de gravité, seuils, règle de priorité."),
                  ("Scores_critères", "Scores des 22 critères utilisés par trois indicateurs."),
                  ("Tests_formules", "Essais des cas limites sur des valeurs fictives."),
                  ("Traçabilité", "Chaîne complète, de la preuve à la preuve de clôture.")],
                 ["Commencez par le tableau de bord et la carte.", "Saisissez chaque mesure dans Journal_mesures avec sa date et sa pièce source.",
                  "Pour revoir une cotation, changez les degrés dans Registre_risques : la criticité et la carte suivent.", "Relancez la génération pour mettre à jour les rapports."],
                 exemple=(["Indicateur", "Période", "Date de mesure", "Numérateur", "Dénominateur", "Pièce source"], ["K14", "1er trimestre 2027", "31/03/2027", "18", "20", "Programme annuel et fiches d’intervention"]))
    return wb


def tracabilite(wb, m: Modele, titre="Traçabilité : de la preuve à la preuve de clôture"):
    tra, r = xl.feuille(wb, "Traçabilité", titre, ["Une ligne par écart. Les identifiants sont les mêmes dans tous les documents."], [8, 28, 20, 11, 10, 14, 11, 38, 11, 42], "gris", 8)
    cl = lambda e: "\n".join(f"{a} : {m.ax[a]['cloture']}" for a in e["actions"])
    xl.tableau(tra, r, [("Écart", "id", {"gras": True}), ("Intitulé", "intitule", {"gras": True}), ("Preuves", lambda e, _: e["codes"] or "73 codes"), ("Critères", lambda e, _: e["criteres"] or "Tous"), ("Risques", "risques"), ("Recommandation", "recommandation"),
                        ("Actions", "actions"), ("Résultat visé", lambda e, _: m.recx[e["recommandation"]]["resultat"]), ("Indicateurs", "kpi"), ("Preuves de clôture", lambda e, _: cl(e))], m.ecarts, 30)
    xl.finir(tra, r, 2, pages_haut=1)
    return tra


if __name__ == "__main__":
    from saisies import Saisies
    s, m = Saisies(), Modele()
    xl.enregistrer(generer(m, s), FICHIERS[F])
    print("écrit :", FICHIERS[F])
