# -*- coding: utf-8 -*-
"""Confrontation_et_matrice_globale.xlsx et le modèle de contribution remis à l'équipe partenaire."""
from __future__ import annotations

from openpyxl.styles import Alignment

import partenaire as pt
import regles as g
import xl
from commun import FICHIERS, MODELE_PARTENAIRE
from modele import CHAMPS, EXISTENCE, MATRICE, Modele
from partenaire import C_DEC, C_EXAM, C_FICHE, C_MAT, C_PART, C_PRO, C_SC2, C_SCR, C_VERS, FICHE, FICHE_TOUT
from xl import plage

F = "confrontation"
C_RIS = ["Avis de l’équipe partenaire", "Cotation commune", "Date"]
C_ARB = ["Décision commune", "Décidée par", "Date"]
ATTENTE = "Contribution non reçue"


def generer(m: Modele, s):
    s.reinitialiser(F)
    wb = xl.classeur("Confrontation des audits et matrice globale — Domaine I", "Séance 1")
    n = len(m.codes)
    cats = "=" + plage("Listes", "A", 5, 16)
    v = lambda f, col: lambda x, _: s.valeur(F, f, x if isinstance(x, str) else x["id"], col)
    sa, dt = {"saisie": True, "brut": True}, {"saisie": True, "centre": True, "fmt": xl.DATE}

    lst, r = xl.feuille(wb, "Listes", "Valeurs autorisées", ["Listes utilisées par les menus déroulants, avec le poids de chaque catégorie."], [32, 12, 20, 92, 26, 28, 16], "gris", 4)
    xl.entete(lst, 4, ["Catégorie de preuve", "Poids", "Lecture", "Définition"])
    for i, c in enumerate(m.categories, 5):
        xl.ecrire(lst, i, 1, c["intitule"], brut=True)
        xl.ecrire(lst, i, 2, c["poids"], centre=True)
    for i, (k, nom) in enumerate(MATRICE.items(), 5):
        xl.ecrire(lst, i, 3, nom, gras=True)
        xl.ecrire(lst, i, 4, m.struct["matrice_definitions"][k])
    xl.entete(lst, 4, ["Textes refusés", "Identités refusées", "Date du jour"], col=5)
    for col, vals in ((5, g.FACTICES), (6, g.NOTRE_EQUIPE)):
        for i, x in enumerate(vals, 5):
            xl.ecrire(lst, i, col, x, brut=True, couleur="gris")
    xl.ecrire(lst, 5, 7, "=TODAY()", xl.DATE, centre=True)
    P_FAC, P_NOUS, JOUR = plage("Listes", "E", 5, 4 + len(g.FACTICES)), plage("Listes", "F", 5, 4 + len(g.NOTRE_EQUIPE)), "'Listes'!$G$5"
    P_CAT, P_LEC = plage("Listes", "A", 5, 16), plage("Listes", "C", 5, 8)
    xl.finir(lst, 4)
    xl.ajuster(lst, 5, 16)
    lect = "=" + plage("Listes", "C", 5, 8)

    # ------------------------------------------------------------------ fiche de l'équipe partenaire
    fic, r = xl.feuille(wb, "Équipe_partenaire", "Contribution de l’équipe partenaire",
                        ["À remplir avec l’équipe partenaire, ou à importer depuis son fichier (voir 90_Technique/REGENERER.md). Son effectif n’est pas supposé.",
                         "Les deux dernières lignes reviennent à notre équipe : sans relecture datée, aucune décision commune n’est recevable."], [44, 80], "accent", 2)
    s.declarer(F, "Équipe_partenaire", C_FICHE, "Rubrique")
    xl.entete(fic, r, ["Rubrique", "Valeur"])
    FV = {}
    for i, k in enumerate(FICHE_TOUT, r + 1):
        xl.ecrire(fic, i, 1, k, gras=True, brut=True)
        xl.ecrire(fic, i, 2, s.valeur(F, "Équipe_partenaire", k, "Valeur"), xl.DATE if k.startswith("Date") else None, saisie=True, brut=True).alignment = Alignment(horizontal="left", vertical="top", wrap_text=True)
        FV[k] = f"'Équipe_partenaire'!$B${i}"
        if k.startswith("Date"):
            xl.valider(fic, f"B{i}", "date", "DATE(2026,1,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    i = r + len(FICHE_TOUT) + 2
    ident = lambda c: f'AND({g.x_norme(c)}<>"",SUMPRODUCT(--({P_FAC}={g.x_norme(c)}))=0,SUMPRODUCT(--({P_NOUS}={g.x_norme(c)}))=0,ISERROR(FIND("|"&{g.x_norme(c)}&"|","|-|?|.|_|*|/|…|—|")))'
    dates = lambda c: f"({g.x_date(c, g.DATE_MIN_VERIF, JOUR)})=1"
    etat_f = (f'=IF(NOT({ident(FV[pt.NOM])}),"équipe partenaire non identifiée",IF(NOT({dates(FV[pt.DATE_C])}),"date de la contribution à préciser",IF(NOT({ident(FV[pt.VERSION])}),"version du document à préciser",'
              f'IF(NOT({g.x_texte_ok(g.x_norme(FV[pt.RELU]), P_FAC)}),"contribution non relue",IF(NOT({dates(FV[pt.DATE_R])}),"date de relecture à préciser",IF(INT({FV[pt.DATE_R]})<INT({FV[pt.DATE_C]}),"date de relecture à préciser","recevable"))))))')
    xl.ecrire(fic, i, 1, "État de l’identification (calculé)", gras=True)
    xl.ecrire(fic, i, 2, etat_f, gras=True)
    ID = f"'Équipe_partenaire'!$B${i}"
    xl.regle(fic, f"B{i}", f'B{i}="recevable"', "DDEFD9")
    xl.regle(fic, f"B{i}", f'B{i}<>"recevable"', "FFF0C2")
    xl.finir(fic, r)

    # ------------------------------------------------------------------ confrontation, 73 lignes
    R0 = 6
    a, b = R0 + 1, R0 + n
    con, _ = xl.feuille(wb, "Confrontation", "Confrontation des audits, code par code",
                        ["Les colonnes de l’équipe partenaire restent vides tant que sa contribution n’est pas reçue. Deux cellules vides ne valent pas accord.",
                         "Aucune moyenne entre équipes. Une décision compte si la ligne partenaire est complète, relue et rattachée à sa version, puis si le motif, l’autorité, la date, la note examinée et la note retenue sont renseignés. Deux catégories différentes se tranchent par écrit."],
                        [9, 9, 9, 36, 8, 20, 21, 36, 11, 22, 34, 30, 24, 36, 34, 12, 36, 24, 13, 10, 22, 30, 9, 14, 12, 9, 9, 9, 9], "petrole", 9)
    s.declarer(F, "Confrontation", [*C_PART, *C_DEC, C_VERS, C_EXAM, *C_SCR], "Code de preuve", cles=m.codes)
    xl.bandeau(con, R0 - 1, [("Référentiel", 1, 4), ("Notre équipe", 5, 8), ("Équipe partenaire", 9, 12), ("Comparaison", 13, 16), ("Décision commune", 17, 23), ("Version et note examinée", 24, 25), ("Rempli par le script", 26, 29)])
    ctl, _ = xl.feuille(wb, "Contrôles", "Contrôle des lignes et des décisions", ["Feuille calculée : ne rien saisir. Chaque ligne contrôle la même ligne de « Confrontation ». 1 : valide ; 0 : vide ; -1 : refusé."], [12] * 24, "gris", 12)
    KC = controles(ctl, m, a, b, P_CAT, P_FAC, JOUR, FV, ID)
    ck = lambda nom, i: f"'Contrôles'!{KC[nom]}{i}"
    cp = lambda nom: plage("Contrôles", KC[nom], a, b)
    arb = {}
    for x in m.arbitrages:
        for c in x["codes"]:
            arb.setdefault(c, []).append(x["id"])
    cols = [("Code de preuve", lambda c, _: c, {"gras": True}), ("Champ", lambda c, _: m.champ_de(c), {"centre": True}), ("Critère", lambda c, _: m.refx[c]["code_critere"], {"centre": True}), ("Libellé exact de la preuve", lambda c, _: m.refx[c]["libelle_preuve"].strip(), {"brut": True}),
            ("Notre note sur 5", lambda c, _: m.notre[c]["note"] if m.notre[c]["note"] is not None else "ND", {"centre": True, "gras": True}), ("Notre catégorie", lambda c, _: m.notre[c]["categorie"], {"brut": True}), ("Existence rapportée", lambda c, _: EXISTENCE[m.fiches[c]["existence"]]),
            ("Notre source", lambda c, _: m.fiches[c]["trace"] or "Note seule, classeur de l’équipe du 27 octobre 2026"),
            ("Note partenaire", v("Confrontation", "Note partenaire"), {"saisie": True, "centre": True}), ("Catégorie partenaire", v("Confrontation", "Catégorie partenaire"), sa), ("Constat partenaire", v("Confrontation", "Constat partenaire"), sa), ("Source partenaire", v("Confrontation", "Source partenaire"), sa),
            ("Résultat de la comparaison", lambda c, i: f'=IF({ck("recue", i)}=0,"{ATTENTE}",IF({ck("note", i)}<>1,"Note partenaire manquante ou refusée",IF(NOT(ISNUMBER(E{i})),"Notre note est à compléter",IF(I{i}=E{i},"Notes identiques, preuves à confronter","Divergence de "&ABS(I{i}-E{i})&" point(s)"))))', {"gras": True}),
            ("Pièces à confronter", lambda c, _: m.fiches[c]["piece"]), ("Point de vigilance", lambda c, _: m.fiches[c]["reserve"]), ("Arbitrages liés", lambda c, _: arb.get(c) or "—"),
            ("Décision motivée", v("Confrontation", "Décision motivée"), sa), ("Autorité", v("Confrontation", "Autorité"), sa), ("Date de décision", v("Confrontation", "Date de décision"), dt), ("Note retenue", v("Confrontation", "Note retenue"), {"saisie": True, "centre": True, "gras": True}),
            ("Catégorie retenue", v("Confrontation", "Catégorie retenue"), sa),
            ("Statut", lambda c, i: f"={ck('statut', i)}", {"gras": True}),
            ("Poids retenu", lambda c, i: f"={ck('poids', i)}", {"centre": True, "fmt": "0", "couleur": "gris"}),
            (C_VERS, v("Confrontation", C_VERS), sa), (C_EXAM, v("Confrontation", C_EXAM), {"saisie": True, "centre": True}),
            *[(c, v("Confrontation", c), {"couleur": "gris", "taille": 8, "retour": False, "brut": True}) for c in C_SCR]]
    xl.tableau(con, R0, cols, m.codes, 32)
    xl.valider(con, f"I{a}:I{b}", "decimal", 0, 5, "Note de 0 à 5. Laissez vide si la note est inconnue.")
    xl.valider(con, f"T{a}:T{b}", "decimal", 0, 5, "Note de 0 à 5, fixée par la décision commune.")
    xl.valider(con, f"S{a}:S{b}", "date", "DATE(2026,12,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    for c in "JU":
        xl.liste(con, f"{c}{a}:{c}{b}", cats)
    xl.regle(con, f"M{a}:M{b}", f'M{a}="{ATTENTE}"', "E6EFF2")
    xl.regle(con, f"M{a}:M{b}", f'LEFT(M{a},10)="Divergence"', "FAD7B5")
    xl.regle(con, f"V{a}:V{b}", f'V{a}="Décidée"', "DDEFD9")
    xl.regle(con, f"V{a}:V{b}", f'OR(ISNUMBER(SEARCH("non recevable",V{a})),V{a}="{pt.PERIMEE}")', "F3B7B2")
    xl.regle(con, f"V{a}:V{b}", f'V{a}<>"{pt.ATTENDUE}"', "FFF0C2")
    xl.valider(con, f"Y{a}:Y{b}", "decimal", 0, 5, "Note de l’équipe partenaire lue au moment de la décision.")
    xl.finir(con, R0, 1, f"A{R0}:{xl.L(len(cols))}{b}", pages_large=3, col_repetees="A:A", zone=f"A{R0 - 1}:Y{b}")
    cr, st, nr, pr = (plage("Confrontation", x, a, b) for x in "CVTW")

    # ------------------------------------------------------------------ matrice globale, 22 critères
    M0 = 5
    ma, mb = M0 + 1, M0 + len(m.criteres)
    mat, _ = xl.feuille(wb, "Matrice_globale", "Matrice d’écart globale : 22 critères",
                        ["Lecture provisoire de notre équipe, fondée sur des traces secondaires. Un score sous 70 % ne vaut pas non-conformité : seule la lecture d’une pièce permet de conclure.",
                         "Le score commun apparaît lorsque toutes les preuves du critère ont une décision recevable. Une lecture ne devient commune qu’avec les lignes partenaire complètes du critère."],
                        [9, 9, 32, 10, 18, 48, 18, 18, 24, 13, 30, 18, 12, 18, 9, 9], "petrole", 9)
    s.declarer(F, "Matrice_globale", [*C_MAT, *C_SC2], "Critère", cles=m.criteres)
    lig_ok = lambda i: f"COUNTIFS({cr},A{i},{cp('ligne_ok')},1)"
    base_m = lambda i: f"""{g.x_norme(f'E{i}')}&"|"&{g.x_norme(f'G{i}')}"""
    dec_m = lambda i: g.x_signature([f"H{i}", f"I{i}", f"J{i}"])
    liste_ok = lambda c: f"SUMPRODUCT(--({P_LEC}={g.x_norme(c)}))=1"

    def statut_critere(c, i):
        prete = f"AND({liste_ok(f'G{i}')},{lig_ok(i)}=COUNTIF({cr},A{i}),{ID}=\"recevable\")"
        ok = f"AND({liste_ok(f'H{i}')},{g.x_texte_ok(g.x_norme(f'I{i}'), P_FAC)},{apres(f'J{i}', JOUR, FV)})"
        vide = f'{g.x_norme(f"H{i}")}&{g.x_norme(f"I{i}")}&{g.x_norme(f"J{i}")}=""'
        return (f'=IF({vide},IF({prete},"{pt.A_ARBITRER}","{pt.ATTENDUE}"),IF(NOT({prete}),"{pt.NON_RECEVABLE}"&IF({ID}<>"recevable",{ID},"contribution partenaire incomplète"),IF(NOT({ok}),"Décision incomplète",'
                f'IF({g_perime(f"O{i}", f"P{i}", base_m(i), dec_m(i))},"{pt.PERIMEE}","{pt.DECIDEE}"))))')

    def score_groupe(rk, cle, okp, notes, poids_, i):
        return f'IF(COUNTIFS({rk},{cle},{okp},1)<COUNTIF({rk},{cle}),"Indéterminé ("&COUNTIFS({rk},{cle},{okp},1)&"/"&COUNTIF({rk},{cle})&")",SUMPRODUCT(({rk}={cle})*{poids_}*{notes})/(5*SUMIF({rk},{cle},{poids_})))'
    xl.tableau(mat, M0, [("Critère", lambda c, _: c, {"gras": True}), ("Champ", lambda c, _: m.parents[m.parents[c]], {"centre": True}), ("Intitulé", lambda c, _: m.titre(c), {"gras": True}),
                         ("Score de notre équipe", lambda c, _: float(m.score(c)) if m.score(c) is not None else "Incomplet", {"fmt": xl.PCT, "centre": True}),
                         ("Lecture de notre équipe", lambda c, _: MATRICE[m.struct["criteres"][c]["matrice"]], {"gras": True, "centre": True}), ("Justification", lambda c, _: m.struct["criteres"][c]["justification"]),
                         ("Lecture partenaire", v("Matrice_globale", "Lecture partenaire"), sa), ("Lecture commune", v("Matrice_globale", "Lecture commune"), sa), ("Décidée par", v("Matrice_globale", "Décidée par"), sa), ("Date", v("Matrice_globale", "Date"), dt),
                         ("Statut", statut_critere, {"gras": True}),
                         ("Score commun", lambda c, i: "=" + score_groupe(cr, f"A{i}", cp("eligible"), cp("retenue"), cp("poids"), i), {"fmt": xl.PCT, "centre": True}),
                         ("Référence", lambda c, _: m.parents[c], {"centre": True, "couleur": "gris"}),
                         ("Score de l’équipe partenaire", lambda c, i: "=" + score_groupe(cr, f"A{i}", cp("ligne_ok"), cp("note_p"), cp("poids_p"), i), {"fmt": xl.PCT, "centre": True}),
                         *[(c, v("Matrice_globale", c), {"couleur": "gris", "taille": 8, "retour": False, "brut": True}) for c in C_SC2]], m.criteres, 32)
    xl.regle(mat, f"K{ma}:K{mb}", f'ISNUMBER(SEARCH("non recevable",K{ma}))', "F3B7B2")
    xl.regle(mat, f"K{ma}:K{mb}", f'K{ma}="{pt.DECIDEE}"', "DDEFD9")
    for col in "GH":
        xl.liste(mat, f"{col}{ma}:{col}{mb}", lect)
    xl.valider(mat, f"J{ma}:J{mb}", "date", "DATE(2026,12,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    couleurs_lecture(mat, f"E{ma}:E{mb}")
    couleurs_lecture(mat, f"G{ma}:H{mb}")
    xl.finir(mat, M0, 3, f"A{M0}:N{mb}", pages_large=2, col_repetees="A:C", zone=f"A{M0}:N{mb}")

    # ------------------------------------------------------------------ processus : proposition de l'équipe partenaire
    prs, r = xl.feuille(wb, "Processus_partenaire", "Processus : observations et corrections de l’équipe partenaire",
                        [f"Processus examiné : {m.proc['identite']['nom']} ({m.proc['identite']['version']}).", "La réponse commune se décide après la lecture de la proposition partenaire. Elle est ensuite soumise aux acteurs."], [8, 28, 44, 40, 40, 40, 24, 13, 30, 9, 9], "accent", 8)
    s.declarer(F, "Processus_partenaire", [*C_PRO, *C_SC2], "Étape", cles=[e["id"] for e in m.proc["etapes"]])

    def statut_etape(e, i):
        prete = f'AND({g.x_norme(f"D{i}")}&{g.x_norme(f"E{i}")}<>"",{ID}="recevable")'
        ok = f"AND({g.x_texte_ok(g.x_norme(f'F{i}'), P_FAC)},{g.x_texte_ok(g.x_norme(f'G{i}'), P_FAC)},{apres(f'H{i}', JOUR, FV)})"
        vide = f'{g.x_norme(f"F{i}")}&{g.x_norme(f"G{i}")}&{g.x_norme(f"H{i}")}=""'
        return (f'=IF({vide},IF({prete},"{pt.A_ARBITRER}","{pt.ATTENDUE}"),IF(NOT({prete}),"{pt.NON_RECEVABLE}"&IF({ID}<>"recevable",{ID},"contribution partenaire incomplète"),IF(NOT({ok}),"Décision incomplète",'
                f'IF({g_perime(f"J{i}", f"K{i}", g.x_signature([f"B{i}", f"D{i}", f"E{i}"]), g.x_signature([f"F{i}", f"G{i}", f"H{i}"]))},"{pt.PERIMEE}","{pt.DECIDEE}"))))')

    xl.tableau(prs, r, [("Étape", "id", {"gras": True}), ("Intitulé", "nom", {"gras": True, "brut": True}), ("Ce que propose notre équipe", "objectif"),
                        *[(c, v("Processus_partenaire", c), dt if c == "Date" else sa) for c in C_PRO], ("Statut", statut_etape, {"gras": True}),
                        *[(c, v("Processus_partenaire", c), {"couleur": "gris", "taille": 8, "retour": False, "brut": True}) for c in C_SC2]], m.proc["etapes"], 30)
    pra, prb = r + 1, r + len(m.proc["etapes"])
    xl.valider(prs, f"H{pra}:H{prb}", "date", "DATE(2026,1,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    xl.regle(prs, f"I{pra}:I{prb}", f'I{pra}="{pt.DECIDEE}"', "DDEFD9")
    xl.regle(prs, f"I{pra}:I{prb}", f'ISNUMBER(SEARCH("non recevable",I{pra}))', "F3B7B2")
    xl.finir(prs, r, 2, f"A{r}:I{prb}", zone=f"A{r}:I{prb}")

    # ------------------------------------------------------------------ bilan : comptes et scores
    bil, r = xl.feuille(wb, "Bilan", "Bilan de la confrontation",
                        ["Le score de notre équipe reste attribué à notre équipe. Le score commun demeure indéterminé tant que les 73 décisions ne sont pas prises."], [36, 17, 17, 17, 17, 17], "petrole", 6)
    xl.entete(bil, r, ["Lecture des 22 critères par notre équipe", *CHAMPS])
    bil.column_dimensions["G"].width = 14
    xl.entete(bil, r, ["Domaine I"], col=7)
    for i, nom in enumerate(MATRICE.values(), r + 1):
        xl.ecrire(bil, i, 1, nom, gras=True)
        for j, c in enumerate(CHAMPS, 2):
            xl.ecrire(bil, i, j, f'=COUNTIFS({plage("Matrice_globale", "B", ma, mb)},"{c}",{plage("Matrice_globale", "E", ma, mb)},$A{i})', "0", centre=True)
        xl.ecrire(bil, i, 7, f"=SUM(B{i}:F{i})", "0", centre=True, gras=True, remplissage="clair")
    couleurs_lecture(bil, f"A{r + 1}:A{r + 4}")
    q = r + 6
    xl.entete(bil, q, ["Avancement de la confrontation", "Codes", "Part"])
    lignes = [("Codes à confronter", f"=ROWS({cr})"), ("Notes partenaire reçues", f'=COUNTIFS({cp("recue")},1,{cp("note")},1)'),
              ("Notes identiques", f'=COUNTIF({plage("Confrontation", "M", a, b)},"Notes identiques*")'), ("Divergences de note", f'=COUNTIF({plage("Confrontation", "M", a, b)},"Divergence*")'), ("Décisions communes recevables", f'=SUM({cp("eligible")})')]
    for i, (t, f) in enumerate(lignes, q + 1):
        xl.ecrire(bil, i, 1, t, gras=True)
        xl.ecrire(bil, i, 2, f, "0", centre=True)
        xl.ecrire(bil, i, 3, f"=B{i}/$B${q + 1}", xl.PCT0, centre=True)
    q2 = q + 8
    xl.entete(bil, q2, ["Score par niveau", "Code", "Notre équipe", "Équipe partenaire", "Score commun", "Champ"])
    sc_c, sp_c = plage("Matrice_globale", "L", ma, mb), plage("Matrice_globale", "N", ma, mb)
    ref_c = plage("Matrice_globale", "M", ma, mb)
    i = q2 + 1
    lr = {}
    for c in m.references:
        lr[c] = i
        i += 1
    lc = {c: i + k for k, c in enumerate(CHAMPS)}
    ld = i + 5
    comm = lambda rk, rv, code, nb: f'=IF(COUNTIFS({rk},{code},{rv},"<>Indéterminé*")<{nb},"Indéterminé",AVERAGEIFS({rv},{rk},{code}))'
    RS, RP = f"$E${q2 + 1}:$E${q2 + 12}", f"$D${q2 + 1}:$D${q2 + 12}"
    for c, k in lr.items():
        nb = len([x for x in m.criteres if m.parents[x] == c])
        ligne_bilan(bil, k, f"Référence : {m.titre(c)}", c, m.score(c), comm(ref_c, sc_c, f'"{c}"', nb), False, partenaire=comm(ref_c, sp_c, f'"{c}"', nb))
        xl.ecrire(bil, k, 6, m.parents[c], centre=True)
    for c, k in lc.items():
        nb = len(m.references_de(c))
        ligne_bilan(bil, k, f"Champ : {m.titre(c)}", c, m.score(c), comm(f"$F${q2 + 1}:$F${q2 + 12}", RS, f'"{c}"', nb), True, partenaire=comm(f"$F${q2 + 1}:$F${q2 + 12}", RP, f'"{c}"', nb))
    for k in (*lc.values(), ld):
        xl.ecrire(bil, k, 6, "—", centre=True, remplissage="clair" if k == ld else None)
    fin = f"E{lc['I1']}:E{lc['I5']}"
    ligne_bilan(bil, ld, "Domaine I — Infrastructures", "I", m.score("I"), f'=IF(COUNT({fin})<5,"Indéterminé ("&{f"B{q + 5}"}&"/"&B{q + 1}&")",AVERAGE({fin}))', True, "clair", partenaire=f'=IF(COUNT({fin.replace("E", "D")})<5,"Indéterminé ("&SUM({cp("ligne_ok")})&"/"&B{q + 1}&")",AVERAGE({fin.replace("E", "D")}))')
    q3 = ld + 2
    xl.entete(bil, q3, ["Suivi de la mise en commun", "Nombre", "Sur"])
    M_K, P_I = plage("Matrice_globale", "K", ma, mb), plage("Processus_partenaire", "I", pra, prb)
    suivi = [("1. Réception : codes renseignés par l’équipe partenaire", f'=SUM({cp("recue")})', n), ("2. Couverture : lignes complètes et relues", f'=SUM({cp("ligne_ok")})', n), ("3. Comparaison : notes rapprochées", f"=B{q + 3}+B{q + 4}", n),
             ("4. Arbitrage : décisions communes recevables", f"=B{q + 5}", n), ("Décisions non recevables, incomplètes ou à reprendre", f'=SUMPRODUCT(--({cp("dec_saisie")}=1))-B{q + 5}', n),
             ("Lectures communes des critères", f'=COUNTIF({M_K},"{pt.DECIDEE}")', len(m.criteres)), ("Étapes commentées par l’équipe partenaire", f'=SUMPRODUCT(--(LEN({plage("Processus_partenaire", "D", pra, prb)})+LEN({plage("Processus_partenaire", "E", pra, prb)})>0))', len(m.proc["etapes"])),
             ("Réponses communes sur le processus", f'=COUNTIF({P_I},"{pt.DECIDEE}")', len(m.proc["etapes"]))]
    for i, (t, f, tot) in enumerate(suivi, q3 + 1):
        xl.ecrire(bil, i, 1, t, gras=True)
        xl.ecrire(bil, i, 2, f, "0", centre=True)
        xl.ecrire(bil, i, 3, tot, "0", centre=True)
    i = q3 + len(suivi) + 1
    xl.ecrire(bil, i, 1, "Identification de l’équipe partenaire", gras=True)
    xl.ecrire(bil, i, 2, f"={ID}", centre=False)
    bil.merge_cells(start_row=i, start_column=2, end_row=i, end_column=5)
    xl.ecrire(bil, i + 1, 1, "5. Validation du processus par les acteurs", gras=True)
    xl.ecrire(bil, i + 1, 2, m.motif_validation[0].upper() + m.motif_validation[1:])
    bil.merge_cells(start_row=i + 1, start_column=2, end_row=i + 1, end_column=5)
    ld = i + 1
    xl.ajuster(bil, r + 1, ld)
    xl.finir(bil, pages_haut=1, paysage=False)

    # ------------------------------------------------------------------ risques majeurs
    maj = sorted([x for x in m.risques if x["p"] * x["g"] >= 10], key=lambda x: (-x["p"] * x["g"], -x["g"], x["id"]))
    ris, r = xl.feuille(wb, "Risques_majeurs", "Risques majeurs du domaine",
                        ["Risques de criticité 10 ou plus (niveaux Élevé et Critique). Cotation provisoire de notre équipe, à revoir avec l’équipe partenaire."], [7, 32, 9, 11, 9, 10, 11, 36, 36, 16, 36, 20, 12, 28], "accent", 9)
    s.declarer(F, "Risques_majeurs", C_RIS, "N°")
    xl.tableau(ris, r, [("N°", "id", {"gras": True}), ("Risque", "intitule", {"gras": True}), ("Champ", "champ", {"centre": True}), ("Probabilité", "p", {"centre": True, "fmt": "0"}), ("Gravité", "g", {"centre": True, "fmt": "0"}), ("Criticité", lambda x, i: f"=D{i}*E{i}", {"centre": True, "gras": True, "fmt": "0"}),
                        ("Niveau", lambda x, i: f'=IF(F{i}>=15,"Critique",IF(F{i}>=10,"Élevé",IF(F{i}>=5,"Modéré","Faible")))', {"centre": True, "gras": True}), ("Cause plausible", "cause"), ("Mesure proposée", "mesure"), ("Actions", "actions"),
                        ("Avis de l’équipe partenaire", v("Risques_majeurs", C_RIS[0]), sa), ("Cotation commune", v("Risques_majeurs", C_RIS[1]), sa), ("Date", v("Risques_majeurs", C_RIS[2]), dt),
                        ("Statut", lambda x, i: decision_simple([f"K{i}", f"L{i}"], f"M{i}", ID, P_FAC, JOUR, FV), {"gras": True})], maj, 30)
    xl.couleurs_statut(ris, f"G{r + 1}:G{r + len(maj)}", ["Élevé", "Critique", "Modéré", "Faible"])
    xl.finir(ris, r, 2, f"A{r}:N{r + len(maj)}", pages_large=2, col_repetees="A:B")

    # ------------------------------------------------------------------ points à arbitrer
    pts_ = [{"id": x["id"], "sujet": x["sujet"], "codes": x["codes"], "constat": x["constat"], "verif": x["verification"], "qui": x["qui"], "effet": m.incidence(x)} for x in m.arbitrages if x["statut"] != "Tranché"]
    pts_ += [{"id": d["id"], "sujet": d["sujet"], "codes": [d["etape"]], "constat": f"Proposition de notre équipe : {d['proposition'][0].lower() + d['proposition'][1:]}.", "verif": "Décision à prendre en revue du processus.", "qui": d["qui"], "effet": "Aucune incidence sur le score."} for d in m.proc["decisions_en_suspens"]]
    par, r = xl.feuille(wb, "Points_à_arbitrer", "Points à arbitrer en séance commune",
                        ["ARB : contradiction ou pièce manquante de l’audit. DS : décision nécessaire au processus. Les simulations de score sont indicatives."], [9, 32, 22, 46, 42, 30, 46, 36, 22, 12, 28], "accent", 8)
    s.declarer(F, "Points_à_arbitrer", C_ARB, "N°")
    xl.tableau(par, r, [("N°", "id", {"gras": True}), ("Sujet", "sujet", {"gras": True}), ("Codes ou étape", "codes"), ("Constat prudent", "constat"), ("Vérification à mener", "verif"), ("Qui peut répondre", "qui"), ("Incidence possible sur le score", "effet"),
                        ("Décision commune", v("Points_à_arbitrer", C_ARB[0]), sa), ("Décidée par", v("Points_à_arbitrer", C_ARB[1]), sa), ("Date", v("Points_à_arbitrer", C_ARB[2]), dt),
                        ("Statut", lambda x, i: decision_simple([f"H{i}", f"I{i}"], f"J{i}", ID, P_FAC, JOUR, FV), {"gras": True})], pts_, 30)
    xl.finir(par, r, 2, f"A{r}:K{r + len(pts_)}", pages_large=2, col_repetees="A:B")

    wb._sheets = [wb[x] for x in ("Bilan", "Confrontation", "Matrice_globale", "Risques_majeurs", "Processus_partenaire", "Points_à_arbitrer", "Équipe_partenaire", "Contrôles", "Listes")]
    xl.lisez_moi(wb, "Confrontation des audits et matrice globale", "Comparer les deux audits du domaine I sur les mêmes 73 codes, puis fixer des décisions communes et motivées.",
                 [m.part["libelle"], "Scores de notre équipe : attribués à notre équipe. " + ("Aucun score commun n’est établi." if m.part["commun"]["I"] is None else "Le score commun figure dans Bilan.")],
                 [("Bilan", "Comptes par lecture, avancement et scores aux différents niveaux."), ("Confrontation", "73 lignes : notre note, note partenaire, comparaison, décision motivée."), ("Matrice_globale", "22 critères lus comme conforme, partiel, manquant ou non vérifiable."),
                  ("Risques_majeurs", f"{len(maj)} risques de criticité 10 ou plus."), ("Points_à_arbitrer", f"{len(pts_)} points à trancher, avec leur incidence possible."), ("Processus_partenaire", "Observations et corrections de la seconde équipe, étape par étape, avec la réponse commune."), ("Équipe_partenaire", "Identité, version et relecture de la contribution."), ("Contrôles", "Calculs : validité de chaque ligne et de chaque décision."), ("Listes", "Catégories, poids et définition des quatre lectures.")],
                 ["Importez la contribution, ou remplissez Équipe_partenaire puis les colonnes jaunes de Confrontation. Reportez la version du document sur chaque ligne.", "Relisez la contribution, puis inscrivez le nom du relecteur et la date.", "Examinez d’abord les divergences et les points de vigilance, pièce à l’appui.",
                  "Pour retenir une note, remplissez le motif, l’autorité, la date, la note partenaire examinée et la note retenue. Si les catégories diffèrent, choisissez la catégorie retenue. Le statut dit ce qui manque.",
                  "Si une donnée change ensuite, la décision redevient « à reprendre » : relisez-la et mettez sa date à jour.", "Complétez ensuite la lecture commune des 22 critères et la réponse sur le processus."],
                 exemple=(["Code de preuve", "Note partenaire", "Catégorie partenaire", "Constat partenaire", "Source partenaire", "Version partenaire", "Décision motivée", "Autorité", "Note partenaire examinée", "Note retenue"], ["I1122", "1", "Enquête / Questionnaire", "Aucun questionnaire retrouvé", "Échange avec le service, compte rendu n° 2", "V1", "Absence d’enquête constatée avec le service du personnel", "Les deux équipes", "1", "0"]))
    return wb


def g_perime(sb: str, sd: str, base: str, dec: str) -> str:
    """Vrai si la base a changé depuis la décision enregistrée, alors que la décision est la même."""
    return f'AND({sb}<>"",NOT(EXACT({sb}&"",{base})),EXACT({sd}&"",{dec}))'


def apres(c: str, jour: str, FV: dict) -> str:
    """Date valide, au plus tôt celle de la contribution examinée."""
    return f"IF(({g.x_date(c, g.DATE_MIN_VERIF, jour)})=1,INT({c})>=INT(N({FV[pt.DATE_C]})),FALSE)"


def decision_simple(textes: list[str], quand: str, ID: str, fac: str, jour: str, FV: dict) -> str:
    """Statut d'une décision commune hors score : jamais recevable sans équipe partenaire identifiée et relue."""
    vide = "&".join(g.x_norme(c) for c in (*textes, quand)) + '=""'
    ok = "AND(" + ",".join(g.x_texte_ok(g.x_norme(c), fac) for c in textes) + f",{apres(quand, jour, FV)})"
    return f'=IF({vide},"{pt.A_ARBITRER}",IF({ID}<>"recevable","{pt.NON_RECEVABLE}"&{ID},IF({ok},"{pt.DECIDEE}","Décision incomplète")))'


def controles(ctl, m: Modele, a: int, b: int, cats: str, fac: str, jour: str, FV: dict, ID: str) -> dict[str, str]:
    """Formules de contrôle par code, mêmes règles que partenaire.ligne()."""
    c = lambda col, i: f"'Confrontation'!{col}{i}"
    K: dict[str, str] = {}
    k = lambda nom, i: f"{K[nom]}{i}"
    vers = g.x_norme(FV[pt.VERSION])
    rel = g.x_signature([FV[pt.RELU], FV[pt.DATE_R], FV[pt.VERSION]])
    poids = lambda cat: f'IFERROR(INDEX({plage("Listes", "B", 5, 16)},SUMPRODUCT(({cats}={cat})*(ROW({cats})-4))),0)'
    vide = lambda cols, i: "&".join(g.x_norme(c(x, i)) for x in cols) + '=""'

    def statut(i):
        v = lambda n: k(n, i)
        nr, lp = pt.NON_RECEVABLE, "igne partenaire à compléter ("
        manque = f'IF({v("note")}<>1,"note",IF({v("cat")}<1,"catégorie",IF({v("constat")}=0,"constat",IF({v("source")}=0,"source",IF({v("version")}=0,"version","nouvelle relecture")))))'
        d = [(v("d_motif") + "=0", "motif"), (v("d_aut") + "=0", "autorité"), (v("d_date") + "<>1", "date"), (v("d_note") + "<>1", "note retenue"), (v("d_exam") + "=0", "note partenaire examinée"), (v("cat_ret") + '=""', "catégorie retenue")]
        s = f'=IF(AND({v("recue")}=0,{v("dec_saisie")}=0),"{pt.ATTENDUE}",IF({ID}<>"recevable",IF({v("dec_saisie")}=1,"{nr}","Contribution à vérifier : ")&{ID},IF({v("recue")}=0,"{nr}aucune contribution sur ce code",'
        s += f'IF({v("ligne_ok")}=0,IF({v("dec_saisie")}=1,"{nr}l{lp}","L{lp}")&{manque}&")",IF({v("dec_saisie")}=0,"{pt.A_ARBITRER}",'
        s += "".join(f'IF({x},"Décision incomplète : {t}",' for x, t in d) + f'IF({v("perime")}=1,"{pt.PERIMEE}","{pt.DECIDEE}")' + ")" * (5 + len(d))
        return s

    cols = [("code", "Code de preuve", lambda i: f"={c('A', i)}"), ("recue", "Contribution présente", lambda i: f"=IF({vide('IJKLX', i)},0,1)"), ("dec_saisie", "Décision présente", lambda i: f"=IF({vide('QRSTUY', i)},0,1)"),
            ("note", "Note partenaire", lambda i: "=" + g.x_nombre(c("I", i))), ("t_cat", "Catégorie lue", lambda i: "=" + g.x_norme(c("J", i))), ("cat", "Catégorie", lambda i: "=" + g.x_liste(k("t_cat", i), cats)),
            ("constat", "Constat", lambda i: f"=IF({g.x_texte_ok(g.x_norme(c('K', i)), fac)},1,0)"), ("source", "Source", lambda i: f"=IF({g.x_texte_ok(g.x_norme(c('L', i)), fac)},1,0)"),
            ("version", "Version concordante", lambda i: f'=IF({g.x_norme(c("X", i))}="",0,IF({g.x_norme(c("X", i))}={vers},1,0))'),
            ("relue", "Ligne inchangée depuis la relecture", lambda i: f'=IF(AND({c("Z", i)}<>"",NOT(EXACT({c("Z", i)}&"",{g.x_signature([c(x, i) for x in "IJKLX"])})),EXACT({c("AA", i)}&"",{rel})),0,1)'),
            ("ligne_ok", "Ligne partenaire recevable", lambda i: f'=IF(AND({ID}="recevable",{k("note", i)}=1,{k("cat", i)}>=1,{k("constat", i)}=1,{k("source", i)}=1,{k("version", i)}=1,{k("relue", i)}=1),1,0)'),
            ("d_motif", "Motif", lambda i: f"=IF({g.x_texte_ok(g.x_norme(c('Q', i)), fac)},1,0)"), ("d_aut", "Autorité", lambda i: f"=IF({g.x_texte_ok(g.x_norme(c('R', i)), fac)},1,0)"),
            ("d_date", "Date", lambda i: f"=IF(({g.x_date(c('S', i), g.DATE_MIN_VERIF, jour)})=1,IF(ISNUMBER({FV[pt.DATE_C]}),IF(INT({c('S', i)})>=INT({FV[pt.DATE_C]}),1,-1),-1),0)"), ("d_note", "Note retenue", lambda i: "=" + g.x_nombre(c("T", i))),
            ("d_exam", "Note examinée", lambda i: f'=IF(AND(ISNUMBER({c("Y", i)}),ISNUMBER({c("I", i)})),IF({c("Y", i)}={c("I", i)},1,0),0)'),
            ("t_ret", "Catégorie retenue lue", lambda i: "=" + g.x_norme(c("U", i))),
            ("cat_ret", "Catégorie applicable", lambda i: f'=IF({k("t_ret", i)}="",IF({k("t_cat", i)}={g.x_norme(c("F", i))},{k("t_cat", i)},""),IF(SUMPRODUCT(--({cats}={k("t_ret", i)}))=1,{k("t_ret", i)},""))'),
            ("perime", "Décision périmée", lambda i: "=IF(" + g_perime(c("AB", i), c("AC", i), g.x_signature([c(x, i) for x in "EFIJKLX"]), g.x_signature([c(x, i) for x in "QRSTUY"])) + ",1,0)"),
            ("statut", "Statut", statut), ("eligible", "Décision recevable", lambda i: f'=IF({k("statut", i)}="{pt.DECIDEE}",1,0)'),
            ("retenue", "Note retenue utilisée", lambda i: f"=IF({k('eligible', i)}=1,{c('T', i)},0)"), ("poids", "Poids retenu", lambda i: f"=IF({k('eligible', i)}=1,{poids(k('cat_ret', i))},0)"),
            ("note_p", "Note partenaire utilisée", lambda i: f"=IF({k('ligne_ok', i)}=1,{c('I', i)},0)"), ("poids_p", "Poids partenaire", lambda i: f"=IF({k('ligne_ok', i)}=1,{poids(k('t_cat', i))},0)")]
    for j, (nom, _, _) in enumerate(cols, 1):
        K[nom] = xl.L(j)
    xl.entete(ctl, a - 1, [t for _, t, _ in cols], 32)
    for i in range(a, b + 1):
        for j, (_, _, f) in enumerate(cols, 1):
            xl.ecrire(ctl, i, j, f(i), couleur="gris", taille=8, retour=False)
    xl.finir(ctl, a - 1, 1, pages_large=2, col_repetees="A:A")
    ctl.sheet_view.zoomScale = 85
    return K


def couleurs_lecture(ws, zone: str) -> None:
    a = zone.split(":")[0]
    for t, c in (("Conforme", "DDEFD9"), ("Partiel", "FFF0C2"), ("Manquant", "F3B7B2"), ("Non vérifiable", "E3E8EA")):
        xl.regle(ws, zone, f'{a}="{t}"', c)


def ligne_bilan(ws, i, titre, code, score, commun, gras, fondc=None, partenaire="Non communiqué"):
    for j, (x, o) in enumerate(((titre, {"gras": gras}), (code, {"centre": True, "gras": True}), (float(score) if score is not None else "Incomplet", {"fmt": xl.PCT, "centre": True, "gras": gras}), (partenaire, {"fmt": xl.PCT, "centre": True, "gras": gras}), (commun, {"fmt": xl.PCT, "centre": True, "gras": gras})), 1):
        xl.ecrire(ws, i, j, x, remplissage=fondc, **o)


# ---------------------------------------------------------------------------------------- modèle de contribution
def modele_partenaire(m: Modele):
    wb = xl.classeur("Modèle de contribution de l’équipe partenaire", "Séance 1")
    cats = xl.feuille(wb, "Listes", "Valeurs autorisées", [""], [32, 20], "gris", 2)[0]
    for i, c in enumerate(m.categories, 5):
        xl.ecrire(cats, i, 1, c["intitule"], brut=True)
    for i, t in enumerate(MATRICE.values(), 5):
        xl.ecrire(cats, i, 2, t, brut=True)
    fic, r = xl.feuille(wb, "Équipe_partenaire", "Identité et démarche", ["Merci d’indiquer la version de votre audit et les acteurs rencontrés."], [44, 80], "accent", 2)
    xl.entete(fic, r, ["Rubrique", "Valeur"])
    for i, k in enumerate(FICHE, r + 1):
        xl.ecrire(fic, i, 1, k, gras=True, brut=True)
        xl.ecrire(fic, i, 2, None, xl.DATE if k.startswith("Date") else None, saisie=True)
    xl.finir(fic, r)
    ws, r = xl.feuille(wb, "Preuves", "Vos notes et constats pour les 73 codes", ["Remplissez les colonnes jaunes. Laissez une note vide si elle est inconnue : un zéro signifie que vous attribuez la note 0."], [10, 10, 44, 12, 26, 46, 46], "petrole", 7)
    xl.tableau(ws, r, [("Code de preuve", lambda c, _: c, {"gras": True}), ("Critère", lambda c, _: m.refx[c]["code_critere"], {"centre": True}), ("Libellé exact de la preuve", lambda c, _: m.refx[c]["libelle_preuve"].strip(), {"brut": True}),
                       *[(c, lambda x, _: None, {"saisie": True, "centre": c == "Note partenaire"}) for c in C_PART]], m.codes, 30)
    b = r + len(m.codes)
    xl.valider(ws, f"D{r + 1}:D{b}", "decimal", 0, 5, "Note de 0 à 5.")
    xl.liste(ws, f"E{r + 1}:E{b}", "=" + plage("Listes", "A", 5, 16))
    xl.finir(ws, r, 1, f"A{r}:G{b}")
    wc, r = xl.feuille(wb, "Critères", "Votre lecture des 22 critères", ["Conforme : une pièce lue répond à tout le critère. Partiel : un élément est signalé. Manquant : l’équipement est signalé absent. Non vérifiable : aucune trace descriptive, ou traces contradictoires."], [10, 44, 22], "petrole", 3)
    xl.tableau(wc, r, [("Critère", lambda c, _: c, {"gras": True}), ("Intitulé", lambda c, _: m.titre(c)), ("Lecture partenaire", lambda c, _: None, {"saisie": True, "centre": True})], m.criteres)
    xl.liste(wc, f"C{r + 1}:C{r + 22}", "=" + plage("Listes", "B", 5, 8))
    xl.finir(wc, r, paysage=False)
    we, r = xl.feuille(wb, "Processus", "Vos remarques sur le processus proposé", [f"Processus examiné : {m.proc['identite']['nom']} ({m.proc['identite']['version']})."], [8, 32, 50, 50], "petrole", 4)
    xl.tableau(we, r, [("Étape", "id", {"gras": True}), ("Intitulé", "nom", {"gras": True}), ("Ce que vous avez observé", lambda x, _: None, {"saisie": True}), ("Correction proposée", lambda x, _: None, {"saisie": True})], m.proc["etapes"])
    xl.finir(we, r)
    wb._sheets = [wb[x] for x in ("Équipe_partenaire", "Preuves", "Critères", "Processus", "Listes")]
    xl.lisez_moi(wb, "Contribution de l’équipe partenaire", "Recueillir les notes, constats et remarques de la seconde équipe Infrastructures, sur les mêmes 73 codes.", ["Modèle vide : aucune contribution n’a été reçue."],
                 [("Équipe_partenaire", "Nom ou numéro, membres, date, démarche."), ("Preuves", "73 lignes à remplir : note, catégorie, constat, source."), ("Critères", "Lecture des 22 critères."), ("Processus", "Observations et corrections par étape."), ("Listes", "Catégories et lectures autorisées.")],
                 ["Enregistrez ce fichier sous un nouveau nom, puis remplissez les cellules jaunes.", "Pour chaque note, indiquez la source : pièce lue, visite ou échange, avec sa date.", "Placez le fichier rempli dans Contributions_partenaire/, puis lancez l’import décrit dans 90_Technique/REGENERER.md."],
                 exemple=(["Code de preuve", "Note partenaire", "Catégorie partenaire", "Constat partenaire", "Source partenaire"], ["I5227", "4", "Rapport officiel", "Extincteurs contrôlés dans deux bâtiments sur quatre", "Rapport du 12/11/2026, service de sécurité"]))
    return wb


if __name__ == "__main__":
    from office import en_parallele
    from saisies import Saisies
    s, m = Saisies(), Modele()
    en_parallele(xl.enregistrer, [(generer(m, s), FICHIERS[F]), (modele_partenaire(m), MODELE_PARTENAIRE)])
    print("écrits :", FICHIERS[F], MODELE_PARTENAIRE)
