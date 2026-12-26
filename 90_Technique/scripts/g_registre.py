# -*- coding: utf-8 -*-
"""Registre_preuves.xlsx : une ligne par code de preuve, une table de pièces liée, des compteurs séparés."""
from __future__ import annotations

from datetime import datetime

import pieces as pc
import regles as rg_
import textes
import xl
from commun import FICHIERS, PIECES
from modele import EXISTENCE, Modele
from regles import CONF, DISPO, SUPPORTS
from xl import plage

F = "registre"
NB_PIECES = 120
RELANCE_P1, RELANCE = datetime(2027, 1, 5), datetime(2027, 1, 10)
C_PIECES = pc.COL
C_CALC = ["État de l’entrée", "Rang retenu"]  # formules, entre les saisies et les colonnes du script
C_REG = ["Relance faite le", "Réponse reçue"]
NIVEAUX = [(0, "Existence signalée", "Quelqu’un mentionne la pièce. Aucun écrit ne l’atteste."),
           (1, "Existence attestée", "Le détenteur confirme par écrit que la pièce existe."),
           (2, "Pièce consultée", "Un membre de l’équipe a lu la pièce, sur place ou en ligne, et l’a consigné."),
           (3, "Pièce consultée et contrôlée", "Date, périmètre et validité ont aussi été vérifiés.")]


def generer(m: Modele, s):
    s.reinitialiser(F)
    wb = xl.classeur("Registre des preuves — Domaine I, Infrastructures", "Livrable 2 : répertoire des preuves")
    n = len(m.codes)
    p1 = {c for e in m.ecarts if e["priorite"] == "P1" for c in e["codes"]}

    reg, _ = xl.feuille(wb, "Registre", "Registre des 73 codes de preuve",
                        ["Trois questions pour chaque code : que demande la grille ? que rapporte l’équipe ? quelle pièce peut-on réellement consulter, et où ?",
                         "Les colonnes « Pièce primaire » se remplissent depuis la feuille « Pièces ». Un dossier de dépôt prévu ne prouve pas le lieu de conservation actuel."],
                        [9, 34, 24, 40, 38, 18, 8, 31, 18, 34, 40, 10, 17, 14, 17, 11, 19, 20, 15, 19, 24, 9, 22, 34, 34, 28, 20, 13, 13, 26, 21, 11], "petrole", 9)
    pie, _ = xl.feuille(wb, "Pièces", "Pièces réellement consultées ou localisées",
                        ["Une ligne par pièce. Plusieurs pièces peuvent porter le même code : le poids du code ne change pas.",
                         "Un code et un niveau ne suffisent pas : la colonne « État de l’entrée » indique ce qui manque. Seule une entrée complète compte. Les champs exigés figurent dans « Listes »."],
                        [11, 17, 34, 24, 18, 22, 12, 24, 28, 13, 18, 15, 26, 36, 22, 13, 34, 30, 20, 28, 28, 11, 40, 9, 30, 16, 16], "accent", 10)
    cpt, _ = xl.feuille(wb, "Compteurs", "Compteurs des preuves",
                        ["Quatre notions distinctes : codes attendus, codes notés, codes dont l’existence est attestée, pièces dont la consultation est documentée.",
                         "Un code compte une seule fois, même avec plusieurs pièces. Un code en contradiction n’est pas justifié."],
                        [46, 11, 11, 11, 11, 11, 13], "petrole", 7)
    lst, _ = xl.feuille(wb, "Listes", "Valeurs autorisées et champs exigés", ["Listes utilisées par la feuille « Pièces », puis champs exigés pour chaque type d’entrée."], [32, 32, 70, 46, 26, 26, 18, 26], "gris", 4)
    ctl, _ = xl.feuille(wb, "Contrôle_pièces", "Contrôle des entrées, ligne par ligne",
                        ["Feuille calculée : ne rien saisir. Chaque ligne contrôle la même ligne de « Pièces ». 1 : valide ; 0 : vide ; -1 : refusé."], [12] * 40, "gris", 12)

    # ------------------------------------------------------------------ listes
    r = 4
    xl.entete(lst, r, ["Niveau de vérification", "Nom", "Définition"])
    for k, (num, nom, d) in enumerate(NIVEAUX, r + 1):
        xl.ecrire(lst, k, 1, num, "0", centre=True)
        xl.ecrire(lst, k, 2, nom, gras=True)
        xl.ecrire(lst, k, 3, d)
    rm = r + 6
    xl.entete(lst, rm, ["État obtenu", "Entrée", "Champs exigés", "Effet"])
    for k, x in enumerate(pc.MINIMA, rm + 1):
        for j, v in enumerate(x, 1):
            xl.ecrire(lst, k, j, v, gras=j == 1)
    rl = rm + len(pc.MINIMA) + 2
    listes = {"nature": [c["intitule"] for c in m.categories], "dispo": DISPO, "support": SUPPORTS, "conf": CONF, "type": rg_.TYPES, "authent": rg_.AUTHENT, "ouinon": rg_.OUI_NON, "factice": rg_.FACTICES}
    xl.entete(lst, rl, ["Nature (catégorie du modèle)", "Disponibilité", "Support", "Confidentialité", "Type d’entrée", "Authentification", "Entrée retirée", "Textes refusés"])
    LISTE = {}
    for col, (nom, vals) in enumerate(listes.items(), 1):
        for k, v in enumerate(vals, rl + 1):
            xl.ecrire(lst, k, col, v, brut=True)
        LISTE[nom] = plage("Listes", xl.L(col), rl + 1, rl + len(vals))
    ra = rl + len(rg_.FACTICES) + 2
    xl.ecrire(lst, ra, 1, "Date du jour (calculée)", gras=True)
    xl.ecrire(lst, ra, 2, "=TODAY()", xl.DATE)
    JOUR = f"'Listes'!$B${ra}"
    xl.ajuster(lst, 5)
    xl.finir(lst, 4, pages_haut=1)

    # ------------------------------------------------------------------ pièces
    P0 = 5
    pa, pb = P0 + 1, P0 + NB_PIECES
    s.declarer(F, "Pièces", [*C_PIECES, *pc.C_CTRL])
    lignes = pc.controler_fichiers(s.lignes(F, "Pièces"), m)
    entetes = [*C_PIECES, *C_CALC, *pc.C_CTRL]
    xl.entete(pie, P0, entetes, 32)
    xl.bandeau(pie, P0 - 1, [("Pièce", 1, 14), ("Vérification", 15, 21), ("Retrait", 22, 22), ("Résultat calculé", 23, 24), ("Rempli par le script", 25, 27)])
    dates = ("Date du document", "Date de vérification")
    for k in range(NB_PIECES):
        x = lignes[k] if k < len(lignes) else {}
        for j, c in enumerate(C_PIECES, 1):
            xl.ecrire(pie, pa + k, j, x.get(c), xl.DATE if c in dates else None, saisie=True, brut=True)
        for c in pc.C_CTRL:
            xl.ecrire(pie, pa + k, entetes.index(c) + 1, x.get(c), couleur="gris", brut=True, retour=c == "Contrôle du fichier", taille=8)
    P = {c: xl.L(j) for j, c in enumerate(entetes, 1)}
    rp = lambda c: plage("Pièces", P[c], pa, pb)
    zone = lambda c: f"{P[c]}{pa}:{P[c]}{pb}"
    xl.liste(pie, zone("Code de preuve"), plage("Registre", "A", 6, 5 + n).join(["=", ""]), "Code de preuve de I1111 à I5228.")
    K = controle_pieces(ctl, P, pa, pb, LISTE, JOUR, plage("Registre", "A", 6, 5 + n))
    for i in range(pa, pb + 1):
        xl.ecrire(pie, i, entetes.index(C_CALC[0]) + 1, f"='Contrôle_pièces'!{K['etat']}{i}", gras=True)
        xl.ecrire(pie, i, entetes.index(C_CALC[1]) + 1, f"='Contrôle_pièces'!{K['rang']}{i}", "0", centre=True)
    e_ = P[C_CALC[0]]
    for t, c in (("documenté", "DDEFD9"), ("attestée", "DDEFD9"), ("signalée", "E6EFF2"), ("retirée", "E3E8EA"), ("attente", "FFF0C2"), ("", "FAD7B5")):
        for zz in (f"A{pa}:A{pb}", f"{e_}{pa}:{e_}{pb}"):
            xl.regle(pie, zz, f'ISNUMBER(SEARCH("{t}",${e_}{pa}))' if t else f'LEN(${e_}{pa})>0', c)
    xl.liste(pie, zone("Authentification de la trace"), "=" + LISTE["authent"], "Obligatoire pour un constat d’absence. « Non signée » ne suffit pas.")
    xl.liste(pie, zone("Entrée retirée"), rg_.OUI_NON, "Oui : l’entrée reste lisible, mais ne compte plus. Indiquez la raison dans Remarque.")
    xl.liste(pie, zone("Type d’entrée"), ["Pièce", "Constat d’absence"], "Un constat d’absence doit être daté, attribué et signé ou authentifié.")
    xl.liste(pie, zone("Nature réelle"), "=" + LISTE["nature"], "Nature de la pièce consultée, qui peut différer de la nature attendue.")
    xl.liste(pie, zone("Support"), SUPPORTS)
    xl.liste(pie, zone("Disponibilité"), "=" + LISTE["dispo"])
    xl.liste(pie, zone("Niveau de vérification"), ["0", "1", "2", "3"], "0 : signalée. 1 : existence attestée par écrit. 2 : consultée. 3 : consultée et contrôlée. Laissez vide pour un constat d’absence.")
    xl.liste(pie, zone("Confidentialité"), CONF)
    for c in dates:
        xl.valider(pie, zone(c), "date", "DATE(1980,1,1)", "DATE(2040,12,31)", "Date au format jj/mm/aaaa.")
    xl.finir(pie, P0, 1, f"A{P0}:{xl.L(len(entetes))}{pb}", pages_large=3, col_repetees="A:A", zone=f"A{P0 - 1}:{P[C_CALC[1]]}{P0 + max(25, len(lignes) + 5)}")

    # ------------------------------------------------------------------ registre
    R0 = 5
    a, b = R0 + 1, R0 + n
    s.declarer(F, "Registre", C_REG, "Code de preuve")
    xl.bandeau(reg, R0 - 1, [("Référentiel", 1, 5), ("Demandé par la grille", 6, 6), ("Rapporté par l’équipe", 7, 11), ("Pièce primaire (feuille Pièces)", 12, 23), ("Vérification et relance", 24, 32)])

    def depuis(col, defaut):
        def f(x, i):
            c = f"INDEX({rp(col)},$AF{i})"
            v = f'TEXT({c},"jj/mm/aaaa")' if col.startswith("Date") else c
            if col == "Version ou échéance":
                d = f'INDEX({rp("Date du document")},$AF{i})'
                v = f'IF({d}="","",DAY({d})&"/"&MONTH({d})&"/"&YEAR({d})&IF({c}="",""," ; "))&{c}'
            return f'=IF($AF{i}="","{defaut}",IF({v}="","{defaut}",{v}))'
        return f

    def ligne_src(x, _):
        return f"DetailInfrastructure_Finalise (1).xlsx, projet4!K{m.base[x]['ligne'] if 'ligne' in m.base[x] else m.codes.index(x) + 2} et N{m.codes.index(x) + 2}"

    lib = lambda niv: lambda x, _: f"{m.refx[x][f'code_{niv}']} — {m.refx[x][f'libelle_{niv}'].strip()}"
    kp = lambda c: plage("Contrôle_pièces", K[c], pa, pb)
    codeP, rang, poids = kp("code"), kp("rang"), kp("poids")
    nb_rang = lambda i, *ks: "+".join(f'COUNTIFS({codeP},$A{i},{rang},{k})' for k in ks)
    conflit = lambda i: f'AND({nb_rang(i, 2)}>0,{nb_rang(i, 1, 3, 4)}>0)'
    retenu = lambda i: f'IF($AF{i}="",0,INDEX({rang},$AF{i}))'

    def statut(x, i):
        r = retenu(i)
        noms = "".join(f'IF({r}={k},"{pc.ETATS[k]}",' for k in (4, 3, 2, 1))
        actives = f'$L{i}-COUNTIFS({codeP},$A{i},{kp("etat")},"{pc.RETIREE}")-COUNTIFS({codeP},$A{i},{kp("etat")},"{pc.DOUBLON}")'
        return f'=IF({conflit(i)},"{pc.STATUTS_CODE[-1]}",{noms}IF(COUNTIFS({codeP},$A{i},{rang},0)>0,"{pc.ETATS[0]}",IF({actives}>0,"{pc.STATUTS_CODE[1]}","{pc.STATUTS_CODE[0]}")))))))'
    cols = [
        ("Code de preuve", lambda x, _: x, {"gras": True}),
        ("Libellé exact de la preuve", lambda x, _: m.refx[x]["libelle_preuve"].strip(), {"brut": True}),
        ("Champ", lib("champ"), {"brut": True}),
        ("Référence", lib("reference"), {"brut": True}),
        ("Critère", lib("critere"), {"brut": True}),
        ("Nature attendue", lambda x, _: m.base[x]["categorie"], {"brut": True}),
        ("Note initiale sur 5", lambda x, _: m.base[x]["note"], {"centre": True, "fmt": "0"}),
        ("Source de l’appréciation", ligne_src, {"brut": True}),
        ("Existence", lambda x, _: EXISTENCE[m.fiches[x]["existence"]]),
        ("Trace secondaire", lambda x, _: m.fiches[x]["trace"] or "Aucune : seule la note est connue"),
        ("Réserve", lambda x, _: m.fiches[x]["reserve"]),
        ("Entrées dans Pièces", lambda x, i: f"=COUNTIF({codeP},$A{i})", {"centre": True, "fmt": "0"}),
        ("Nature réelle", depuis("Nature réelle", "Non connue")),
        ("Support", depuis("Support", "Non connu")),
        ("Disponibilité", depuis("Disponibilité", "Disponibilité à vérifier")),
        ("Niveau de vérification", lambda x, i: f"=IF({retenu(i)}>=3,{retenu(i)}-1,IF({retenu(i)}=1,1,0))", {"centre": True, "fmt": "0"}),
        ("Détenteur confirmé", depuis("Détenteur confirmé", "Non confirmé")),
        ("Lieu réel de conservation", depuis("Lieu réel de conservation", "Lieu non communiqué")),
        ("Date ou version", depuis("Version ou échéance", "Non communiquée")),
        ("Accès et confidentialité", depuis("Confidentialité", "À préciser")),
        ("Fichier déposé", depuis("Fichier déposé (chemin relatif)", "Aucun")),
        ("Code justifié", lambda x, i: f'=IF(AND({retenu(i)}>=2,NOT({conflit(i)})),"Oui","Non")', {"centre": True, "gras": True}),
        ("Statut de la preuve", statut, {"gras": True}),
        ("Vérification demandée", lambda x, _: m.fiches[x]["verif"]),
        ("Pièce à demander", lambda x, _: m.fiches[x]["piece"]),
        ("Service à interroger (proposition)", lambda x, _: m.fiches[x]["ou"]),
        ("Membre chargé du suivi", lambda x, _: m.nom_membre(m.champ_de(x))),
        ("Échéance de relance proposée", lambda x, _: RELANCE_P1 if x in p1 else RELANCE, {"fmt": xl.DATE, "centre": True}),
        ("Relance faite le", lambda x, _: s.valeur(F, "Registre", x, "Relance faite le"), {"fmt": xl.DATE, "saisie": True, "centre": True}),
        ("Réponse reçue", lambda x, _: s.valeur(F, "Registre", x, "Réponse reçue"), {"saisie": True}),
        ("Dossier de dépôt prévu", lambda x, _: "", {}),
        ("Entrée retenue (rang dans Pièces)", lambda x, i: f'=IF(SUMPRODUCT(MAX(({codeP}=$A{i})*{poids}))=0,"",MATCH(SUMPRODUCT(MAX(({codeP}=$A{i})*{poids})),{poids},0))', {"centre": True, "fmt": "0", "couleur": "gris"}),
    ]
    xl.tableau(reg, R0, cols, m.codes, 44)
    for i, c in enumerate(m.codes, a):
        x = m.refx[c]
        d = f"Pieces/{x['code_champ']}/{x['code_reference']}/{x['code_critere']}"
        xl.lien(reg, i, len(cols) - 1, d, d)
    xl.valider(reg, f"AC{a}:AC{b}", "date", "DATE(2026,12,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    xl.regle(reg, f"I{a}:I{b}", f'I{a}="{EXISTENCE["A"]}"', "FAD7B5")
    xl.regle(reg, f"I{a}:I{b}", f'I{a}="{EXISTENCE["S"]}"', "E6EFF2")
    xl.regle(reg, f"V{a}:V{b}", f'V{a}="Oui"', "DDEFD9")
    xl.regle(reg, f"W{a}:W{b}", f'OR(W{a}="{pc.STATUTS_CODE[1]}",W{a}="{pc.STATUTS_CODE[-1]}")', "FAD7B5")
    xl.finir(reg, R0, 2, f"A{R0}:{xl.L(len(cols))}{b}", pages_large=4, col_repetees="A:B")

    # ------------------------------------------------------------------ compteurs
    K0 = 4
    cpt.row_dimensions[3].height = 28
    CH = ["I1", "I2", "I3", "I4", "I5"]
    xl.entete(cpt, K0, ["Compteur", *CH, "Domaine I"])
    rg = lambda col: plage("Registre", col, a, b)
    mes = [
        ("Codes de preuve attendus", lambda c: f'COUNTIFS({rg("C")},"{c} — *")'),
        ("Codes notés dans la version de départ", lambda c: f'COUNTIFS({rg("C")},"{c} — *",{rg("G")},">=0")'),
        ("Codes avec existence signalée par une trace secondaire", lambda c: f'COUNTIFS({rg("C")},"{c} — *",{rg("I")},"{EXISTENCE["S"]}")'),
        ("Codes avec absence signalée, à confirmer", lambda c: f'COUNTIFS({rg("C")},"{c} — *",{rg("I")},"{EXISTENCE["A"]}")'),
        ("Codes sans information transmise, hors la note", lambda c: f'COUNTIFS({rg("C")},"{c} — *",{rg("I")},"{EXISTENCE["N"]}")'),
        ("Codes avec existence attestée ou pièce consultée", lambda c: f'COUNTIFS({rg("C")},"{c} — *",{rg("P")},">=1",{rg("W")},"<>{pc.STATUTS_CODE[-1]}")'),
        ("Codes avec une consultation documentée (niveau 2 ou 3)", lambda c: f'COUNTIFS({rg("C")},"{c} — *",{rg("P")},">=2")'),
        ("Pièces dont la consultation est documentée", lambda c: f'COUNTIFS({codeP},"{c}*",{rang},">=3")'),
        ("Constats d’absence documentés", lambda c: f'COUNTIFS({codeP},"{c}*",{rang},2)'),
        ("Codes justifiés (numérateur de l’indicateur K03)", lambda c: f'COUNTIFS({rg("C")},"{c} — *",{rg("V")},"Oui")'),
    ]
    for k, (t, f) in enumerate(mes, K0 + 1):
        xl.ecrire(cpt, k, 1, t, gras=True)
        for j, c in enumerate(CH, 2):
            xl.ecrire(cpt, k, j, "=" + f(c), "0", centre=True)
        xl.ecrire(cpt, k, 7, f"=SUM(B{k}:F{k})", "0", centre=True, gras=True, remplissage="clair")
    k = K0 + len(mes) + 1
    xl.ecrire(cpt, k, 1, "Part des codes justifiés (indicateur K03, cible proposée 100 %)", gras=True)
    for j in range(2, 8):
        xl.ecrire(cpt, k, j, f'=IF({xl.L(j)}{K0 + 1}=0,"ND",{xl.L(j)}{k - 1}/{xl.L(j)}{K0 + 1})', xl.PCT, centre=True, gras=True, remplissage="clair" if j == 7 else None)
    k += 1  # quatrième état de l'information ; placé ici pour garder l'adresse des autres compteurs
    xl.ecrire(cpt, k, 1, "Codes avec information indirecte : la trace concerne un sujet voisin", gras=True)
    for j, c in enumerate(CH, 2):
        xl.ecrire(cpt, k, j, f'=COUNTIFS({rg("C")},"{c} — *",{rg("I")},"{EXISTENCE["I"]}")', "0", centre=True)
    xl.ecrire(cpt, k, 7, f"=SUM(B{k}:F{k})", "0", centre=True, gras=True, remplissage="clair")
    fk = k
    xl.entete(cpt, k + 2, ["Suivi des entrées de « Pièces »", *CH, "Toutes"])
    suivi = [("Entrées conservées", lambda c: f'COUNTIFS({codeP},"{c}*")'), ("Entrées à compléter, à corriger ou en attente", lambda c: f'COUNTIFS({codeP},"{c}*",{rang},-1)-COUNTIFS({codeP},"{c}*",{kp("etat")},"{pc.RETIREE}")-COUNTIFS({codeP},"{c}*",{kp("etat")},"{pc.DOUBLON}")'),
             ("Doublons", lambda c: f'COUNTIFS({codeP},"{c}*",{kp("etat")},"{pc.DOUBLON}")'), ("Entrées retirées", lambda c: f'COUNTIFS({codeP},"{c}*",{kp("etat")},"{pc.RETIREE}")'),
             ("Codes en contradiction", lambda c: f'COUNTIFS({rg("C")},"{c} — *",{rg("W")},"{pc.STATUTS_CODE[-1]}")')]
    for k, (t, f) in enumerate(suivi, fk + 3):
        xl.ecrire(cpt, k, 1, t, gras=True)
        for j, c in enumerate(CH, 2):
            xl.ecrire(cpt, k, j, "=" + f(c), "0", centre=True)
        total = {0: f'SUM({kp("remplie")})', 1: f'COUNTIFS({kp("remplie")},1,{rang},-1)-G{fk + 5}-G{fk + 6}'}.get(k - fk - 3, f"SUM(B{k}:F{k})")
        xl.ecrire(cpt, k, 7, "=" + total, "0", centre=True, gras=True, remplissage="clair")
    xl.ecrire(cpt, k + 2, 1, f'="Une note n’est pas une preuve : "&G{K0 + 2}&" codes sont notés, "&G{K0 + 10}&" sont justifiés. "&IF(G{K0 + 7}=0,"Le dossier transmis ne permet pas de déterminer quelles pièces primaires les auditeurs ont consultées.","Consultation documentée pour "&G{K0 + 7}&" code(s).")', bordure=False, couleur="gris", italique=True)
    cpt.merge_cells(start_row=k + 2, start_column=1, end_row=k + 2, end_column=7)
    cpt.row_dimensions[k + 2].height = 30
    xl.finir(cpt)
    xl.ajuster(cpt, K0 + 1, k)

    wb.move_sheet("Compteurs", -1)
    xl.lisez_moi(wb, "Registre des preuves du domaine I", "Indiquer, pour chacun des 73 codes, ce que la grille demande, ce que l’équipe rapporte et la pièce que l’on peut consulter.",
                 [statut_registre(lignes, m)],
                 [("Registre", "Une ligne par code : hiérarchie, nature attendue, note, trace, réserve, pièce, relance."),
                  ("Compteurs", "Codes attendus, notés, signalés, attestés et pièces consultées, par champ."),
                  ("Pièces", "Table à remplir : une ligne par pièce ou par constat d’absence."),
                  ("Contrôle_pièces", "Calculs : validité de chaque champ, état et rang de chaque entrée."),
                  ("Listes", "Valeurs autorisées, niveaux de vérification et champs exigés.")],
                 ["Filtrez le registre par champ ou par membre, puis demandez les pièces au service proposé.",
                  "Pour chaque réponse, ajoutez une ligne dans Pièces. La colonne « État de l’entrée » dit ce qui manque ; le registre et les compteurs suivent.",
                  "Déposez le fichier dans le dossier du critère, puis lancez generer_tout.py : le script vérifie que le fichier existe. Avant ce passage, l’entrée reste en attente.",
                  "Une pièce consultable uniquement sur place se décrit sans être copiée : lieu, détenteur, lecteur, date et référence du compte rendu de lecture.",
                  "Si la pièce n’existe pas, choisissez « Constat d’absence » : référence du constat, auteur, date et authentification. Un refus ou un lieu inconnu ne prouve pas une absence.",
                  "Après une modification, refaites la vérification et mettez sa date à jour : une ancienne vérification ne couvre pas une fiche changée."],
                 exemple=(["Code de preuve", "Type d’entrée", "Intitulé de la pièce", "Nature réelle", "Support", "Disponibilité", "Niveau de vérification", "Détenteur confirmé", "Lieu réel de conservation", "Vérifié par", "Date de vérification", "Référence de la trace"],
                          ["I5227", "Pièce", "Rapport de contrôle des extincteurs, bâtiment A", "Rapport officiel", "Papier", "Consultable sur place", "2", "Service de sécurité", "Bureau du service, classeur rouge", "Nom et prénom du lecteur", "Date de lecture", "Compte rendu de lecture n° 4"]))
    return wb


def controle_pieces(ctl, P: dict, pa: int, pb: int, LISTE: dict, JOUR: str, codes: str) -> dict[str, str]:
    """Écrit les formules de contrôle, mêmes règles que pieces.etat(). Renvoie nom -> lettre de colonne."""
    c = lambda nom, i: f"'Pièces'!{P[nom]}{i}"
    K: dict[str, str] = {}
    k = lambda nom, i: f"{K[nom]}{i}"
    txt = lambda nom: lambda i: f'=IF({rg_.x_texte_ok(rg_.x_norme(c(nom, i)), LISTE["factice"])},1,0)'
    lis = lambda nom, l: lambda i: "=" + rg_.x_liste(k(nom, i), LISTE[l])
    nor = lambda nom: lambda i: "=" + rg_.x_norme(c(nom, i))
    I, INC = pc.ETATS, "Incomplète : "

    def etat(i):
        v = lambda n: k(n, i)
        ab, pi = f"{v('type')}=2", f"{v('type')}=1"
        r = [(f"{v('retrait')}=1", pc.RETIREE), (f'{v("code")}=""', INC + "code de preuve"), (f"{v('connu')}=0", "Code de preuve inconnu"),
             (f"{v('type')}=0", INC + "type d’entrée"), (f"{v('type')}=-1", "Type d’entrée non reconnu")]
        r += [(f"{v(a)}=-1", f"Valeur non reconnue : {b}") for a, b in (("nature", "nature réelle"), ("support", "support"), ("dispo", "disponibilité"), ("conf", "confidentialité"), ("authent", "authentification de la trace"), ("retrait", "entrée retirée"))]
        r += [(f"{v('niveau')}=-1", "Niveau non reconnu : 0, 1, 2 ou 3"), (f"{v('d_doc')}=-1", "Date du document non valide"), (f"{v('d_ver')}=-1", "Date de vérification non valide"),
              (f"{v('ordre')}=-1", "Contradiction : document postérieur à sa vérification"),
              (f"AND({ab},{v('niveau')}>0)", "Contradiction : une absence n’a pas de niveau de consultation"),
              (f"AND({ab},{v('dispo')}>=1,{v('dispo')}<=4)", "Contradiction : une pièce inaccessible ou disponible n’est pas une pièce absente"),
              (f"AND({pi},{v('niveau')}>=2,{v('dispo')}>=3)", "Contradiction : consultation déclarée sans accès à la pièce"),
              (f"AND({pi},{v('dispo')}=1,{v('chemin')}=0)", "Contradiction : pièce dite déposée, sans chemin de fichier"),
              (f"{v('titre')}=0", INC + "intitulé de la pièce"), (f"AND({pi},{v('niveau')}=-2)", INC + "niveau de vérification"),
              (f"{v('perime')}=1", pc.PERIMEE)]
        s = "".join(f"IF({cond},{rg_.xq(t)}," for cond, t in r)
        s += f"IF(AND({v('chemin')}=1,{v('fichier')}<>1),IF({v('fichier')}=-1,{c('Contrôle du fichier', i)},{rg_.xq(pc.ATTENTE)}),"
        s += f"IF(AND({pi},{v('niveau')}=0),{rg_.xq(I[0])},"
        b = [(f"AND({ab},{v('trace')}=0)", "référence du constat"), (f"AND({ab},OR({v('authent')}<1,{v('authent')}>3))", "authentification du constat"),
             (f"AND({pi},{v('detenteur')}=0)", "détenteur confirmé"), (f"AND({pi},{v('niveau')}=1,{v('trace')}=0)", "référence de l’écrit")]
        n2 = f"{pi},{v('niveau')}>=2"
        b += [(f"AND({n2},{v('nature')}=0)", "nature réelle"), (f"AND({n2},{v('support')}=0)", "support"), (f"AND({n2},{v('dispo')}=0)", "disponibilité"), (f"AND({n2},{v('lieu')}=0)", "lieu réel ou conditions d’accès"),
              (f"AND({n2},{v('chemin')}=0,{v('trace')}=0)", "fichier ou compte rendu de lecture"), (f"AND({pi},{v('niveau')}=3,{v('d_doc')}=0)", "date du document"), (f"AND({pi},{v('niveau')}=3,{v('perimetre')}=0)", "périmètre contrôlé"),
              (f"AND({pi},{v('niveau')}=3,{v('validite')}=0)", "validité contrôlée"), (f"{v('verif')}=0", "vérificateur"), (f"{v('d_ver')}=0", "date de vérification")]
        s += "".join(f"IF({cond},{rg_.xq(INC + t)}," for cond, t in b)
        s += f"IF({ab},{rg_.xq(I[2])},IF({v('niveau')}=1,{rg_.xq(I[1])},IF({v('niveau')}=2,{rg_.xq(I[3])},{rg_.xq(I[4])})))"
        return f'=IF({v("remplie")}=0,"",{s}{")" * (len(r) + 2 + len(b))})'

    zc = lambda nom: f"${K[nom]}${pa}:${K[nom]}${pb}"
    cols = [("remplie", "Ligne remplie", lambda i: f"=IF(SUMPRODUCT(--(LEN(TRIM(SUBSTITUTE('Pièces'!{P[C_PIECES[0]]}{i}:{P[C_PIECES[-1]]}{i}&\"\",CHAR(160),\" \")))>0))>0,1,0)"),
            ("code", "Code normalisé", lambda i: f"=UPPER({rg_.x_norme(c('Code de preuve', i))})"),
            ("connu", "Code connu", lambda i: f'=IF({k("code", i)}="",0,SUMPRODUCT(--({codes}={k("code", i)})))'),
            ("t_type", "Type lu", nor("Type d’entrée")), ("type", "Type", lis("t_type", "type")),
            ("niveau", "Niveau", lambda i: f'=IF(ISNUMBER({c("Niveau de vérification", i)}),IF(AND({c("Niveau de vérification", i)}>=0,{c("Niveau de vérification", i)}<=3,{c("Niveau de vérification", i)}=INT({c("Niveau de vérification", i)})),{c("Niveau de vérification", i)},-1),IF({rg_.x_norme(c("Niveau de vérification", i))}="",-2,-1))'),
            ("t_nature", "Nature lue", nor("Nature réelle")), ("nature", "Nature", lis("t_nature", "nature")), ("t_support", "Support lu", nor("Support")), ("support", "Support", lis("t_support", "support")),
            ("t_dispo", "Disponibilité lue", nor("Disponibilité")), ("dispo", "Disponibilité", lis("t_dispo", "dispo")), ("t_conf", "Confidentialité lue", nor("Confidentialité")), ("conf", "Confidentialité", lis("t_conf", "conf")),
            ("t_authent", "Authentification lue", nor("Authentification de la trace")), ("authent", "Authentification", lis("t_authent", "authent")), ("t_retrait", "Retrait lu", nor("Entrée retirée")), ("retrait", "Retrait", lis("t_retrait", "ouinon")),
            ("titre", "Intitulé", txt("Intitulé de la pièce")), ("detenteur", "Détenteur", txt("Détenteur confirmé")), ("t_lieu", "Lieu", txt("Lieu réel de conservation")), ("t_acces", "Conditions d’accès", txt("Conditions d’accès")),
            ("lieu", "Lieu ou accès", lambda i: f"=MAX({k('t_lieu', i)},{k('t_acces', i)})"),
            ("trace", "Référence", txt("Référence de la trace")), ("perimetre", "Périmètre", txt("Périmètre contrôlé")), ("validite", "Validité", txt("Validité contrôlée")), ("verif", "Vérificateur", txt("Vérifié par")),
            ("d_doc", "Date du document", lambda i: "=" + rg_.x_date(c("Date du document", i), rg_.DATE_MIN_DOC, JOUR)), ("d_ver", "Date de vérification", lambda i: "=" + rg_.x_date(c("Date de vérification", i), rg_.DATE_MIN_VERIF, JOUR)),
            ("ordre", "Ordre des dates", lambda i: f"=IF(AND({k('d_doc', i)}=1,{k('d_ver', i)}=1),IF({c('Date du document', i)}>{c('Date de vérification', i)},-1,1),0)"),
            ("chemin", "Chemin indiqué", lambda i: f'=IF({rg_.x_norme(c("Fichier déposé (chemin relatif)", i))}="",0,1)'),
            ("s_fiche", "Fiche actuelle", lambda i: "=" + rg_.x_signature([c(x, i) for x in pc.FICHE])), ("s_verif", "Vérification actuelle", lambda i: "=" + rg_.x_signature([c(x, i) for x in pc.VERIF])),
            ("fichier", "Fichier contrôlé", lambda i: f'=IF(OR({c("Contrôle du fichier", i)}="",NOT(EXACT({c("Fiche contrôlée", i)}&"",{k("s_fiche", i)}))),0,IF(LEFT({c("Contrôle du fichier", i)},7)="Présent",1,-1))'),
            ("perime", "Vérification périmée", lambda i: f'=IF(AND(OR({k("type", i)}=2,{k("niveau", i)}>0),{k("d_ver", i)}=1,{c("Fiche contrôlée", i)}<>"",NOT(EXACT({c("Fiche contrôlée", i)}&"",{k("s_fiche", i)})),EXACT({c("Vérification contrôlée", i)}&"",{k("s_verif", i)})),1,0)'),
            ("etat0", "État avant doublons", etat),
            ("rang0", "Rang avant doublons", lambda i: "=" + "".join(f'IF({k("etat0", i)}={rg_.xq(t)},{n},' for n, t in I.items()) + "-1" + ")" * len(I)),
            ("cle", "Clé de la pièce", lambda i: "=" + k("code", i) + '&"|"&' + rg_.x_signature([c(x, i) for x in ("Type d’entrée", "Intitulé de la pièce", "Fichier déposé (chemin relatif)", "Référence de la trace", "Date du document")])),
            ("double", "Doublon", lambda i: f"=IF({k('rang0', i)}<0,0,IF(SUMPRODUCT(({zc('cle')}={k('cle', i)})*({zc('rang0')}>=0)*(({zc('rang0')}>{k('rang0', i)})+({zc('rang0')}={k('rang0', i)})*(ROW({zc('rang0')})<ROW())))>0,1,0))"),
            ("etat", "État", lambda i: f'=IF({k("double", i)}=1,{rg_.xq(pc.DOUBLON)},{k("etat0", i)})'), ("rang", "Rang", lambda i: f"=IF({k('double', i)}=1,-1,{k('rang0', i)})"),
            ("poids", "Poids de classement", lambda i: f"=IF({k('rang', i)}<1,0,{k('rang', i)}*10^10+INT({c('Date de vérification', i)})*10^4+9999-(ROW()-{pa}))")]
    for j, (nom, _, _) in enumerate(cols, 1):
        K[nom] = xl.L(j)
    xl.entete(ctl, pa - 1, [t for _, t, _ in cols], 32)
    for i in range(pa, pb + 1):
        for j, (nom, _, f) in enumerate(cols, 1):
            x = xl.ecrire(ctl, i, j, f(i), couleur="gris", taille=8, retour=False)
            assert len(x.value) < 8000, (nom, len(x.value))
    xl.finir(ctl, pa - 1, 0, pages_large=4, zone=f"A{pa - 1}:{xl.L(len(cols))}{pa + 14}")
    ctl.sheet_view.zoomScale = 85
    return K


def pieces(s, m: Modele | None = None) -> list[dict]:
    """Entrées évaluées, fichiers déposés contrôlés au passage."""
    m = m or Modele()
    return pc.evaluer(pc.controler_fichiers(s.lignes(F, "Pièces"), m), m)


def statut_registre(lignes: list[dict], m: Modele) -> str:
    k = m.compteurs(pc.evaluer(lignes, m))
    if not lignes:
        return textes.consultation(k) + " " + textes.jointes(k)
    return f"Codes justifiés : {k['justifies']} sur {k['attendus']}, dont {k['consultes']} par une consultation documentée. Entrées à compléter ou à corriger : {k['a_completer']}."


def dossiers(m: Modele) -> int:
    """Crée les 22 dossiers de dépôt (champ / référence / critère), sans aucun fichier."""
    for x in m.ref:
        (PIECES / x["code_champ"] / x["code_reference"] / x["code_critere"]).mkdir(parents=True, exist_ok=True)
    return len({(x["code_champ"], x["code_reference"], x["code_critere"]) for x in m.ref})


if __name__ == "__main__":
    from saisies import Saisies
    s, m = Saisies(), Modele()
    print(dossiers(m), "dossiers")
    xl.enregistrer(generer(m, s), FICHIERS[F])
    print("écrit :", FICHIERS[F])
