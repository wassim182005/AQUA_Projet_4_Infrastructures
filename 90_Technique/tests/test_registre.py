# -*- coding: utf-8 -*-
"""Preuves : une entrée ne confirme rien sans trace complète. Python et Excel sont comparés sur les mêmes cas."""
from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path

from outils import Bilan, jour, seances

import g_registre
import g_risques
import pieces as pc
import regles as g
import xl
from commun import TRAVAIL
from modele import Modele
from saisies import Saisies

T = Bilan("Registre des preuves")
m = Modele()
C = dict(zip(("code", "type", "titre", "nature", "support", "dispo", "niv", "det", "lieu", "ddoc", "vers", "conf", "acces", "fic", "par", "dver", "rem", "ref", "auth", "peri", "vali", "ret"), pc.COL))


def e(**k) -> dict:
    return {C[a]: v for a, v in k.items() if v is not None}


PLACE = dict(code="I5227", type="Pièce", titre="Rapport fictif de contrôle", nature="Rapport officiel", support="Papier", dispo="Consultable sur place", niv=2, det="Service fictif de sécurité",
             lieu="Bureau fictif, classeur rouge", par="Lectrice Fictive", dver=jour(3), ref="Compte rendu de lecture n° 4")
ABSENT = dict(code="I1122", type="Constat d’absence", titre="Questionnaire fictif", ref="Constat n° 7", auth="Signée", par="Témoin Fictif", dver=jour(2))
sans = lambda d, *k, **n: {**{a: b for a, b in d.items() if a not in k}, **n}

racine = Path(tempfile.mkdtemp(prefix="pieces_", dir=TRAVAIL.mkdir(parents=True, exist_ok=True) or TRAVAIL))
(racine / "Pieces" / "I5").mkdir(parents=True)
(racine / "Pieces" / "I5" / "I5227_fictif.txt").write_text("contenu fictif", encoding="utf-8")
(racine / "Pieces" / "vide.txt").write_text("", encoding="utf-8")
DEPOT = sans(PLACE, "ref", dispo="Déposée dans le dossier", support="Numérique", fic="Pieces/I5/I5227_fictif.txt")
ctrl = lambda l: pc.controler_fichiers(l, m, racine, racine / "Pieces")

# nom, entrées saisies, (codes consultés, codes justifiés), état de la première entrée
CAS = [
    ("deux cellules seulement", [e(code="I1111", niv=2)], (0, 0), "Incomplète : type d’entrée"),
    ("trois cellules", [e(code="I1111", type="Pièce", niv=2)], (0, 0), "Incomplète : intitulé de la pièce"),
    ("consultation sur place complète", [e(**PLACE)], (1, 1), pc.ETATS[3]),
    ("fichier déposé et présent", [e(**DEPOT)], (1, 1), pc.ETATS[3]),
    ("chemin plausible, fichier inexistant", [e(**sans(DEPOT, fic="Pieces/I5/I52/I522/I5227_rapport-extincteurs_2026-11-12_v1.pdf"))], (0, 0), "Fichier introuvable"),
    ("chemin absolu", [e(**sans(DEPOT, fic="C:/Windows/win.ini"))], (0, 0), "Chemin refusé : il doit être relatif et rester dans Pieces/"),
    ("chemin hors du dossier", [e(**sans(DEPOT, fic="Pieces/../../x.pdf"))], (0, 0), "Chemin refusé : il doit être relatif et rester dans Pieces/"),
    ("fichier vide", [e(**sans(DEPOT, fic="Pieces/vide.txt"))], (0, 0), "Fichier vide"),
    ("déposée sans chemin", [e(**sans(DEPOT, "fic"))], (0, 0), "Contradiction : pièce dite déposée, sans chemin de fichier"),
    ("code inconnu", [e(**sans(PLACE, code="I9999"))], (0, 0), "Code de preuve inconnu"),
    ("code avec joker", [e(**sans(PLACE, code="I522?"))], (0, 0), "Code de preuve inconnu"),
    ("code avec espaces et minuscule", [e(**sans(PLACE, code="\u00a0i5227 "))], (1, 1), pc.ETATS[3]),
    ("type collé hors liste", [e(**sans(PLACE, type="Document"))], (0, 0), "Type d’entrée non reconnu"),
    ("niveau 2,5", [e(**sans(PLACE, niv=2.5))], (0, 0), "Niveau non reconnu : 0, 1, 2 ou 3"),
    ("niveau écrit en texte", [e(**sans(PLACE, niv="deux"))], (0, 0), "Niveau non reconnu : 0, 1, 2 ou 3"),
    ("nature collée hors liste", [e(**sans(PLACE, nature="Photocopie"))], (0, 0), "Valeur non reconnue : nature réelle"),
    ("vérificateur vide (espaces)", [e(**sans(PLACE, par="   \u00a0"))], (0, 0), "Incomplète : vérificateur"),
    ("détenteur factice", [e(**sans(PLACE, det="à compléter"))], (0, 0), "Incomplète : détenteur confirmé"),
    ("lieu factice", [e(**sans(PLACE, lieu="???"))], (0, 0), "Incomplète : lieu réel ou conditions d’accès"),
    ("accès contrôlé sans lieu", [e(**sans(PLACE, "lieu", acces="Autorisation fictive n° 12, lecture sur poste", conf="Restreint"))], (1, 1), pc.ETATS[3]),
    ("date de vérification future", [e(**sans(PLACE, dver=jour(-5)))], (0, 0), "Date de vérification non valide"),
    ("date écrite en texte", [e(**sans(PLACE, dver="hier"))], (0, 0), "Date de vérification non valide"),
    ("document postérieur à la vérification", [e(**sans(PLACE, ddoc=jour(1)))], (0, 0), "Contradiction : document postérieur à sa vérification"),
    ("accès refusé, consultation déclarée", [e(**sans(PLACE, dispo="Accès refusé"))], (0, 0), "Contradiction : consultation déclarée sans accès à la pièce"),
    ("niveau 3 sans périmètre", [e(**sans(PLACE, niv=3, ddoc=jour(40)))], (0, 0), "Incomplète : périmètre contrôlé"),
    ("niveau 3 complet", [e(**sans(PLACE, niv=3, ddoc=jour(40), peri="Bâtiment fictif A", vali="Valide un an, échéance relevée"))], (1, 1), pc.ETATS[4]),
    ("existence signalée", [e(code="I1111", type="Pièce", titre="Attestation fictive", niv=0)], (0, 0), pc.ETATS[0]),
    ("existence attestée", [e(code="I1111", type="Pièce", titre="Attestation fictive", niv=1, det="Service fictif", ref="Courriel du service", par="Lectrice Fictive", dver=jour(1))], (0, 0), pc.ETATS[1]),
    ("absence sans authentification", [e(**sans(ABSENT, "auth"))], (0, 0), "Incomplète : authentification du constat"),
    ("absence non signée", [e(**sans(ABSENT, auth="Non signée"))], (0, 0), "Incomplète : authentification du constat"),
    ("absence documentée", [e(**ABSENT)], (0, 1), pc.ETATS[2]),
    ("absence après un refus d’accès", [e(**sans(ABSENT, dispo="Accès refusé"))], (0, 0), "Contradiction : une pièce inaccessible ou disponible n’est pas une pièce absente"),
    ("absence avec un niveau 2", [e(**sans(ABSENT, niv=2))], (0, 0), "Contradiction : une absence n’a pas de niveau de consultation"),
    ("entrée retirée", [e(**sans(PLACE, ret="Oui", rem="Pièce remplacée"))], (0, 0), pc.RETIREE),
    ("doublon exact", [e(**PLACE), e(**PLACE)], (1, 1), pc.ETATS[3]),
    ("deux pièces, un code", [e(**PLACE), e(**sans(PLACE, titre="Second rapport fictif"))], (1, 1), pc.ETATS[3]),
    ("affirmations contraires", [e(**sans(PLACE, code="I1122")), e(**ABSENT)], (1, 0), pc.ETATS[3]),
    ("contradiction levée par retrait", [e(**sans(PLACE, code="I1122", ret="Oui")), e(**ABSENT)], (0, 1), pc.RETIREE),
]
FAIBLE = e(code="I5227", type="Pièce", titre="Note fictive ancienne", niv=1, det="Ancien détenteur fictif", ref="Lettre fictive", par="Lecteur Fictif", dver=jour(1), lieu="Ancien lieu fictif")
FORTE = e(**sans(PLACE, niv=3, ddoc=jour(40), peri="Bâtiment fictif A", vali="Valide un an"))
CAS += [("faible puis forte", [FAIBLE, FORTE], (1, 1), pc.ETATS[1]), ("forte puis faible", [FORTE, FAIBLE], (1, 1), pc.ETATS[4])]


def python() -> None:
    for nom, lignes, (cons, just), et in CAS:
        ev = pc.evaluer(ctrl(lignes), m)
        k = m.compteurs(ev)
        T(f"{nom} [état]", ev[0]["etat"], et)
        T(f"{nom} [compteurs]", (k["consultes"], k["justifies"]), (cons, just))
        T(f"{nom} [entrées conservées]", k["entrees"], len(lignes))
    r = [pc.par_code(pc.evaluer(ctrl(l), m), m)["I5227"]["retenue"][C["lieu"]] for l in ([FAIBLE, FORTE], [FORTE, FAIBLE])]
    T("ordre des lignes sans effet sur la fiche retenue", r, ["Bureau fictif, classeur rouge"] * 2)
    eg = [e(**sans(PLACE, titre="Rapport fictif B", lieu="Lieu fictif B")), e(**sans(PLACE, titre="Rapport fictif A", lieu="Lieu fictif A"))]
    T("égalité : première ligne retenue", pc.par_code(pc.evaluer(ctrl(eg), m), m)["I5227"]["retenue"][C["lieu"]], "Lieu fictif B")
    eg[1][C["dver"]] = jour(0)
    T("égalité : vérification la plus récente retenue", pc.par_code(pc.evaluer(ctrl(eg), m), m)["I5227"]["retenue"][C["lieu"]], "Lieu fictif A")

    # une ancienne vérification ne couvre pas une fiche ou un fichier modifié
    l = ctrl([e(**PLACE)])
    l[0][C["det"]] = "Autre détenteur fictif"
    T("fiche modifiée", pc.evaluer(l, m)[0]["etat"], pc.PERIMEE)
    T("fiche modifiée, après un nouveau passage", pc.evaluer(ctrl(l), m)[0]["etat"], pc.PERIMEE)
    l[0][C["dver"]] = jour(0)
    T("nouvelle vérification", pc.evaluer(ctrl(l), m)[0]["etat"], pc.ETATS[3])
    l = ctrl([e(**DEPOT)])
    f = racine / "Pieces" / "I5" / "I5227_fictif.txt"
    f.write_text("autre contenu", encoding="utf-8")
    l = ctrl(l)
    T("contenu du fichier modifié", pc.evaluer(l, m)[0]["etat"], pc.CONTENU)
    T("contenu modifié, second passage", pc.evaluer(ctrl(l), m)[0]["etat"], pc.CONTENU)
    f.write_text("contenu fictif", encoding="utf-8")
    l = ctrl([e(**DEPOT)])
    f.rename(f.with_suffix(".bak"))
    T("fichier supprimé ensuite", pc.evaluer(ctrl(l), m)[0]["etat"], "Fichier introuvable")
    f.with_suffix(".bak").rename(f)
    l = ctrl([e(**sans(PLACE, "det"))])
    l[0][C["det"]] = "Service fictif"
    T("entrée complétée après un passage", pc.evaluer(ctrl(l), m)[0]["etat"], pc.ETATS[3])
    T("ligne vidée oubliée", ctrl([{"Fiche contrôlée": "x", "Vérification contrôlée": "y"}]), [])


def excel() -> None:
    dossier = Path(tempfile.mkdtemp(prefix="registre_", dir=TRAVAIL))
    p = dossier / "Registre.xlsx"
    s = Saisies()
    s.valeurs = {}
    xl.enregistrer(g_registre.generer(m, s), p)
    entetes = [*pc.COL, *g_registre.C_CALC, *pc.C_CTRL]
    L = {c: xl.L(i) for i, c in enumerate(entetes, 1)}
    vider = [("Pièces", f"A6:{L[pc.COL[-1]]}10", None), ("Pièces", f"{L[pc.C_CTRL[0]]}6:{L[pc.C_CTRL[-1]]}10", None)]
    lire = [("Pièces", f"{L[g_registre.C_CALC[0]]}6"), ("Compteurs", "G11"), ("Compteurs", "G14"), ("Compteurs", "G19"), ("Compteurs", "G20"), ("Registre", "P6"), ("Registre", "V6"), ("Registre", "R78"), ("Registre", "Q78")]
    etapes, attendus = [], []
    for nom, lignes, _, _ in CAS:
        suivies = ctrl(lignes)
        w = list(vider) + [("Pièces", f"{L[c]}{i}", v) for i, x in enumerate(suivies, 6) for c, v in x.items()]
        ev = pc.evaluer(suivies, m)
        k, pr = m.compteurs(ev), pc.par_code(ev, m)["I5228"]
        etapes.append((w, lire))
        attendus.append((nom, ev[0]["etat"], k["consultes"], k["justifies"], k["entrees"], k["a_completer"]))
    # dépôt saisi sans passage du script, puis fiche contrôlée modifiée dans Excel
    brut = e(**DEPOT)
    etapes.append((vider + [("Pièces", f"{L[c]}6", v) for c, v in brut.items()], lire))
    attendus.append(("dépôt non contrôlé", pc.ATTENTE, 0, 0, 1, 1))
    suivi = ctrl([e(**PLACE)])[0]
    etapes.append((vider + [("Pièces", f"{L[c]}6", v) for c, v in suivi.items()] + [("Pièces", f"{L[C['lieu']]}6", "Autre lieu fictif")], lire))
    attendus.append(("fiche modifiée dans Excel", pc.PERIMEE, 0, 0, 1, 1))
    etapes.append((vider, lire))
    attendus.append(("table vidée", None, 0, 0, 0, 0))
    for (nom, et, cons, just, nb, corr), r in zip(attendus, seances(p, etapes)):
        T(f"Excel, {nom}", (r[0] or None, r[1], r[2], r[3]), (et, cons, just, nb))
        T(f"Excel, {nom} [à corriger]", r[4], corr)
        if nom == "deux cellules seulement":
            T("Excel, cas signalé par l’audit : Registre!P6 et V6", (r[5], r[6]), (0, "Non"))

    # métadonnées : tout vient de la même entrée, dans les deux ordres
    ligne = 6 + m.codes.index("I5227")
    cel = [("Registre", f"{c}{ligne}") for c in "LMNOPQRSTVW"]
    for nom, l in (("faible puis forte", [FAIBLE, FORTE]), ("forte puis faible", [FORTE, FAIBLE])):
        r = seances(p, [(vider + [("Pièces", f"{L[c]}{i}", v) for i, x in enumerate(ctrl(l), 6) for c, v in x.items()], cel)])[0]
        d = jour(40)
        T(f"Excel, métadonnées d’une seule entrée, {nom}", r, [2, "Rapport officiel", "Papier", "Consultable sur place", 3, "Service fictif de sécurité", "Bureau fictif, classeur rouge", f"{d.day}/{d.month}/{d.year}", "À préciser", "Oui", pc.ETATS[4]])

    # aller et retour : saisies relues, registre et K03 régénérés
    import openpyxl
    from office import essai
    s.declarer("registre", "Pièces", [*pc.COL, *pc.C_CTRL])
    for nom, l, just in (("deux justifiés", [e(**PLACE), e(**ABSENT)], 2), ("retrait d’une entrée valide", [e(**sans(PLACE, ret="Oui")), e(**ABSENT)], 1)):
        s.valeurs = {"registre": {"Pièces": [{c: ({"date": v.strftime("%Y-%m-%d")} if hasattr(v, "strftime") else v) for c, v in x.items()} for x in l]}}
        q = dossier / "R2.xlsx"
        xl.enregistrer(g_registre.generer(m, s), q)
        s.recolter("registre", q)
        k = m.compteurs(g_registre.pieces(s, m))
        m.lier(s)
        xl.enregistrer(g_risques.generer(m, s), dossier / "K.xlsx")
        w1, w2 = openpyxl.load_workbook(q, data_only=True), openpyxl.load_workbook(dossier / "K.xlsx", data_only=True)
        k03 = next(r[3].value for r in w2["Tableau_de_bord"].iter_rows(min_row=6) if r[0].value == "K03")
        T(f"K03 après régénération, {nom}", (w1["Compteurs"]["G14"].value, k["justifies"], round(k03 * 73, 9)), (just, just, just))
    shutil.rmtree(dossier, ignore_errors=True)


if __name__ == "__main__":
    try:
        python()
        excel()
    finally:
        shutil.rmtree(racine, ignore_errors=True)
    sys.exit(T.fin())
