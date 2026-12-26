# -*- coding: utf-8 -*-
"""Pièces du registre : champs minimaux, état de chaque entrée, entrée retenue par code, compteurs.

Les mêmes règles sont écrites en formules dans Registre_preuves.xlsx (g_registre.py). Le contrôle des
fichiers déposés n'est possible qu'ici : Excel affiche le résultat du dernier passage du script.
"""
from __future__ import annotations

from datetime import date
from pathlib import Path

import regles as g
from commun import L2, PIECES

COL = ["Code de preuve", "Type d’entrée", "Intitulé de la pièce", "Nature réelle", "Support", "Disponibilité", "Niveau de vérification", "Détenteur confirmé",
       "Lieu réel de conservation", "Date du document", "Version ou échéance", "Confidentialité", "Conditions d’accès", "Fichier déposé (chemin relatif)",
       "Vérifié par", "Date de vérification", "Remarque", "Référence de la trace", "Authentification de la trace", "Périmètre contrôlé", "Validité contrôlée", "Entrée retirée"]
C_CTRL = ["Contrôle du fichier", "Fiche contrôlée", "Vérification contrôlée"]  # remplies par le script, reprises d'une génération à l'autre
FICHE = [c for c in COL if c not in ("Niveau de vérification", "Vérifié par", "Date de vérification", "Remarque", "Entrée retirée")]
VERIF = ["Niveau de vérification", "Vérifié par", "Date de vérification"]

# (état, rang) ; rang : -1 non retenue, 0 signalée, 1 attestée, 2 absence, 3 consultée, 4 contrôlée
RETIREE, DOUBLON = "Entrée retirée", "Doublon"
ETATS = {0: "Existence signalée", 1: "Existence attestée", 2: "Absence documentée", 3: "Consultation documentée", 4: "Consultation et contrôles documentés"}
ATTENTE = "En attente du contrôle du fichier par le script"
CONTENU = "Contenu du fichier modifié depuis la vérification"
PERIMEE = "Vérification à refaire : la fiche a changé"
MINIMA = [
    ("Existence signalée", "Pièce, niveau 0", "Code, type, intitulé.", "Rien : l’indication est conservée, sans effet sur les compteurs de preuve."),
    ("Existence attestée", "Pièce, niveau 1", "En plus : détenteur confirmé, référence de l’écrit qui atteste l’existence, vérificateur, date de vérification.", "Compte dans « existence attestée ». Ne vaut pas consultation."),
    ("Consultation documentée", "Pièce, niveau 2", "En plus : nature réelle, support, disponibilité « Déposée » ou « Consultable sur place », lieu réel ou conditions d’accès, fichier déposé et contrôlé ou référence du compte rendu de lecture.", "Compte dans « pièce consultée » et justifie le code."),
    ("Consultation et contrôles documentés", "Pièce, niveau 3", "En plus : date du document, périmètre contrôlé, validité contrôlée.", "Compte dans « pièce consultée » et justifie le code."),
    ("Absence documentée", "Constat d’absence", "Code, type, intitulé de la pièce recherchée, référence du constat, authentification (signée, message daté de son auteur ou visa), auteur du constat, date. Aucun niveau.", "Justifie le code sans jamais compter comme pièce consultée."),
]


def _fichier_ok(x: dict, fiche: str) -> bool:
    return str(x.get("Contrôle du fichier") or "").startswith("Présent") and x.get("Fiche contrôlée") == fiche


def etat(x: dict, codes, natures, jour: date | None = None) -> tuple[str, int]:
    """État et rang d'une entrée, dans l'ordre exact des formules du classeur."""
    v = lambda c: x.get(c)
    t = lambda c: g.texte_ok(v(c))
    code = g.norme(v("Code de preuve")).upper()
    genre = g.liste_ok(v("Type d’entrée"), g.TYPES)
    absence = genre == g.TYPES[1]
    niv = v("Niveau de vérification")
    vide = g.norme(niv) == ""
    n = int(niv) if g.nombre_ok(niv, 0, 3) and niv == int(niv) else (None if vide else -1)
    dispo = g.liste_ok(v("Disponibilité"), g.DISPO)
    rd = g.DISPO.index(dispo) + 1 if dispo else 0
    retrait = g.liste_ok(v("Entrée retirée"), g.OUI_NON)
    if retrait == "Oui":
        return RETIREE, -1
    if not code:
        return "Incomplète : code de preuve", -1
    if code not in codes:
        return "Code de preuve inconnu", -1
    if genre is None:
        return ("Incomplète : type d’entrée" if g.norme(v("Type d’entrée")) == "" else "Type d’entrée non reconnu"), -1
    for c, vals in (("Nature réelle", natures), ("Support", g.SUPPORTS), ("Disponibilité", g.DISPO), ("Confidentialité", g.CONF), ("Authentification de la trace", g.AUTHENT), ("Entrée retirée", g.OUI_NON)):
        if g.norme(v(c)) and g.liste_ok(v(c), vals) is None:
            return f"Valeur non reconnue : {c.lower()}", -1
    if n == -1:
        return "Niveau non reconnu : 0, 1, 2 ou 3", -1
    dd, dv = v("Date du document"), v("Date de vérification")
    if g.norme(dd) and not g.date_ok(dd, g.DATE_MIN_DOC, jour):
        return "Date du document non valide", -1
    if g.norme(dv) and not g.date_ok(dv, g.DATE_MIN_VERIF, jour):
        return "Date de vérification non valide", -1
    if g.norme(dd) and g.norme(dv) and g.serie(dd) > g.serie(dv):
        return "Contradiction : document postérieur à sa vérification", -1
    fiche = g.signature(v(c) for c in FICHE)
    chemin = g.norme(v("Fichier déposé (chemin relatif)")) != ""
    if absence and (n or 0) > 0:
        return "Contradiction : une absence n’a pas de niveau de consultation", -1
    if absence and rd in (1, 2, 3, 4):
        return "Contradiction : une pièce inaccessible ou disponible n’est pas une pièce absente", -1
    if not absence and (n or 0) >= 2 and rd in (3, 4, 5):
        return "Contradiction : consultation déclarée sans accès à la pièce", -1
    if not absence and rd == 1 and not chemin:
        return "Contradiction : pièce dite déposée, sans chemin de fichier", -1
    if not t("Intitulé de la pièce"):
        return "Incomplète : intitulé de la pièce", -1
    if not absence and n is None:
        return "Incomplète : niveau de vérification", -1
    sf, sv = x.get("Fiche contrôlée"), x.get("Vérification contrôlée")
    if (absence or n) and g.norme(dv) and sf and sf != fiche and sv == g.signature(v(c) for c in VERIF):
        return PERIMEE, -1
    if chemin and not _fichier_ok(x, fiche):
        c = str(x.get("Contrôle du fichier") or "")
        return (c if c and not c.startswith("Présent") and x.get("Fiche contrôlée") == fiche else ATTENTE), -1
    if not absence and n == 0:
        return ETATS[0], 0
    trace = t("Référence de la trace")
    if absence:
        besoins = [("référence du constat", trace), ("authentification du constat", g.liste_ok(v("Authentification de la trace"), g.AUTHENT[:3]) is not None)]
    else:
        besoins = [("détenteur confirmé", t("Détenteur confirmé"))]
        if n == 1:
            besoins += [("référence de l’écrit", trace)]
        else:
            besoins += [("nature réelle", g.norme(v("Nature réelle")) != ""), ("support", g.norme(v("Support")) != ""), ("disponibilité", rd in (1, 2)),
                        ("lieu réel ou conditions d’accès", t("Lieu réel de conservation") or t("Conditions d’accès")), ("fichier ou compte rendu de lecture", chemin or trace)]
        if n == 3:
            besoins += [("date du document", g.norme(dd) != ""), ("périmètre contrôlé", t("Périmètre contrôlé")), ("validité contrôlée", t("Validité contrôlée"))]
    besoins += [("vérificateur", t("Vérifié par")), ("date de vérification", g.norme(dv) != "")]
    for nom, ok in besoins:
        if not ok:
            return f"Incomplète : {nom}", -1
    rang = 2 if absence else {1: 1, 2: 3, 3: 4}[n]
    return ETATS[rang], rang


def _cle(x: dict) -> str:
    """Deux entrées de même clé décrivent la même pièce."""
    return g.signature([g.norme(x.get("Code de preuve")).upper(), x.get("Type d’entrée"), x.get("Intitulé de la pièce"), x.get("Fichier déposé (chemin relatif)"), x.get("Référence de la trace"), x.get("Date du document")]).casefold()


def poids(x: dict, i: int) -> int:
    """Classement des entrées d'un code : rang, puis vérification la plus récente, puis première ligne."""
    if x["rang"] < 1:
        return 0
    return x["rang"] * 10 ** 10 + g.serie(x["Date de vérification"]) * 10 ** 4 + 9999 - i


def evaluer(lignes: list[dict], m, jour: date | None = None) -> list[dict]:
    """Toutes les entrées, dans l'ordre du classeur, avec leur état, leur rang et leur poids."""
    codes, natures = set(m.codes), [c["intitule"] for c in m.categories]
    out = []
    for i, x in enumerate(lignes):
        e, r = etat(x, codes, natures, jour)
        out.append({**x, "ligne": i, "code": g.norme(x.get("Code de preuve")).upper(), "etat": e, "rang": r, "cle": _cle(x)})
    for x in out:
        if x["rang"] >= 0:
            jumeau = [y for y in out if y is not x and y["rang"] >= 0 and y["cle"] == x["cle"] and (y["rang"], -y["ligne"]) > (x["rang"], -x["ligne"])]
            x["_double"] = bool(jumeau)
    for x in out:
        if x.pop("_double", False):
            x["etat"], x["rang"] = DOUBLON, -1
        x["poids"] = poids(x, x["ligne"])
    return out


STATUTS_CODE = ["Aucune entrée", "Entrée à compléter ou à corriger", *ETATS.values(), "Contradiction à trancher"]


def par_code(evaluees: list[dict], m) -> dict[str, dict]:
    """Pour chaque code : entrée retenue pour toutes les métadonnées, contradiction éventuelle, justification."""
    out = {}
    for c in m.codes:
        l = [x for x in evaluees if x["code"] == c]
        r = max(l, key=lambda x: x["poids"], default=None)
        r = r if r and r["poids"] else None
        absence, presence = any(x["rang"] == 2 for x in l), any(x["rang"] in (1, 3, 4) for x in l)
        conflit = absence and presence
        rang = r["rang"] if r else 0
        actives = [x for x in l if x["etat"] not in (RETIREE, DOUBLON)]
        statut = STATUTS_CODE[-1] if conflit else ETATS[rang] if r else ETATS[0] if any(x["rang"] == 0 for x in l) else STATUTS_CODE[1] if actives else STATUTS_CODE[0]
        out[c] = {"entrees": len(l), "retenue": r, "conflit": conflit, "statut": statut, "niveau": {1: 1, 3: 2, 4: 3}.get(rang, 0),
                  "atteste": rang in (1, 3, 4) and not conflit, "consulte": rang >= 3, "absent": rang == 2 and not conflit, "justifie": rang >= 2 and not conflit}
    return out


def controler_fichiers(lignes: list[dict], m, racine: Path = L2, dossier: Path = PIECES) -> list[dict]:
    """Passage du script : contrôle les chemins déposés et enregistre ce qui a été vérifié.

    Une fiche modifiée sans nouvelle vérification (niveau, vérificateur, date) garde son ancienne trace : elle reste « à refaire ».
    """
    codes, natures, out = set(m.codes), [c["intitule"] for c in m.categories], []
    for x in lignes:
        x = dict(x)
        if not any(g.norme(x.get(c)) for c in COL):
            continue  # ligne vidée : la trace technique disparaît avec elle
        fiche, verif = g.signature(x.get(c) for c in FICHE), g.signature(x.get(c) for c in VERIF)
        f = g.controle_fichier(x.get("Fichier déposé (chemin relatif)"), racine, dossier)
        ancien, sf, sv = str(x.get("Contrôle du fichier") or ""), x.get("Fiche contrôlée"), x.get("Vérification contrôlée")
        if sf and sv == verif:  # déjà vérifiée : seule une nouvelle vérification peut couvrir un changement
            if sf == fiche and ancien.startswith("Présent") and f.startswith("Présent") and f != ancien:
                x["Contrôle du fichier"] = CONTENU
            elif sf == fiche and ancien != CONTENU:
                x["Contrôle du fichier"] = f or None
        else:
            x["Contrôle du fichier"], x["Fiche contrôlée"], x["Vérification contrôlée"] = f or None, fiche, None
            if etat(x, codes, natures)[1] >= 1:
                x["Vérification contrôlée"] = verif
        out.append({k: v for k, v in x.items() if v is not None})
    return out
