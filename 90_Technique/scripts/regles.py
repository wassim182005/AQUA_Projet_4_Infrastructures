# -*- coding: utf-8 -*-
"""Règles de recevabilité des saisies, écrites deux fois : en Python (scripts) et en formules Excel (classeurs).

Principe : une saisie ne confirme rien si elle est vide, factice, hors liste, incomplète, contradictoire ou
périmée. Le motif est toujours affiché. tests/ compare les deux écritures sur les mêmes cas.
Une formule vérifie qu'une trace est décrite ; elle n'authentifie ni une signature ni le contenu d'un fichier.
"""
from __future__ import annotations

import hashlib
import re
from datetime import date, datetime
from pathlib import Path, PurePosixPath

# Textes qui ne renseignent rien (comparés sans tenir compte des majuscules)
FACTICES = ["n/a", "s/o", "tbd", "xxx", "xxxx", "test", "exemple", "todo", "none", "null", "nan", "inconnu", "inconnue", "non connu", "non connue", "non connus",
            "à compléter", "a compléter", "a completer", "à préciser", "a preciser", "à confirmer", "a confirmer", "à vérifier", "à définir", "à venir",
            "non communiqué", "non communiquée", "non renseigné", "non renseignée", "non confirmé", "non transmis", "lieu non communiqué", "disponibilité à vérifier",
            "aucun", "aucune", "vide", "quelqu’un", "nom prénom", "nom et prénom", "fictif", "sans objet"]
# Désignations qui n'identifient pas une seconde équipe
NOTRE_EQUIPE = ["notre équipe", "équipe", "équipe partenaire", "seconde équipe", "équipe infrastructures", "groupe", "groupe n°", "groupe n° ____"]

SUPPORTS = ["Numérique", "Papier", "Affichage sur place", "Objet ou installation"]
DISPO = ["Déposée dans le dossier", "Consultable sur place", "Annoncée, non reçue", "Accès refusé", "Sans objet"]
CONF = ["Public", "Interne", "Restreint"]
TYPES = ["Pièce", "Constat d’absence"]
AUTHENT = ["Signée", "Message daté de son auteur", "Visa sur place", "Non signée"]
OUI_NON = ["Oui", "Non"]
DATE_MIN_DOC, DATE_MIN_VERIF = date(1980, 1, 1), date(2026, 1, 1)
EPOQUE = date(1899, 12, 30)

# ---------------------------------------------------------------------------------- Python


def norme(v) -> str:
    """Texte comparable : espaces ordinaires, apostrophe typographique, sans blancs aux extrémités."""
    if v is None:
        return ""
    if isinstance(v, (datetime, date)):
        return str(serie(v))
    if isinstance(v, float) and v == int(v):
        v = int(v)
    t = str(v).replace("\u00a0", " ").replace("\u202f", " ").replace("'", "’").replace("\n", " ").replace("\t", " ").replace("\r", " ")
    return re.sub(" +", " ", t).strip(" ")


def serie(d) -> int:
    """Numéro de série Excel d'une date."""
    d = d.date() if isinstance(d, datetime) else d
    return (d - EPOQUE).days


def texte_ok(v, interdits: list[str] = ()) -> bool:
    t = norme(v)
    utile = re.sub(r"[-.?_—…*/]", "", t).strip(" ")
    return len(t) >= 3 and len(utile) >= 2 and t.casefold() not in {x.casefold() for x in (*FACTICES, *interdits)}


def liste_ok(v, valeurs) -> str | None:
    """Valeur de la liste, telle qu'elle y est écrite, ou None."""
    t = norme(v).casefold()
    return next((x for x in valeurs if norme(x).casefold() == t), None) if t else None


def date_ok(v, mini: date = DATE_MIN_VERIF, jour: date | None = None) -> bool:
    if isinstance(v, datetime):
        v = v.date()
    return isinstance(v, date) and mini <= v <= (jour or date.today())


def nombre_ok(v, a: float = 0, b: float = 5) -> bool:
    return isinstance(v, (int, float)) and not isinstance(v, bool) and v == v and a <= v <= b


def signature(valeurs) -> str:
    """Contenu mis bout à bout, comparé caractère par caractère dans Excel."""
    return "|".join(norme(v).replace(",", ".") for v in valeurs)  # virgule ou point : dépend du poste


def empreinte(obj) -> str:
    return hashlib.sha256(repr(obj).encode("utf-8")).hexdigest()[:12]


def controle_fichier(chemin, racine: Path, dossier: Path) -> str:
    """Contrôle local d'un chemin déposé : relatif, sous Pieces/, présent et non vide."""
    t = str(chemin or "").replace("\\", "/").strip()
    if not t:
        return ""
    p = PurePosixPath(t)
    if t.startswith("/") or ":" in t or "://" in t or ".." in p.parts:
        return "Chemin refusé : il doit être relatif et rester dans Pieces/"
    cible = (racine / Path(*p.parts)).resolve()
    if dossier.resolve() not in cible.parents:
        return "Chemin refusé : le fichier doit être placé dans Pieces/"
    if not cible.is_file():
        return "Fichier introuvable"
    if cible.stat().st_size == 0:
        return "Fichier vide"
    return "Présent, empreinte " + hashlib.sha256(cible.read_bytes()).hexdigest()[:12]


# ---------------------------------------------------------------------------------- Excel
def xq(t: str) -> str:
    return '"' + t.replace('"', '""') + '"'


def x_norme(c: str) -> str:
    """Même normalisation que norme(). c : référence de cellule."""
    t = f'{c}&""'
    for a, b in (("CHAR(160)", '" "'), ("_xlfn.UNICHAR(8239)", '" "'), ('"\'"', '"’"'), ("CHAR(10)", '" "'), ("CHAR(9)", '" "'), ("CHAR(13)", '" "')):
        t = f"SUBSTITUTE({t},{a},{b})"
    return f"TRIM({t})"


def x_texte_ok(n: str, factices: str, autres: str = "") -> str:
    """n : cellule déjà normalisée ; factices : plage des textes factices. Renvoie une condition."""
    u = n
    for s in "-.?_—…*/":
        u = f'SUBSTITUTE({u},"{s}","")'
    ex = "".join(f",SUMPRODUCT(--({p}={n}))=0" for p in (factices, autres) if p)
    return f"AND(LEN({n})>=3,LEN(TRIM({u}))>=2{ex})"


def x_liste(n: str, plage: str) -> str:
    """Rang dans la liste (1, 2…), 0 si la cellule est vide, -1 si la valeur n'y figure pas."""
    return f'IF({n}="",0,IF(SUMPRODUCT(--({plage}={n}))=0,-1,SUMPRODUCT(({plage}={n})*(ROW({plage})-MIN(ROW({plage}))+1))))'


def x_date(c: str, mini: date, aujourdhui: str) -> str:
    """1 : date valide ; 0 : vide ; -1 : valeur refusée."""
    return f'IF(ISNUMBER({c}),IF(AND({c}>={serie(mini)},{c}<{aujourdhui}+1),1,-1),IF({x_norme(c)}="",0,-1))'


def x_nombre(c: str, a=0, b=5) -> str:
    """1 : nombre valide ; 0 : vide ; -1 : valeur refusée. Un zéro est valide."""
    return f'IF(ISNUMBER({c}),IF(AND({c}>={a},{c}<={b}),1,-1),IF({x_norme(c)}="",0,-1))'


def x_signature(cellules: list[str]) -> str:
    return '&"|"&'.join(f'SUBSTITUTE({x_norme(c)},",",".")' for c in cellules)
