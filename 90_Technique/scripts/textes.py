# -*- coding: utf-8 -*-
"""Textes des fichiers YAML reliés aux données : un score cité dans une phrase suit toujours le calcul.

{s:CODE} score · {pos:CODE} position par rapport à la cible · {n:CODE} note ou étendue des notes · {unif:CHAMP} phrase sur la dispersion
{rang:CHAMP} place du champ · {part:CHAMP} part du champ dans l'écart du domaine · {crit:Rxx} criticité · {grav:Rxx} gravité
{pieces:constat|cause|statut|controle} état de la justification des 73 codes
"""
from __future__ import annotations

import re

import calcul
from commun import NBSP, nb, pct

JETON = re.compile(r"\{(s|pos|n|unif|rang|part|crit|grav|pieces):([\w]+)\}")
CHAMPS = ["I1", "I2", "I3", "I4", "I5"]


def points(x: float) -> str:
    return nb(abs(x), 2)


def position(m, code: str) -> str:
    """« à 10,00 points sous la cible », quel que soit le signe de l'écart."""
    e = calcul.ecart(m.score(code))
    if e is None:
        return "au score indéterminé"
    e = round(100 * float(e), 10)
    return "au niveau de la cible" if e == 0 else f"à {points(e)} points {'sous' if e < 0 else 'au-dessus de'} la cible"


def notes(m, code: str) -> str:
    v = [m.notre[c]["note"] for c in ([code] if code in m.notre else m.preuves_de(code))]
    d = sorted(float(x) for x in v if x is not None)
    f = lambda x: nb(x, 0) if x == int(x) else nb(x, 1)
    if not d:
        return "note manquante"
    t = f"{f(d[0])}/5" if d[0] == d[-1] else f"{f(d[0])} à {f(d[-1])} sur 5"
    return t if len(d) == len(v) else t + " (notes incomplètes)"


def uniformite(m, ch: str) -> str:
    v = [m.notre[c]["note"] for c in m.preuves_de(ch)]
    if None not in v and len(set(v)) == 1:
        return f"Les {len(v)} preuves du champ portent la même note de {notes(m, ch)}, ce qui renseigne peu sur les différences réelles."
    return f"Les {len(v)} preuves du champ sont notées {notes(m, ch)}."


def rang(m, ch: str) -> str:
    v = {c: m.score(c) for c in CHAMPS}
    if v[ch] is None:
        return "Score indéterminé : une note manque"
    if None not in v.values() and list(v.values()).count(v[ch]) == 1:
        if v[ch] == max(v.values()):
            return f"Champ le mieux noté ({pct(v[ch])})"
        if v[ch] == min(v.values()):
            return f"Champ le moins bien noté ({pct(v[ch])})"
    return f"Score de {pct(v[ch])}"


def part(m, ch: str) -> str:
    d, c = calcul.ecart(m.score("I")), calcul.ecart(m.score(ch))
    if d is None or c is None or d >= 0 or c >= 0:
        return f"Le champ {ch} est {position(m, ch)}"
    return f"Le champ {ch} explique {points(100 * float(c) / len(CHAMPS))} des {points(100 * float(d))} points qui séparent le domaine de sa cible"


# ------------------------------------------------------------------ état des preuves
def accord(n: int, un: str, plusieurs: str) -> str:
    return un if n < 2 else plusieurs


def consultation(k: dict) -> str:
    """Ce que le dossier permet de dire sur les pièces consultées, d'après les entrées du registre."""
    debut = f"Les {k['notes']} codes de preuve ont été notés." if k["notes"] == k["attendus"] else f"{k['notes']} codes de preuve sur {k['attendus']} ont été notés."
    n = k["consultes"]
    if not n:
        return debut + " Le dossier transmis ne permet pas de déterminer quelles pièces primaires les auditeurs ont consultées."
    if n < k["attendus"]:
        return debut + f" Une consultation est documentée pour {n} {accord(n, 'code', 'codes')}. Pour les autres, le dossier ne permet pas de déterminer quelles pièces ont été consultées."
    return debut + " Une consultation est documentée pour chacun d’eux."


def jointes(k: dict) -> str:
    return "Aucune pièce primaire n’est jointe au dossier examiné." if not k["jointes"] else f"{k['jointes']} {accord(k['jointes'], 'fichier est joint', 'fichiers sont joints')} au dossier de preuves."


def justification(k: dict) -> str:
    n = k["justifies"]
    return f"{n} {accord(n, 'code justifié', 'codes justifiés')} sur {k['attendus']}"


def _pieces(k: dict, quoi: str) -> str:
    n, reste = k["justifies"], k["attendus"] - k["justifies"]
    if quoi == "constat":
        a = "aucun n’est encore justifié" if not n else "tous justifiés" if not reste else f"{n} {accord(n, 'justifié', 'justifiés')}, {reste} à justifier"
        return f"{k['notes']} codes notés ; {a}. {jointes(k)}" + ("" if k["consultes"] else " Le dossier ne dit pas quelles pièces les auditeurs ont consultées.")
    if quoi == "cause":
        return "Chaque code a une consultation documentée ou un constat d’absence." if not reste else f"{reste} {accord(reste, 'code', 'codes')} sur {k['attendus']} sans consultation documentée ni constat d’absence signé."
    if quoi == "statut":
        return "Justification complète" if not reste else "Constaté dans le dossier reçu"
    return f"Registre des preuves ouvert ; {justification(k)}."


def rendre(m, x):
    """Remplace les repères dans tous les textes d'une structure lue en YAML."""
    if isinstance(x, dict):
        return {k: rendre(m, v) for k, v in x.items()}
    if isinstance(x, list):
        return [rendre(m, v) for v in x]
    if not isinstance(x, str) or "{" not in x:
        return x

    def un(t):
        g, c = t[1], t[2]
        if g == "s":
            s = m.score(c)
            return "indéterminé" if s is None else pct(s)
        if g == "crit":
            r = next(r for r in m.risques if r["id"] == c)
            v, n = m.criticite(r)
            return f"Risque {n.lower()} (criticité {v})"
        if g == "grav":
            r = next(r for r in m.risques if r["id"] == c)
            return f"Gravité {next(e['nom'] for e in m.ech['echelle_gravite'] if e['n'] == r['g']).lower()} ({r['g']} sur 5)"
        return {"pos": position, "n": notes, "unif": uniformite, "rang": rang, "part": part}[g](m, c) if g != "pieces" else _pieces(m.cpt, c)
    return JETON.sub(un, x).replace(f"{NBSP}{NBSP}", NBSP)
