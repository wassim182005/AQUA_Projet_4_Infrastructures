# -*- coding: utf-8 -*-
"""Valeurs des indicateurs et avancement mesuré des actions, relus dans les saisies. Mêmes règles que les formules des classeurs.

ND : dénominateur nul, absent ou inconnu. Un zéro mesuré, avec un dénominateur positif, vaut bien zéro.
"""
from __future__ import annotations

from datetime import date, datetime
from statistics import median

import calcul
import regles as g

def _jour(d):
    """Numéro de jour, ou None si la valeur n'est pas une date."""
    return g.serie(d) if isinstance(d, (date, datetime)) else None


F_KPI, F_PAC, FEUILLE = "risques", "pac", "Mesures_de_réalisation"
C_MES = ["Numérateur mesuré", "Dénominateur mesuré", "Date de mesure", "Pièce source"]


def rapport(n, d):
    """Numérateur / dénominateur, ou None. Un booléen, un texte ou un nombre négatif ne sont pas des mesures."""
    ok = lambda x: isinstance(x, (int, float)) and not isinstance(x, bool) and x >= 0
    return n / d if ok(n) and ok(d) and d > 0 else None


def journal(s) -> dict[str, dict]:
    """Mesure la plus récente de chaque indicateur (la dernière ligne en cas de même date)."""
    out: dict[str, dict] = {}
    for x in s.lignes(F_KPI, "Journal_mesures"):
        k, d = g.norme(x.get("Indicateur")), _jour(x.get("Date de mesure"))
        if k and d is not None and (k not in out or d >= out[k]["serie"]):
            out[k] = {"serie": d, "date": x.get("Date de mesure"), "num": x.get("Numérateur"), "den": x.get("Dénominateur"), "source": x.get("Pièce source"), "valeur": rapport(x.get("Numérateur"), x.get("Dénominateur"))}
    return out


def demandes(s) -> dict[str, dict]:
    clos, delais, traces, dates = 0, [], 0, []
    for x in s.lignes(F_KPI, "Extrait_demandes"):
        a, b = _jour(x.get("Date d’enregistrement")), _jour(x.get("Date de clôture"))
        if b is None:
            continue
        clos += 1
        dates.append((b, x["Date de clôture"]))
        traces += x.get("Résultat noté") == "Oui" and x.get("Visa de contrôle") == "Oui"
        if a is not None and b >= a:
            delais.append(b - a)
    q = max(dates)[1] if dates else None
    return {"K15": {"valeur": median(delais) if delais else None, "num": None, "den": len(delais), "date": q, "source": "Extrait_demandes"},
            "K16": {"valeur": traces / clos if clos else None, "num": traces, "den": clos, "date": q, "source": "Extrait_demandes"}}


def indicateurs(m, s) -> dict[str, dict]:
    """Une entrée par indicateur : valeur (ou None), numérateur, dénominateur, date, source."""
    seuil = calcul.F(str(m.par["cible"]))
    vide = {"valeur": None, "num": None, "den": None, "date": None, "source": None}

    def part(codes):
        v = [m.score(c) for c in codes]
        n = None if None in v else sum(1 for x in v if x >= seuil)
        return {**vide, "valeur": None if n is None else n / len(v), "num": n, "den": len(v)}
    dom = m.score("I")
    J, out = {**journal(s), **demandes(s)}, {}
    for k in m.kpi:
        i = k["id"]
        out[i] = {"K01": {**vide, "valeur": None if dom is None else float(dom)}, "K02": part(m.criteres), "K04": part(["I1", "I2", "I3", "I4", "I5"]),
                  "K03": {**vide, "valeur": m.cpt["justifies"] / m.cpt["attendus"], "num": m.cpt["justifies"], "den": m.cpt["attendus"]}}.get(i) or {**vide, **{a: b for a, b in J.get(i, {}).items() if a in vide}}
    return out


def realisations(m, s) -> dict[str, dict]:
    """Mesure de réalisation de chaque action : compteur saisi dans PAC_equipe.xlsx, ou indicateur cité."""
    out = {}
    for a in m.actions:
        x, k = a["mesure"], a["mesure"].get("kpi")
        if k:
            v, fk = m.kval[k], m.kx[k]
            r = {**v, "libelle_num": fk["numerateur"], "libelle_den": fk["denominateur"], "cible": fk["cible"], "source_prevue": fk["source"], "kpi": k}
        else:
            lu = lambda c: s.valeur(F_PAC, FEUILLE, a["id"], c)
            n, d, q, src = (lu(c) for c in C_MES)
            ok = _jour(q) is not None and g.texte_ok(src)
            r = {"valeur": rapport(n, d) if ok else None, "num": n, "den": d, "date": q, "source": src, "libelle_num": x["numerateur"], "libelle_den": x["denominateur"], "cible": x["cible"], "source_prevue": x["source"], "kpi": None}
        r["etat"] = "ND" if r["valeur"] is None else "Réalisée" if round(r["valeur"], 12) >= r["cible"] else "En cours"
        out[a["id"]] = r
    return out


def boucles(actions: list[dict]) -> list[str]:
    """Contrôle du graphe des dépendances : prédécesseur absent, circuit, dates incompatibles avec un enchaînement fin à début."""
    ax, err = {a["id"]: a for a in actions}, []
    for a in actions:
        if not a["debut"] < a["fin"]:
            err.append(f"{a['id']} : la fin ne suit pas le début")
        for d in a["dependances"]:
            if d not in ax:
                err.append(f"{a['id']} : prédécesseur inconnu {d}")
            elif a["debut"] < ax[d]["fin"]:
                err.append(f"{a['id']} commence à J{a['debut']}, avant la fin de {d} (J{ax[d]['fin']})")
    etat: dict[str, int] = {}

    def visite(i, chemin):
        if etat.get(i) == 1:
            err.append("Dépendances en boucle : " + " -> ".join(chemin[chemin.index(i):] + [i]))
        elif i not in etat and i in ax:
            etat[i] = 1
            for d in ax[i]["dependances"]:
                visite(d, chemin + [i])
            etat[i] = 2
    for i in ax:
        visite(i, [])
    return err
