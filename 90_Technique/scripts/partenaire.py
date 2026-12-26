# -*- coding: utf-8 -*-
"""Contribution de l'équipe partenaire : réception, couverture, comparaison, arbitrage et validation, suivis séparément.

Une décision commune n'est recevable que si la ligne partenaire est identifiée, relue, complète et rattachée à sa
version. Les mêmes règles sont écrites en formules dans Confrontation_et_matrice_globale.xlsx (g_confrontation.py).
"""
from __future__ import annotations

import json
from datetime import date
from pathlib import Path

import calcul
import regles as g
from commun import DONNEES, FICHIERS, PROJET, lire_yaml, sha256

F = "confrontation"
C_PART = ["Note partenaire", "Catégorie partenaire", "Constat partenaire", "Source partenaire"]
C_VERS, C_EXAM = "Version partenaire", "Note partenaire examinée"
C_DEC = ["Décision motivée", "Autorité", "Date de décision", "Note retenue", "Catégorie retenue"]
C_SCR = ["Ligne relue (script)", "Relecture (script)", "Base décidée (script)", "Décision (script)"]
C_MAT = ["Lecture partenaire", "Lecture commune", "Décidée par", "Date"]
C_PRO = ["Observation partenaire", "Correction proposée", "Réponse commune", "Décidée par", "Date"]
C_SC2 = C_SCR[2:]
C_FICHE = ["Valeur"]
NOM, MEMBRES, DATE_C, VERSION, DEMARCHE = "Nom ou numéro de l’équipe", "Membres (Nom Prénom, séparés par ;)", "Date de la contribution", "Version du document transmis", "Démarche d’enquête et acteurs rencontrés"
RELU, DATE_R = "Contribution relue par", "Date de la relecture"
FICHE = [NOM, MEMBRES, DATE_C, VERSION, DEMARCHE]           # rempli par l'équipe partenaire
FICHE_TOUT = [*FICHE, RELU, DATE_R]                          # les deux dernières : relecture par notre équipe
ATTENDUE = "Contribution attendue"
DECIDEE, A_ARBITRER = "Décidée", "À arbitrer"
LECTURES = ["Conforme", "Partiel", "Manquant", "Non vérifiable"]
PERIMEE = "Décision à reprendre : une donnée a changé"
NON_RECEVABLE = "Décision non recevable : "


def _rempli(*v) -> bool:
    return any(g.norme(x) for x in v)


def fiche(val: dict, jour: date | None = None) -> str:
    """'' si l'équipe est identifiée et sa contribution relue, sinon ce qui manque."""
    v = lambda k: val.get(k, {}).get("Valeur")
    if not g.norme(v(NOM)) or not _identite_ok(v(NOM)):
        return "équipe partenaire non identifiée"
    if not g.date_ok(v(DATE_C), g.DATE_MIN_VERIF, jour):
        return "date de la contribution à préciser"
    if not _version_ok(v(VERSION)):
        return "version du document à préciser"
    if not g.texte_ok(v(RELU)):
        return "contribution non relue"
    if not g.date_ok(v(DATE_R), g.DATE_MIN_VERIF, jour) or g.serie(v(DATE_R)) < g.serie(v(DATE_C)):
        return "date de relecture à préciser"
    return ""


def _identite_ok(v) -> bool:
    t = g.norme(v)
    return t.casefold() not in {x.casefold() for x in (*g.FACTICES, *g.NOTRE_EQUIPE)} and len(t) >= 1 and t not in "-?._*/…—"


def _version_ok(v) -> bool:
    return _identite_ok(v)


def base_ligne(m, c: str, x: dict) -> str:
    return g.signature([m.notre[c]["note"], m.notre[c]["categorie"], *(x.get(k) for k in C_PART), x.get(C_VERS)])


def perimee(x: dict, base: str, dec: str) -> bool:
    return bool(x.get(C_SC2[0])) and x[C_SC2[0]] != base and x.get(C_SC2[1]) == dec


def ligne(m, c: str, x: dict, val: dict, motif: str, jour: date | None = None) -> dict:
    """État d'un code : ligne partenaire, puis décision commune."""
    cats = list(m.poids)
    note, cat, constat, source, vers = (x.get(k) for k in (*C_PART, C_VERS))
    dec = [x.get(k) for k in (*C_DEC, C_EXAM)]
    recue, a_dec = _rempli(note, cat, constat, source, vers), _rempli(*dec)
    relecture = g.signature([val.get(RELU, {}).get("Valeur"), val.get(DATE_R, {}).get("Valeur"), val.get(VERSION, {}).get("Valeur")])
    actuelle = g.signature([note, cat, constat, source, vers])
    manque = ""
    for nom, ok in (("note", g.nombre_ok(note)), ("catégorie", g.liste_ok(cat, cats) is not None), ("constat", g.texte_ok(constat)), ("source", g.texte_ok(source)),
                    ("version", g.norme(vers) != "" and g.norme(vers).casefold() == g.norme(val.get(VERSION, {}).get("Valeur")).casefold())):
        if not ok:
            manque = nom
            break
    if recue and not manque and x.get(C_SCR[0]) and x[C_SCR[0]] != actuelle and x.get(C_SCR[1]) == relecture:
        manque = "nouvelle relecture"
    partenaire_ok = recue and not manque and not motif
    r = {"recue": recue, "partenaire_ok": partenaire_ok, "manque": manque, "note": note if g.nombre_ok(note) else None, "categorie": g.liste_ok(cat, cats), "constat": constat, "source": source, "retenue": None, "categorie_retenue": None,
         "motif": dec[0], "eligible": False}
    ecart = None if r["note"] is None or m.notre[c]["note"] is None else abs(float(r["note"]) - float(m.notre[c]["note"]))
    r["ecart"] = ecart
    if not recue and not a_dec:
        r["statut"] = ATTENDUE
    elif motif:
        r["statut"] = NON_RECEVABLE + motif if a_dec else "Contribution à vérifier : " + motif
    elif not recue:
        r["statut"] = NON_RECEVABLE + "aucune contribution sur ce code"
    elif manque:
        r["statut"] = (NON_RECEVABLE + "ligne partenaire à compléter (" if a_dec else "Ligne partenaire à compléter (") + manque + ")"
    elif not a_dec:
        r["statut"] = A_ARBITRER
    else:
        choix = g.liste_ok(dec[4], cats)
        commune = choix or (r["categorie"] if not g.norme(dec[4]) and r["categorie"] == m.notre[c]["categorie"] else None)
        dc = val.get(DATE_C, {}).get("Valeur")
        for nom, ok in (("motif", g.texte_ok(dec[0])), ("autorité", g.texte_ok(dec[1])), ("date", g.date_ok(dec[2], g.DATE_MIN_VERIF, jour) and g.serie(dec[2]) >= g.serie(dc)), ("note retenue", g.nombre_ok(dec[3])),
                        ("note partenaire examinée", g.nombre_ok(dec[5]) and dec[5] == note), ("catégorie retenue", commune is not None)):
            if not ok:
                r["statut"] = f"Décision incomplète : {nom}"
                break
        else:
            if perimee(x, base_ligne(m, c, x), g.signature(dec)):
                r["statut"] = PERIMEE
            else:
                r.update(statut=DECIDEE, eligible=True, retenue=dec[3], categorie_retenue=commune)
    return r


def decision(x: dict, cles: list[str], base: str, motif: str, prete: bool, jour, lecture: bool, recue_le=None) -> str:
    """Statut d'une décision commune sur un critère ou une étape (les trois dernières colonnes de cles)."""
    quoi, qui, quand = (x.get(k) for k in cles[-3:])
    if not _rempli(quoi, qui, quand):
        return A_ARBITRER if prete else ATTENDUE
    if motif or not prete:
        return NON_RECEVABLE + (motif or "contribution partenaire incomplète")
    ok = (g.liste_ok(quoi, LECTURES) is not None if lecture else g.texte_ok(quoi)) and g.texte_ok(qui) and g.date_ok(quand, g.DATE_MIN_VERIF, jour) and (recue_le is None or g.serie(quand) >= g.serie(recue_le))
    if not ok:
        return "Décision incomplète"
    return PERIMEE if perimee(x, base, g.signature([quoi, qui, quand])) else DECIDEE


def point_decide(part: dict, s, i: str) -> bool:
    """Décision commune sur un point à arbitrer : équipe partenaire identifiée et relue, texte, auteur, date valide."""
    v = lambda c: s.valeur(F, "Points_à_arbitrer", i, c)
    d = v("Date")
    return bool(not part["motif"] and part["cle"] != "attendue" and g.texte_ok(v("Décision commune")) and g.texte_ok(v("Décidée par")) and g.date_ok(d) and g.serie(d) >= g.serie(s.valeur(F, "Équipe_partenaire", DATE_C, "Valeur")))


def base_critere(m, k: str, x: dict) -> str:
    return g.signature([m.struct["criteres"][k]["matrice"], x.get("Lecture partenaire")])


def base_etape(e: dict, x: dict) -> str:
    return g.signature([e["nom"], x.get(C_PRO[0]), x.get(C_PRO[1])])


def evaluer(m, s, jour: date | None = None) -> dict:
    """État complet de la mise en commun, relu dans les saisies."""
    t = lambda f: {k: {c: s.valeur(F, f, k, c) for c in d} for k, d in (s.valeurs.get(F, {}).get(f) or {}).items()}
    fic, con, mat, pro = t("Équipe_partenaire"), t("Confrontation"), t("Matrice_globale"), t("Processus_partenaire")
    motif = fiche(fic, jour)
    dc = None if motif else fic[DATE_C]["Valeur"]
    L = {c: ligne(m, c, con.get(c, {}), fic, motif, jour) for c in m.codes}
    crit = {}
    for k in m.criteres:
        x, codes = mat.get(k, {}), m.preuves_de(k)
        lp = g.liste_ok(x.get("Lecture partenaire"), LECTURES)
        prete = lp is not None and all(L[c]["partenaire_ok"] for c in codes) and not motif
        st = decision(x, C_MAT, base_critere(m, k, x), motif, prete, jour, True, dc)
        crit[k] = {"partenaire": lp, "commune": g.liste_ok(x.get("Lecture commune"), LECTURES) if st == DECIDEE else None, "statut": st, "decidees": sum(L[c]["eligible"] for c in codes), "codes": len(codes)}
    etapes = {}
    for e in m.proc["etapes"]:
        x = pro.get(e["id"], {})
        prete = _rempli(x.get(C_PRO[0]), x.get(C_PRO[1])) and not motif
        st = decision(x, C_PRO, base_etape(e, x), motif, prete, jour, False, dc)
        etapes[e["id"]] = {"observation": x.get(C_PRO[0]), "correction": x.get(C_PRO[1]), "reponse": x.get(C_PRO[2]) if st == DECIDEE else None, "statut": st}
    n = len(m.codes)
    recues, relues, dec = (sum(1 for x in L.values() if x[k]) for k in ("recue", "partenaire_ok", "eligible"))
    commun = calcul.partiel([{**p, "note": L[p["code_preuve"]]["retenue"], "categorie": L[p["code_preuve"]]["categorie_retenue"] or p["categorie"]} for p in m.retenues.values()], m.poids)
    lp = calcul.partiel([{**p, "note": L[p["code_preuve"]]["note"] if L[p["code_preuve"]]["partenaire_ok"] else None, "categorie": L[p["code_preuve"]]["categorie"] or p["categorie"]} for p in m.retenues.values()], m.poids)
    com = sum(1 for x in crit.values() if x["statut"] == DECIDEE)
    recu_qqch = recues or _rempli(*(d.get("Valeur") for d in fic.values())) or any(x["partenaire"] for x in crit.values()) or any(e["observation"] or e["correction"] for e in etapes.values())
    if not recu_qqch:
        cle, lib = "attendue", "Projet de consolidation — contribution de l’équipe partenaire attendue"
    elif motif:
        cle, lib = "a_relire", f"Projet de consolidation — contribution partenaire à vérifier : {motif}"
    elif relues < n:
        cle, lib = "partielle", f"Projet de consolidation — contribution partenaire partielle : {relues} codes sur {n}"
    elif dec < n or com < len(crit):
        cle, lib = "en_cours", f"Projet de consolidation — décisions communes : {dec} codes sur {n}, {com} critères sur {len(crit)}"
    else:
        cle, lib = "consolidee", "Audits consolidés : 73 décisions communes et 22 lectures partagées"
    v = lambda k: fic.get(k, {}).get("Valeur")
    return {"cle": cle, "libelle": lib, "motif": motif, "nom": g.norme(v(NOM)) if not motif else "", "version": g.norme(v(VERSION)), "demarche": g.norme(v(DEMARCHE)), "membres": [x.strip() for x in str(v(MEMBRES) or "").split(";") if x.strip()] if not motif else [],
            "complete": cle in ("en_cours", "consolidee"), "consolidee": cle == "consolidee", "lignes": L, "criteres": crit, "etapes": etapes, "recues": recues, "relues": relues, "decidees": dec, "communes": com,
            "identiques": sum(1 for x in L.values() if x["ecart"] == 0), "divergences": sum(1 for x in L.values() if x["ecart"]), "commun": commun, "scores_partenaire": lp}


def enregistrer(m, s) -> None:
    """Fixe ce que chaque relecture et chaque décision ont couvert. Une donnée changée ensuite les rend caduques."""
    v = s.valeurs.setdefault(F, {})
    lu = lambda f: {k: {c: s.valeur(F, f, k, c) for c in d} for k, d in (v.get(f) or {}).items()}
    fic, con, mat, pro = lu("Équipe_partenaire"), lu("Confrontation"), lu("Matrice_globale"), lu("Processus_partenaire")
    rel = g.signature([fic.get(k, {}).get("Valeur") for k in (RELU, DATE_R, VERSION)])
    etapes = {e["id"]: e for e in m.proc["etapes"]}
    ok = not fiche(fic)

    def fixer(d: dict, a: str, b: str, base: str, dec: str) -> None:
        if not (d.get(a) and d.get(b) == dec):
            d[a], d[b] = base, dec

    for c, x in con.items():
        d = v["Confrontation"][c]
        if ok and _rempli(*(x.get(k) for k in C_PART)):
            fixer(d, C_SCR[0], C_SCR[1], g.signature([x.get(k) for k in (*C_PART, C_VERS)]), rel)
    # une décision n'est fixée qu'une fois recevable ; une décision rejetée n'est jamais certifiée par le script
    e = evaluer(m, s)
    for c, x in con.items():
        if c in e["lignes"] and e["lignes"][c]["eligible"]:
            fixer(v["Confrontation"][c], *C_SC2, base_ligne(m, c, x), g.signature([x.get(k) for k in (*C_DEC, C_EXAM)]))
    for k, x in mat.items():
        if k in e["criteres"] and e["criteres"][k]["statut"] == DECIDEE:
            fixer(v["Matrice_globale"][k], *C_SC2, base_critere(m, k, x), g.signature([x.get(q) for q in C_MAT[-3:]]))
    for k, x in pro.items():
        if k in e["etapes"] and e["etapes"][k]["statut"] == DECIDEE:
            fixer(v["Processus_partenaire"][k], *C_SC2, base_etape(etapes[k], x), g.signature([x.get(q) for q in C_PRO[-3:]]))


# ------------------------------------------------------------------ validation du processus par les acteurs
def empreinte_processus() -> str:
    return g.empreinte(json.dumps(lire_yaml("processus.yaml"), ensure_ascii=False, sort_keys=True))


def validation(par: dict, jour: date | None = None, projet: Path = PROJET) -> tuple[bool, str]:
    """(accord établi, motif). Un nom de fichier, un modèle vide ou une autre version du processus ne valent pas accord."""
    from datetime import datetime
    v = par.get("validation_processus") or {}
    if not _rempli(*(v.get(k) for k in ("version_examinee", "date", "trace_accord", "empreinte_examinee")), *(v.get("signataires") or [])):
        return False, "aucune trace d’accord des acteurs"
    if str(v.get("version_examinee") or "").strip() != lire_yaml("processus.yaml")["identite"]["version"]:
        return False, "la version examinée n’est pas la version en cours"
    if str(v.get("empreinte_examinee") or "").strip() != empreinte_processus():
        return False, "le processus a changé depuis l’accord"
    try:
        d = v.get("date")
        d = d if isinstance(d, date) else datetime.strptime(str(d), "%Y-%m-%d").date()
    except ValueError:
        return False, "date d’accord non valide"
    if not g.date_ok(d, g.DATE_MIN_VERIF, jour):
        return False, "date d’accord non valide"
    if not [x for x in (v.get("signataires") or []) if g.texte_ok(x)]:
        return False, "aucun signataire indiqué"
    t = str(v.get("trace_accord") or "").replace("\\", "/")
    p = (projet / t).resolve()
    if not t or ".." in t.split("/") or projet.resolve() not in p.parents or not p.is_file() or p.stat().st_size == 0:
        return False, "pièce d’accord introuvable"
    if p in {x.resolve() for x in FICHIERS.values()} or (FICHIERS["pv"].exists() and sha256(p) == sha256(FICHIERS["pv"])):
        return False, "la pièce indiquée est un document généré, pas un accord signé"
    return True, f"accord du {d:%d/%m/%Y}"
