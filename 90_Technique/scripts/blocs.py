# -*- coding: utf-8 -*-
"""Tableaux et passages communs aux rapports Word : les mêmes données donnent les mêmes chiffres partout."""
from __future__ import annotations

from collections import Counter

import calcul
import partenaire as pt
import pieces as pc
import textes
from commun import NBSP, nb, pct, pts
from dx import Doc
from modele import CHAMPS, EXISTENCE, MATRICE, Modele

LETTRES = ["zéro", "un", "deux", "trois", "quatre", "cinq", "six", "sept", "huit", "neuf", "dix", "onze", "douze", "treize", "quatorze", "quinze", "seize", "dix-sept", "dix-huit", "dix-neuf", "vingt", "vingt et un", "vingt-deux", "vingt-trois", "vingt-quatre", "vingt-cinq", "vingt-six", "vingt-sept", "vingt-huit", "vingt-neuf", "trente"]
NOM_COURT = {"S": "Signalée", "A": "Absence signalée", "N": "Non transmise", "I": "Information indirecte"}


# ------------------------------------------------------------------ formats
def plage(codes: list[str]) -> str:
    """I3211, I3212, I3213 -> « I3211 à I3213 »."""
    out, i = [], 0
    while i < len(codes):
        j = i
        while j + 1 < len(codes) and codes[j + 1][:-1] == codes[j][:-1] and int(codes[j + 1][-1]) == int(codes[j][-1]) + 1:
            j += 1
        out += [f"{codes[i]} à {codes[j]}"] if j - i >= 2 else codes[i:j + 1]
        i = j + 1
    return ", ".join(out)


def lettres(n: int, maj: bool = False) -> str:
    t = LETTRES[n] if n < len(LETTRES) else str(n)
    return t[0].upper() + t[1:] if maj else t


def attente(m: Modele, statut: str = "En attente de pièce") -> int:
    return sum(1 for a in m.arbitrages if a["statut"] == statut)


def niv(score) -> str:
    n = calcul.niveau(score)
    return "Indéterminé" if n is None else f"{n[0]} · {n[1]}"


def ecart(score) -> str:
    e = calcul.ecart(score)
    return "ND" if e is None else f"{pts(e)}{NBSP}pts"


def deficit(m: Modele, champ: str) -> float | None:
    """Contribution du champ à l'écart du domaine, en points ; None si une note manque."""
    e = calcul.ecart(m.score(champ))
    return None if e is None else 100 * float(e) / len(CHAMPS)


def atteints(m: Modele, codes) -> list[str]:
    """Éléments au niveau de la cible ou au-dessus."""
    seuil = calcul.F(str(m.par["cible"]))
    return [c for c in codes if m.score(c) is not None and m.score(c) >= seuil]


def incomplets(m: Modele, codes) -> list[str]:
    return [c for c in codes if m.score(c) is None]


def liste(l: list[str]) -> str:
    """« I1, I2 et I5 »."""
    return "".join(l) if len(l) < 2 else ", ".join(l[:-1]) + " et " + l[-1]


def phrase_cible(m: Modele) -> str:
    """Champs et critères au niveau de la cible, d'après les scores du moment."""
    ch, cr, inc = atteints(m, CHAMPS), atteints(m, m.criteres), incomplets(m, CHAMPS)
    calcules = len(CHAMPS) - len(inc)
    a = ("Aucun champ n’atteint la cible de 70 %" if not inc else f"Aucun des {lettres(calcules)} champs calculés n’atteint la cible de 70 %" if calcules > 1 else "Aucun champ calculé n’atteint la cible de 70 %") if not ch else "Les cinq champs atteignent la cible de 70 %" if len(ch) == len(CHAMPS) else f"{'Le champ' if len(ch) == 1 else 'Les champs'} {liste(ch)} {textes.accord(len(ch), 'atteint', 'atteignent')} la cible de 70 %"
    n = len(m.criteres)
    c = f"aucun critère sur {n} ne l’atteint" if not cr else f"seul le critère {cr[0]} l’atteint, avec {pct(m.score(cr[0]))}" if len(cr) == 1 else f"{lettres(len(cr))} critères sur {n} l’atteignent"
    return f"{a} ; {c}." + (f" Score incomplet pour {liste(inc)} : une note manque." if inc else "")


def poids_domaine(m: Modele) -> dict[str, float]:
    """Part de chaque preuve dans le score du domaine (somme : 1)."""
    enfants = Counter(m.parents[x] for x in (*m.criteres, *m.references))
    out = {}
    for c in m.codes:
        cr = m.refx[c]["code_critere"]
        rf = m.parents[cr]
        out[c] = float(m.res["preuves"][c]["W"]) / enfants[rf] / enfants[m.parents[rf]] / len(CHAMPS)
    return out


def noms(ids: list[str], dico: dict) -> str:
    return " ; ".join(f"{i}, {dico[i]['intitule'][0].lower() + dico[i]['intitule'][1:]}" for i in ids)


def minus(t: str) -> str:
    return t if t[1:2].isupper() else t[0].lower() + t[1:]   # un sigle garde ses capitales


# ------------------------------------------------------------------ état de la mise en commun, des étapes et des mesures
def phrase_partenaire(m: Modele) -> str:
    """Ce que l'on peut dire de la contribution partenaire à la date du document."""
    p, n = m.part, len(m.codes)
    return {"attendue": "Les résultats de l’équipe partenaire n’ont pas été transmis : aucun score commun n’est donc donné.",
            "a_relire": f"Une contribution de l’équipe partenaire figure au dossier, mais elle ne peut pas encore servir ({p['motif']}). Aucun score commun n’est donné.",
            "partielle": f"La contribution de l’équipe partenaire est partielle : {p['relues']} codes sur {n} sont complets et relus. Aucun score commun n’est donné pour le domaine.",
            "en_cours": f"La contribution de l’équipe partenaire est complète. Les deux équipes ont tranché {p['decidees']} codes sur {n} et {p['communes']} critères sur {len(m.criteres)}." + (" Le score commun du domaine reste indéterminé." if p["commun"]["I"] is None else ""),
            "consolidee": f"Les deux équipes ont tranché ensemble les {n} codes et les {len(m.criteres)} critères."}[p["cle"]]


def nom_partenaire(m: Modele) -> str:
    p = m.part
    return " ; ".join(x for x in (p["nom"], ", ".join(p["membres"])) if x) or "Nom et membres à compléter"


def nb_etats(m: Modele) -> Counter:
    return Counter(e["etat"] for e in m.proc["etapes"])


def etapes_a_l_etat(m: Modele, e: str) -> str:
    return liste([x["id"] for x in m.proc["etapes"] if x["etat"] == e])


def phrase_etats(m: Modele) -> str:
    """« Une étape est rapportée, quatre restent à vérifier et deux sont proposées. »"""
    n = nb_etats(m)
    f = lambda k, un, plus: [] if not n[k] else [f"{'une' if n[k] == 1 else lettres(n[k])} {textes.accord(n[k], un, plus)}"]
    t = liste(f("O", "est observée", "sont observées") + f("R", "est rapportée par le brouillon", "sont rapportées par le brouillon") + f("?", "reste à vérifier", "restent à vérifier") + f("P", "est proposée", "sont proposées"))
    return f"Sur {lettres(len(m.proc['etapes']))} étapes, {t}"


def pire(m: Modele) -> str | None:
    """Champ au score le plus bas, s'il est seul dans ce cas et si tous les scores sont connus."""
    v = {c: m.score(c) for c in CHAMPS}
    bas = [c for c in CHAMPS if None not in v.values() and v[c] == min(v.values())]
    return bas[0] if len(bas) == 1 else None


def phrase_part(m: Modele) -> str:
    """Champ qui pèse le plus dans l'écart du domaine. Vide si aucun ne se détache."""
    c = pire(m)
    return "" if c is None or m.score("I") >= calcul.F(str(m.par["cible"])) else textes.part(m, c) + "."


def uniformes(m: Modele) -> str:
    """Champs où toutes les preuves portent la même note."""
    l = [f"{c} porte partout {textes.notes(m, c)}" for c in CHAMPS if len({m.notre[x]["note"] for x in m.preuves_de(c)}) == 1]
    return " ; ".join(l) + "." if l else ""


# ------------------------------------------------------------------ enquête
def tab_effectifs(d: Doc, m: Modele, signet="t_effectifs") -> None:
    lignes = [{"c": f"**{c}** · {m.titre(c)}", "m": m.nom_membre(c), "r": len(m.references_de(c)), "k": len(m.criteres_de(c)), "p": len(m.preuves_de(c))} for c in CHAMPS]
    lignes.append({"c": "Domaine I", "m": "", "r": len(m.references), "k": len(m.criteres), "p": len(m.codes)})
    c = {"centre": True}
    d.tableau([("Champ audité", "c", 7.4), ("Membre chargé de l’audit", "m", 4.6), ("Références", "r", 1.8, c), ("Critères", "k", 1.6, c), ("Preuves", "p", 1.6, c)], lignes,
              "Périmètre de l’audit et répartition du travail", signet, total=True)


def tab_acteurs(d: Doc, m: Modele, signet="t_acteurs") -> None:
    c = {"centre": True}
    d.tableau([("Acteur déclaré", "acteur", 2.7, {"gras": True}), ("Fonction", "fonction", 3.9), ("Critère", "critere", 1.3, c), ("Preuve", "preuve", 1.4, c), ("Objet de la preuve", lambda a: m.fiches[a["preuve"]]["titre"], 4.7),
               ("Note", lambda a: f"{a['note']}/5", 1.1, c), ("Score du critère", lambda a: f"{a['score']}{NBSP}%", 1.9, c)], m.guide["acteurs_declares"],
              "Acteurs questionnés et appréciations déclarées au 30 novembre 2026", signet)


def tab_compteurs(d: Doc, m: Modele, signet="t_compteurs") -> None:
    k = m.cpt
    v = sorted({float(p["note"]) for p in m.notre.values() if p["note"] is not None})
    nt = [nb(x, 0) if x == int(x) else nb(x, 1) for x in v]
    lignes = [("Codes de preuve attendus", k["attendus"], "Lignes de la grille transmise par l’enseignant"),
              ("Codes notés par l’équipe", k["notes"], f"Notes de {', '.join(nt[:-1])} ou {nt[-1]} sur 5" if len(nt) > 1 else "Notes sur 5"),
              ("Existence signalée", k["signales"], "Une trace de travail décrit l’élément attendu"),
              ("Information indirecte", k["indirects"], "La trace concerne un sujet voisin, sans établir la preuve attendue"),
              ("Absence signalée, à confirmer", k["absents"], "Le brouillon dit l’élément absent, non dédié ou non formalisé"),
              ("Sans autre indication que la note", k["non_transmis"], "Ni description, ni lieu, ni détenteur"),
              ("Existence attestée par son détenteur", k["attestes"], "Écrit daté du détenteur, avec le nom du vérificateur"),
              ("Consultation documentée", k["consultes"], "Lecture datée, attribuée et rattachée à une pièce"),
              ("Absence documentée", k["absences"], "Constat daté et signé ; ce n’est pas une consultation")]
    d.tableau([("Ce que l’on compte", lambda x: x[0], 5.6, {"gras": True}), ("Nombre", lambda x: x[1], 1.7, {"centre": True}), ("Ce que cela signifie", lambda x: x[2], 9.7)], lignes,
              "Codes de preuve attendus, notés, signalés et justifiés", signet)


# ------------------------------------------------------------------ méthode
def tab_seuils(d: Doc, signet="t_seuils") -> None:
    b = lambda f: str(round(100 * float(f)))
    lignes = [(f"{n}", f"{b(lo)} ≤ score < {b(hi)}{NBSP}%" if n < 5 else f"{b(lo)} ≤ score ≤ {b(hi)}{NBSP}%", nom, cond) for lo, hi, n, nom, cond in calcul.SEUILS]
    d.tableau([("Niveau", lambda x: x[0], 1.4, {"centre": True, "gras": True}), ("Intervalle", lambda x: x[1], 3.6), ("Intitulé", lambda x: x[2], 3.4), ("Condition associée par l’enseignant", lambda x: x[3], 8.6)], lignes,
              "Niveaux de maturité transmis par l’enseignant", signet)


def _simuler(m: Modele, note) -> dict:
    """Scores obtenus si I1122 recevait une autre note, à partir de la version de départ."""
    return calcul.calculer([{**p, "note": note if p["code_preuve"] == "I1122" else p["note"]} for p in calcul.preuves_initiales()], m.poids)


def exemple_i112(d: Doc, m: Modele) -> None:
    """Calcul de bout en bout sur I112, avec les notes de départ."""
    r = m.initial
    p1, p2 = r["preuves"]["I1121"], r["preuves"]["I1122"]
    S = lambda k, g: r[g][k]["score"]
    d.p("Le critère I112 demande des locaux administratifs suffisants et fonctionnels. Deux preuves de poids différents l’évaluent. L’exemple reprend les notes de départ.", garder=True)
    d.tableau([("Preuve", lambda x: x[0], 6.4, {"gras": True}), ("Catégorie", lambda x: x[1], 3.8), ("Poids w", lambda x: x[2], 1.6, {"centre": True}), ("Poids normalisé W", lambda x: x[3], 2.2, {"centre": True}), ("Note N", lambda x: x[4], 1.5, {"centre": True}), ("Contribution C", lambda x: x[5], 2.3, {"centre": True})],
              [("I1121 · Occupation des locaux", "Données statistiques", p1["w"], pct(p1["W"]), f"{p1['N']}/5", pct(p1["C"])), ("I1122 · Enquête de satisfaction du PATS", "Enquête / Questionnaire", p2["w"], pct(p2["W"]), f"{p2['N']}/5", pct(p2["C"])),
               ("Critère I112", "", p1["w"] + p2["w"], pct(1.0), "", pct(S("I112", "criteres")))], "Calcul du critère I112", "t_i112", total=True)
    d.p("Le poids normalisé rapporte chaque poids à la somme des poids du critère, puis la contribution tient compte de la note :", garder=True)
    d.equation("W_I1121 = ", "35⁄35 + 20", f" = {pct(p1['W'])}", "      C_I1121 = ", f"{pct(p1['W'])} × ", "3⁄5", f" = {pct(p1['C'])}")
    d.equation("S_I112 = ", f"{pct(p1['C'])} + {pct(p2['C'])} = {pct(S('I112', 'criteres'))}")
    d.p("Le résultat remonte ensuite par moyennes simples :", garder=True)
    d.puces([f"**Référence I11** : moyenne de I111 ({pct(S('I111', 'criteres'))}) et de I112 ({pct(S('I112', 'criteres'))}), soit {pct(S('I11', 'references'))}.",
             f"**Champ I1** : moyenne de I11 ({pct(S('I11', 'references'))}) et de I12 ({pct(S('I12', 'references'))}), soit {pct(S('I1', 'champs'))}.",
             f"**Domaine I** : moyenne des cinq champs, soit {pct(r['domaine']['score'])}."])
    s5, s0 = _simuler(m, 5), _simuler(m, 0)
    d.p(f"Si l’enquête (I1122) obtenait 5 au lieu de 4, I112 passerait à {pct(s5['criteres']['I112']['score'])} et le domaine à {pct(s5['domaine']['score'])}. Avec une note de 0, I112 tomberait à {pct(s0['criteres']['I112']['score'])} et le domaine à {pct(s0['domaine']['score'])}. "
        "Cette preuve fait donc varier le critère de 36 points, et le domaine de moins de 2 points.")


# ------------------------------------------------------------------ résultats
def appreciation_domaine(m: Modele) -> str:
    sous = sum(1 for c in CHAMPS if m.score(c) is not None and m.score(c) < calcul.F(7, 10))
    haut = sum(1 for c in m.criteres if m.score(c) is not None and m.score(c) >= calcul.F(7, 10))
    if m.score("I") is None:
        return f"Score indéterminé : une note manque dans {liste(incomplets(m, CHAMPS))}."
    a = {5: "Les cinq champs sont sous la cible", 0: "Les cinq champs atteignent la cible", 1: "Un champ sur cinq est sous la cible"}.get(sous, f"{lettres(sous, True)} champs sur cinq sont sous la cible")
    h = {0: "aucun critère sur 22 ne l’atteint", 1: "un seul critère sur 22 l’atteint"}.get(haut, f"{haut} critères sur 22 l’atteignent")
    return f"{a} ; {h}. Résultat fondé sur les notes de l’équipe."


def tab_champs(d: Doc, m: Modele, signet="t_champs", legende="Résultats et appréciations des cinq champs et du domaine", taille=9) -> None:
    lignes = [(c, f"**{c}** · {m.titre(c)}", m.struct["champs"][c]["appreciation"]) for c in CHAMPS] + [("I", "**Domaine I** · Infrastructures", appreciation_domaine(m))]
    f = lambda x: "clair" if x[0] == "I" else None
    o = {"centre": True, "fond": f}
    d.tableau([("Champ", lambda x: x[1], 4.2, {"fond": f}), ("Score", lambda x: f"**{pct(m.score(x[0]))}**", 1.7, o), ("Écart à 70 %", lambda x: ecart(m.score(x[0])), 1.9, o), ("Niveau indicatif", lambda x: niv(m.score(x[0])), 2.6, {"fond": f}),
               ("Appréciation", lambda x: x[2], 6.6, {"fond": f})], lignes, legende, signet, taille=taille)


def tab_references(d: Doc, m: Modele, signet="t_references", legende="Résultats et appréciations des douze références", taille=9) -> None:
    o = {"centre": True}
    d.tableau([("Référence", lambda c: f"**{c}** · {m.titre(c)}", 4.8), ("Score", lambda c: f"**{pct(m.score(c))}**", 1.7, o), ("Écart à 70 %", lambda c: ecart(m.score(c)), 1.9, o), ("Niveau", lambda c: str(calcul.niveau(m.score(c))[0]) if m.score(c) is not None else "ND", 1.3, o),
               ("Appréciation", lambda c: m.struct["references"][c]["appreciation"], 7.3)], m.references, legende, signet, taille=taille)


def tab_criteres(d: Doc, m: Modele, signet="t_criteres", legende="Résultats et appréciations des 22 critères, par référence", taille=8.5, references=True) -> None:
    lignes = []
    for r in m.references:
        if references:
            lignes.append(("r", r))
        lignes += [("c", c) for c in m.criteres if m.parents[c] == r]
    f = lambda x: "clair" if x[0] == "r" else None
    o = {"centre": True, "fond": f}
    lect = lambda x: "" if x[0] == "r" else MATRICE[m.struct["criteres"][x[1]]["matrice"]]
    from dx import FONDS
    d.tableau([("Code", lambda x: f"**{x[1]}**", 1.2, {"fond": f}), ("Intitulé", lambda x: f"**{m.titre(x[1])}**" if x[0] == "r" else m.titre(x[1]), 4.2, {"fond": f}), ("Score", lambda x: f"**{pct(m.score(x[1]))}**", 1.6, o), ("Écart", lambda x: ecart(m.score(x[1])), 1.9, o),
               ("Niveau", lambda x: str(calcul.niveau(m.score(x[1]))[0]) if m.score(x[1]) is not None else "ND", 1.3, o), ("Lecture", lect, 1.9, {"fond": lambda x: f(x) or FONDS.get(lect(x)), "centre": True}),
               ("Appréciation", lambda x: m.struct["references" if x[0] == "r" else "criteres"][x[1]]["appreciation"], 5.9, {"fond": f})], lignes, legende, signet, taille=taille)


def tab_preuves_calcul(d: Doc, m: Modele, signet="t_preuves", legende="Les 73 preuves, leur poids et leur contribution au critère", taille=8.5) -> None:
    P = m.res["preuves"]
    o = {"centre": True}
    d.tableau([("Code", lambda c: c, 1.2, {"gras": True}), ("Preuve attendue (titre abrégé)", lambda c: m.titre(c), 6.0), ("Catégorie", lambda c: m.retenues[c]["categorie"], 3.5), ("w", lambda c: P[c]["w"], 0.8, o), ("W", lambda c: pct(P[c]["W"]), 1.6, o),
               ("Note", lambda c: "ND" if P[c]["N"] is None else f"{nb(float(P[c]['N']), 0) if float(P[c]['N']).is_integer() else nb(float(P[c]['N']), 1)}/5", 1.1, o), ("C", lambda c: "ND" if P[c]["C"] is None else pct(P[c]["C"]), 1.5, o),
               ("Existence", lambda c: NOM_COURT[m.fiches[c]["existence"]], 2.7)], m.codes, legende, signet, taille=taille)


def tab_localisation(d: Doc, m: Modele, signet="t_localisation", legende="Note, nature, lieu de conservation et disponibilité des 73 preuves", taille=8.5) -> None:
    """Une ligne par code. Toutes les métadonnées viennent de la même entrée du registre, la plus solide."""
    par = pc.par_code(m.pieces, m)

    def lu(champ, defaut, avant=""):
        def f(c):
            r = par[c]["retenue"]
            v = pc.g.norme(r.get(champ)) if r and not par[c]["conflit"] else ""
            return avant + v if v else defaut
        return f

    def existence(c):
        x = par[c]
        return pc.STATUTS_CODE[-1] if x["conflit"] else x["statut"] if x["retenue"] else NOM_COURT[m.fiches[c]["existence"]]

    def nature(c):
        r = lu("Nature réelle", "")(c)
        return m.retenues[c]["categorie"] + (f"\nRéelle : {r}" if r else "")

    def lieu(c):
        q = lu("Détenteur confirmé", "")(c)
        return lu("Lieu réel de conservation", "Lieu non communiqué")(c) + (f"\nDétenteur : {q}" if q else "")
    d.tableau([("Code", lambda c: c, 1.3, {"gras": True}), ("Preuve attendue (titre abrégé)", lambda c: m.titre(c), 4.6), ("Note sur 5", lambda c: "—" if m.notre[c]["note"] is None else str(m.notre[c]["note"]).replace(".", ","), 1.2, {"centre": True, "gras": True}), ("Nature attendue", nature, 3.2), ("Existence", existence, 2.4), ("Lieu réel", lieu, 2.5),
               ("Disponibilité", lu("Disponibilité", "Disponibilité à vérifier"), 2.3), ("Service à interroger (proposé)", lambda c: m.fiches[c]["ou"], 4.7), ("Trace connue", lambda c: m.fiches[c]["trace"].replace("Brouillon L1, ", "") or "Note seule", 5.0)], m.codes, legende, signet, taille=taille)


# ------------------------------------------------------------------ écarts, priorités, décisions
def tab_ecarts(d: Doc, m: Modele, signet="t_ecarts", legende=None, taille=8.5) -> None:
    ordre = {"P1": 0, "P2": 1, "P3": 2}
    lignes = sorted(m.ecarts, key=lambda e: (ordre[e["priorite"]], e["id"]))
    legende = legende or f"Matrice synthétique des {lettres(len(m.ecarts))} écarts"
    d.tableau([("N°", "id", 1.4, {"gras": True}), ("Écart", lambda e: f"**{e['intitule']}**", 3.9), ("Preuves", lambda e: plage(e["codes"]) or "73 codes", 2.4), ("Ce que rapporte le dossier", "constat", 7.4), ("Statut", "statut", 2.6),
               ("Priorité", "priorite", 1.5, {"centre": True, "gras": True}), ("Motif", "motif", 3.7), ("Risque", "risques", 1.4, {"centre": True}), ("Actions", "actions", 2.0)], lignes, legende, signet, taille=taille)


def tab_priorites(d: Doc, m: Modele, signet="t_priorites") -> None:
    lignes = [(p, t, ", ".join(e["id"] for e in m.ecarts if e["priorite"] == p)) for p, t in m.regle_priorite.items()]
    d.tableau([("Priorité", lambda x: x[0], 1.6, {"centre": True, "gras": True}), ("Règle appliquée", lambda x: x[1], 9.4), ("Écarts concernés", lambda x: x[2], 6.0)], lignes, "Règle de priorité et écarts concernés", signet)


def tab_decisions(d: Doc, m: Modele, signet="t_decisions", legende=None, taille=9.5) -> None:
    legende = legende or f"{lettres(len(m.decisions), True)} décisions prioritaires"
    d.tableau([("Décision", lambda x: f"**{x['id']}. {x['titre']}**\n{x['detail']}", 7.4), ("Pourquoi maintenant", "pourquoi", 4.9), ("Qui décide (proposé)", "qui", 2.7), ("Actions", "actions", 2.0)], m.decisions, legende, signet, taille=taille)


def tab_arbitrages(d: Doc, m: Modele, signet="t_arbitrages", taille=8.5, legende=None) -> None:
    a = [x for x in m.arbitrages if x["statut"] == "En attente de pièce"]
    legende = legende or f"{lettres(len(a), True)} contradictions ou manques à trancher avec une pièce"

    def effet(x):
        s = m.arbitrage_simule(x)
        return " ; ".join(f"{k} : {pct(v)}" for k, v in s["criteres"].items()) + f"\n{s['champ']} : {pct(s['score_champ'])} ; domaine : {pct(s['domaine'])}"
    d.tableau([("N°", "id", 1.5, {"gras": True}), ("Sujet", lambda x: f"**{x['sujet']}**", 2.9), ("Ce qui ne concorde pas", "constat", 4.3), ("Ce qui permettra de trancher", lambda x: f"{x['verification']}\nInterlocuteur : {x['qui'][0].lower() + x['qui'][1:] if not x['qui'].startswith('DR') else x['qui']}.", 4.4),
               ("Suivi et relance", lambda x: f"{x.get('suivi', 'À désigner')}\n{jour(x.get('relance'))}", 2.3), ("Simulation : note ramenée à 0", effet, 3.2)], a, legende, signet, taille=taille)


def jour(d) -> str:
    """Date en toutes lettres."""
    from commun import date_fr
    return "Date à fixer" if not d else date_fr(d if isinstance(d, str) else d)


def _coupable(nom: str) -> str:
    """Un nom de fichier très long peut passer à la ligne après un tiret bas."""
    return nom.replace("_", "_\u200b") if max(len(x) for x in nom.split()) > 30 else nom


def tab_sources(d: Doc, m: Modele, chemins=None, signet="t_sources", legende="Documents utilisés", taille=8.5) -> None:
    lignes = [s for s in m.sources if (s["fiabilite"] in ("Autorité", "Déclaration de l’équipe", "Document de travail") if chemins is None else s["chemin"] in chemins)]
    d.tableau([("Document", lambda s: f"**{_coupable(s['chemin'].split('/')[-1])}**", 5.2), ("Partie utilisée", "plage", 2.5), ("Date", "date", 2.0), ("Usage", "role", 4.1), ("Réserve", "reserve", 4.0)], lignes, legende, signet, taille=taille)


def tab_cours(d: Doc, m: Modele, outils=None, signet="t_cours", legende="Outils du cours mobilisés", taille=8.5) -> None:
    lignes = [c for c in m.cours if outils is None or c["outil"] in outils]
    d.tableau([("Outil", "outil", 3.8, {"gras": True}), ("Support", "source", 4.3), ("Diapositives", "diapos", 2.3), ("Usage dans ce travail", "usage", 6.6)], lignes, legende, signet, taille=taille)


# ------------------------------------------------------------------ risques, indicateurs, actions
def risques_tries(m: Modele, mini: int = 0) -> list[dict]:
    return sorted((r for r in m.risques if m.criticite(r)[0] >= mini), key=lambda r: (-m.criticite(r)[0], -r["g"], r["id"]))


def tab_risques(d: Doc, m: Modele, mini=0, signet="t_risques", legende="Registre synthétique des risques", taille=8.5, residuel=True, complet=False, bloc=None) -> None:
    from dx import FONDS
    o = {"centre": True, "gras": True}
    f = lambda res: lambda r: FONDS.get(m.criticite(r, res)[1])
    t = lambda res: lambda r: f"{m.criticite(r, res)[1]} ({m.criticite(r, res)[0]})"
    cols = [("N°", "id", 1.1, {"gras": True}), ("Risque", lambda r: f"**{r['intitule']}**", 4.3), ("Cause plausible", "cause", 4.6)]
    if complet:
        cols += [("P × G", lambda r: f"{r['p']} × {r['g']}", 1.2, {"centre": True})]
    cols += [("Exposition actuelle", t(False), 1.9, {**o, "fond": f(False)})]
    if complet:
        cols += [("Pourquoi cette cotation", lambda r: f"P : {r['just_p']}\nG : {r['just_g']}", 4.6), ("Solidité", "solidite", 2.3, {"neutre": True})]
    if residuel:
        cols += [("Projeté après mesures", t(True), 2.0, {**o, "fond": f(True)})]
    cols += [("Mesure proposée", "mesure", 4.4), ("Actions", "actions", 1.6)]
    d.tableau(cols, risques_tries(m, mini), legende, signet, taille=taille, bloc=bloc)


def valeur_kpi(m: Modele, k: dict) -> str:
    """Valeur connue de l'indicateur, « ND » sinon. Un zéro mesuré reste un zéro."""
    v = m.kval[k["id"]]["valeur"]
    if v is None:
        return "ND"
    return pct(float(v)) if k["format"] == "pct" else f"{nb(float(v), 1 if k['format'] == 'nb1' or float(v) % 1 else 0)}{NBSP}{'jours' if k['format'] == 'jours' else k.get('unite', '')}".strip()


def detail_kpi(m: Modele, k: dict) -> str:
    """Valeur suivie du numérateur et du dénominateur quand ils sont connus : « 0,00 % (0 sur 73) »."""
    x, f = m.kval[k["id"]], lambda v: nb(v, 0) if float(v) == int(v) else nb(v, 1)
    return valeur_kpi(m, k) + (f" ({f(x['num'])} sur {f(x['den'])})" if x["valeur"] is not None and x["num"] is not None and x["den"] is not None else "")


def tab_kpi(d: Doc, m: Modele, ids=None, signet="t_kpi", legende="Indicateurs de suivi", taille=8.5, formule=True) -> None:
    o = {"centre": True}
    cols = [("N°", "id", 1.1, {"gras": True}), ("Indicateur", lambda k: f"**{k['nom']}**", 4.2), ("Champ", lambda k: k["champ"], 1.6, o)]
    if formule:
        cols.append(("Formule", "formule", 5.2))
    cols += [("Départ", lambda k: valeur_kpi(m, k), 1.6, o), ("Cible proposée", "cible_txt", 3.0), ("Source de vérification", "source", 4.2), ("Fréquence", "frequence", 2.6)]
    d.tableau(cols, [k for k in m.kpi if ids is None or k["id"] in ids], legende, signet, taille=taille)


def realisation(m: Modele, a: dict) -> str:
    """Mesure de réalisation d'une action : ce qui est compté, sur quoi, cible et valeur."""
    r = m.real[a["id"]]
    v = f"{a['mesure']['kpi']}. " if r["kpi"] else ""
    return f"{v}{r['libelle_num']} ÷ {minus(r['libelle_den'])}"


def tab_actions(d: Doc, m: Modele, ids=None, signet="t_actions", legende="Plan d’actions proposé", taille=8.5, detail=True) -> None:
    ordre = {"P1": 0, "P2": 1, "P3": 2}
    lignes = sorted((a for a in m.actions if ids is None or a["id"] in ids), key=lambda a: (ordre[a["priorite"]], a["fin"], a["id"]))
    cols = [("N°", "id", 1.5, {"gras": True}), ("Action et résultat attendu" if detail else "Action", lambda a: f"**{a['intitule']}**\n" + (f"Résultat : {minus(a['resultat'])}" if detail else a["type"]), 4.6), ("Prio.", "priorite", 1.1, {"centre": True, "gras": True}), ("Responsable proposé", "pilote", 3.0), ("Délai", "delai", 2.2)]
    if detail:
        cols += [("Mesure de réalisation (cible 100 %)", lambda a: realisation(m, a), 6.2), ("Effet suivi", "kpi", 1.6, {"centre": True}), ("Preuve de clôture", "cloture", 4.0)]
    else:
        cols += [("Résultat attendu", "resultat", 5.2)]
    d.tableau(cols, lignes, legende, signet, taille=taille)


def tab_echelles(d: Doc, m: Modele, taille=9) -> None:
    """Degrés des deux axes, puis seuils de traitement."""
    ep, eg = m.ech["echelle_probabilite"], m.ech["echelle_gravite"]
    d.tableau([("Degré", lambda x: str(x[0]["n"]), 1.4, {"centre": True, "gras": True}), ("Probabilité", lambda x: f"**{x[0]['nom']}.** {x[0]['sens']}", 12.0), ("Gravité", lambda x: f"**{x[1]['nom']}.** {x[1]['sens']}", 12.3)], list(zip(ep, eg)), "Échelles de cotation proposées", "t_echelles", taille=taille)
    d.tableau([("Niveau", "nom", 3.0, {"centre": True, "gras": True}), ("Criticité", lambda x: f"{x['min']} à {x['max']}", 3.0, {"centre": True}), ("Traitement", "traitement", 19.7)], m.ech["seuils"], "Seuils de traitement", "t_seuils_risques", taille=taille)


def tab_instruire(d: Doc, m: Modele, signet="t_instruire", taille=8.5) -> None:
    d.tableau([("N°", "id", 1.6, {"gras": True}), ("Risque à instruire", "intitule", 6.4, {"gras": True}), ("Champ", "champ", 1.6, {"centre": True}), ("Ce qui manque", "manque", 6.2), ("Pièce à demander", "demande", 6.0), ("Interlocuteur proposé", "interlocuteur", 3.9)], m.a_instruire, "Risques à instruire avant toute cotation", signet, taille=taille)


def tab_chaine(d: Doc, m: Modele, signet="t_chaine", taille=9) -> None:
    """Parcours complet d'une preuve, de l'exigence à la vérification de l'effet."""
    ec, r, act, k = m.ecx["EC-12"], m.rx["R10"], m.ax["PAC-14"], m.kx["K16"]
    d.tableau([("Maillon", lambda x: x[0], 3.4, {"gras": True}), ("Contenu", lambda x: x[1], 9.6), ("Solidité", lambda x: x[2], 4.0)],
              [("Exigence", f"{ec['attendu']} (I5114, critère I511)", "Grille de l’enseignant"), ("Ce que l’on sait", ec["constat"] + f" Note : {m.base['I5114']['note']}/5.", "Signalé, sans pièce"), ("Écart", f"EC-12. {ec['consequence']}", "À confirmer"),
               ("Risque", f"R10. {r['evenement']} Probabilité {r['p']} × gravité {r['g']} = {m.criticite(r)[0]}, niveau {m.criticite(r)[1].lower()}.", "Estimation provisoire"), ("Vérification", act["etapes"][0] + " et ses modalités de clôture.", "À faire"),
               ("Action", f"PAC-14. {act['intitule']}, {act['delai']}. Pilote proposé : {minus(act['pilote'])}.", "Proposée"), ("Indicateur", f"K16. {k['nom']} : date, résultat et visa. Cible {k['cible_txt']}.", "Départ inconnu, sans extrait"), ("Clôture", act["cloture"] + ".", "À produire"), ("Effet", act["efficacite"] + ".", "À vérifier")],
              "Chaîne complète pour la preuve I5114", signet, taille=taille, bloc=True)


def tab_pdca(d: Doc, signet="t_pdca", taille=9) -> None:
    d.tableau([("Phase", lambda x: x[0], 2.6, {"gras": True}), ("Ce que l’on fait", lambda x: x[1], 6.4), ("Quand", lambda x: x[2], 3.6), ("Trace", lambda x: x[3], 4.4)],
              [("Planifier", "Approuver les actions, désigner les responsables, fixer les cibles", "T0", "Plan daté et approuvé"), ("Réaliser", "Mener les actions et ranger les preuves à mesure", "Chaque mois", "Registre et fiches d’intervention"),
               ("Vérifier", "Comparer prévu et réalisé, mesurer les indicateurs, contrôler l’effet", "Chaque trimestre", "Compte rendu de revue"), ("Ajuster", "Modifier le programme, les priorités ou les moyens", "Après chaque revue", "Nouvelle version du plan")], "Boucle de suivi du plan", signet, taille=taille)


def tab_attendues(d: Doc, m: Modele, signet="t_attendues", taille=9) -> None:
    lignes = _attendues(m)
    d.tableau([("Décision", lambda x: f"**{x[0]}**", 5.6), ("Qui peut décider (proposé)", lambda x: x[1], 3.8), ("Ce qu’elle permet", lambda x: x[2], 4.4), ("Trace à conserver", lambda x: x[3], 3.2)],
              lignes, f"{lettres(len(lignes), True)} décisions à prendre", signet, taille=taille)


def _attendues(m: Modele) -> list[tuple]:
    a = [] if m.par.get("date_approbation_pac") else [("Approuver le plan et fixer T0", "Direction de l’établissement", "Faire courir les délais", "Décision datée")]
    a += [("Vérifier la salle serveurs et les moyens d’extinction (PAC-07, PAC-16)", "Responsable des infrastructures", "Traiter les risques R04 et R12", "Rapports d’essai et de contrôle"),
          ("Désigner le point d’entrée et le référent HSE (DS-01, DS-05)", "Secrétariat général", "Pourvoir deux rôles vacants du processus", "Note de désignation")]
    a += [("Ouvrir l’accès aux pièces et nommer un correspondant par service (PAC-18)", "Secrétariat général", f"Justifier ou corriger les {m.cpt['attendus'] - m.cpt['justifies']} notes sans justification", "Liste des correspondants")] if m.cpt["justifies"] < m.cpt["attendus"] else []
    a += [] if m.valide else [("Examiner le processus en revue", "Acteurs concernés et deux équipes", "Passer du processus proposé au processus validé", "Compte rendu de revue signé")]
    return a + ([] if m.part["consolidee"] else [("Retenir un score commun", "Deux équipes", "Remplacer le score de notre équipe par un résultat partagé", f"{len(m.codes)} décisions motivées")])


# ------------------------------------------------------------------ confrontation des deux équipes
def confrontation(m: Modele, s) -> dict:
    """État de la mise en commun (partenaire.evaluer), avec les points à arbitrer déjà tranchés."""
    points = [a["id"] for a in m.arbitrages if a["statut"] != "Tranché"] + [x["id"] for x in m.proc["decisions_en_suspens"]]
    tranches = [i for i in points if pt.point_decide(m.part, s, i)]
    return {**m.part, "points": points, "tranches": tranches}


def score_commun(c: dict, total: int = 73) -> str:
    v = c["commun"]["I"]
    return pct(v) if v is not None else f"Indéterminé ({c['decidees']} {textes.accord(c['decidees'], 'décision', 'décisions')} sur {total})"


def tab_etat_confrontation(d: Doc, m: Modele, c: dict, signet="t_etat_conf") -> None:
    n = len(m.codes)
    lignes = [("Codes de preuve à comparer", n, "Les mêmes 73 codes pour les deux équipes"), ("Codes renseignés par l’équipe partenaire", c["recues"], "Contribution attendue" if not c["recues"] else "Au moins une donnée transmise"),
              ("Lignes partenaire complètes et relues", c["relues"], "Note, catégorie, constat, source et version réunis"),
              ("Notes identiques", c["identiques"], "À décider quand même : un accord des notes ne tranche rien"), ("Notes divergentes", c["divergences"], "À trancher pièce en main"),
              ("Décisions communes complètes", c["decidees"], "Contribution relue, motif, autorité, date et note retenue"), ("Lectures communes des 22 critères", c["communes"], "Conforme, partiel, manquant ou non vérifiable"), ("Points à arbitrer déjà tranchés", f"{len(c['tranches'])} sur {len(c['points'])}", "Audit et processus réunis")]
    d.tableau([("Élément suivi", lambda x: x[0], 6.2, {"gras": True}), ("Nombre", lambda x: str(x[1]), 2.2, {"centre": True}), ("Lecture", lambda x: x[2], 8.6)], lignes, "État de la confrontation à la date de cette version", signet)


def tab_matrice(d: Doc, m: Modele, c: dict | None = None, signet="t_matrice", legende="Matrice d’écart globale : 22 critères", taille=8.5) -> None:
    """Lecture provisoire des 22 critères ; colonnes partenaire et commune lorsque la confrontation est fournie."""
    from dx import FONDS
    f = lambda x: MATRICE[m.struct["criteres"][x]["matrice"]]
    o = {"centre": True}
    cols = [("Critère", lambda x: x, 1.4, {"gras": True}), ("Intitulé", lambda x: m.titre(x), 4.6), ("Score", lambda x: pct(m.score(x)), 1.6, o), ("Lecture de notre équipe", f, 2.5, {**o, "gras": True, "fond": lambda x: FONDS.get(f(x))}), ("Justification", lambda x: m.struct["criteres"][x]["justification"], 11.6)]
    if c is not None:
        cols += [("Lecture partenaire", lambda x: c["criteres"][x]["partenaire"] or "Attendue", 2.1, o), ("Lecture commune", lambda x: c["criteres"][x]["commune"] or "À décider", 1.9, o)]
    d.tableau(cols, m.criteres, legende, signet, taille=taille)


def tab_lectures_champ(d: Doc, m: Modele, signet="t_lectures", legende="Lecture des 22 critères par champ") -> None:
    ordre = ["conforme", "partiel", "manquant", "non vérifiable"]
    n = lambda ch, k: sum(1 for x in (m.criteres_de(ch) if ch else m.criteres) if m.struct["criteres"][x]["matrice"] == k)
    o = {"centre": True}
    lignes = [(f"**{ch}** · {m.titre(ch)}", [n(ch, k) for k in ordre]) for ch in CHAMPS] + [("Domaine I", [n(None, k) for k in ordre])]
    d.tableau([("Champ", lambda x: x[0], 7.4)] + [(MATRICE[k], (lambda i: lambda x: str(x[1][i]))(i), 2.4, o) for i, k in enumerate(ordre)], lignes, legende, signet, total=True)


def tab_points(d: Doc, m: Modele, c: dict | None = None, signet="t_points", legende=None, taille=9) -> None:
    """Contradictions de l'audit (ARB) et décisions du processus (DS) encore ouvertes."""
    lignes = [{"id": a["id"], "sujet": a["sujet"], "constat": a["constat"], "suite": a["verification"] + (f"\nÀ décider : {minus(a['a_decider'])}" if a.get("a_decider") else ""), "qui": a["qui"], "attente": "Pièce" if a["statut"] == "En attente de pièce" else "Enseignant", "suivi": f"{a.get('suivi', 'Chef de projet')}\n{jour(a.get('relance'))}"} for a in m.arbitrages if a["statut"] != "Tranché"]
    lignes += [{"id": x["id"], "sujet": x["sujet"], "constat": f"Étape {x['etape']}. Proposition : {minus(x['proposition']) if not x['proposition'].startswith('Énergie') else x['proposition'][0].lower() + x['proposition'][1:]}.", "suite": "Décision à prendre en revue du processus.", "qui": x["qui"], "attente": "Décision", "suivi": "Chef de projet\nRevue du processus"} for x in m.proc["decisions_en_suspens"]]
    legende = legende or f"{lettres(len(lignes), True)} points à arbitrer"
    d.tableau([("N°", "id", 1.6, {"gras": True}), ("Sujet", "sujet", 3.9, {"gras": True}), ("Ce que l’on sait", "constat", 6.3), ("Ce qui permettra de trancher", "suite", 6.7), ("Qui peut répondre", "qui", 3.2), ("Suivi et relance", "suivi", 2.4), ("Attente", "attente", 1.8, {"centre": True})], lignes, legende, signet, taille=taille)
