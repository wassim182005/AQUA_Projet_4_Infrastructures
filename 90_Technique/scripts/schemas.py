# -*- coding: utf-8 -*-
"""Schémas natifs PowerPoint du processus unique PROC-INF. Les mêmes fonctions servent aux présentations et, par export PNG, aux documents Word."""
from __future__ import annotations

from commun import STATUT_COUL, TRAVAIL
from modele import CHAMPS, Modele
from px import BAS, DROITE, GAUCHE, HAUT, Deck

ETAT = {"O": ("DDEFD9", "encre", False, "encre"), "R": ("blanc", "petrole", False, "petrole"), "?": ("blanc", "gris", True, "gris"), "P": ("accent_clair", "accent", False, "accent")}  # fond, trait, tirets, pastille


def etape(d: Deck, s, x, y, w, h, texte: str, etat: str, nom: str, taille=12, alt=None):
    """Boîte d'activité avec sa pastille d'état : O observé, R rapporté, ? à vérifier, P proposé."""
    fond, trait, tirets, past = ETAT[etat]
    b = d.forme(s, "arrondi", x, y, w, h, texte, fond=fond, trait=trait, epais=1.75, tirets=tirets, nom=nom, taille=taille, marge=(0.04, 0.02), align="centre", alt=alt)
    return b, (x + w, y, etat, past)


def pastilles(d: Deck, s, liste) -> None:
    for x, y, e, c in liste:
        d.forme(s, "rond", x - 0.17, y - 0.10, 0.25, 0.25, e, fond=c, couleur="blanc", gras=True, taille=11, align="centre", marge=(0, 0), nom=f"État {e}")


def legende_etats(d: Deck, s, m: Modele, x, y, voies=True, taille=12) -> None:
    larg = {"O": 1.5, "R": 3.05, "?": 1.55, "P": 1.4}
    for e, t in (("O", "Observé"), ("R", "Rapporté par le brouillon, sans pièce"), ("?", "À vérifier"), ("P", "Proposé")):
        if e != "P" and not any(z["etat"] == e for z in m.proc["etapes"]):
            continue
        fond, trait, tirets, past = ETAT[e]
        d.forme(s, "arrondi", x, y + 0.02, 0.36, 0.24, None, fond=fond, trait=trait, epais=1.5, tirets=tirets, nom=f"Légende {e}")
        d.forme(s, "rond", x + 0.27, y - 0.03, 0.2, 0.2, e, fond=past, couleur="blanc", gras=True, taille=10, align="centre", marge=(0, 0), nom=f"Légende pastille {e}")
        d.texte(s, x + 0.54, y + 0.02, larg[e] - 0.1, 0.25, t, taille=taille, ancre="milieu", nom=f"Légende texte {e}")
        x += 0.6 + larg[e]
    if voies:
        d.texte(s, x + 0.1, y + 0.02, 4.7, 0.25, "**S** besoin structurel   **C** courant   **U** urgence", taille=taille, ancre="milieu", nom="Légende des voies")


def couloirs(d: Deck, s, m: Modele, x0=0.45, y0=1.55, suspens=False) -> None:
    """Diagramme en couloirs : six rôles, étapes E1 à E7, trois voies, reprise et boucle d'amélioration. Encombrement : 12,2 x 5,35 pouces."""
    LAB, LARG, H = 1.6, 12.2, 0.82
    et = {e["id"]: e for e in m.proc["etapes"]}
    ordre = [("DEM", "Usagers et services demandeurs"), ("ENT", "Point d’entrée\n(à désigner)"), ("SG", "Secrétariat général"), ("INF", "Responsable des infrastructures"), ("HSE", "Référent HSE\n(à désigner)"), ("INT", "Entretien, informatique, prestataires")]
    yc = {}
    for i, (k, t) in enumerate(ordre):
        y = y0 + i * H
        d.forme(s, "rect", x0, y, LARG, H, None, fond="tres_clair" if i % 2 == 0 else "blanc", trait="filet", epais=0.75, nom=f"Couloir {k}")
        d.forme(s, "rect", x0, y, LAB, H, t, fond="clair", trait="filet", epais=0.75, gras=True, couleur="encre", taille=12, marge=(0.08, 0.02), nom=f"Rôle {k}", align="gauche")
        yc[k] = y + H / 2
    bw, bh, lw, lh = 1.45, 0.58, 1.3, 0.56
    past = []

    def boite(cle, role, cx, texte, etat, nom, alt=None):
        b, p = etape(d, s, x0 + cx - bw / 2, yc[role] - bh / 2, bw, bh, texte, etat, nom, alt=alt)
        past.append(p)
        if cle in et and et[cle].get("etat_detail"):  # une partie de l'étape est proposée : seconde pastille
            past.append((p[0], p[1] + 0.29, "P", ETAT["P"][3]))   # sous la première, pour ne pas toucher le texte
        return b

    def losange(role, cx, texte, nom):
        f = d.forme(s, "losange", x0 + cx - lw / 2, yc[role] - lh / 2, lw, lh, texte, fond="encre", couleur="blanc", gras=True, taille=12, marge=(0, 0), align="centre", nom=nom)
        f.text_frame.word_wrap = False
        return f

    n = lambda k, t: (f"**{k}** " + t)
    deb = d.forme(s, "borne", x0 + 2.425 - 0.8, yc["DEM"] - bh / 2, 1.6, bh, "Besoin, anomalie,\ncontrôle, échéance", fond="encre", couleur="blanc", taille=12, marge=(0.02, 0), align="centre", nom="Début")
    e1 = boite("E1", "ENT", 2.425, n("E1", "Enregistrer\nla demande"), et["E1"]["etat"], "E1")
    e2 = boite("E2", "INF", 2.425, n("E2", "Qualifier\net prioriser"), et["E2"]["etat"], "E2")
    voie = losange("INF", 4.05, "Voie ?", "Décision : voie")
    sg = boite("SG", "SG", 4.05, "Étudier\net arbitrer", "P", "Étude et arbitrage")
    hse = boite("HSE", "HSE", 4.05, "Mettre\nen sécurité", "P", "Mise en sécurité")
    e3 = boite("E3", "INF", 5.85, n("E3", "Choisir\nles moyens"), et["E3"]["etat"], "E3")
    e4 = boite("E4", "INT", 6.95, n("E4", "Réaliser\nl’intervention"), et["E4"]["etat"], "E4")
    e5 = boite("E5", "INF", 8.05, n("E5", "Contrôler\nle résultat"), et["E5"]["etat"], "E5")
    conf = losange("INF", 9.625, "Conforme ?", "Décision : conformité")
    e6 = boite("E6", "ENT", 10.45, n("E6", "Clôturer\net archiver"), et["E6"]["etat"], "E6")
    e7 = boite("E7", "INF", 11.325, n("E7", "Analyser\net ajuster"), et["E7"]["etat"], "E7")
    fin = d.forme(s, "borne", x0 + 10.45 - 0.8, yc["DEM"] - bh / 2, 1.6, bh, "Usager informé,\ntrace conservée", fond="encre", couleur="blanc", taille=12, marge=(0.02, 0), align="centre", nom="Fin")
    r = lambda *a, **k: d.relier(s, *a, **k)
    r(deb, BAS, e1, HAUT, nom="Début vers E1")
    r(e1, BAS, e2, HAUT, nom="E1 vers E2")
    r(e2, DROITE, voie, GAUCHE, nom="E2 vers voie")
    r(voie, HAUT, sg, BAS, nom="Voie S")
    r(voie, DROITE, e3, GAUCHE, nom="Voie C")
    r(voie, BAS, hse, HAUT, nom="Voie U")
    r(sg, DROITE, e3, HAUT, forme="coude2", nom="Arbitrage vers E3")
    r(hse, BAS, e4, GAUCHE, forme="coude2", nom="Mise en sécurité vers E4")
    r(e3, DROITE, e4, HAUT, forme="coude2", nom="E3 vers E4")
    r(e4, DROITE, e5, BAS, forme="coude2", nom="E4 vers E5")
    r(e5, DROITE, conf, GAUCHE, nom="E5 vers conformité")
    r(conf, HAUT, e3, HAUT, forme="coude3", reglages=(yc["SG"],), couleur="accent", nom="Non conforme : reprise en E3")
    r(conf, DROITE, e6, BAS, forme="coude2", nom="Conforme vers E6")
    r(e6, HAUT, fin, BAS, nom="E6 vers fin")
    r(e6, DROITE, e7, HAUT, forme="coude2", nom="E6 vers E7")
    r(e7, DROITE, deb, HAUT, forme="coude4", reglages=(x0 + LARG + 0.14, y0 - 0.16), couleur="accent", nom="E7 vers le programme préventif")
    et_ = lambda x, y, t, w=0.2, c="blanc", tc="encre": d.forme(s, "rect", x0 + x - w / 2, y - 0.1, w, 0.2, t, fond=c, couleur=tc, gras=True, taille=12, marge=(0, 0), align="centre", nom=f"Étiquette {t}")
    haut_inf, bas_inf = yc["INF"] - H / 2, yc["INF"] + H / 2
    et_(4.23, haut_inf + 0.02, "S", 0.18, None)
    et_(4.83, yc["INF"] - 0.13, "C", 0.18, None)
    et_(4.23, bas_inf - 0.02, "U", 0.18, None)
    et_(8.4, yc["SG"], "non : reprise", 1.15, "tres_clair", "accent")
    et_(10.45, yc["SG"], "oui", 0.36, "tres_clair")
    et_(6.4, y0 - 0.16, "programme préventif ajusté", 2.2, "blanc", "accent")
    pastilles(d, s, past)
    if suspens:
        pos = {"DS-01": e1, "DS-02": e2, "DS-03": sg, "DS-04": e4, "DS-05": hse, "DS-06": e6, "DS-07": e7}
        for k, b in pos.items():
            bx, by = b.left / 914400, b.top / 914400
            d.forme(s, "arrondi", bx - 0.12, by - 0.13, 0.58, 0.23, k, fond="accent", couleur="blanc", gras=True, taille=10, marge=(0, 0), align="centre", nom=f"Décision en suspens {k}")
    legende_etats(d, s, m, x0, y0 + 6 * H + 0.12)


def parcours(d: Deck, s, m: Modele, y0=1.5) -> None:
    """Parcours simplifié pour l'écran : sept étapes, trois voies, une reprise. Encombrement : 12,2 x 5,5 pouces."""
    et = {e["id"]: e for e in m.proc["etapes"]}
    x1, xv, xl, x3, x4, x5, x6 = 0.55, 2.55, 4.0, 6.7, 8.25, 9.8, 11.45
    w1, wl, w = 1.7, 2.4, 1.28
    haut, haut2, mil, bas = y0, y0 + 1.15, y0 + 2.45, y0 + 3.85
    past = []

    def boite(cle, x, y, larg, texte, h=1.05):
        b, p = etape(d, s, x, y, larg, h, [(cle, {"gras": True, "taille": 16, "couleur": "encre", "apres": 0}), (texte, {"taille": 14})], et[cle]["etat"], cle)
        past.append(p)
        if et[cle].get("etat_detail"):
            past.append((p[0] - 0.29, p[1], "P", ETAT["P"][3]))
        return b

    def voie(lettre, y, titre, texte):
        return d.forme(s, "arrondi", xl, y, wl, 1.05, [(f"{lettre} · {titre}", {"gras": True, "taille": 16, "couleur": "encre", "apres": 1}), (texte, {"taille": 14})], fond="tres_clair", trait="gris_clair", nom=f"Voie {lettre}", marge=(0.1, 0.03))
    deb = d.forme(s, "borne", x1, haut + 0.1, w1, 0.75, "Besoin, panne ou échéance", fond="encre", couleur="blanc", taille=14, align="centre", marge=(0.03, 0), nom="Début")
    e1 = boite("E1", x1, haut2, w1, "Enregistrer")
    e2 = boite("E2", x1, mil, w1, "Prioriser")
    q = d.forme(s, "losange", xv, mil + 0.12, 1.15, 0.8, "Voie ?", fond="encre", couleur="blanc", gras=True, taille=14, marge=(0, 0), align="centre", nom="Décision : voie")
    q.text_frame.word_wrap = False
    vs = voie("S", haut2, "Projet", "Étude, puis arbitrage")
    vc = voie("C", mil, "Courant", "Dans le budget annuel")
    vu = voie("U", bas, "Urgence", "Mise en sécurité d’abord")
    e3 = boite("E3", x3, mil, w, "Planifier")
    e4 = boite("E4", x4, mil, w, "Intervenir")
    e5 = boite("E5", x5, mil, w, "Contrôler")
    e6 = boite("E6", x6, mil, w, "Clôturer")
    e7 = boite("E7", x6, haut, w, "Analyser", 0.95)
    r = lambda *a, **k: d.relier(s, *a, **k)
    r(deb, BAS, e1, HAUT, nom="Début vers E1")
    r(e1, BAS, e2, HAUT, nom="E1 vers E2")
    r(e2, DROITE, q, GAUCHE, nom="E2 vers voie")
    r(q, HAUT, vs, GAUCHE, forme="coude2", nom="Voie S")
    r(q, DROITE, vc, GAUCHE, nom="Voie C")
    r(q, BAS, vu, GAUCHE, forme="coude2", nom="Voie U")
    r(vs, DROITE, e3, HAUT, forme="coude2", nom="Arbitrage vers E3")
    r(vc, DROITE, e3, GAUCHE, nom="Voie C vers E3")
    r(vu, DROITE, e4, BAS, forme="coude2", nom="Mise en sécurité vers E4")
    r(e3, DROITE, e4, GAUCHE, nom="E3 vers E4")
    r(e4, DROITE, e5, GAUCHE, nom="E4 vers E5")
    r(e5, DROITE, e6, GAUCHE, nom="E5 vers E6")
    r(e5, HAUT, e3, HAUT, forme="coude3", reglages=(mil - 0.45,), couleur="accent", nom="Non conforme : reprise en E3")
    r(e6, HAUT, e7, BAS, nom="E6 vers E7")
    r(e7, GAUCHE, deb, DROITE, couleur="accent", nom="E7 vers le programme préventif")
    d.texte(s, x4 - 0.1, mil - 0.82, 2.0, 0.3, "Non conforme : reprise", taille=14, couleur="accent", gras=True, nom="Étiquette reprise")
    d.texte(s, 4.0, haut + 0.02, 4.2, 0.3, "Le programme préventif est ajusté", taille=14, couleur="accent", gras=True, nom="Étiquette programme")
    pastilles(d, s, past)
    legende_etats(d, s, m, x1, y0 + 5.12, voies=False, taille=14)


def contexte(d: Deck, s, m: Modele, x0=0.55, y0=1.45) -> None:
    """Carte de contexte : pilotage, réalisation, support autour du processus. Encombrement : 12,2 x 5,3 pouces."""
    LAB, LARG = 1.45, 12.2
    it = m.proc["interfaces"]
    bandes = [("Pilotage", 0.0, 1.3), ("Réalisation", 1.65, 2.0), ("Support", 4.0, 1.3)]
    for nom, y, h in bandes:
        d.forme(s, "rect", x0, y0 + y, LARG, h, None, fond="tres_clair", nom=f"Bande {nom}")
        d.forme(s, "rect", x0, y0 + y, LAB, h, nom, fond="clair", couleur="encre", gras=True, taille=16, align="centre", nom=f"Titre {nom}")

    def carte(i, x, y, w, h):
        return d.forme(s, "arrondi", x0 + x, y0 + y, w, h, [(i["nom"], {"gras": True, "couleur": "encre", "taille": 14, "apres": 3}), (f"**Apporte :** {_min(i['apport'])}", {"taille": 12, "apres": 2}), (f"**Reçoit :** {_min(i['retour'])}", {"taille": 12})],
                       fond="blanc", trait="petrole", epais=1.25, tirets=True, marge=(0.12, 0.05), nom=i["nom"])

    g = [i for i in it if i["type"] == "Pilotage"]
    r = [i for i in it if i["type"] == "Réalisation"]
    u = [i for i in it if i["type"] == "Support"]
    larg = LARG - LAB
    a = [carte(i, LAB + larg * (k + 0.5) / 2 - (larg / 2 - 0.35) / 2, 0.13, larg / 2 - 0.35, 1.04) for k, i in enumerate(g)]
    c = [carte(r[0], LAB + 0.18, 1.85, 2.85, 1.6), carte(r[1], LARG - 3.03, 1.85, 2.85, 1.6)]
    b = [carte(i, LAB + larg * (k + 0.5) / 3 - (larg / 3 - 0.28) / 2, 4.13, larg / 3 - 0.28, 1.04) for k, i in enumerate(u)]
    p = d.forme(s, "arrondi", x0 + LAB + 3.45, y0 + 1.8, larg - 6.9, 1.7, [("PROC-INF", {"gras": True, "taille": 14, "couleur": "clair", "apres": 2}), (m.proc["identite"]["nom"], {"gras": True, "taille": 14, "apres": 2}), ("Sept étapes, de E1 à E7", {"taille": 12, "couleur": "clair"})],
                fond="encre", couleur="blanc", align="centre", marge=(0.12, 0.05), nom="Processus PROC-INF")
    k = dict(couleur="petrole", pointe_debut=True)
    ym = y0 + 1.475
    d.relier(s, a[0], BAS, p, HAUT, forme="coude3", reglages=(ym,), nom="Gouvernance et processus", **k)
    d.relier(s, a[1], BAS, p, HAUT, forme="coude3", reglages=(ym,), nom="Démarche qualité et processus", **k)
    d.relier(s, c[0], DROITE, p, GAUCHE, nom="Formation, recherche et processus", **k)
    d.relier(s, c[1], GAUCHE, p, DROITE, nom="Vie étudiante et processus", **k)
    yb = y0 + 3.825
    d.relier(s, b[0], HAUT, p, BAS, forme="coude3", reglages=(yb,), nom="Système d’information et processus", **k)
    d.relier(s, b[1], HAUT, p, BAS, forme="coude3" if abs(_cx(b[1]) - _cx(p)) > 0.03 else "droit", reglages=(yb,) if abs(_cx(b[1]) - _cx(p)) > 0.03 else (), nom="Achats et processus", **k)
    d.relier(s, b[2], HAUT, p, BAS, forme="coude3", reglages=(yb,), nom="Ressources humaines et processus", **k)


def _cx(f) -> float:
    return (f.left + f.width / 2) / 914400


def _min(t: str) -> str:
    """Met la première lettre en minuscule, sauf pour un sigle."""
    return t if len(t) < 2 or t[1].isupper() else t[0].lower() + t[1:]


def domaine(d: Deck, s, m: Modele, x0=0.55, y0=1.45) -> None:
    """Carte du domaine I et de ses interactions avec les sept autres domaines. Encombrement : 12,2 x 5,3 pouces."""
    ints = m.proc["interactions_domaines"]
    ordre = [ints[i] for i in (0, 1, 2, 3)], [ints[i] for i in (4, 5, 6)]
    W, xg, xd = 4.15, 0.0, 8.05
    cx, cw = 4.95, 2.3
    p = d.forme(s, "arrondi", x0 + cx, y0 + 0.0, cw, 5.25, None, fond="encre", nom="Domaine I et processus PROC-INF", marge=(0.12, 0.12), ancre="haut")
    d.ecrire(p.text_frame, [("Domaine I", {"gras": True, "taille": 18, "couleur": "blanc", "apres": 1}), ("Infrastructures", {"taille": 14, "couleur": "clair", "apres": 6}), ("PROC-INF", {"gras": True, "taille": 14, "couleur": "blanc", "apres": 1}),
                             ("Disponibilité, entretien et sécurité", {"taille": 12, "couleur": "clair"})], align="centre")
    noms = {"I1": "I1 Administration", "I2": "I2 Pédagogie", "I3": "I3 Recherche", "I4": "I4 Santé, sport, social", "I5": "I5 Entretien, HSE"}
    for i, c in enumerate(CHAMPS):
        d.forme(s, "arrondi", x0 + cx + 0.15, y0 + 2.0 + i * 0.62, cw - 0.3, 0.5, noms[c], fond="blanc", couleur="encre", gras=True, taille=12, align="centre", marge=(0.03, 0.02), nom=noms[c])
    for col, x in ((ordre[0], xg), (ordre[1], xd)):
        h = 1.24
        pas = (5.25 - h) / 3 if len(col) == 4 else (5.25 - h) / 2
        for i, t in enumerate(col):
            y = y0 + i * pas
            vide = t["fournit"] == "—"
            l = [(f"{t['code']} · {t['domaine']}", {"gras": True, "taille": 14, "couleur": "encre", "apres": 2})]
            l += [("Aucune interaction identifiée à ce stade", {"taille": 12})] if vide else [(f"**Vers I :** {_min(t['recoit'])}", {"taille": 13, "apres": 1}), (f"**De I :** {_min(t['fournit'])}", {"taille": 13})]
            c = d.forme(s, "arrondi", x0 + x, y, W, h, l, fond="blanc", trait="gris_clair" if vide else "petrole", tirets=True, epais=1.25, marge=(0.12, 0.05), nom=t["domaine"])
            if vide:
                continue
            g = x < cx
            xa, xb = (x0 + x + W, x0 + cx) if g else (x0 + cx + cw, x0 + x)
            yy = y + h / 2
            q = s.shapes.add_connector(1, *(round(v * 914400) for v in (xa + 0.04, yy, xb - 0.04, yy)))
            q.name = f"Interaction {t['id']}"
            _fleche_double(q)
            d.forme(s, "arrondi", (xa + xb) / 2 - 0.33, yy - 0.36, 0.66, 0.24, t["id"], fond="accent_clair", couleur="encre", gras=True, taille=11, marge=(0, 0), align="centre", nom=f"Repère {t['id']}")


def _fleche_double(q) -> None:
    from pptx.dml.color import RGBColor  # noqa: F401
    from pptx.oxml import parse_xml
    from pptx.oxml.ns import nsdecls, qn
    from px import _remplissage
    st = q._element.find(qn("p:style"))
    if st is not None:
        q._element.remove(st)
    sp = q._element.find(qn("p:spPr"))
    for x in sp.findall(qn("a:ln")):
        sp.remove(x)
    sp.append(parse_xml(f'<a:ln {nsdecls("a")} w="22225">{_remplissage("petrole")}<a:prstDash val="dash"/><a:round/><a:headEnd type="triangle"/><a:tailEnd type="triangle"/></a:ln>'))


def ishikawa(d: Deck, s, m: Modele, x0=0.55, y0=1.5, compact=False) -> None:
    """Diagramme d'Ishikawa (5M) de l'écart de maintenance. Encombrement : 12,2 x 5 pouces ; compact, pour Word : 9,3 x 5,1 pouces."""
    k = m.ishikawa
    b = {x["m"]: x["causes"] for x in k["branches"]}
    # largeur d'étiquette, décalage du pied, début et largeur du texte, position et largeur de l'effet, demi-hauteur, tailles
    lab, pied_x, tx, tl, ex, el, demi, t1, t2 = (1.5, 1.5, -0.95, 1.63, 7.4, 1.85, 2.55, 13, 14) if compact else (1.75, 2.0, -1.35, 2.15, 9.75, 2.45, 2.55, 14, 16)
    haut_x, bas_x = ((0.95, 3.28, 5.61), (2.0, 4.6)) if compact else ((1.25, 4.25, 7.25), (2.5, 6.1))
    yl = y0 + demi
    tete = d.forme(s, "arrondi", x0 + ex, yl - 0.9, el, 1.8, k["effet"], fond="encre", couleur="blanc", gras=True, taille=t2, align="centre", nom="Effet")
    ar = d.forme(s, "rond", x0, yl - 0.04, 0.08, 0.08, None, fond="encre", nom="Origine de l’arête")
    d.relier(s, ar, DROITE, tete, GAUCHE, couleur="encre", epais=3, nom="Arête principale")

    def branche(nom, x, haut):
        y = y0 if haut else y0 + 2 * demi - 0.42
        t = d.forme(s, "arrondi", x0 + x, y, lab, 0.42, nom, fond="petrole", couleur="blanc", gras=True, taille=t2, align="centre", marge=(0.04, 0.02), nom=nom)
        pied = d.forme(s, "rond", x0 + x + pied_x, yl - 0.03, 0.06, 0.06, None, fond="petrole", nom=f"Attache {nom}")
        d.relier(s, t, BAS if haut else HAUT, pied, HAUT if haut else BAS, couleur="petrole", epais=2, pointe=False, nom=f"Arête {nom}")
        l = [(f"{c['t']}\n**{c['s'].lower()}**", {"taille": t1, "apres": 6 if compact else 8, "couleur": "texte"}) for c in b[nom]]
        d.texte(s, x0 + x + tx, y0 + 0.52 if haut else yl + 0.12, tl, demi - 0.6, l, nom=f"Causes {nom}", align="droite")

    for nom, x in zip(("Méthodes", "Matériel", "Main-d’œuvre"), haut_x):
        branche(nom, x, True)
    for nom, x in zip(("Matières", "Milieu"), bas_x):
        branche(nom, x, False)


def matrice(d: Deck, s, m: Modele, x, y, cote=4.6, residuel=False, taille=14) -> None:
    """Carte des risques 5 x 5 en cellules natives."""
    c = cote / 5
    cases: dict[tuple[int, int], list[str]] = {}
    for r in m.risques:
        cases.setdefault((r["p_res"], r["g_res"]) if residuel else (r["p"], r["g"]), []).append(r["id"])
    for p in range(1, 6):
        for g in range(1, 6):
            ids = sorted(cases.get((p, g), []))
            t = "\n".join(" ".join(ids[i:i + 2]) for i in range(0, len(ids), 2)) or None
            d.forme(s, "rect", x + (g - 1) * c, y + (5 - p) * c, c, c, t, fond=STATUT_COUL[m.niveau_risque(p * g)], trait="blanc", epais=2, gras=True, couleur="encre", taille=taille, align="centre", marge=(0, 0), nom=f"Case P{p} G{g}")
    for i in range(1, 6):
        d.texte(s, x - 0.32, y + (5 - i) * c, 0.26, c, str(i), taille=12, ancre="milieu", align="centre", nom=f"Probabilité {i}")
        d.texte(s, x + (i - 1) * c, y + cote + 0.04, c, 0.24, str(i), taille=12, align="centre", nom=f"Gravité {i}")
    d.texte(s, x, y + cote + 0.28, cote, 0.26, "Gravité, de 1 négligeable à 5 extrême", taille=12, align="centre", couleur="gris", nom="Axe gravité")
    t = d.texte(s, x - 0.36 - cote / 2 - 0.12, y + cote / 2 - 0.13, cote, 0.26, "Probabilité, de 1 très faible à 5 très forte", taille=12, align="centre", couleur="gris", nom="Axe probabilité")
    t.rotation = -90


def planches(m: Modele) -> dict[str, object]:
    """Exporte les schémas en PNG pour les documents Word (chaque schéma sur une planche à sa taille)."""
    from office import exporter_ppt
    dossier = TRAVAIL / "figures"
    dossier.mkdir(parents=True, exist_ok=True)
    defs = {"couloirs": (couloirs, 12.75, 5.72, dict(x0=0.12, y0=0.36)), "couloirs_ds": (couloirs, 12.75, 5.72, dict(x0=0.12, y0=0.36, suspens=True)),
            "contexte": (contexte, 12.36, 5.46, dict(x0=0.08, y0=0.08)), "domaine": (domaine, 12.36, 5.46, dict(x0=0.08, y0=0.1)), "ishikawa": (ishikawa, 9.45, 5.3, dict(x0=0.1, y0=0.1, compact=True))}
    taches = []
    for nom, (f, w, h, kw) in defs.items():
        d = Deck(nom, "Planche de travail", "", w, h)
        s = d.diapo(None)
        for ph in list(s.placeholders):
            ph._element.getparent().remove(ph._element)
        f(d, s, m, **kw)
        p = dossier / f"planche_{nom}.pptx"
        d.enregistrer(p)
        taches.append((p, None, dossier / f"_{nom}"))
    exporter_ppt(taches, 3000)
    out = {}
    for nom in defs:
        cible = dossier / f"{nom}.png"
        (dossier / f"_{nom}" / "diapo_01.png").replace(cible)
        (dossier / f"_{nom}").rmdir()
        out[nom] = cible
    return out


if __name__ == "__main__":
    for k, v in planches(Modele()).items():
        print(k, v)
