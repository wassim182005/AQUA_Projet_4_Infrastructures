# -*- coding: utf-8 -*-
"""Deux PDF de lecture des livrables 4 et 5 : carte des risques et tableau de bord ; plan d'actions proposé. Sources Word dans 90_Technique/sources_pdf/."""
from __future__ import annotations

from collections import Counter

import blocs as b
import figures
import textes
from blocs import lettres, plage
from commun import FICHIERS, TECH, date_fr, nb, pct
from dx import Doc
from modele import CHAMPS, Modele

SOURCES_PDF = TECH / "sources_pdf"
DOCX = {"risques_pdf": SOURCES_PDF / "Carte_risques_et_tableau_de_bord.docx", "pac_pdf": SOURCES_PDF / "Plan_actions_propose.docx"}


def _debut(d: Doc, m: Modele, sous_titre: str, statut: str) -> None:
    """Titre en tête de page : ces documents courts n'ont pas de couverture."""
    d.d.sections[0].different_first_page_header_footer = False
    d.p(d.titre_doc, "Title", taille=22, apres=2)
    d.p(sous_titre, "Subtitle", apres=6)
    noms = ", ".join(f"{x['prenom']} {x['nom']}" for x in m.par["equipe"])
    d.p(f"{m.par['module']} · {m.par['projet']} · {m.par.groupe} · version du {date_fr(str(m.par['date_version']))}. Équipe : {noms}.", "Note", apres=6)
    d.encadre(None, [statut], "accent_clair", apres=6, taille=10)


# ------------------------------------------------------------------ livrable 4
def _lecture(m: Modele, k: dict) -> str:
    """Phrase de lecture d'une valeur disponible."""
    if k["id"] == "K01":
        return f"Le domaine est {textes.position(m, 'I')}."
    if k["id"] == "K03":
        return f"{textes.justification(m.cpt)[0].upper() + textes.justification(m.cpt)[1:]}. {textes.jointes(m.cpt)}"
    x = m.kval[k["id"]]
    if k["id"] == "K02":
        return f"{b.lettres(x['num'], True)} {textes.accord(x['num'], 'critère', 'critères')} sur {x['den']}" + (f" : {b.liste(b.atteints(m, m.criteres))}." if 0 < x["num"] <= 6 else ".")
    if k["id"] == "K04":
        return ("Aucun champ" if not x["num"] else f"{b.lettres(x['num'], True)} {textes.accord(x['num'], 'champ', 'champs')}") + f" sur {b.lettres(x['den'])} au niveau de la cible."
    return b.detail_kpi(m, k)


def risques(m: Modele) -> Doc:
    maj, tous = b.risques_tries(m, 10), b.risques_tries(m)
    crit = [r for r in maj if m.criticite(r)[1] == "Critique"]
    calc = [k for k in m.kpi if b.valeur_kpi(m, k) != "ND"]
    d = Doc("Carte des risques et tableau de bord", "Livrable 4 : risques cotés, risques à instruire et indicateurs", "Livrable 4 · Risques et indicateurs", "Cotations provisoires de l’équipe", paysage=True, marges=(1.8, 1.6, 1.6, 1.6), taille=10.5)
    _debut(d, m, "Domaine I, Infrastructures · livrable 4 de l’équipe",
           f"**Estimations provisoires.** Les cotations reposent sur le brouillon de l’équipe ; aucun incident n’est documenté. {textes.consultation(m.cpt)}")
    d.titre("Carte des risques")
    d.p(f"L’équipe cote {lettres(len(m.risques))} risques. {lettres(len(maj), True)} atteignent au moins 10 sur 25, dont {lettres(len(crit))} au niveau critique{' : ' if crit else ''}{b.liste([f'{b.minus(r['court'])} ({r['id']}, {m.criticite(r)[0]})' for r in crit])}. "
        "À droite de la {ref:f_cartes}, la projection suppose toutes les mesures réalisées. Elle reste une hypothèse.", garder=True)
    d.figure(figures.risques(m, "risques_l4", True, 25.0, 8.9), "Exposition actuelle et risque résiduel projeté", "Deux matrices cinq sur cinq. Exposition actuelle : " + ", ".join(f"{r['id']} {m.criticite(r)[0]}" for r in tous) + ". Après mesures : " + ", ".join(f"{r['id']} {m.criticite(r, True)[0]}" for r in tous) + ".", 25.4, "f_cartes")

    d.titre("Règles de cotation", saut=True)
    d.p("Criticité = probabilité × gravité. La probabilité vient des facteurs signalés dans le dossier ; un score RNAQES faible ne suffit pas à l’estimer.", garder=True)
    b.tab_echelles(d, m)
    d.p(m.ech["regle_gravite5"], "Note")
    d.tableau([("Solidité", lambda x: x[0], 3.0, {"gras": True, "neutre": True}), ("Ce que recouvre le terme", lambda x: x[1], 22.7)], list(m.ech["echelle_solidite"].items()), "Solidité des informations, jugée à part", "t_solidite", taille=9)

    d.titre("Registre des risques", saut=True)
    d.p("Le classeur Risques_et_indicateurs.xlsx ajoute l’événement redouté, les impacts et les hypothèses de chaque projection.", garder=True)
    from dx import FONDS
    f = lambda res: lambda r: FONDS.get(m.criticite(r, res)[1])
    t = lambda res: lambda r: f"{m.criticite(r, res)[1]} ({m.criticite(r, res)[0]})"
    o = {"centre": True, "gras": True}
    d.tableau([("N°", "id", 1.2, {"gras": True}), ("Risque et codes", lambda r: f"**{r['intitule']}**\n{plage(r['codes']) or '73 codes'}", 4.7), ("Cause plausible", "cause", 4.3), ("Contrôles connus", "controles", 3.2), ("P × G", lambda r: f"{r['p']} × {r['g']}", 1.3, {"centre": True}),
               ("Exposition actuelle", t(False), 2.0, {**o, "fond": f(False)}), ("Solidité", "solidite", 2.3, {"neutre": True}), ("Projeté après mesures", t(True), 2.0, {**o, "fond": f(True)}), ("Mesure proposée", "mesure", 4.3), ("Propriétaire proposé", "proprietaire", 2.8),
               ("Suivi", lambda r: ", ".join([*r["kpi"], *r["actions"]]), 1.7)], tous, f"Registre des {lettres(len(tous))} risques, du plus au moins critique", "t_registre", taille=8.5)
    d.p(f"{lettres(len(m.a_instruire), True)} risques attendent une information avant toute cotation ({{ref:t_instruire}}).", garder=True)
    b.tab_instruire(d, m)

    d.titre("Tableau de bord", saut=True)
    d.p(f"{lettres(len(calc), True)} {textes.accord(len(calc), 'indicateur', 'indicateurs')} sur {lettres(len(m.kpi))} {textes.accord(len(calc), 'a', 'ont')} une valeur ({{ref:t_calculables}}). " + (f"Les {lettres(len(m.kpi) - len(calc))} autres attendent une première mesure : ils affichent « ND », non disponible, et jamais zéro." if len(calc) < len(m.kpi) else ""), garder=True)
    d.tableau([("N°", "id", 1.2, {"gras": True}), ("Indicateur", lambda k: f"**{k['nom']}**", 5.6), ("Valeur", lambda k: b.valeur_kpi(m, k), 2.4, {"centre": True, "gras": True}), ("Cible", "cible_txt", 4.6), ("Seuil d’alerte", lambda k: _alerte(k), 2.6, {"centre": True}), ("Lecture", lambda k: _lecture(m, k), 9.8)],
              calc, "Valeurs disponibles à la date de cette version", "t_calculables", taille=9)
    d.p("Le {ref:t_bord} relie chaque indicateur à une décision. Le seuil d’alerte déclenche cette décision, sans attendre la revue trimestrielle.", garder=True)
    d.tableau([("N°", "id", 1.2, {"gras": True}), ("Indicateur", lambda k: f"**{k['nom']}**", 4.4), ("Champ", "champ", 1.8, {"centre": True}), ("Formule", "formule", 5.0), ("Départ", lambda k: b.valeur_kpi(m, k), 1.7, {"centre": True}), ("Cible", "cible_txt", 3.2), ("Alerte", _alerte, 1.8, {"centre": True}),
               ("Décision associée", "decision", 4.7), ("Fréquence", "frequence", 2.8), ("Responsable proposé", "responsable", 3.4)], m.kpi, f"Dictionnaire synthétique des {lettres(len(m.kpi))} indicateurs", "t_bord", taille=8.5)
    d.p("**Pour ajouter une mesure.** Saisir le numérateur, le dénominateur, la date et la source dans la feuille Journal_mesures du classeur Risques_et_indicateurs.xlsx. Le tableau de bord se met à jour. Un dénominateur nul ou absent affiche « ND » avec son motif.", apres=0)
    return d


def _alerte(k: dict) -> str:
    if k["alerte"] is None:
        return "À fixer"
    return ("> " if k["sens"] == "baisse" else "< ") + pct(k["alerte"], 0)


# ------------------------------------------------------------------ livrable 5
def plan(m: Modele) -> Doc:
    n, t = Counter(a["priorite"] for a in m.actions), Counter(a["type"] for a in m.actions)
    court = sorted((a for a in m.actions if a["fin"] <= 30), key=lambda a: (a["fin"], a["id"]))
    d = Doc("Plan d’actions correctives proposé", f"Livrable 5 : {lettres(len(m.actions))} actions reliées aux écarts, aux risques et aux indicateurs", "Livrable 5 · Plan d’actions", "Plan proposé, en attente d’approbation", paysage=True, marges=(1.8, 1.6, 1.6, 1.6), taille=10.5)
    _debut(d, m, "Domaine I, Infrastructures · livrable 5 de l’équipe", "**Plan proposé.** " + ("Aucune action n’est approuvée, aucun responsable n’a accepté sa mission et aucune dépense n’est engagée." if not m.par.get("date_approbation_pac") else f"Date T0 : {date_fr(str(m.par['date_approbation_pac']))}. Les responsables restent proposés tant que leur accord n’est pas enregistré."))
    d.titre("Vue d’ensemble")
    d.p(f"Le plan compte {lettres(len(m.actions))} actions : {lettres(n['P1'])} de priorité 1, {lettres(n['P2'])} de priorité 2 et {lettres(n['P3'])} de priorité 3. Les délais partent de T0, date future d’approbation du plan. Le 15 janvier 2027 est la date de remise académique, pas une échéance du plan.")
    sens = {"Vérification": "Établir les faits avant de décider", "Mesure immédiate": "Réduire un risque grave ou réunir les preuves sans attendre", "Corrective": "Agir sur une cause", "Projet structurel": "Créer ou étendre un service, après une étude"}
    ordre = {"P1": 0, "P2": 1, "P3": 2}
    d.tableau([("Type d’action", lambda x: x, 4.0, {"gras": True}), ("But", lambda x: sens[x], 9.0), ("Nombre", lambda x: str(t[x]), 1.8, {"centre": True}), ("Actions", lambda x: ", ".join(a["id"] for a in sorted(m.actions, key=lambda a: (ordre[a["priorite"]], a["id"])) if a["type"] == x), 11.0)],
              [x for x in sens if t[x]], f"{lettres(len(t), True)} types d’action", "t_types", taille=9.5)
    b.tab_priorites(d, m)
    d.p(f"**À terminer dans les trente premiers jours :** {', '.join(a['id'] for a in court)}. Ces {lettres(len(court))} actions vérifient, contrôlent ou réunissent des preuves avant toute dépense d’investissement.", apres=0)

    d.titre("Plan d’actions détaillé", saut=True)
    d.p("Les actions sont classées par priorité, puis par échéance. Une action est terminée quand sa mesure de réalisation atteint 100 % et que sa preuve de clôture est classée. Les indicateurs d’effet se lisent dans la durée.", garder=True)
    b.tab_actions(d, m, taille=8.5)
    d.titre("Causes, dépendances et contrôle de l’effet", saut=True)
    d.p("Un service conduit l’action ; un étudiant suit les preuves du champ concerné. Une action qui dépend d’un constat incertain attend la vérification citée.", garder=True)
    lignes = sorted(m.actions, key=lambda a: (ordre[a["priorite"]], a["fin"], a["id"]))
    d.tableau([("N°", "id", 1.6, {"gras": True}), ("Écarts et risques", lambda a: ", ".join([*a["ecarts"], *a["risques"]]), 2.5), ("Cause visée", "cause", 5.0), ("Motif de la priorité", "motif", 4.0), ("Après", lambda a: ", ".join(a["dependances"]) or "—", 1.7), ("Contributeurs", "contributeurs", 4.6),
               ("Ressources", "ressources", 4.4), ("Suivi étudiant", "suivi", 3.6), ("Vérification de l’effet", "efficacite", 4.6)], lignes, "Causes, dépendances et vérification de l’effet", "t_causes", taille=8.5)

    d.titre("Calendrier", saut=True)
    d.p("Le calendrier place les vérifications en tête. Les projets structurels attendent leurs résultats.", garder=True)
    d.figure(figures.gantt(m, "gantt_l5", 24.5, 12.6), "Calendrier proposé, en jours après T0", f"Diagramme de Gantt des {lettres(len(m.actions))} actions. " + " ; ".join(f"{a['id']} : jour {a['debut']} à jour {a['fin']}" for a in m.actions) + ".", 24.0, "f_calendrier")
    d.titre("Suivi et exemple complet", saut=True)
    d.p("Chaque trimestre, la revue compare le prévu et le réalisé, puis ajuste le plan ({ref:t_pdca} ; séance 3, diapositives 11 et 12).", garder=True)
    b.tab_pdca(d)
    d.p("Le {ref:t_chaine} montre le trajet d’une preuve jusqu’à l’action et à la vérification de l’effet.", garder=True)
    b.tab_chaine(d, m)
    d.p("Le classeur PAC_equipe.xlsx détaille les étapes de chaque action et calcule les échéances dès que la date T0 est saisie.", apres=0)
    return d


def ecrire(m, s):
    risques(m).enregistrer(DOCX["risques_pdf"])
    plan(m).enregistrer(DOCX["pac_pdf"])
    return DOCX


if __name__ == "__main__":
    from office import finaliser_word
    from saisies import Saisies
    from office import en_parallele
    x = ecrire(Modele(), Saisies())
    print(en_parallele(lambda k: finaliser_word([(x[k], FICHIERS[k])]), list(x), 2), "pages")
