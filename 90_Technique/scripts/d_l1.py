# -*- coding: utf-8 -*-
"""Livrable 1 : rapport de diagnostic des écarts (Word et PDF)."""
from __future__ import annotations

import blocs as b
import figures
import textes
from blocs import minus, plage
from commun import DONNEES, FICHIERS, date_fr, nb, pct, pts
from dx import Doc
from modele import CHAMPS, Modele

SUITE = {
    "I1": "Réunir les attestations par bâtiment et retrouver l’enquête auprès des personnels. Mesurer ensuite l’occupation des bureaux avant toute réaffectation.",
    "I2": "Vérifier d’abord l’onduleur et la climatisation de la salle serveurs. Mesurer ensuite les surfaces et les effectifs, salle par salle.",
    "I3": "Établir le statut réel des espaces d’incubation et de start-up, puis obtenir les certificats des laboratoires. La décision d’affectation vient après.",
    "I4": "Constater ce qui existe pour chaque service, recenser le besoin, puis choisir entre création, partage de locaux et convention. Aucune dépense avant ce choix.",
    "I5": "Contrôler séparément les issues et les moyens d’extinction. Ouvrir ensuite un registre unique des demandes et un programme préventif annuel.",
}


def generer(m: Modele, s) -> Doc:
    k = m.cpt
    fig = figures.tout(m)
    dom = m.score("I")
    statut = f"Diagnostic de l’équipe : {textes.justification(k)}"
    d = Doc("Diagnostic des écarts", "Livrable 1 : diagnostic des écarts du domaine I au regard du RNAQES", "Livrable 1 · Diagnostic des écarts", statut)
    d.couverture("Les infrastructures de l’établissement au regard du référentiel RNAQES",
                 ["**Travail de notre équipe.** L’audit de l’équipe partenaire est traité dans le diagnostic global.", f"**Résultats provisoires.** Les notes sont celles de l’équipe ; {textes.justification(k)}."],
                 [("Notes retenues", f"Classeur de l’équipe du {date_fr(str(m.par['date_notes']))}")])

    # ------------------------------------------------------------------ synthèse
    d.titre("Synthèse pour la direction", 1, numero=False, saut=True)
    d.p(f"Le domaine Infrastructures obtient **{pct(dom)}**, {textes.position(m, 'I')} de 70 % fixée par l’équipe." if dom is not None else "Le score du domaine n’est pas calculable : une note manque.", "Chapeau")
    d.puces([b.phrase_cible(m), *([b.phrase_part(m)] if b.phrase_part(m) else []),
             "Le brouillon de l’équipe signale deux équipements absents ou non dédiés : une garderie (I431) et un lieu de culte (I432)."])
    d.encadre("Limite principale", ["Les notes viennent du classeur de l’équipe, et les constats, de son brouillon du 27 octobre 2026. " + textes.consultation(k) + " "
                                    "Un score inférieur à 70 % désigne donc un écart à instruire : il n’établit pas une non-conformité. " + f"{b.lettres(b.attente(m), True)} points restent à trancher avec une pièce (section 8)."], "accent_clair")
    d.p(f"{b.lettres(len(m.decisions), True)} décisions permettent d’agir sans attendre le détail du plan. Les responsables cités sont proposés, aucun n’est désigné.", garder=True)
    b.tab_decisions(d, m, "t_decisions")

    d.tdm()

    # ------------------------------------------------------------------ 1
    d.titre("Mandat, périmètre et auteurs", saut=True)
    d.p("Le projet 4 du module AQUA demande d’auditer les moyens généraux et l’informatique, puis de formaliser la maintenance des équipements et la sécurité HSE (projetInfrastructure.pdf, p. 1). "
        "Ce rapport en est le premier livrable. Il compare la situation rapportée par l’équipe aux exigences du domaine I du RNAQES.")
    d.p("Le domaine comprend 5 champs, 12 références, 22 critères et 73 preuves attendues. Chaque membre de l’équipe a audité un champ ({ref:t_effectifs}).")
    b.tab_effectifs(d, m)
    d.p("Les supports du module situent le projet à l’École nationale supérieure d’informatique (ESI). Aucune lettre de mission de la campagne actuelle n’a été transmise : la question est posée à l’enseignant (ARB-21).")
    d.p("Ce rapport ne pose aucun diagnostic technique ou réglementaire et ne chiffre aucune dépense. Il désigne les écarts, leur priorité et les pièces qui permettront de conclure.")

    # ------------------------------------------------------------------ 2
    d.titre("Enquête et acteurs")
    d.titre("Démarche documentée", 2)
    d.p("L’équipe a classé chacune des 73 preuves attendues dans une catégorie, puis lui a attribué une note sur 5. Le chef de projet a consolidé ces notes dans un classeur daté du 27 octobre 2026. "
        "Le brouillon de rapport du même jour décrit les constats champ par champ.")
    d.titre("Acteurs questionnés", 2)
    d.p("L’état d’avancement du 30 novembre 2026 déclare deux acteurs et leur associe sept appréciations ({ref:t_acteurs}). La date, le lieu et le contenu des échanges n’ont pas été transmis. Le prénom de Lotamani manque également.")
    b.tab_acteurs(d, m)
    d.p("Le guide d’entretien (Guide_entretiens_et_verifications.xlsx, feuille Suivi_acteurs) prévoit une question de relance et une pièce à demander pour chacune de ces associations.")
    d.titre("Ce que le dossier permet d’affirmer", 2)
    d.p("Attribuer une note ne suffit pas à prouver. Le {ref:t_compteurs} sépare ce que la grille attend, ce que l’équipe a noté et ce qui est justifié.")
    b.tab_compteurs(d, m)
    d.p(f"{textes.consultation(k)} {textes.jointes(k)}")
    d.titre("Limites de l’audit", 2)
    d.puces([f"**Consultations peu documentées.** {textes.justification(k)[0].upper() + textes.justification(k)[1:]}.",
             "**Catégories estimées.** Le type de chaque preuve, donc son poids, a été déduit de son libellé. Une pièce réelle peut relever d’une autre catégorie.",
             *([f"**Notes uniformes.** {b.uniformes(m)} Ces notes distinguent peu les situations entre locaux."] if b.uniformes(m) else []),
             "**Traces contradictoires.** Le brouillon dément certaines notes, par exemple pour l’enquête auprès des personnels (I1122) ou les espaces d’incubation (I321)."])

    # ------------------------------------------------------------------ 3
    d.titre("Méthode de calcul")
    d.titre("Des preuves au domaine", 2)
    d.p("Le calcul suit le modèle de scoring de l’enseignant (ModeleScoring.pdf, p. 1 et 2). Chaque preuve reçoit un poids w selon sa catégorie et une note N de 0 à 5. Pour une preuve i du critère c :", garder=True)
    d.equation("W_i = ", "w_i⁄Σ w", "      C_i = W_i × ", "N_i⁄5", "      S_c = Σ C_i")
    d.p("Le score d’une référence est la moyenne simple de ses critères. Le score d’un champ est la moyenne de ses références, et celui du domaine la moyenne des cinq champs. Les calculs gardent toute leur précision : seul l’affichage est arrondi à deux décimales.")
    d.p("Les poids vont de 60 pour un acte officiel à 8 pour un document d’une autre nature. L’enseignant présente cette grille comme une proposition non officielle (ModeleScoring.pdf, p. 3). Une note absente bloque le score du critère et de ses parents ; un zéro reste une note valide.")
    d.titre("Exemple : le critère I112", 2)
    b.exemple_i112(d, m)
    d.titre("Niveaux de maturité", 2)
    d.p("L’enseignant a transmis cinq niveaux, avec un intervalle de score et une condition qualitative ({ref:t_seuils}).", garder=True)
    b.tab_seuils(d)
    d.p("L’intervalle donne un niveau indicatif. La condition du niveau 3 demande des procédures validées et des preuves d’application traçables sur la majorité des critères : le dossier ne permet pas encore de la vérifier.")

    # ------------------------------------------------------------------ 4
    d.titre("Résultats du domaine et des champs")
    d.titre("Vue d’ensemble", 2)
    d.p(f"{b.phrase_cible(m)} Les scores vont de {pct(min(v))} à {pct(max(v))} selon le champ ({{ref:f_champs}}). Niveau indicatif du domaine : {b.niv(dom)}." if len(v := [m.score(c) for c in CHAMPS if m.score(c) is not None]) else "Aucun champ n’a de score complet.")
    d.figure(fig["champs"], "Scores des cinq champs et du domaine face à la cible de 70 %", "Diagramme en barres. " + ", ".join(f"{c} {pct(m.score(c))}" for c in CHAMPS) + f", domaine {pct(dom)}. Cible 70 %.", 16.6, "f_champs")
    b.tab_champs(d, m)
    if dom is not None:
        x = b.pire(m)
        d.p("Chaque champ compte pour un cinquième du domaine. " + (f"L’écart de {b.ecart(m.score(x))} dans {x} pèse donc {pts(b.deficit(m, x) / 100)} points sur le score global ({{ref:f_deficit}})." if x else "Le détail figure dans le {ref:f_deficit}."))
        d.figure(fig["deficit"], "Contribution de chaque champ à l’écart entre le domaine et la cible", "Diagramme en barres. " + ", ".join(f"{c} {pts(b.deficit(m, c) / 100)}" for c in CHAMPS) + f". Total {b.ecart(dom)}.", 15.5, "f_deficit")
    d.titre("Résultats par référence", 2)
    rs = [r for r in m.references if m.score(r) is not None]
    bas, haut = min(m.score(r) for r in rs), max(m.score(r) for r in rs)
    d.p(f"Les douze références montrent où se forme l’écart. Les scores vont de {pct(bas)} ({b.liste([r for r in rs if m.score(r) == bas])}) à {pct(haut)} ({b.liste([r for r in rs if m.score(r) == haut])}).")
    b.tab_references(d, m)
    d.titre("Résultats par critère", 2)
    d.p("Plusieurs critères obtiennent exactement le même score ({ref:f_criteres}), car leurs preuves portent la même note. Ces résultats ne peuvent donc pas servir à classer ces critères entre eux. L’annexe A donne l’appréciation de chacun.")
    d.figure(fig["criteres"], "Scores des 22 critères face à la cible de 70 %", "Diagramme en barres des 22 critères. " + ", ".join(f"{x} {pct(m.score(x))}" for x in m.criteres) + ".", 16.0, "f_criteres")
    d.titre("Score faible et urgence : deux lectures", 2)
    d.p(f"Le score mesure la distance entre des preuves et une exigence. Il ne mesure pas un danger. Deux critères le montrent. La sécurité des locaux (I522) est notée {pct(m.score('I522'))}, mais aucun rapport joint ne montre l’état des extincteurs : un défaut mettrait des personnes en danger. "
        f"La garderie (I431) est {textes.position(m, 'I431')}, sans danger immédiat.")
    d.p("La priorité combine donc quatre éléments : l’écart, la sécurité, la continuité des services et la solidité des traces. La section 6 expose la règle.")

    # ------------------------------------------------------------------ 5
    d.titre("Analyse par champ", saut=True)
    d.p("Les constats viennent du brouillon de l’équipe. Toutes les causes sont des hypothèses à vérifier avec les services.")
    for c in CHAMPS:
        x = m.struct["champs"][c]
        ec = [e for e in m.ecarts if e["champ"] == c]
        d.titre(f"Champ {c} : {minus(m.titre(c))}", 2)
        res = f"**{pct(m.score(c))}**, {textes.position(m, c)}. " + " ; ".join(f"{r} : {pct(m.score(r))}" for r in m.references_de(c)) + "."
        acts = list(dict.fromkeys(a for e in ec for a in e["actions"]))
        d.rubriques([("Résultat", res), ("Ce que demande le référentiel", x["exigence"]), ("Points forts rapportés", x["forces"]), ("Manques et incertitudes", x["manques"]), ("Causes possibles", x["causes"]), ("Conséquences", x["consequences"]),
                     ("Écarts et priorité", "\n".join(f"**{e['id']} · {e['priorite']}** {e['intitule']} ({plage(e['codes'])})" for e in ec)),
                     ("Suite proposée", f"{SUITE[c]} Actions : {', '.join(acts)}.")], 3.6, 9.5, apres=10)
    d.titre("Causes possibles de l’écart de maintenance", 2)
    d.p("La maintenance (I51) sert les cinq champs : une panne de climatisation, une attestation expirée ou un sanitaire hors service passent par la même organisation. Le diagramme d’Ishikawa classe ses causes possibles selon les 5M (Seance5_06112025.pptx, diapositives 15 et 16).")
    d.figure(figures.DOSSIER / "ishikawa.png", "Causes possibles d’un suivi difficile à tracer (critère I511)", "Diagramme d’Ishikawa. " + " ".join(f"{x['m']} : " + ", ".join(f"{y['t']} ({y['s'].lower()})" for y in x["causes"]) + "." for x in m.ishikawa["branches"]), 16.6, "f_ishikawa")
    cs = [y for x in m.ishikawa["branches"] for y in x["causes"]]
    sg = [minus(y["t"]) for y in cs if y["s"] == "Signalé"]
    d.p(f"{b.lettres(len(sg), True)} causes sont signalées par le brouillon : {b.liste(sg)}. Les {b.lettres(len(cs) - len(sg))} autres attendent une vérification auprès du responsable des infrastructures.")

    # ------------------------------------------------------------------ 6
    d.section(True)
    d.titre("Matrice des écarts")
    d.p(f"La matrice réunit {b.lettres(len(m.ecarts))} écarts, classés par priorité. Un critère n’est déclaré conforme que si une consultation documentée le montre. Pour chaque code, le registre des preuves (dossier L2_Repertoire_preuves, Registre_preuves.xlsx, feuille Registre) donne la pièce à demander, le service à interroger et l’échéance de relance.")
    b.tab_ecarts(d, m)
    d.titre("Règle de priorité", 2)
    d.p("La priorité ne découle pas du seul score. La règle suivante est proposée par l’équipe et s’applique à tous les écarts.", garder=True)
    b.tab_priorites(d, m)

    # ------------------------------------------------------------------ 7
    d.section(False)
    d.titre("Priorités et suites")
    d.titre("Vérifications à lancer d’abord", 2)
    tot = [a["id"] for a in m.actions if a["fin"] <= 30]
    d.p(f"{b.lettres(len(tot), True)} actions tiennent en un mois. Elles servent surtout à vérifier : leurs résultats confirmeront ou réduiront les écarts avant toute dépense. T0 désigne la date d’approbation du plan.")
    b.tab_actions(d, m, tot, "t_premieres", "Actions à terminer dans les trente jours", 9, detail=False)
    d.titre("Où commencer la collecte des pièces", 2)
    P = b.poids_domaine(m)
    tri = sorted(m.codes, key=lambda c: -P[c])
    cum, moitie = 0.0, 0
    for c in tri:
        cum += P[c]
        moitie += 1
        if cum >= 0.5:
            break
    dix = tri[:10]
    d.p(f"Toutes les preuves n’ont pas le même effet sur le score. Les dix du {{ref:t_poids}} portent {nb(100 * sum(P[c] for c in dix), 0)} % du résultat du domaine, et {moitie} preuves sur 73 en portent la moitié. "
        f"Le rapport de conformité des laboratoires (I3121) compte à lui seul pour {nb(100 * P['I3121'], 0)} %, car il est l’unique preuve de son critère.")
    d.tableau([("Code", lambda c: c, 1.3, {"gras": True}), ("Preuve", lambda c: m.titre(c), 5.6), ("Part dans le score du domaine", lambda c: f"{nb(100 * P[c])} %", 2.4, {"centre": True}), ("Note", lambda c: textes.notes(m, c), 1.4, {"centre": True}),
               ("Service à interroger (proposé)", lambda c: m.fiches[c]["ou"], 6.5)], dix, "Les dix preuves qui pèsent le plus dans le score du domaine", "t_poids")
    d.p("Ce classement dépend des catégories estimées par l’équipe. Il complète les priorités de sécurité sans les remplacer : les rapports d’extinction (I5227) restent à demander en premier, même si leur poids est faible.")
    d.titre("Suite du travail", 2)
    d.puces(["**Répertoire des preuves (L2)** : une ligne par code, avec la pièce à demander et le lieu de conservation à confirmer.",
             "**Processus (L3)** : le parcours commun aux cinq champs, de la demande à la clôture.",
             f"**Risques et indicateurs (L4)** : {b.lettres(len(m.risques))} risques cotés et {b.lettres(len(m.kpi))} indicateurs, dont {b.lettres(m.mesures_connues)} avec une valeur.",
             f"**Plan d’actions (L5)** : {b.lettres(len(m.actions))} actions rattachées aux écarts de la section 6.",
             "**Diagnostic global** : la confrontation avec l’équipe partenaire, sur les mêmes 73 codes."])

    # ------------------------------------------------------------------ 8
    d.titre("Divergences et arbitrages")
    d.p("Les notes reçues sont conservées, même lorsqu’une trace les contredit. Chaque divergence porte un numéro ARB, repris dans tous les documents.")
    d.titre("Choix déjà faits", 2)
    ax = {a["id"]: a for a in m.arbitrages}
    d.puces([f"**Scores (ARB-03).** Le rapport d’octobre donnait d’autres résultats. Le classeur, l’état d’avancement et un second calcul indépendant donnent {pct(m.score('I', True))} : ce chiffre est retenu.",
             "**Rattachement (ARB-01).** Le critère I512, hygiène des locaux, dépend de la référence I52, comme l’indique la grille actuelle.",
             "**Nombre de preuves (ARB-02).** La grille contient 73 codes. La séance 4 en annonçait 74 : la question reste posée à l’enseignant.",
             "**Exemple du modèle (ARB-14).** Le document affiche 66,14 % par troncature. La formule exacte donne 66,15 %."])
    d.titre("Questions à poser à l’enseignant", 2)
    d.puces([f"**{ax[i]['sujet']} ({i}).** {ax[i]['verification']}" for i in ("ARB-02", "ARB-21", "ARB-22")])
    d.section(True)
    d.titre("Points en attente d’une pièce", 2)
    d.p(f"{b.lettres(b.attente(m), True)} points attendent une pièce. La dernière colonne simule une note de 0 pour en mesurer l’enjeu : ce calcul n’a pas valeur de décision. Le journal complet des {b.lettres(len(m.arbitrages))} arbitrages figure dans le dossier de pilotage (Sources_exigences_et_arbitrages.xlsx, feuille Arbitrages).")
    b.tab_arbitrages(d, m)
    d.section(False)

    # ------------------------------------------------------------------ annexes
    d.titre("Annexe A — Résultats et appréciations par critère et par référence", 1, numero=False)
    d.p("La lecture suit quatre états. « Partiel » : un élément du critère est signalé. « Manquant » : l’équipement est signalé absent. « Non vérifiable » : seules les notes sont connues, ou les traces se contredisent. « Conforme » exige une consultation documentée.")
    b.tab_criteres(d, m)
    d.titre("Annexe B — Les 73 preuves et leur contribution", 1, numero=False, saut=True)
    d.p("w : poids de la catégorie. W : poids normalisé dans le critère. C : contribution au score du critère, égale à W × note ÷ 5. Le libellé exact de chaque preuve figure dans le registre et dans le classeur de scoring.")
    b.tab_preuves_calcul(d, m)
    d.titre("Annexe C — Sources", 1, numero=False, saut=True)
    d.p("Les consignes et la grille de l’enseignant font autorité. Les documents de l’équipe décrivent ses notes et ses constats. Les rapports d’autres promotions n’ont fourni aucun résultat.")
    b.tab_sources(d, m)
    b.tab_cours(d, m, ["Besoin, exigence, satisfaction", "Structure RNAQES et approche par processus", "Diagramme d’Ishikawa (5M)"])
    return d


def ecrire(m, s, sortie=None):
    p = sortie or FICHIERS["l1_docx"]
    generer(m, s).enregistrer(p)
    return p


if __name__ == "__main__":
    from office import finaliser_word
    from saisies import Saisies
    p = ecrire(Modele(), Saisies())
    print(p, finaliser_word([(p, FICHIERS["l1_pdf"])]), "pages")
