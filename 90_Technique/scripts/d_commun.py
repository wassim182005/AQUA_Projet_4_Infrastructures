# -*- coding: utf-8 -*-
"""Rapport commun du domaine I : processus retenu, synthèse des audits, recommandations et plan d'amélioration (source Word, PDF de remise)."""
from __future__ import annotations

from collections import Counter

import blocs as b
import calcul
import d_fiches as fp
import d_sipoc
import figures
import textes
from blocs import lettres, minus, plage
from commun import FICHIERS, TRAVAIL, date_fr, nb, pct
from dx import ETAT_COUL, Doc
from modele import CHAMPS, MATRICE, Modele

FIG = TRAVAIL / "figures"
KPI_UTILES = ["K01", "K03", "K04", "K09", "K13", "K14", "K16", "K17", "K19", "K20"]


# ------------------------------------------------------------------ synthèse
def synthese(d: Doc, m: Modele, c: dict) -> None:
    dom, k = m.score("I"), m.cpt
    maj = b.risques_tries(m, 10)
    crit = [r for r in maj if m.criticite(r)[1] == "Critique"]
    d.titre("Synthèse pour décider", 1, numero=False, saut=True)
    manquants = [t for t, x in ((("l’audit de l’équipe partenaire" if m.part["cle"] == "attendue" else "l’accord des deux équipes sur les 73 codes"), not m.part["consolidee"]), ("l’accord des acteurs sur le processus", not m.valide)) if x]
    tete = f"obtient **{pct(dom)}**, {textes.position(m, 'I')} de 70 %" if dom is not None else "n’a pas de score : une note manque"
    d.p(f"D’après l’audit de notre équipe, le domaine Infrastructures {tete}. Ce rapport propose un processus unique, explique {lettres(len(m.ecarts))} écarts et présente {lettres(len(m.actions))} actions. "
        + (f"Il reste un projet : il manque {' et '.join(manquants)}." if manquants else "Les deux équipes ont comparé leurs audits et les acteurs ont validé le processus."), "Chapeau")
    premiers = sum(1 for a in m.actions if a["fin"] <= 30)
    reste = f"Une consultation ou un constat d’absence documenté pour {k['attendus'] - k['justifies']} codes." if k["justifies"] < k["attendus"] else "Rien : les 73 codes sont justifiés."
    d.tableau([("Axe", lambda x: f"**{x[0]}**", 2.7), ("Ce que montre le rapport", lambda x: x[1], 8.3), ("Ce qui reste à obtenir", lambda x: x[2], 6.0)],
              [("1. Processus", f"Un parcours unique sert les cinq champs, de la demande à la clôture. {b.phrase_etats(m)}.",
                f"L’avis des acteurs{'' if m.part['consolidee'] else ' et de l’équipe partenaire'}, ainsi que {lettres(len(m.proc['decisions_en_suspens']))} décisions." if not m.valide else "Le suivi des réserves inscrites au compte rendu de revue."),
               ("2. Audits", f"{b.phrase_cible(m)} {b.phrase_part(m)}".strip(), reste + ("" if m.part["consolidee"] else " La comparaison avec l’audit partenaire.")),
               ("3. Amélioration", f"{lettres(len(maj), True)} risques sont majeurs" + (f", dont {lettres(len(crit))} {textes.accord(len(crit), 'critique', 'critiques')} : {b.liste([minus(r['court']) for r in crit])}" if crit else "") + f". {lettres(premiers, True)} actions peuvent se terminer dans le premier mois.",
                "L’approbation du plan, qui fixe la date T0, et la désignation des responsables.")], "L’essentiel du rapport selon les trois axes demandés", "t_essentiel", taille=9.5)
    d.p(f"{lettres(len(m.decisions), True)} décisions passent en premier. Les responsables cités sont proposés, aucun n’est désigné.", garder=True)
    b.tab_decisions(d, m, "t_decisions", taille=9)
    d.encadre("Origine et limites des chiffres", [f"Les scores viennent des notes de notre équipe (classeur du {date_fr(str(m.par['date_notes']))}), recalculées par un second programme. « Notre équipe » désigne les cinq auteurs cités en couverture. {textes.consultation(k)} "
                                       "Les cotations de risque, les cibles et les délais sont des propositions." + ("" if c["commun"]["I"] is not None else " Aucun score commun aux deux équipes n’est établi.")], "accent_clair", taille=10)


def reperes(d: Doc, m: Modele) -> None:
    """Clé de lecture des sigles et des codes, pour que le rapport se lise seul."""
    d.p("Repères de lecture", gras=True, couleur="encre", taille=13, garder=True, avant=8, apres=3)
    d.tableau([("Sigle ou code", lambda x: x[0], 3.6, {"gras": True}), ("Sens", lambda x: x[1], 13.4)],
              [("RNAQES", "Référentiel national de l’assurance qualité de l’enseignement supérieur. Le domaine I couvre les infrastructures."),
               ("I1, I11, I111, I1111", "Champ, référence, critère et preuve attendue. Chaque niveau ajoute un chiffre. Exception : le critère I512 dépend de la référence I52."),
               ("PROC-INF, E1 à E7", "Processus retenu et ses sept étapes. DS : décision en suspens. INT : interaction avec un autre domaine."),
               ("EC, R, REC, PAC, K", "Écart, risque, recommandation, action du plan et indicateur. ARB : point arbitré ou à arbitrer. P1, P2, P3 : priorités, de la plus forte à la plus faible."),
               ("T0", "Date d’approbation du plan d’actions. Elle n’est pas encore fixée." if not m.par["date_approbation_pac"] else f"Date d’approbation du plan d’actions : {date_fr(str(m.par['date_approbation_pac']))}."),
               ("HSE, PATS, PMR", "Hygiène, sécurité, environnement. Personnels administratifs, techniques et de service. Personnes à mobilité réduite.")], taille=8.5, bloc=True, apres=1)


# ------------------------------------------------------------------ axe 1
def processus(d: Doc, m: Modele, c: dict) -> None:
    p, i = m.proc, m.proc["identite"]
    recu, valide = m.part["cle"] != "attendue", m.valide
    d.titre("Processus retenu et état de sa validation", saut=True)
    d.p("Les deux équipes doivent présenter un seul processus pour le domaine I. " + ("Cette version vient de notre équipe. Elle sera comparée à la proposition de l’équipe partenaire, puis examinée par les acteurs." if not recu else
                                                                                   "Cette version vient de notre équipe. Les observations de l’équipe partenaire figurent à la fin de cette partie." + ("" if valide else " Les acteurs doivent encore l’examiner.")))
    d.titre("Choix, objectif et limites", 2)
    d.p("Le processus retenu porte sur la disponibilité, l’entretien et la sécurité des infrastructures, car ce parcours sert les cinq champs. Une attestation expirée, une salle saturée, une climatisation en panne ou une garderie absente suivent les mêmes étapes : enregistrer, qualifier, décider, agir, contrôler et clore. "
        "Un parcours commun évite d’écrire cinq procédures pour les mêmes gestes.")
    d.rubriques([("Intitulé", f"**{i['nom']}** ({i['id']})"), ("Objectif", i["finalite"]), ("Début", i["debut"]), ("Fin", i["fin"]), ("Pilote", i["pilote"]), ("Périmètre", i["perimetre"]), ("Hors périmètre", i["hors_perimetre"])], 3.0, 9.5,
                legende="Objectif et limites du processus PROC-INF", signet="t_identite")
    d.p("Toutes les demandes entrent par la même étape. Elles suivent ensuite l’une des trois voies du {ref:t_voies}, et peuvent en changer : une urgence révèle parfois un besoin structurel.", garder=True)
    fp.tab_voies(d, m, taille=8.5)
    d.p("Les cinq champs utilisent ce parcours avec des déclencheurs différents ({ref:t_parcours}).", garder=True)
    fp.tab_champs_parcours(d, m, taille=8.5)

    d.section(True)
    d.titre("Fiche SIPOC", 2)
    d.p("Le {ref:t_sipoc} résume le processus : qui fournit quoi, pour quelles activités, avec quel résultat et pour qui. La mention placée après chaque activité indique son état.", garder=True)
    d.legende("Tableau", "Fiche SIPOC du processus PROC-INF", "t_sipoc")
    d_sipoc.corps(d, m, 10.5)
    e = p["etats"]
    d.p(" ".join(f"**{x['nom']}** : {minus(x['sens'])}" for x in e.values()) + " Les codes entre parenthèses désignent les preuves attendues par le RNAQES ; ils n’attestent pas l’existence des pièces.", "Note")

    d.titre("Activités et déroulement", 2).paragraph_format.page_break_before = True
    d.p("Le diagramme en couloirs attribue chaque étape à un acteur ({ref:f_couloirs}). Deux boucles complètent le parcours : un résultat non conforme revient au choix des moyens (E3), et la revue (E7) ajuste le programme préventif.", garder=True)
    d.figure(FIG / "couloirs.png", "Cartographie du processus PROC-INF : acteurs, étapes et décisions", fp.alt_couloirs(m), 25.0, "f_couloirs")
    n, noms = b.nb_etats(m), lambda k: b.etapes_a_l_etat(m, k)
    etat = lambda k, un, plus: "" if not n[k] else f"L’étape {noms(k)} {un}. " if n[k] == 1 else f"Les étapes {noms(k)} {plus}. "
    d.p(etat("O", "a été observée", "ont été observées") + etat("R", "s’appuie sur une pratique rapportée, sans pièce jointe", "s’appuient sur une pratique rapportée, sans pièce jointe") + etat("?", "est nécessaire au parcours, mais son déroulement actuel n’est pas connu", "sont nécessaires au parcours, mais leur déroulement actuel n’est pas connu")
        + etat("P", "est proposée", "sont proposées") + "En E1, seul un suivi informel des pannes est rapporté ; la demande numérotée et datée est une proposition. Le contrôle des extincteurs, rapporté lui aussi, ne vaut pas réception d’une réparation : E5 reste à vérifier. " + f"Le {{ref:t_activites}} précise ce que chacune reçoit, décide et produit.")
    d.tableau([("Étape", lambda x: f"**{x['id']}** {x['nom']}\n{{i:{m.etat_etape(x)}}}", 3.6, {"fond": lambda x: ETAT_COUL[e[x["etat"]]["nom"]]}), ("Déclencheur", "declencheur", 3.6), ("Responsable", lambda x: f"{x['responsable']} ({minus(x['responsable_statut'])})", 3.6),
               ("Information reçue", "recu", 4.2), ("Décision", "decision", 4.0), ("Sortie et destinataire", lambda x: f"{x['sortie']}\nVers : {x['destinataire'][0].lower() + x['destinataire'][1:]}", 4.2), ("Preuves RNAQES", "traces", 2.5)],
              p["etapes"], "Les sept activités du processus", "t_activites", taille=8.5, bloc=True)

    d.titre("Interactions avec les autres fonctions et domaines", 2).paragraph_format.page_break_before = True
    d.p("Le processus reçoit des priorités, des besoins et des moyens. Il rend des locaux utilisables et des preuves classées ({ref:f_contexte}). Ces échanges sont proposés : les fonctions concernées ne les ont pas encore confirmés.", garder=True)
    d.figure(FIG / "contexte.png", "Place du processus parmi les fonctions de pilotage, de réalisation et de support", "Schéma en trois bandes. " + " ".join(f"{x['type']}, {x['nom']} : apporte {minus(x['apport'])} ; reçoit {minus(x['retour'])}." for x in p["interfaces"]), 25.0, "f_contexte")
    d.section(False)
    n = sum(1 for x in p["interactions_domaines"] if x["fournit"] != "—")
    d.p(f"Le RNAQES compte huit domaines. Le {{ref:t_interactions}} propose {lettres(n)} interactions avec les autres domaines ; la septième reste à étudier. Une interaction sera retenue lorsque les deux domaines s’accorderont sur l’information échangée, sur celui qui l’envoie et sur celui qui la reçoit.")
    fp.tab_interactions(d, m, avis=False)

    d.titre("Acteurs et responsabilités", 2)
    d.p("L’état d’avancement cite deux acteurs : le responsable des infrastructures et le secrétaire général. Les quatre autres rôles sont nécessaires au parcours ; leurs titulaires restent à désigner ou à confirmer ({ref:t_roles}).")
    fp.tab_roles(d, m)
    d.p("Un seul rôle rend compte du résultat à chaque étape, même lorsque plusieurs services interviennent ({ref:t_raci}).", garder=True)
    fp.tab_raci(d, m)

    d.titre("Mode de consolidation", 2)
    if not recu:
        d.p("La version commune se construira en cinq étapes. La première attend la contribution de l’équipe partenaire.", garder=True)
    else:
        d.p(f"La version commune se construit en cinq étapes. {b.phrase_partenaire(m)}", garder=True)
    d.numeros(["Recueillir la proposition de l’équipe partenaire dans un modèle commun : intitulé, limites, pilote, étapes et voies.", "Comparer les deux versions élément par élément, sans fusion automatique.", "Trancher chaque différence ensemble, avec un motif et une date.",
               "Faire examiner la version unique par les acteurs, étape par étape.", "Corriger la version, puis inscrire l’accord dans un compte rendu qui la cite."])

    d.titre("État de la validation", 2)
    v = m.par["validation_processus"]
    if valide:
        d.p(f"Les acteurs ont examiné la version {v['version_examinee']} le {date_fr(str(v['date']))}. {m.motif_validation[0].upper() + m.motif_validation[1:]}, signé par {b.liste(v['signataires'])}. La trace est conservée hors de ce rapport.")
    else:
        d.p("Le processus n’est pas validé. Le {ref:t_validation} indique ce qui est prêt et ce qui manque.", garder=True)
    att = lambda ok, a="Reçu", z="En attente": a if ok else z
    d.tableau([("Élément", lambda x: x[0], 5.4, {"gras": True}), ("État", lambda x: x[1], 3.6), ("Ce qui permettra de conclure", lambda x: x[2], 8.0)],
              [("Version à examiner", v["version_examinee"] if valide else i["version"], "La même version remise à tous les participants"), ("Proposition de l’équipe partenaire", att(any(x["observation"] or x["correction"] for x in m.part["etapes"].values()), "Reçue", "Attendue"), "Son intitulé, ses limites, ses étapes et ses observations"),
               ("Avis du responsable des infrastructures et du secrétaire général", att(valide), "Une revue des sept étapes, avec les corrections et les réserves"), ("Avis des autres rôles et des domaines en interaction", att(valide), "Des interlocuteurs désignés et une réponse datée"),
               ("Trace de l’accord", att(valide, "Conservée", "Aucune"), "Un compte rendu daté, qui cite la version examinée et les participants")], "Validation du processus : état à la date de cette version", "t_validation")
    if not valide:
        d.p(f"{lettres(len(p['decisions_en_suspens']), True)} décisions conditionnent cette validation ({{ref:t_suspens}}). DS-01 et DS-05 viennent en premier : sans point d’entrée ni référent HSE, plusieurs responsabilités restent vacantes.", garder=True)
        fp.tab_suspens(d, m, taille=8.5)
    if any(x["observation"] or x["correction"] for x in m.part["etapes"].values()):
        d.titre("Observations de l’équipe partenaire", 2)
        d.p("Le {ref:t_partenaire} reprend les observations de l’équipe partenaire et la réponse commune, étape par étape. Une observation sans réponse reste ouverte.", garder=True)
        fp.tab_partenaire(d, m, taille=8.5)


# ------------------------------------------------------------------ axe 2
def audits(d: Doc, m: Modele, c: dict, fig: dict) -> None:
    recu, dom, k = m.part["cle"] != "attendue", m.score("I"), m.cpt
    d.titre("Synthèse des audits")
    d.p("Cette partie présente l’audit de notre équipe. " + b.phrase_partenaire(m) + (" La partie « Divergences » compare les deux audits." if recu else ""))
    d.titre("Démarche d’investigation", 2)
    d.p("Le {ref:t_demarche} décrit les étapes dont le dossier garde une trace. Il ne permet pas de dire combien de visites ou d’entretiens ont eu lieu.", garder=True)
    d.tableau([("Étape", lambda x: x[0], 3.0, {"gras": True}), ("Ce qui a été fait", lambda x: x[1], 5.6), ("Trace", lambda x: x[2], 4.0), ("Limite", lambda x: x[3], 4.4)],
              [("Classer les preuves", "Chacune des 73 preuves attendues a reçu une catégorie, qui fixe son poids dans le calcul.", f"Classeur de l’équipe, {date_fr(str(m.par['date_notes']))}", "Catégories déduites des libellés des preuves"),
               ("Noter les preuves", f"{k['notes']} preuves sur {k['attendus']} ont reçu une note : {textes.notes(m, 'I')}.", "Même classeur", "Le motif de chaque note n’est pas écrit"),
               ("Décrire les constats", "Un brouillon de rapport décrit la situation, champ par champ.", f"Brouillon du {date_fr(str(m.par['date_notes']))}", "Les documents cités ne sont pas joints"),
               ("Échanger avec des acteurs", "Deux acteurs sont déclarés et associés à sept preuves.", f"État d’avancement du {date_fr(str(m.par['date_etat_avancement']))}", "Date, lieu et propos non transmis"),
               ("Vérifier les calculs", "Les scores ont été recalculés de deux façons : par les formules d’un classeur et par un programme.", f"Contrôles du {date_fr(str(m.par['date_version']))}", "Le contrôle porte sur le calcul, pas sur l’exactitude des notes")], "Étapes documentées de l’enquête", "t_demarche")
    d.p("Chaque membre de l’équipe a audité un champ ({ref:t_effectifs}).", garder=True)
    b.tab_effectifs(d, m)

    d.titre("Échanges avec les acteurs", 2)
    d.p("L’état d’avancement associe deux acteurs à sept appréciations ({ref:t_acteurs}). Le dossier ne donne ni la date, ni le lieu, ni le contenu des échanges ; le prénom de Lotamani manque également. Ce rapport ne cite donc aucun propos.", garder=True)
    b.tab_acteurs(d, m)
    d.p("Des entretiens complémentaires sont préparés. Le guide couvre les 22 critères. Il prévoit pour chaque question l’interlocuteur, la pièce à demander et la vérification à faire.")

    d.titre("Critères examinés et preuves", 2)
    d.p("L’équipe a examiné les 22 critères du domaine. L’annexe A donne le résultat de chacun. L’annexe B indique, pour les 73 preuves, la nature attendue, le lieu de conservation, la disponibilité et la trace connue.")
    d.p("Une note ne prouve pas l’existence d’un document. Le {ref:t_compteurs} sépare donc ce qui est attendu, noté, signalé et justifié.", garder=True)
    b.tab_compteurs(d, m)
    d.p(f"{textes.consultation(k)} {textes.jointes(k)} Une réponse écrite d’un service suffit pour attester une existence ; elle ne remplace pas une consultation.")
    n = {x: sum(1 for y in m.criteres if m.struct["criteres"][y]["matrice"] == x) for x in MATRICE}
    d.p(f"Sur cette base, notre équipe lit {lettres(n['partiel'])} critères comme partiels, {lettres(n['manquant'])} comme manquants et {lettres(n['non vérifiable'])} comme non vérifiables ({{ref:t_lectures}}). " + ("Aucun n’est déclaré conforme, faute de consultation documentée." if not n["conforme"] else f"{lettres(n['conforme'], True)} sont conformes."), garder=True)
    b.tab_lectures_champ(d, m)

    d.titre("Résultats par niveau", 2)
    d.p("Le score d’un critère pondère les notes de ses preuves. Les scores des références, des champs et du domaine sont ensuite des moyennes simples (annexe C). " + b.phrase_cible(m)[:-1] + " ({ref:f_champs}).", garder=True)
    d.figure(fig["champs"], "Scores de notre équipe face à la cible de 70 %", "Diagramme en barres. " + ", ".join(f"{x} {pct(m.score(x))}" for x in CHAMPS) + f", domaine {pct(dom)}. Cible 70 %.", 16.4, "f_champs", source=f"Source : notes de notre équipe, classeur du {date_fr(str(m.par['date_notes']))}.")
    b.tab_champs(d, m)
    nv = calcul.niveau(dom)
    if nv:
        d.p(f"Le score place le domaine au niveau {nv[0]} sur 5, « {nv[1].lower()} », à titre indicatif. L’enseignant associe à ce niveau une condition : {minus(nv[2]).rstrip('.')}. Le dossier ne permet pas de la démontrer. " + (b.phrase_part(m)[:-1] + ", car les cinq champs ont le même poids." if b.phrase_part(m) else ""))
    d.p("Plusieurs critères obtiennent exactement le même score, car leurs preuves portent la même note ({ref:f_criteres}). " + b.uniformes(m) + " Ces résultats ne suffisent pas à classer les critères entre eux.", garder=True)
    d.figure(fig["criteres"], "Scores des 22 critères face à la cible de 70 %", "Diagramme en barres des 22 critères. " + ", ".join(f"{x} {pct(m.score(x))}" for x in m.criteres) + ".", 15.4, "f_criteres")

    d.titre("Constats par champ", 2)
    d.p("Le {ref:t_constats} réunit les constats du brouillon de l’équipe. Ils sont rapportés, et non prouvés par une pièce.", garder=True)
    ch = m.struct["champs"]
    d.tableau([("Champ", lambda x: f"**{x}** · {m.titre(x)}\n{pct(m.score(x))}", 2.9), ("Points forts rapportés", lambda x: ch[x]["forces"], 5.0), ("Manques et incertitudes", lambda x: ch[x]["manques"], 9.1)], CHAMPS, "Points forts et manques rapportés, champ par champ", "t_constats", taille=9, bloc=False)

    d.titre("Divergences", 2)
    d.p("**Entre nos propres sources.** Le classeur et le brouillon se contredisent sur plusieurs points. Les notes reçues sont conservées et chaque contradiction porte un numéro.")
    d.puces([f"**Scores retenus (ARB-03).** Une première version du rapport donnait d’autres chiffres. Le classeur, l’état d’avancement et le second calcul donnent {pct(m.score('I', True))} : ce résultat est retenu.",
             "**Rattachement de l’hygiène (ARB-01).** Le critère I512 dépend de la référence I52, comme l’indique la grille de l’enseignant.",
             "**Nombre de preuves (ARB-02).** La grille en contient 73 ; un support de cours en annonçait 74. Le rapport en conserve 73."])
    a = [x for x in m.arbitrages if x["statut"] == "En attente de pièce"]
    d.p(f"{lettres(len(a), True)} points attendent une pièce ({{ref:t_contradictions}}). La dernière colonne montre l’enjeu : elle simule une note de 0 et n’a pas valeur de décision.", garder=True)
    sim = {x["id"]: m.arbitrage_simule(x) for x in a}
    d.tableau([("N°", "id", 1.6, {"gras": True}), ("Sujet", lambda x: f"**{x['sujet']}**", 4.2), ("Ce qui ne concorde pas", "constat", 7.6), ("Score du domaine avec une note de 0", lambda x: pct(sim[x["id"]]["domaine"]), 3.0, {"centre": True})], a, "Contradictions ou manques à trancher avec une pièce", "t_contradictions", taille=9)
    d.p("**Entre les deux équipes.** " + ("Aucune comparaison n’est possible à ce jour. Les deux équipes utiliseront les mêmes 73 codes ; elles liront ensemble les pièces avant de retenir une note, sans calculer de moyenne." if not recu else b.phrase_partenaire(m) + " Le {ref:t_etat_conf} résume la comparaison."), garder=recu)
    if recu:
        b.tab_etat_confrontation(d, m, c)
        if c["decidees"]:
            sc = lambda x: c["commun"][x]
            d.tableau([("Niveau", lambda x: f"**{x}** · {m.titre(x) if x != 'I' else 'Domaine Infrastructures'}", 8.0), ("Notre équipe", lambda x: pct(m.score(x)), 3.0, {"centre": True}), ("Codes tranchés", lambda x: f"{sum(c['lignes'][y]['eligible'] for y in m.preuves_de(x))} sur {len(m.preuves_de(x))}", 3.0, {"centre": True}), ("Score commun", lambda x: "Indéterminé" if sc(x) is None else pct(sc(x)), 3.0, {"centre": True})], [*CHAMPS, "I"], "Scores de notre équipe et scores communs", "t_communs")

    d.titre("Écarts et causes", 2)
    d.p(f"Le {{ref:t_ecarts}} compare, pour {lettres(len(m.ecarts))} écarts, ce que demande le référentiel et ce que rapporte le dossier. Toutes les causes sont des hypothèses, à vérifier avec les services.")
    cs = [y["s"] for x in m.ishikawa["branches"] for y in x["causes"]]
    d.p(f"La maintenance concerne les cinq champs. Le diagramme d’Ishikawa classe les causes possibles de son écart selon les 5M ({{ref:f_ishikawa}}). {lettres(cs.count('Signalé'), True)} causes sont signalées par le brouillon ; les {lettres(len(cs) - cs.count('Signalé'))} autres sont à vérifier auprès du responsable des infrastructures.", garder=True)
    d.figure(FIG / "ishikawa.png", "Causes possibles d’un suivi difficile à tracer (critère I511)", "Diagramme d’Ishikawa. " + " ".join(f"{x['m']} : " + ", ".join(f"{y['t']} ({y['s'].lower()})" for y in x["causes"]) + "." for x in m.ishikawa["branches"]), 16.6, "f_ishikawa")
    d.section(True)
    ordre = {"P1": 0, "P2": 1, "P3": 2}
    cause = lambda x: x["cause"].replace("Hypothèse : ", "", 1)
    d.tableau([("N°", "id", 1.4, {"gras": True}), ("Écart et preuves", lambda x: f"**{x['intitule']}**\n{plage(x['codes']) or '73 codes'}", 4.0), ("Exigence du référentiel", "attendu", 4.6), ("Pratique rapportée", "constat", 5.8), ("Cause possible (hypothèse)", lambda x: cause(x)[0].upper() + cause(x)[1:], 4.5),
               ("Conséquence", "consequence", 4.0), ("Priorité", "priorite", 1.4, {"centre": True, "gras": True})], sorted(m.ecarts, key=lambda x: (ordre[x["priorite"]], x["id"])), "Écarts entre les exigences et les pratiques rapportées, par priorité", "t_ecarts", taille=8.5)
    d.section(False)

    d.titre("Difficultés et limites", 2)
    lim = _limites(m, c)
    d.p(f"{lettres(len(lim), True)} difficultés réduisent la portée des résultats ({{ref:t_limites}}).", garder=True)
    d.tableau([("Difficulté", lambda x: x[0], 3.6, {"gras": True}), ("Effet sur l’audit", lambda x: x[1], 7.0), ("Réponse prévue", lambda x: x[2], 6.4)],
              lim, "Difficultés rencontrées et réponses prévues", "t_limites")


def _limites(m: Modele, c: dict) -> list[tuple]:
    k, u = m.cpt, b.uniformes(m)
    l = [("Consultations peu documentées", f"{textes.justification(k)}. Un score désigne un écart à instruire, pas une non-conformité établie.", "Registre des preuves et demandes aux services (PAC-18)")] if k["justifies"] < k["attendus"] else []
    l += [("Échanges peu tracés", "Les avis des acteurs ne peuvent être ni cités ni datés.", "Entretiens complémentaires avec compte rendu")]
    l += [("Notes uniformes", u + " Les différences entre locaux n’apparaissent pas.", "Nouvelle notation après lecture des pièces")] if u else []
    l += [("Catégories estimées", "Le poids d’une preuve peut changer lorsque la pièce réelle sera connue.", "Vérification de la nature de chaque pièce"),
          ("Mandat non transmis", "Aucune lettre de mission de la campagne actuelle ne figure au dossier. L’accès aux pièces peut en dépendre.", "Question posée à l’enseignant (ARB-21)")]
    if not m.part["consolidee"]:
        l.append(("Un seul audit disponible", "Les résultats n’engagent que notre équipe.", "Comparaison des 73 codes en séance commune") if m.part["cle"] == "attendue" else ("Mise en commun inachevée", b.phrase_partenaire(m), "Suite des décisions en séance commune"))
    return l


# ------------------------------------------------------------------ axe 3
def ameliorations(d: Doc, m: Modele, fig: dict) -> None:
    d.titre("Recommandations et plan d’amélioration")
    d.titre("Priorités", 2)
    d.p(f"Un score faible n’est pas toujours une urgence, et un bon score peut cacher un danger. La sécurité des locaux est notée {pct(m.score('I522'))}, {textes.position(m, 'I522')}, alors qu’aucun rapport joint ne montre l’état des extincteurs. La garderie est {textes.position(m, 'I431')}, sans danger immédiat.")
    d.p("La règle du {ref:t_priorites} combine donc l’écart, la sécurité des personnes, la continuité des services et la validité des documents.", garder=True)
    b.tab_priorites(d, m)

    d.titre("Recommandations", 2)
    d.p(f"{lettres(len(m.recos), True)} recommandations répondent aux {lettres(len(m.ecarts))} écarts ({{ref:t_reco}}). Chacune cite le constat qui la fonde et le résultat attendu.", garder=True)
    d.tableau([("N°", "id", 1.7, {"gras": True}), ("Recommandation", lambda x: f"**{x['intitule']}**", 4.4), ("Constat qui la fonde", "constat", 4.3), ("Résultat attendu", "resultat", 4.4), ("Écarts", "ecarts", 1.6), ("Actions", "actions", 1.8)], m.recos, "Recommandations fondées sur les constats", "t_reco", taille=9, bloc=False)

    d.titre("Risques", 2)
    maj = b.risques_tries(m, 10)
    d.p(f"Notre équipe a coté {lettres(len(m.risques))} risques selon leur probabilité et leur gravité, de 1 à 5 ({{ref:f_risques}}). La cotation est provisoire : elle s’appuie sur des signalements, et non sur des incidents mesurés. Un score RNAQES faible n’a pas servi à estimer une probabilité.", garder=True)
    d.figure(fig["risques_p"], "Carte des risques : exposition actuelle (estimation provisoire)", "Matrice cinq sur cinq, probabilité et gravité : " + ", ".join(f"{r['id']} {m.criticite(r)[0]}" for r in b.risques_tries(m)) + ".", 15.6, "f_risques")
    d.p(f"{lettres(len(maj), True)} risques atteignent au moins 10 sur 25 et sont dits majeurs ({{ref:t_majeurs}}). La sécurité incendie (R12) en fait partie{' malgré un critère au-dessus de la cible' if 'I522' in b.atteints(m, m.criteres) else ''}, car sa gravité est la plus élevée. L’annexe D présente le registre complet.")
    b.tab_risques(d, m, 10, "t_majeurs", f"Les {lettres(len(maj))} risques majeurs", 8.5, bloc=False)

    d.titre("De la preuve à l’action : l’exemple du suivi des pannes", 2)
    d.p("Le {ref:t_chaine} suit la preuve I5114 jusqu’à la vérification de l’effet. Les autres écarts suivent la même chaîne.", garder=True)
    b.tab_chaine(d, m)

    d.section(True)
    d.titre("Plan d’actions proposé", 2)
    d.p(f"Le plan réunit {lettres(len(m.actions))} actions ({{ref:t_actions}}). Les responsables cités sont proposés : aucun n’a encore accepté sa mission. Les délais partent de T0, date d’approbation du plan. Chaque action a sa propre mesure de réalisation ; les indicateurs d’effet se lisent plus tard. Les budgets seront chiffrés après les vérifications.")
    b.tab_actions(d, m)
    d.p("Le calendrier place d’abord les vérifications ({ref:f_gantt}). Les projets structurels attendent leurs résultats : on ne crée pas un service avant d’avoir constaté l’existant et mesuré le besoin.", garder=True)
    d.figure(fig["gantt"], "Calendrier proposé, en jours après T0", f"Diagramme de Gantt des {lettres(len(m.actions))} actions, de T0 à T0 plus 365 jours. " + " ; ".join(f"{a['id']} : jour {a['debut']} à jour {a['fin']}" for a in m.actions) + ".", 24.0, "f_gantt")
    d.section(False)

    d.titre("Indicateurs et suivi", 2)
    nul = len(m.kpi) - m.mesures_connues
    d.p(f"{lettres(len(m.kpi), True)} indicateurs sont définis (annexe E). {lettres(m.mesures_connues, True)} {textes.accord(m.mesures_connues, 'a', 'ont')} une valeur" + (f" ; {lettres(nul)} attendent une première mesure et affichent « ND », non disponible" if nul else "") + f". Le {{ref:t_kpi}} retient les {lettres(len(KPI_UTILES))} plus utiles à la décision.", garder=True)
    b.tab_kpi(d, m, KPI_UTILES, legende=f"{lettres(len(KPI_UTILES), True)} indicateurs pour suivre le plan", taille=8.5, formule=False)
    d.p("Le suivi applique le cycle PDCA présenté en cours (séance 3, diapositives 11 et 12). Le {ref:t_pdca} fixe un rythme trimestriel.", garder=True)
    b.tab_pdca(d)

    d.titre("Décisions attendues", 2)
    d.p("Le plan ne peut pas démarrer sans les décisions suivantes ({ref:t_attendues}).", garder=True)
    b.tab_attendues(d, m)


# ------------------------------------------------------------------ annexes
def annexes(d: Doc, m: Modele) -> None:
    d.titre("Annexe A — Résultats des 22 critères et des 12 références", 1, numero=False, saut=True)
    d.p("Scores de notre équipe. Lecture « Partiel » : un élément du critère est signalé. « Manquant » : l’équipement est signalé absent. « Non vérifiable » : seules les notes sont connues, ou les traces se contredisent. « Conforme » exige une consultation documentée. Le niveau, de 1 à 5, est indicatif.")
    b.tab_criteres(d, m, legende="Matrice des 22 critères et des 12 références")

    d.section(True)
    d.titre("Annexe B — Les 73 preuves : nature, lieu et disponibilité", 1, numero=False)
    d.p("La nature attendue est la catégorie retenue pour le calcul. « Signalée » : une trace de travail décrit l’élément. « Information indirecte » : la trace concerne un sujet voisin. « Absence signalée » : le brouillon le dit absent, non dédié ou non formalisé. « Non transmise » : seule la note est connue. La trace renvoie au paragraphe du brouillon de rapport du 27 octobre 2026. Les services à interroger sont proposés et n’ont pas confirmé qu’ils détiennent la pièce.")
    b.tab_localisation(d, m)

    d.section(False)
    d.titre("Annexe C — Méthode de calcul", 1, numero=False)
    d.p("La méthode suit le modèle de scoring de l’enseignant. Chaque preuve i du critère c reçoit un poids w selon sa catégorie et une note N de 0 à 5 :", garder=True)
    d.equation("W_i = ", "w_i⁄Σ w", "      C_i = W_i × ", "N_i⁄5", "      S_c = Σ C_i")
    d.p("Le score d’une référence est la moyenne simple de ses critères, celui d’un champ la moyenne de ses références, et celui du domaine la moyenne des cinq champs. Seul l’affichage est arrondi. Une note absente bloque le score du groupe ; un zéro reste une note valide.")
    n = Counter(m.retenues[x]["categorie"] for x in m.codes)
    d.p("Le {ref:t_poids} donne les poids. L’enseignant les présente comme une proposition non officielle.", garder=True)
    d.tableau([("Catégorie de preuve", "intitule", 8.0, {"gras": True}), ("Poids w", "poids", 3.0, {"centre": True}), ("Preuves du domaine I", lambda x: str(n.get(x["intitule"], 0)), 4.0, {"centre": True})], m.categories, "Poids des douze catégories de preuve", "t_poids", taille=9, bloc=True)
    d.p("Exemple : le critère I112", gras=True, couleur="petrole", taille=11.5, garder=True, avant=6, apres=3)
    b.exemple_i112(d, m)
    d.p("Le {ref:t_seuils} fixe les niveaux de maturité. L’intervalle donne un niveau indicatif ; la condition associée demande des preuves.", garder=True)
    b.tab_seuils(d)

    d.section(True)
    d.titre("Annexe D — Registre des risques", 1, numero=False)
    d.p("Criticité = probabilité × gravité. Les cotations sont des estimations de notre équipe. La colonne « Projeté après mesures » est une hypothèse : elle suppose les actions menées à bien.", garder=True)
    b.tab_echelles(d, m)
    d.p(m.ech["regle_gravite5"], "Note")
    b.tab_risques(d, m, 0, "t_registre", f"Registre des {lettres(len(m.risques))} risques cotés", 8.5, complet=True)
    d.p(f"{lettres(len(m.a_instruire), True)} risques ne peuvent pas être cotés avec les informations disponibles ({{ref:t_instruire}}).", garder=True)
    b.tab_instruire(d, m)

    d.titre(f"Annexe E — Les {lettres(len(m.kpi))} indicateurs", 1, numero=False, saut=True)
    d.p("« ND » signifie qu’aucune mesure n’est disponible. Aucune valeur manquante n’est remplacée par zéro. Les cibles sont proposées, sauf celle de 70 %, fixée par l’équipe.", garder=True)
    b.tab_kpi(d, m, signet="t_kpi_tous", legende="Dictionnaire des indicateurs")

    d.section(False)
    d.titre("Annexe F — Sources et outils", 1, numero=False)
    d.p("Les consignes et la grille de l’enseignant font autorité. Les documents de notre équipe décrivent ses notes et ses constats. Les travaux d’autres promotions n’ont fourni aucun résultat.")
    b.tab_sources(d, m)
    b.tab_cours(d, m)


def generer(m: Modele, s) -> Doc:
    c, fig = b.confrontation(m, s), figures.tout(m)
    st = m.statuts_communs()
    d = Doc("Rapport commun du domaine Infrastructures", "Rapport commun des deux équipes affectées au domaine I du RNAQES", "Rapport commun · Domaine I, Infrastructures", " ; ".join(x.split(" — ")[0] for x in st))
    d.couverture("Processus retenu, synthèse des audits et plan d’amélioration",
                 [f"**{x.split(' — ')[0]}** — {x.split(' — ')[1]}" if " — " in x else f"**{x}**" for x in st] + (["**Scores de notre équipe uniquement** — aucun score commun n’est établi"] if c["commun"]["I"] is None else ["**Score commun établi** — 73 décisions motivées"]),
                 [("Équipe partenaire", b.nom_partenaire(m))])
    synthese(d, m, c)
    d.tdm()
    reperes(d, m)
    processus(d, m, c)
    audits(d, m, c, fig)
    ameliorations(d, m, fig)
    annexes(d, m)
    return d


def ecrire(m, s, sortie=None):
    f = sortie or FICHIERS["rapport_docx"]
    generer(m, s).enregistrer(f)
    return f


if __name__ == "__main__":
    from office import finaliser_word
    from saisies import Saisies
    f = ecrire(Modele(), Saisies())
    print(f, finaliser_word([(f, FICHIERS["rapport_pdf"])]), "pages")
