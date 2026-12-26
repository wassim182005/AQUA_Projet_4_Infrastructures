# -*- coding: utf-8 -*-
"""Séance 1 : diagnostic global du domaine, fondé sur la confrontation des deux audits (Word et PDF)."""
from __future__ import annotations

import blocs as b
import figures
import textes
from blocs import lettres
from commun import FICHIERS, date_fr, nb, pct
from dx import Doc
from modele import CHAMPS, MATRICE, Modele



def _comparer(x: dict) -> str:
    if x["ecart"] is None:
        return "Contribution attendue" if not x["recue"] else "Non comparable"
    e = x["ecart"]
    return "Notes identiques" if e == 0 else f"Écart de {nb(e, 0) if e == int(e) else nb(e, 1)} {'point' if e < 2 else 'points'}"


def generer(m: Modele, s) -> Doc:
    c = b.confrontation(m, s)
    fig = figures.tout(m)
    recu = m.part["cle"] != "attendue"
    dom = m.score("I")
    k = {x: sum(1 for y in m.criteres if m.struct["criteres"][y]["matrice"] == x) for x in MATRICE}
    maj = b.risques_tries(m, 10)
    crit = [r for r in maj if m.criticite(r)[1] == "Critique"]
    n_pi, n_en, n_ds = b.attente(m), b.attente(m, "À poser à l’enseignant"), len(m.proc["decisions_en_suspens"])
    manq = [x for x in m.criteres if m.struct["criteres"][x]["matrice"] == "manquant"]
    st = [m.part["libelle"]]
    d = Doc("Diagnostic global du domaine I", "Séance 1 : confrontation des deux audits du domaine Infrastructures", "Séance 1 · Diagnostic global", st[0])
    d.couverture("Infrastructures : confrontation des audits, matrice d’écart et risques majeurs",
                 [f"**{x.split(' — ')[0]}**" + (f" — {x.split(' — ')[1]}" if " — " in x else "") for x in st] + ["**Scores de notre équipe uniquement.** Aucun score commun n’est établi." if c["commun"]["I"] is None else "**Score commun établi** sur 73 décisions motivées."],
                 [("Équipe partenaire", b.nom_partenaire(m)), ("Notes de notre équipe", f"Classeur du {date_fr(str(m.par['date_notes']))}")])

    # ------------------------------------------------------------------ synthèse
    d.titre("Synthèse", 1, numero=False, saut=True)
    if not recu:
        d.p("Notre équipe a noté les preuves attendues du domaine I. L’équipe partenaire n’a pas encore transmis son audit. Ce document prépare la mise en commun : il présente notre base, la règle de comparaison et les points à trancher ensemble.", "Chapeau")
    else:
        d.p(b.phrase_partenaire(m), "Chapeau")
    d.puces([f"**Score de notre équipe : {pct(dom)}**, {textes.position(m, 'I')} de 70 %. Ce chiffre n’engage que notre équipe. Le score commun est : {b.score_commun(c).lower()}.",
             f"**Matrice : {k['partiel']} critères partiels, {k['manquant']} manquants, {k['non vérifiable']} non vérifiables.** " + ("Aucun n’est déclaré conforme, faute de consultation documentée." if not k["conforme"] else f"{lettres(k['conforme'], True)} {textes.accord(k['conforme'], 'est conforme', 'sont conformes')}."),
             f"**Risques : {lettres(len(maj))} risques majeurs, dont {lettres(len(crit))} {textes.accord(len(crit), 'critique', 'critiques')}**" + (f" ({b.liste([b.minus(r['court']) for r in crit])})." if crit else "."),
             f"**À trancher : {len(c['points'])} points.** {lettres(n_pi, True)} attendent une pièce, {lettres(n_en)} une réponse de l’enseignant et {lettres(n_ds)} une décision sur le processus."])
    d.encadre("Ce qui manque pour conclure", [f"Les notes et les constats de l’équipe partenaire, les pièces des {lettres(n_pi)} points contradictoires et une décision écrite pour chacun des 73 codes. Un accord ne se déduit jamais de deux cases vides." if not recu else
                                              f"Il reste {73 - c['decidees']} décisions communes à prendre et {len(c['points']) - len(c['tranches'])} points à arbitrer."], "accent_clair")
    d.p("La séance commune peut s’ouvrir sur trois décisions :", garder=True)
    d.tableau([("Décision", lambda x: f"**{x[0]}**", 5.2), ("Pourquoi en premier", lambda x: x[1], 6.6), ("Document utile", lambda x: x[2], 5.2)],
              [("Adopter la règle de comparaison", "Sans règle commune, une note choisie au hasard ou une moyenne remplacerait la preuve.", "Section 2 de ce rapport"),
               (f"Se répartir les {lettres(n_pi)} demandes de pièces", "Chaque pièce tranche une contradiction et peut modifier un score.", "Confrontation_et_matrice_globale.xlsx, feuille Points_à_arbitrer"),
               ("Fixer ensemble la lecture des 22 critères", "La matrice commune fonde les risques et le plan d’actions globaux.", "Section 4 ; feuille Matrice_globale")], "Trois décisions pour ouvrir la séance commune", "t_ouverture", taille=9.5)

    d.tdm(saut=False)

    # ------------------------------------------------------------------ 1
    d.titre("Objet et état de la mise en commun", saut=True)
    d.p("La séance 1 demande de confronter les preuves des deux équipes Infrastructures, d’établir une matrice d’écart globale et d’identifier les risques majeurs (projetInfrastructure.pdf, p. 1). "
        "Les deux équipes travaillent sur les mêmes 73 codes, 22 critères, 12 références et 5 champs.")
    d.p("Le {ref:t_etat_conf} donne l’avancement réel. Il se met à jour à partir du classeur Confrontation_et_matrice_globale.xlsx.", garder=True)
    b.tab_etat_confrontation(d, m, c)
    if not recu:
        d.p("Pour contribuer, l’équipe partenaire remplit le fichier Modele_contribution_partenaire.xlsx, placé dans le dossier Contributions_partenaire. Elle y indique :", garder=True)
        d.puces(["son nom ou son numéro, ses membres et sa démarche d’enquête ;", "sa note, sa catégorie, son constat et sa source pour chacun des 73 codes ;", "sa lecture des 22 critères ;", "ses observations sur les sept étapes du processus."])

    # ------------------------------------------------------------------ 2
    d.titre("Règle de comparaison et de décision")
    d.p("La comparaison porte sur les preuves avant de porter sur les notes. Chaque situation appelle une conduite précise ({ref:t_regles}).")
    d.tableau([("Situation", lambda x: f"**{x[0]}**", 4.2), ("Conduite à tenir", lambda x: x[1], 7.4), ("Erreur à éviter", lambda x: x[2], 5.4)],
              [("Contribution non reçue", "Garder la case vide et la mention « Contribution non reçue ».", "Lire deux cases vides comme un accord."),
               ("Notes identiques", "Comparer les sources. Si elles diffèrent, vérifier laquelle est la plus solide.", "Conclure sans regarder les preuves : deux notes égales peuvent reposer sur la même erreur."),
               ("Notes différentes", "Lire la pièce ensemble, puis retenir la note qu’elle justifie.", "Calculer une moyenne des deux notes."),
               ("Constats contradictoires, sans pièce", "Laisser le code en attente, désigner qui demande la pièce et à quelle date.", "Choisir la note la plus favorable."),
               ("Même pièce citée par les deux équipes", "L’inscrire une seule fois dans le registre et indiquer les deux lecteurs.", "Compter deux preuves pour un seul document.")], "Conduite à tenir selon la situation", "t_regles")
    d.p("Une décision est recevable lorsque la ligne partenaire est complète et relue, et que la décision réunit le motif, l’autorité, la date, la note partenaire examinée et la note retenue. Si les deux équipes ont choisi des catégories différentes, la catégorie retenue est écrite. Le score commun d’un critère n’apparaît que si toutes ses preuves ont une décision complète.")
    f = b._simuler(m, 0)
    d.p(f"**Exemple.** Pour l’enquête auprès des personnels (I1122), notre note de départ est de 4/5, alors que notre propre brouillon dit qu’aucune enquête formalisée n’existe. Si les deux équipes constatent son absence et retiennent 0, le critère I112 passe de {pct(m.score('I112', True))} à {pct(f['criteres']['I112']['score'])}, "
        f"et le domaine de {pct(m.score('I', True))} à {pct(f['domaine']['score'])}. Cette simulation montre l’enjeu ; elle n’anticipe pas la décision.")

    # ------------------------------------------------------------------ 3
    d.titre("Base chiffrée de notre équipe")
    d.p(f"Ces résultats viennent des notes de notre équipe. Ils ont été recalculés deux fois, dans le classeur de scoring et par un programme indépendant. {b.phrase_cible(m)[:-1]} ({{ref:f_champs}}).")
    d.figure(fig["champs"], "Scores de notre équipe face à la cible de 70 %", "Diagramme en barres. " + ", ".join(f"{x} {pct(m.score(x))}" for x in CHAMPS) + f", domaine {pct(dom)}. Cible 70 %.", 16.2, "f_champs")
    b.tab_champs(d, m, legende="Résultats de notre équipe par champ")
    if b.phrase_part(m):
        d.p(f"{b.phrase_part(m)} C’est donc le premier champ à comparer avec l’équipe partenaire.")

    # ------------------------------------------------------------------ 4
    d.titre("Matrice d’écart globale")
    d.p("La matrice distingue ce qui est conforme de ce qui manque, comme le demande la consigne. Elle ajoute deux états pour ne pas forcer la conclusion :", garder=True)
    defs = m.struct["matrice_definitions"]
    d.tableau([("Lecture", lambda x: MATRICE[x], 2.8, {"gras": True, "centre": True}), ("Définition", lambda x: defs[x], 14.2)], list(MATRICE), "Définition des quatre lectures", "t_definitions")
    d.figure(fig["etats"], "Lecture provisoire des 22 critères par notre équipe", f"Barre empilée : conforme {k['conforme']}, partiel {k['partiel']}, manquant {k['manquant']}, non vérifiable {k['non vérifiable']}.", 16.0, "f_etats")
    d.p(f"Critères manquants : {', '.join(f'{b.minus(m.titre(x))} ({x})' for x in manq) or 'aucun'}. Le {{ref:t_lectures}} répartit les quatre lectures entre les champs.")
    b.tab_lectures_champ(d, m)
    d.section(True)
    d.p("Chaque lecture s’appuie sur une justification courte ({ref:t_matrice}). Les deux dernières colonnes reviennent à l’équipe partenaire, puis à la séance commune.")
    b.tab_matrice(d, m, c)
    d.section(False)

    # ------------------------------------------------------------------ 5
    d.titre("Risques majeurs")
    d.p(f"Un risque est dit majeur lorsque sa criticité, produit de la probabilité par la gravité, atteint 10 sur 25. Notre équipe en retient {lettres(len(maj))} sur {lettres(len(m.risques))} ({{ref:f_risques}}). La cotation est provisoire : elle repose sur des signalements, pas sur des incidents mesurés. La cotation commune s’inscrira dans la feuille Risques_majeurs du classeur de confrontation.")
    d.figure(fig["risques_p"], "Carte des risques : exposition actuelle (estimation provisoire)", "Matrice cinq sur cinq, probabilité et gravité : " + ", ".join(f"{r['id']} {m.criticite(r)[0]}" for r in b.risques_tries(m)) + ".", 15.6, "f_risques")
    d.p(f"Le score RNAQES ne sert pas à estimer la probabilité d’un incident. Un critère bien noté peut porter un risque grave : la sécurité incendie (R12) reste majeure alors que le critère I522 est noté {pct(m.score('I522'))}.")
    d.tableau([("N°", "id", 1.0, {"gras": True}), ("Risque", lambda r: f"**{r['intitule']}**", 4.1), ("Champ", "champ", 1.2, {"centre": True}), ("P × G", lambda r: f"{r['p']} × {r['g']} = {m.criticite(r)[0]}", 1.9, {"centre": True}), ("Niveau", lambda r: m.criticite(r)[1], 1.4, {"centre": True, "gras": True}), ("Mesure proposée", "mesure", 5.9), ("Actions", "actions", 1.5)],
              maj, f"{lettres(len(maj)).capitalize()} risques majeurs, à revoir avec l’équipe partenaire", "t_majeurs", taille=9)

    # ------------------------------------------------------------------ 6
    d.section(True)
    d.titre("Points à arbitrer")
    d.p("Les points ARB viennent de l’audit : une contradiction ou une pièce manquante. Les points DS viennent du processus : une décision que les acteurs doivent prendre. " + ("Aucun n’est tranché à ce jour." if not c["tranches"] else f"Points déjà tranchés : {b.liste(c['tranches'])}."))
    b.tab_points(d, m, c)
    d.section(False)

    # ------------------------------------------------------------------ 7
    d.titre("Préparer la séance commune")
    d.p("Aucune date n’est fixée à ce jour. L’ordre du jour suivant tient compte des urgences et de ce qui bloque le reste du travail.", garder=True)
    d.numeros(["Adopter la règle de comparaison de la section 2.", "Comparer d’abord les codes des écarts P1 : salle serveurs, sécurité incendie, garderie, lieu de culte et terrains de sport.", f"Traiter les {lettres(n_pi)} contradictions, pièce en main, et inscrire chaque décision dans le classeur.",
               "Fixer la lecture commune des 22 critères, puis la cotation des risques majeurs.", "Comparer les deux propositions de processus, étape par étape.", "Désigner qui demande chaque pièce manquante, et pour quelle date."])
    d.p("Chaque équipe apporte ses notes, ses sources et les pièces qu’elle a pu consulter. Elle signale aussi les refus d’accès : un refus daté explique une absence de preuve.")
    d.p("Le socle chiffré, la matrice et les risques seront régénérés à partir des décisions inscrites dans le classeur. Le statut « consolidé » n’apparaîtra qu’après 73 décisions communes et 22 lectures partagées.")
    if recu:
        d.titre("Annexe — Comparaison code par code", 1, numero=False, saut=True)
        L = c["lignes"]
        d.tableau([("Code", lambda x: x, 1.3, {"gras": True}), ("Preuve", lambda x: m.titre(x), 5.4), ("Notre note", lambda x: textes.notes(m, x), 1.5, {"centre": True}), ("Note partenaire", lambda x: "—" if L[x]["note"] is None else f"{L[x]['note']}/5", 1.8, {"centre": True}),
                   ("Comparaison", lambda x: _comparer(L[x]), 3.6), ("Note retenue", lambda x: "À décider" if L[x]["retenue"] is None else f"{L[x]['retenue']}/5", 1.8, {"centre": True})], m.codes, "Notes des deux équipes et décisions", "t_codes", taille=8.5)
    return d


def ecrire(m, s, sortie=None):
    f = sortie or FICHIERS["global_docx"]
    generer(m, s).enregistrer(f)
    return f


if __name__ == "__main__":
    from office import finaliser_word
    from saisies import Saisies
    f = ecrire(Modele(), Saisies())
    print(f, finaliser_word([(f, FICHIERS["global_pdf"])]), "pages")
