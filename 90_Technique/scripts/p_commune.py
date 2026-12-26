# -*- coding: utf-8 -*-
"""Presentation_commune_Infrastructures.pptx : support commun des deux équipes, 16 diapositives avec notes orales sourcées."""
from __future__ import annotations

import blocs as b
import schemas
import textes
from blocs import lettres, minus
from commun import FICHIERS, STATUT_COUL, TRAVAIL, pct, pts
from figures import _court
from modele import CHAMPS, Modele
from px import M_G, Deck

Y = 1.45  # ordonnée du contenu
BROUILLON = "Livrable1_Rapport_Diagnostic_Ecarts (1) (1).docx"


def carte(d: Deck, s, x, y, w, h, titre: str, corps, nom: str, fond="clair", taille=14, **kw):
    l = [(titre, {"gras": True, "taille": 16, "couleur": "encre", "apres": 4})] + [(t, {"taille": taille, "apres": 4}) for t in ([corps] if isinstance(corps, str) else corps)]
    return d.forme(s, "arrondi", x, y, w, h, l, fond=fond, ancre="haut", marge=(0.2, 0.14), nom=nom, **kw)


def chiffre(d: Deck, s, x, y, w, h, valeur: str, legende: str, nom: str, fond="clair", coul="encre") -> None:
    d.forme(s, "arrondi", x, y, w, h, [(valeur, {"gras": True, "taille": 32, "couleur": coul, "apres": 2}), (legende, {"taille": 14, "couleur": "blanc" if fond == "encre" else "texte"})], fond=fond, marge=(0.18, 0.08), nom=nom)


ETAT_FOND = {"O": "DDEFD9", "R": "E6EFF2", "?": "F1F3F4", "P": "FBEDE1"}
DECISIONS = {"Vérifier la salle serveurs et les moyens d’extinction (PAC-07, PAC-16)": "Vérifier la salle serveurs et les extincteurs", "Désigner le point d’entrée et le référent HSE (DS-01, DS-05)": "Désigner le point d’entrée et le référent HSE",
             "Ouvrir l’accès aux pièces et nommer un correspondant par service (PAC-18)": "Ouvrir l’accès aux pièces"}


def _titre_champs(m: Modele) -> str:
    """Titre de la diapositive des résultats, d'après les scores du moment."""
    inc, haut, pire = b.incomplets(m, CHAMPS), b.atteints(m, CHAMPS), b.pire(m)
    if inc:
        return f"Résultats incomplets : une note manque dans {b.liste(inc)}"
    a = "Aucun champ n’atteint 70 %" if not haut else "Les cinq champs atteignent 70 %" if len(haut) == 5 else f"{lettres(len(haut), True)} {textes.accord(len(haut), 'champ atteint', 'champs atteignent')} 70 %"
    return a + (f" ; le champ {pire} est le plus éloigné" if pire and pire not in haut else "")


def generer(m: Modele, s_) -> Deck:
    c, k = b.confrontation(m, s_), m.cpt
    recu, seul, valide = m.part["cle"] != "attendue", c["commun"]["I"] is None, m.valide
    dom = m.score("I")
    maj = b.risques_tries(m, 10)
    crit = [r for r in maj if m.criticite(r)[1] == "Critique"]
    ds = m.proc["decisions_en_suspens"]
    statuts = m.statuts_communs()
    n_et = lettres(len(m.proc["etapes"]))
    d = Deck("Présentation commune — Domaine I, Infrastructures", "Support commun des deux équipes affectées au domaine I du RNAQES", " ; ".join(x.split(" — ")[0].lower() if i else x.split(" — ")[0] for i, x in enumerate(statuts)))

    reserves = ([] if m.part["consolidee"] else [b.phrase_partenaire(m)]) + ([] if valide else ["Les acteurs n’ont pas encore validé le processus."])
    d.couverture("Infrastructures : de l’audit au plan d’amélioration", "Processus retenu, synthèse des audits et plan proposé pour le domaine I du RNAQES", statuts,
                 "À dire. Nous présentons un processus unique, les résultats de l’audit et un plan d’amélioration pour le domaine I.\n"
                 + (f"À préciser d’emblée. Les scores montrés sont ceux de notre équipe. {' '.join(reserves)}\n" if reserves else "")
                 + "Source. instructions_by_Teacher.md, message sur la remise commune ; projetInfrastructure.pdf, p. 1 et 2.", partenaire=b.nom_partenaire(m))

    # 2 -------------------------------------------------------------- mission et réponse
    bas = dom is not None and dom < b.calcul.F(str(m.par["cible"]))
    suite = "preuves à réunir" if k["justifies"] < k["attendus"] else "preuves justifiées"
    t2 = "Le score du domaine est incomplet : une note manque" if dom is None else f"Le domaine atteint {pct(dom)} : {'sous la cible' if bas else 'cible atteinte'}, {suite}"
    s = d.diapo(t2, "À dire. La mission demande d’auditer le domaine I, de formaliser son processus et de proposer un plan. Notre réponse tient en trois constats.\n"
                f"Score. {pct(dom)} est le résultat de notre équipe, recalculé deux fois. La cible de 70 % a été fixée par l’équipe ; elle correspond au début du niveau 4.\n"
                f"Prudence. Un score sous la cible désigne un écart à instruire. Il ne prouve pas une non-conformité. {textes.consultation(k)}\nSource. Scoring_RNAQES.xlsx, feuille Synthèse ; Registre_preuves.xlsx, feuille Compteurs ; Seuils de maturité .docx.")
    d.texte(s, M_G, Y, 12.2, 0.7, "**Mission.** Auditer le domaine avec la grille RNAQES, formaliser son processus et proposer un plan d’amélioration.", taille=16, nom="Mission")
    pos = "score de notre équipe" + ("" if dom is None else f", {textes.position(m, 'I')}")
    for i, (v, t, f, co) in enumerate(((pct(dom), pos, "encre", "blanc"), (f"{k['justifies']} sur {k['attendus']}", "codes de preuve justifiés par une consultation ou un constat d’absence documenté", "clair", "encre"), (f"{len(maj)} risques", f"majeurs, dont {len(crit)} {textes.accord(len(crit), 'critique', 'critiques')}, sur {len(m.risques)} risques cotés", "clair", "encre"))):
        chiffre(d, s, M_G + i * 4.14, 2.35, 3.95, 1.5, v, t, f"Chiffre {i + 1}", f, co)
    nb_p = sum(a["fin"] <= 30 for a in m.actions)
    for i, (t, x) in enumerate((("1. Processus", f"Un parcours unique pour les cinq champs. {b.phrase_etats(m)}."), ("2. Audits", f"{_titre_champs(m)}. {b.phrase_part(m)}"),
                                ("3. Amélioration", f"{lettres(len(m.actions), True)} actions proposées. {lettres(nb_p, True)} peuvent se terminer dans le premier mois."))):
        carte(d, s, M_G + i * 4.14, 4.1, 3.95, 2.25, t, x, t, "tres_clair", 16)

    # 3 -------------------------------------------------------------- enquête, preuves et limites
    s = d.diapo(f"L’enquête a noté {k['notes']} preuves ; {'leur consultation reste à documenter' if k['consultes'] < k['attendus'] else 'chacune a une consultation documentée'}", "À dire. Chaque membre a audité un champ, avec la grille de l’enseignant. Deux acteurs sont déclarés dans l’état d’avancement : le responsable des infrastructures et le secrétaire général, pour sept appréciations.\n"
                f"Limite. {textes.consultation(k)} {textes.jointes(k)} Les dates, les lieux et le contenu des échanges avec les acteurs n’ont pas été transmis.\n"
                "Exemple de contradiction. L’enquête auprès des personnels (I1122) est notée 4/5, alors que le brouillon dit qu’aucune enquête formalisée n’est conduite. La note est conservée jusqu’à l’examen d’une pièce.\n"
                f"Source. Etat_Avancement_N1_rempli.pdf, p. 1 ; DetailInfrastructure_Finalise (1).xlsx ; {BROUILLON}, § 3 ; Registre_preuves.xlsx, feuille Compteurs.")
    cat = [("Codes attendus", "attendus", "encre"), ("Codes notés", "notes", "encre"), ("Existence signalée", "signales", "petrole"), ("Information indirecte", "indirects", "petrole"), ("Absence signalée", "absents", "accent"), ("Note seule", "non_transmis", "gris"), ("Codes justifiés", "justifies", "accent")]
    d.barres(s, M_G, Y + 0.38, 6.6, 3.75, [x[0] for x in cat], [k[x[1]] for x in cat], couleurs=[x[2] for x in cat], fmt="0", maxi=82, horizontal=True, nom="Des codes attendus aux codes justifiés", nom_serie="Codes", alt="Barres : " + ", ".join(f"{x[0].lower()} {k[x[1]]}" for x in cat) + ".")
    d.texte(s, M_G, Y, 6.6, 0.35, "Ce que contient le dossier, en nombre de codes", taille=16, gras=True, couleur="encre", nom="Titre du graphique")
    d.texte(s, M_G, 5.7, 6.6, 0.8, "« Signalée » : une trace de travail décrit l’élément. « Note seule » : ni description, ni lieu, ni détenteur. « Justifié » : consultation ou absence documentée.", taille=14, couleur="gris", nom="Lecture du graphique")
    carte(d, s, 7.5, Y, 5.28, 1.4, "Démarche documentée", "Cinq champs répartis entre cinq auditeurs. Sept appréciations associées à deux acteurs de l’établissement.", "Démarche", taille=16)
    carte(d, s, 7.5, 3.0, 5.28, 1.65, "Limite principale", textes.consultation(k).split(". ", 1)[1], "Limites", taille=16)
    carte(d, s, 7.5, 4.8, 5.28, 1.6, "Une contradiction type : I1122", f"L’enquête auprès des personnels est notée {textes.notes(m, 'I1122')}. Le brouillon indique qu’aucune enquête formalisée n’est conduite.", "Contradiction", "accent_clair", 16)

    # 4 -------------------------------------------------------------- résultats
    p1, p2 = m.res["preuves"]["I1121"], m.res["preuves"]["I1122"]
    ex = "" if None in (p1["C"], p2["C"]) else f"Exemple I112. Deux preuves de poids {p1['w']} et {p2['w']}, notées {textes.notes(m, 'I1121')} et {textes.notes(m, 'I1122')} : {pct(p1['C'])} + {pct(p2['C'])} = {pct(m.score('I112'))}.\n"
    s = d.diapo(_titre_champs(m), "À dire. Ces résultats sont ceux de notre équipe. Chaque champ pèse un cinquième du domaine.\n"
                "Méthode de calcul. Chaque preuve reçoit un poids selon sa nature et une note de 0 à 5. Le score d’un critère est la somme pondérée des notes. Une référence, un champ et le domaine sont des moyennes simples.\n"
                f"{ex}Si on nous interroge sur les poids. Ils viennent du modèle de l’enseignant, présenté comme une proposition non officielle.\nSource. ModeleScoring.pdf, p. 1 à 3 ; Scoring_RNAQES.xlsx, feuille Synthèse.")
    lig, pire = [*CHAMPS, "I"], b.pire(m)
    val = [None if m.score(x) is None else round(100 * float(m.score(x)), 2) for x in lig]
    d.barres(s, M_G, Y + 0.1, 8.3, 4.9, [f"{x} · {_court(m, x)}" for x in CHAMPS] + ["Domaine I"], val, cible=70, maxi=min(100, max(80, 10 * (int(max([v for v in val if v is not None] or [0]) // 10) + 1))), couleurs=["accent" if x == pire else "petrole" for x in CHAMPS] + ["encre"], taille=14, nom="Scores des cinq champs et du domaine",
             alt="Colonnes : " + ", ".join(f"{x} {pct(m.score(x))}" for x in lig) + " ; ligne de cible à 70 %.", nom_cible="Cible de l’équipe")
    d.texte(s, M_G, 6.42, 8.3, 0.3, "Ligne en tirets : cible de l’équipe, 70 %. Scores de notre équipe uniquement.", taille=14, couleur="gris", nom="Légende de la cible")
    d.tableau(s, 9.15, Y + 0.1, [2.05, 1.58], ["Champ", "Écart à 70 %"], [[f"**{x}**" if x != "I" else "**Domaine I**", b.ecart(m.score(x))] for x in lig], taille=14, haut=0.42, centre={1}, nom="Écarts à la cible")
    if b.phrase_part(m):
        d.forme(s, "arrondi", 9.15, 4.85, 3.63, 1.5, [(b.phrase_part(m), {"gras": True, "taille": 16, "couleur": "encre"})], fond="accent_clair", nom="À retenir", marge=(0.2, 0.1))

    # 5 -------------------------------------------------------------- urgence
    p1s = [e for e in m.ecarts if e["priorite"] == "P1"]
    s = d.diapo(f"Un score ne dit pas l’urgence : {lettres(len(p1s))} écarts passent en priorité 1", "À dire. Notre règle combine l’écart, la sécurité des personnes, la continuité d’un service et la validité des documents.\n"
                f"Incendie et évacuation (EC-14). Le critère I522 est noté {pct(m.score('I522'))}, mais aucun rapport joint ne montre l’état des extincteurs. Des personnes seraient en danger si un dispositif était défaillant.\n"
                f"Salle serveurs (EC-04, critère I231, {pct(m.score('I231'))}). Le brouillon signale un onduleur sans suivi et une climatisation sans secours.\n"
                f"Terrains de sport (EC-09, I421, {pct(m.score('I421'))}), garderie (EC-07, I431, {pct(m.score('I431'))}) et lieu de culte (EC-08, I432, {pct(m.score('I432'))}). Le besoin et l’existant sont à établir avant toute dépense.\n"
                "Réserve. Tous ces constats viennent du brouillon de notre équipe ; une pièce ou une visite doit les confirmer.\nSource. Rapport commun, parties « Écarts et causes » et « Priorités » ; DetailInfrastructure_Finalise (1).xlsx, lignes I2312, I4211, I4311, I4321 et I5227.")
    d.texte(s, M_G, Y, 12.2, 0.35, "Vérifier sous 15 jours : la sécurité et la continuité", taille=18, gras=True, couleur="accent", nom="Titre du premier groupe")
    for i, (t, x) in enumerate((("Incendie et évacuation", f"Critère noté {pct(m.score('I522'))}, mais aucun rapport joint sur les extincteurs."), ("Salle serveurs", "Onduleur sans suivi et climatisation sans secours, d’après le brouillon."))):
        d.forme(s, "arrondi", M_G + i * 6.2, 1.9, 6.03, 1.65, [(t, {"gras": True, "taille": 20, "couleur": "encre", "apres": 5}), (x, {"taille": 18})], fond="accent_clair", ancre="haut", marge=(0.22, 0.16), nom=t)
    d.texte(s, M_G, 3.85, 12.2, 0.35, "Établir l’existant et le besoin avant de dépenser", taille=18, gras=True, couleur="petrole", nom="Titre du second groupe")
    for i, (t, x) in enumerate((("Terrains de sport", "Accès partiel signalé pour les personnes à mobilité réduite."), ("Garderie", "Absence signalée ; aucun recensement du besoin."), ("Lieu de culte", "Aucun lieu dédié signalé ; un usage partagé reste possible."))):
        d.forme(s, "arrondi", M_G + i * 4.14, 4.3, 3.95, 1.65, [(t, {"gras": True, "taille": 18, "couleur": "encre", "apres": 5}), (x, {"taille": 16})], fond="clair", ancre="haut", marge=(0.2, 0.14), nom=t)
    d.texte(s, M_G, 6.2, 12.2, 0.4, "Constats rapportés par le brouillon de notre équipe, à confirmer par une pièce ou une visite.", taille=16, couleur="gris", nom="Réserve")

    # 6 -------------------------------------------------------------- causes
    cs = [y["s"] for x in m.ishikawa["branches"] for y in x["causes"]]
    sg = cs.count("Signalé")
    s = d.diapo(f"Maintenance : {lettres(sg)} causes sont signalées, {lettres(len(cs) - sg)} restent à vérifier", "À dire. Nous avons choisi cet écart parce qu’un entretien mal suivi peut toucher tous les locaux. Le diagramme classe les causes selon les 5M.\n"
                f"Solidité. Le brouillon signale un programme préventif non formalisé et un suivi sans outil. Les {lettres(len(cs) - sg)} autres causes sont des hypothèses.\nSi on nous interroge sur Pareto. Nous n’avons aucune fréquence d’incident ; un classement 80/20 serait inventé.\n"
                f"Source. {BROUILLON}, § 3 (I5) ; Seance5_06112025.pptx, diapositives 15 et 16.")
    schemas.ishikawa(d, s, m, y0=1.55)

    # 7 -------------------------------------------------------------- confrontation
    n_pi = b.attente(m)
    titres = {"attendue": "Le score commun attend l’audit de l’équipe partenaire", "a_relire": "La contribution partenaire est reçue, mais reste à vérifier", "partielle": f"Contribution partenaire partielle : {c['relues']} codes sur {k['attendus']}",
              "en_cours": f"Confrontation : {c['decidees']} décisions communes sur {k['attendus']} codes", "consolidee": f"Les deux équipes retiennent un score commun de {pct(c['commun']['I'])}" if not seul else "Confrontation terminée"}
    s = d.diapo(titres[c["cle"]], "À dire. Les deux équipes comparent les mêmes 73 codes. La preuve passe avant la note.\nRègle. Une case vide n’est pas un accord. Deux notes égales ne tranchent rien. Nous ne faisons jamais la moyenne de deux notes.\n"
                "Décision recevable. La ligne partenaire est complète et relue ; le motif, l’autorité, la date et la note retenue sont écrits.\n" + b.phrase_partenaire(m) + "\nSource. Confrontation_et_matrice_globale.xlsx, feuilles Bilan, Confrontation et Points_à_arbitrer ; projetInfrastructure.pdf, p. 1, séance 1.")
    nr = "Contribution attendue"
    n = {x: sum(1 for y in m.criteres if m.struct["criteres"][y]["matrice"] == x) for x in ("conforme", "partiel", "manquant", "non vérifiable")}
    lect = ", ".join(f"{v} {x if v < 2 else x + 's'}" for x, v in n.items() if v)
    lu = sum(1 for x in c["criteres"].values() if x["partenaire"])
    d.tableau(s, M_G, Y + 0.05, [3.3, 4.7, 4.23], ["Élément", "Notre équipe", "Équipe partenaire"],
              [["Codes notés", f"{k['notes']} sur {k['attendus']}", f"{c['relues']} complets et relus sur {k['attendus']}" if recu else nr], ["Score du domaine", pct(dom), nr if not recu else "Incomplet" if c["scores_partenaire"]["I"] is None else pct(c["scores_partenaire"]["I"])],
               ["Lecture des 22 critères", lect, nr if not recu else f"{lu} {textes.accord(lu, 'lecture reçue', 'lectures reçues')}"]],
              taille=16, haut=0.5, haut_tete=0.45, gras={0}, fonds=lambda i, j, v: "FBEDE1" if v == nr else None, nom="État de la confrontation")
    d.forme(s, "arrondi", M_G, 3.7, 12.23, 0.75, [(f"**En commun :** {c['decidees']} {textes.accord(c['decidees'], 'code tranché', 'codes tranchés')} sur {k['attendus']}, {c['communes']} {textes.accord(c['communes'], 'critère tranché', 'critères tranchés')} sur {len(m.criteres)}. **Score commun :** {'indéterminé' if seul else pct(c['commun']['I'])}.", {"taille": 18})], fond="accent_clair" if seul else "clair", nom="Résultat commun", marge=(0.2, 0.08))
    for i, (t, x) in enumerate((("1. Comparer", "Mettre les sources côte à côte, code par code."), ("2. Vérifier", f"Lire la pièce, surtout pour les {lettres(n_pi)} contradictions déjà repérées."), ("3. Décider", "Inscrire le motif, l’autorité, la date et la note retenue."))):
        carte(d, s, M_G + i * 4.14, 4.75, 3.95, 1.6, t, x, t, "clair", 16)

    # 8 -------------------------------------------------------------- SIPOC
    p, si = m.proc, m.proc["sipoc_court"]
    s = d.diapo("Un seul processus, du besoin jusqu’à la trace conservée", "À dire. Le processus sert les cinq champs. Il commence par un besoin, un signalement, un contrôle ou une échéance. Il finit quand le résultat est vérifié et la trace conservée.\n"
                f"Pourquoi ce choix. Une réparation, un contrôle et une demande de local suivent la même boucle ; seule la voie change.\nÉtats. {b.phrase_etats(m)}. En E1, seul un suivi informel est rapporté ; la demande numérotée et datée est une proposition.\n"
                f"Détail des entrées. {' ; '.join(p['sipoc']['entrees'])}.\nLimite. Le pilote est proposé et reste à confirmer.\nSource. Fiche_SIPOC.docx, avec les codes de preuve ; projetInfrastructure.pdf, p. 1, livrable 3.")
    d.texte(s, M_G, Y - 0.02, 12.23, 0.4, f"**{p['identite']['id']}** · {p['identite']['nom']}", taille=18, couleur="encre", nom="Processus")
    cols = [("Fournisseurs", si["fournisseurs"], 2.2), ("Entrées", si["entrees"], 2.2), ("Processus", None, 3.35), ("Sorties", si["sorties"], 2.2), ("Clients", si["clients"], 1.88)]
    x, y0, h = M_G, 2.1, 4.2
    for t, l, w in cols:
        d.forme(s, "rect", x, y0, w, 0.45, t, fond="petrole", couleur="blanc", gras=True, taille=18, nom=f"Titre {t}", align="centre")
        if l:
            d.forme(s, "rect", x, y0 + 0.5, w, h - 0.5, [(v, {"apres": 14}) for v in l], fond="tres_clair", taille=18, ancre="milieu", marge=(0.14, 0.12), nom=t)
        else:
            pas = (h - 0.5) / len(p["etapes"])
            for i, e in enumerate(p["etapes"]):
                d.forme(s, "rect", x, y0 + 0.5 + i * pas, w, pas, f"**{e['id']}** {e['nom']}", fond=ETAT_FOND[e["etat"]], trait="blanc", epais=1.5, taille=16, marge=(0.1, 0.02), nom=f"Étape {e['id']}")
        x += w + 0.1
    noms = {"O": "vert, observée", "R": "bleu, rapportée", "?": "gris, à vérifier", "P": "orangé, proposée"}
    d.texte(s, M_G, 6.42, 12.2, 0.32, "Fond des étapes : " + " ; ".join(v for q, v in noms.items() if any(e["etat"] == q for e in p["etapes"])) + ". En E1, le numéro et la date sont proposés.", taille=14, couleur="gris", nom="Légende")

    # 9 -------------------------------------------------------------- parcours
    s = d.diapo("Trois voies selon l’enjeu : urgence, maintenance courante, projet", "À dire. Suivre une demande de gauche à droite. La décision « Voie ? » distingue l’urgence, la maintenance courante et le besoin structurel.\n"
                "Exemple d’urgence. Une alarme de température dans la salle serveurs : mise en sécurité, intervention, contrôle.\nExemple de projet. Une garderie : étude, arbitrage, convention ou travaux.\nReprise. Un résultat non conforme revient à la planification (E3). L’analyse (E7) ajuste le programme préventif, qui crée de nouvelles demandes.\n"
                "Responsabilités. Le diagramme complet, avec un couloir par acteur, figure dans le rapport commun et dans la cartographie consolidée.\nSource. Fiches_processus.docx, sections 3 et 4 ; Cartographie_consolidee.pptx.")
    schemas.parcours(d, s, m)

    # 10 ------------------------------------------------------------- interactions
    s = d.diapo("Six domaines échangent avec le processus ; tout reste à confirmer", "À dire. Chaque flèche en tirets est une interaction proposée. Exemple : la formation fournit les effectifs ; le processus rend des salles disponibles.\n"
                "Limite. Aucune interaction n’a encore été confirmée par le domaine concerné.\nSource. Fiches_processus.docx, section 5 ; Seance4_30_10_2025.pptx, diapositives 4, 6, 8 et 9. Last_year_exemple/P6.xlsx n’a servi que de piste.")
    schemas.domaine(d, s, m)

    # 11 ------------------------------------------------------------- validation
    s = d.diapo(f"{lettres(len(ds), True)} décisions conditionnent la validation du processus" if not valide else "Le processus a été validé ; ses réserves restent suivies", "À dire. " + ("Le processus est proposé. Les acteurs doivent l’examiner étape par étape, puis laisser une trace de leur accord.\n" if not valide else f"Un {m.motif_validation} porte sur la version {p['identite']['version']}.\n")
                + "Ordre conseillé. Commencer par DS-01 et DS-05 : sans point d’entrée ni référent HSE, plusieurs responsabilités restent vacantes.\nPreuve de validation. Version examinée, participants, date, remarques, réserves et pièce signée.\n"
                "Source. Revue_du_processus_et_PV.docx ; PAC_global.xlsx, feuille Décisions_en_suspens.")
    d.tableau(s, M_G, Y + 0.02, [0.95, 4.35, 3.1], ["N°", "Décision à prendre", "Autorité proposée"], [[x["id"], x["sujet"], x["qui"].replace("Responsable des infrastructures ; service informatique", "Infrastructures ; informatique")] for x in ds], taille=14, haut=0.58, gras={0}, nom="Décisions en suspens")
    carte(d, s, 9.25, Y + 0.02, 3.53, 2.6, "État réel", [b.phrase_etats(m) + ".", "Validation des acteurs en attente." if not valide else "Accord des acteurs enregistré."], "État réel", "accent_clair", 16)
    carte(d, s, 9.25, 4.25, 3.53, 1.85, "Trace attendue" if not valide else "Trace conservée", ["Version, participants, date, réserves et pièce signée."], "Trace attendue", taille=16)

    # 12 ------------------------------------------------------------- risques
    aut = [r for r in maj if r not in crit]
    s = d.diapo(f"{lettres(len(maj), True)} risques majeurs, dont {lettres(len(crit))} {textes.accord(len(crit), 'critique', 'critiques')}" + (f" : {b.liste([minus(r['court']) for r in crit])}" if 0 < len(crit) <= 2 else ""), "À dire. Criticité = probabilité × gravité, sur des échelles de 1 à 5. Un risque est majeur à partir de 10.\n"
                "Prudence. Les cotations sont provisoires : elles viennent de signalements, pas d’incidents mesurés. Un score RNAQES faible n’a pas servi à estimer une probabilité.\n"
                + "\n".join(f"{r['id']}. Probabilité {r['p']}, gravité {r['g']}, criticité {m.criticite(r)[0]} ({m.criticite(r)[1].lower()}). Première mesure : {minus(r['mesure'])}" for r in maj) + "\nSource. Risques_et_indicateurs.xlsx, feuille Registre_risques.")
    schemas.matrice(d, s, m, 1.35, Y + 0.02, 4.5)
    x0 = 6.55
    for i, r in enumerate(crit[:2]):
        d.forme(s, "arrondi", x0 + i * 3.17, Y + 0.02, 3.06, 1.55, [(f"{r['id']} · {m.criticite(r)[0]} sur 25", {"gras": True, "taille": 16, "couleur": "encre", "apres": 3}), (r["court"], {"taille": 18, "gras": True, "couleur": "encre"})], fond=STATUT_COUL["Critique"], ancre="milieu", marge=(0.18, 0.1), nom=f"Risque critique {r['id']}")
    d.texte(s, x0, 3.3 if crit else Y, 6.2, 0.35, "Autres risques majeurs, par criticité" if crit else "Risques majeurs, par criticité", taille=16, gras=True, couleur="encre", nom="Titre des autres risques")
    col = (len(aut) + 1) // 2
    for i in range(2):
        l = aut[:col] if i == 0 else aut[col:]
        if l:
            d.texte(s, x0 + i * 3.17, 3.75 if crit else Y + 0.45, 3.06, 1.9, [(f"**{r['id']}** · {m.criticite(r)[0]} · {r['court']}", {"apres": 7}) for r in l], taille=16, nom=f"Autres risques {i + 1}")
    for i, x in enumerate(m.ech["seuils"]):
        d.forme(s, "rect", x0 + i * 1.57, 5.85, 1.5, 0.6, f"{x['nom']}\n{x['min']} à {x['max']}", fond=STATUT_COUL[x["nom"]], taille=14, align="centre", marge=(0.02, 0.02), nom=f"Seuil {x['nom']}")

    # 13 ------------------------------------------------------------- indicateurs
    nd = len(m.kpi) - m.mesures_connues
    k3 = f"Lecture. K03 vaut {b.detail_kpi(m, m.kx['K03'])}. C’est une valeur mesurée, pas une absence de mesure.\n"
    s = d.diapo(f"{lettres(m.mesures_connues, True)} indicateurs ont une valeur ; {lettres(nd)} restent à mesurer" if nd else "Tous les indicateurs ont une première valeur", "À dire. « ND » signifie non disponible. Nous n’écrivons jamais zéro à la place d’une mesure absente.\n" + k3
                + "Deux usages. Chaque action a sa mesure de réalisation dans le plan ; ces indicateurs montrent l’effet dans la durée.\nLes cibles sont proposées, sauf 70 %, fixée par l’équipe.\nSource. Risques_et_indicateurs.xlsx, feuilles Dictionnaire_KPI et Tableau_de_bord.")
    ids = ["K01", "K03", "K05", "K09", "K13", "K14", "K16", "K17", "K19", "K20"]
    d.tableau(s, M_G, Y + 0.02, [0.85, 5.0, 1.1, 1.5, 3.78], ["N°", "Indicateur", "Champ", "Départ", "Cible"], [[i, m.kx[i]["nom"], m.kx[i]["champ"], b.valeur_kpi(m, m.kx[i]), m.kx[i]["cible_txt"]] for i in ids], taille=14, haut=0.42, gras={0, 3}, centre={2, 3},
              fonds=lambda i, j, v: "F1F3F4" if j == 3 and v == "ND" else None, nom="Indicateurs principaux")
    d.texte(s, M_G, 6.25, 12.2, 0.5, f"ND : non disponible. Chaque champ est couvert par au moins un indicateur ; le classeur en contient {lettres(len(m.kpi))}.", taille=14, couleur="gris", nom="Lecture")

    # 14 ------------------------------------------------------------- exemple
    a, r, kp = m.ax["PAC-14"], m.rx["R10"], m.kx["K16"]
    s = d.diapo("De la preuve à l’action : l’exemple du suivi des pannes (I5114)", "À dire. Nous suivons une seule preuve, du constat à la vérification de l’effet. Tous les écarts suivent la même chaîne.\n"
                "Ce que nous savons. Le brouillon décrit un suivi « de manière informelle, sans outil de ticketing ». Aucun extrait n’est joint au dossier.\nPremier pas. Demander un extrait anonymisé d’un mois. L’outil vient ensuite, si la lacune est confirmée.\n"
                f"Fait ou pas ? L’action est terminée quand {minus(m.real['PAC-14']['libelle_num'])} atteignent 100 % des {minus(m.real['PAC-14']['libelle_den'])}. L’effet se lit ensuite avec K16.\n"
                f"Source. {BROUILLON}, § 3 (I5) ; PAC_equipe.xlsx, action PAC-14 ; Risques_et_indicateurs.xlsx, R10 et K16.")
    et = [("Preuve", f"I5114 · suivi des pannes, note {textes.notes(m, 'I5114')}", "clair"), ("Critère", f"I511 · {pct(m.score('I511'))}, {textes.position(m, 'I511')}", "clair"), ("Écart", "EC-12 · suivi signalé informel, clôture non décrite", "clair"), ("Risque", f"R10 · demande perdue, criticité {m.criticite(r)[0]} sur 25", "clair"),
          ("Action", f"PAC-14 · registre unique, {a['delai'].replace(' ', chr(160))}", "accent_clair"), ("Indicateur", f"K16 · demandes closes avec trace ; départ {b.valeur_kpi(m, kp)}, cible {pct(kp['cible'], 0)}", "accent_clair"), ("Clôture", "Registre ouvert et extrait anonymisé d’un mois", "accent_clair"), ("Effet", "Contrôler dix demandes closes tirées au hasard", "accent_clair")]
    bo = []
    for i, (t, v, f) in enumerate(et):
        j = i if i < 4 else 7 - i
        bo.append(d.forme(s, "arrondi", M_G + j * 3.11, 1.95 if i < 4 else 4.45, 2.9, 1.65, [(t, {"gras": True, "taille": 16, "couleur": "encre", "apres": 3}), (v, {"taille": 16})], fond=f, ancre="haut", marge=(0.15, 0.12), nom=t))
    d.texte(s, M_G, Y, 8, 0.35, "Ce que dit le dossier", taille=16, gras=True, couleur="petrole", nom="Ligne du constat")
    d.texte(s, M_G, 4.03, 8, 0.35, "Ce que nous proposons", taille=16, gras=True, couleur="accent", nom="Ligne de la proposition")
    for i in range(7):
        pa, pb = (3, 1) if i < 3 else ((2, 0) if i == 3 else (1, 3))
        d.relier(s, bo[i], pa, bo[i + 1], pb, couleur="petrole", nom=f"{et[i][0]} vers {et[i + 1][0].lower()}")

    # 15 ------------------------------------------------------------- plan d'actions
    t0 = m.par.get("date_approbation_pac")
    s = d.diapo("Le plan vérifie d’abord, corrige ensuite, puis lance les projets", f"À dire. {lettres(len(m.actions), True)} actions, de T0 à douze mois. " + ("T0 est la date future d’approbation du plan ; le 15 janvier 2027 est seulement la date de remise académique.\n" if not t0 else f"T0 est fixé au {b.jour(str(t0))}.\n")
                + "Priorité. Les deux premières actions portent sur la salle serveurs et la sécurité incendie.\nEnchaînement. Le programme préventif (PAC-15) commence après l’ouverture du registre (PAC-14) ; la vérification du stock (PAC-19) le suit.\n"
                "Responsables. Ils sont proposés ; aucun n’a encore accepté. Les budgets seront chiffrés après les vérifications.\nSuivi. Une revue chaque trimestre, selon le cycle PDCA.\n"
                "Source. PAC_global.xlsx, feuilles PAC et Mesures_de_réalisation ; Seance3_23_10_2025.pptx, diapositives 11 et 12.")
    ph = [("Vérifier et sécuriser", ["PAC-07", "PAC-16", "PAC-01", "PAC-18"]), ("Corriger les causes", ["PAC-14", "PAC-08", "PAC-15", "PAC-02"]), ("Mener les projets", ["PAC-13", "PAC-10", "PAC-06", "PAC-12"])]
    court = {"PAC-07": "Tester l’onduleur et la climatisation", "PAC-16": "Contrôler évacuation et extincteurs", "PAC-01": "Recenser les attestations", "PAC-18": "Réunir les preuves", "PAC-14": "Ouvrir un registre des demandes", "PAC-08": "Suivre la continuité informatique",
             "PAC-15": "Établir le programme préventif", "PAC-02": "Renouveler les attestations", "PAC-13": "Rendre les terrains accessibles", "PAC-10": "Statuer sur les espaces d’innovation", "PAC-06": "Réviser l’affectation des locaux", "PAC-12": "Ouvrir les services sociaux décidés"}
    qui = {"Responsable du service informatique (à identifier)": "Service informatique", "Référent HSE (à désigner) ; à défaut, responsable des infrastructures": "Référent HSE", "Responsable des infrastructures": "Infrastructures", "Secrétariat général": "Secrétariat général", "Service des sports": "Service des sports", "Direction de l’établissement, sur proposition du secrétariat général": "Direction"}
    for i, (t, l) in enumerate(ph):
        f = [m.ax[x]["fin"] for x in l]
        q = f"Fin au plus tard à T0 + {max(f)} jours"
        d.forme(s, "pentagone" if i < 2 else "rect", M_G + i * 4.14, Y, 4.05 if i < 2 else 3.95, 0.85, [(t, {"gras": True, "taille": 18, "apres": 0}), (q, {"taille": 14})], fond=("accent", "petrole", "encre")[i], couleur="blanc", nom=t, marge=(0.2, 0.04))
        d.tableau(s, M_G + i * 4.14, 2.45, [0.95, 3.0], None, [[x, f"**{court[x]}**\n{qui.get(m.ax[x]['pilote'], m.ax[x]['pilote'])}, {m.ax[x]['delai'].split(' ; travaux à ')[-1]}"] for x in l], taille=14, haut=0.85, gras={0}, marge=(0.07, 0.03), nom=f"Actions : {t}")
    d.texte(s, M_G, 6.2, 12.2, 0.55, f"Douze des {lettres(len(m.actions))} actions sont montrées, avec le pilote proposé et le délai. Chacune a une mesure de réalisation et une preuve de clôture dans le plan complet.", taille=14, couleur="gris", nom="Lecture du plan")

    # 16 ------------------------------------------------------------- décisions
    dec = [(DECISIONS.get(x[0], x[0]), x[1]) for x in b._attendues(m)][:6]
    s = d.diapo(f"{lettres(len(dec), True)} décisions permettent de passer du projet à l’action", "À dire. " + ("Le plan ne démarre pas sans T0. " if not t0 else "") + "Les deux vérifications de sécurité peuvent être demandées dès maintenant au responsable des infrastructures.\n"
                "Demande à l’enseignant. Confirmer si une 74e preuve est prévue et si une lettre de mission existe pour cette campagne (ARB-02 et ARB-21).\n" + (f"Conclusion. Ce travail reste un projet. {' '.join(reserves)}\n" if reserves else "Conclusion. Le processus et les notes sont partagés ; le plan peut commencer.\n")
                + "Source. Rapport commun, partie « Décisions attendues » ; Sources_exigences_et_arbitrages.xlsx, feuille Arbitrages.")
    for i, (t, q) in enumerate(dec):
        x, y = M_G + (i % 3) * 4.14, Y + 0.05 + (i // 3) * 2.3
        d.forme(s, "arrondi", x, y, 3.95, 2.05, [(f"{i + 1}", {"gras": True, "taille": 24, "couleur": "accent", "apres": 2}), (t, {"gras": True, "taille": 18, "couleur": "encre", "apres": 6}), (q, {"taille": 16})], fond="clair", ancre="haut", marge=(0.2, 0.14), nom=f"Décision {i + 1}")
    d.texte(s, M_G, 6.1, 12.2, 0.4, "Les autorités citées sont proposées. La décision et sa date restent à consigner.", taille=14, couleur="gris", nom="Réserve")
    return d


def ecrire(m, s, sortie=None):
    f = sortie or FICHIERS["presentation"]
    generer(m, s).enregistrer(f)
    return f


if __name__ == "__main__":
    from office import exporter_ppt
    from saisies import Saisies
    f = ecrire(Modele(), Saisies())
    print(exporter_ppt([(f, None, TRAVAIL / "rendus" / "commune")], 1600), "diapositives")
