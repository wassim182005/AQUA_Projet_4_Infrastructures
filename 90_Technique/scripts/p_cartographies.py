# -*- coding: utf-8 -*-
"""Cartographie_processus.pptx (livrable 3 de l'équipe) et Cartographie_consolidee.pptx (séance 2)."""
from __future__ import annotations

import blocs as b
import schemas
import textes
from blocs import lettres
from commun import FICHIERS
from modele import Modele
from px import M_G, Deck

S_PROC = "Processus proposé — validation des acteurs en attente"
CORPS = 1.45  # ordonnée du contenu
FOND = {"O": "DDEFD9", "R": "E6EFF2", "?": "F1F3F4", "P": "FBEDE1"}
NOMS = {"O": "vert, étape observée", "R": "bleu, rapportée", "?": "gris, à vérifier", "P": "orangé, proposée"}


def d_etat(m: Modele, e: str) -> str:
    return m.proc["etats"][e]["nom"]


def etapes(d: Deck, m: Modele, ids: list[str], titre: str, notes: str) -> None:
    s = d.diapo(titre, notes)
    et = [e for e in m.proc["etapes"] if e["id"] in ids]
    lignes = [[f"{e['id']}\n{e['nom']}", e["declencheur"], f"{e['responsable']} ({e['responsable_statut'].lower()})", e["recu"], e["decision"], e["sortie"], e["destinataire"], ", ".join(e["traces"])] for e in et]
    d.tableau(s, M_G, CORPS - 0.05, [1.4, 1.45, 1.5, 1.65, 1.75, 2.2, 1.2, 1.08], ["Étape", "Déclencheur", "Responsable", "Information reçue", "Décision", "Sortie", "Destinataire", "Preuves"], lignes, taille=12, haut=0.95, haut_tete=0.36,
              gras={0}, fonds=lambda i, j, v: FOND[et[i]["etat"]] if j == 0 else None, nom="Étapes du processus", marge=(0.06, 0.03))
    d.texte(s, M_G, 6.72, 12.2, 0.28, "Fond de la première colonne : " + " ; ".join(v for q, v in NOMS.items() if any(e["etat"] == q for e in m.proc["etapes"])) + ". En E1, la demande numérotée et datée est proposée.", taille=12, couleur="gris", nom="Légende")


def equipe(m: Modele):
    p = m.proc
    i = p["identite"]
    st = S_PROC if not m.valide else f"Processus validé — {m.motif_validation}"
    d = Deck("Cartographie du processus — Domaine I", "Livrable 3 de l’équipe", st)
    d.couverture("Cartographie du processus Infrastructures", "Contexte, couloirs, parcours et cas de discussion", [st, "Reconstitution à partir du brouillon de l’équipe ; aucune observation sur place n’est documentée"],
                 "À dire. Ce support décrit un seul processus, PROC-INF. Il accompagne la fiche SIPOC et sert de base à la discussion avec les acteurs.\n"
                 + ("Ce qu’il ne dit pas. Aucune étape n’a encore été validée par le responsable des infrastructures ni par le secrétaire général.\n" if not m.valide else "") +
                 "Source. projetInfrastructure.pdf, p. 1, livrable 3 ; Livrable1_Rapport_Diagnostic_Ecarts (1) (1).docx, § 3 et 4.", partenaire=b.nom_partenaire(m))

    s = d.diapo("Un seul processus couvre les cinq champs du domaine I", f"À dire. Le processus va du besoin jusqu’à la trace conservée. Il porte le même identifiant, {i['id']}, dans tous les documents.\n"
                "Limite. Le pilote est proposé d’après les acteurs cités dans l’état d’avancement ; il reste à confirmer.\nSource. Fiches_processus.docx, fiche d’identité ; Etat_Avancement_N1_rempli.pdf, § 4.")
    d.forme(s, "arrondi", M_G, CORPS, 12.23, 1.05, [(f"{i['id']} · {i['nom']}", {"gras": True, "taille": 20, "apres": 3}), (i["finalite"], {"taille": 16, "couleur": "clair"})], fond="encre", couleur="blanc", nom="Identité", marge=(0.25, 0.08))
    for k, (t, v) in enumerate((("Début", i["debut"]), ("Fin", i["fin"]), ("Pilote", i["pilote"]))):
        d.forme(s, "arrondi", M_G + k * 4.14, 2.75, 3.95, 1.5, [(t, {"gras": True, "couleur": "petrole", "taille": 16, "apres": 4}), (v, {"taille": 16})], fond="clair", ancre="haut", marge=(0.2, 0.15), nom=t)
    d.texte(s, M_G, 4.55, 12.2, 0.35, f"{lettres(len(p['etats']), True)} états séparent l’observé, le rapporté, l’incertain et le proposé", taille=18, gras=True, couleur="encre", nom="Titre des états")
    for k, (e, x) in enumerate(p["etats"].items()):
        fond, trait, tirets, past = schemas.ETAT[e]
        d.forme(s, "arrondi", M_G + k * 3.1, 5.05, 2.93, 1.75, [(x["nom"], {"gras": True, "taille": 16, "couleur": "encre", "apres": 4}), (x["sens"], {"taille": 14})], fond=fond, trait=trait, tirets=tirets, epais=1.75, ancre="haut", marge=(0.14, 0.1), nom=f"État {x['nom']}")
        schemas.pastilles(d, s, [(M_G + k * 3.1 + 2.93, 5.05, e, past)])

    s = d.diapo("Le processus dépend de sept interfaces, toutes à confirmer", "À dire. En haut, ce qui oriente le processus ; au milieu, ceux qui l’utilisent ; en bas, ce qui le soutient.\nLes tirets signalent que ces échanges sont déduits du périmètre, sans document transmis.\n"
                "Source. processus décrit dans Fiches_processus.docx ; Seance4_30_10_2025.pptx, diapositives 8 et 9, pour l’articulation entre domaine et processus.")
    schemas.contexte(d, s, m)

    s = d.diapo(b.phrase_etats(m), f"À dire. Lire de gauche à droite. La décision « Voie ? » oriente la demande : urgence, maintenance courante ou besoin structurel. La décision « Conforme ? » renvoie à l’étape E3 si le résultat est insuffisant.\n"
                "Point d’attention. En E1, le brouillon rapporte un suivi informel des pannes ; la demande numérotée et datée est proposée. En E5, le contrôle des extincteurs ne vaut pas réception d’une réparation : l’étape reste à vérifier.\n"
                "Une urgence passe d’abord par la mise en sécurité ; la dépense est régularisée ensuite.\nSource. Livrable1_Rapport_Diagnostic_Ecarts (1) (1).docx, § 3 (I5) ; question pour chaque étape dans Guide_entretiens_et_verifications.xlsx, feuille Par_activité.")
    schemas.couloirs(d, s, m)

    src = "Source. Fiches_processus.docx, fiches E1 à E7 ; codes de preuve de DetailInfrastructure.xlsx, feuille projet4."
    etapes(d, m, ["E1", "E2", "E3", "E4"], "De la demande à l’intervention : qui reçoit, décide et produit quoi", "À dire. Chaque ligne donne le déclencheur, la décision et la sortie. Les responsables sont proposés.\nQuestion à poser. Par quels canaux les demandes arrivent-elles, et qui décide de l’urgence ?\n" + src)
    etapes(d, m, ["E5", "E6", "E7"], "Du contrôle à l’amélioration : ce qui rend le travail vérifiable", "À dire. La clôture tient en trois mentions : date, résultat, visa. La revue trimestrielle ajuste le programme préventif.\nQuestion à poser. Qui signe la fin d’une intervention, et sur quel document ?\n" + src)

    s = d.diapo("Chaque champ entre dans le processus par un déclencheur différent", "À dire. Une réparation ne suffit pas toujours. Une garderie ou une extension de salles suit la voie S : étude, arbitrage, projet, réception.\nExemple. La salle serveurs peut passer de l’urgence au projet si la redondance est retenue.\n"
                "Source. Scoring_RNAQES.xlsx pour les codes ; Livrable1_Rapport_Diagnostic_Ecarts (1) (1).docx, § 3, pour les constats rapportés.")
    d.tableau(s, M_G, CORPS + 0.05, [2.6, 2.9, 1.0, 1.1, 4.63], ["Champ", "Déclencheur type", "Voie", "Étapes clés", "Exemple de parcours"], [[f"**{x['champ']}** {m.titre(x['champ'])}", x["declencheur"], x["voie"], x["etapes"], x["exemple"]] for x in p["champs_parcours"]], taille=14, haut=0.88, centre={2, 3}, nom="Parcours des cinq champs")
    d.texte(s, M_G, 6.45, 12.2, 0.3, "**U** urgence   **C** maintenance courante   **S** besoin structurel", taille=14, couleur="gris", nom="Légende des voies")

    s = d.diapo("Deux cas de discussion mettent le modèle à l’épreuve", "À dire. Ces deux cas sont fictifs. Ils servent à tester le modèle avec les acteurs.\nCas A. Il montre qu’une urgence peut ouvrir un besoin structurel, et que deux services doivent se répartir les rôles.\nCas B. Il montre que, sans programme écrit, rien ne déclenche l’entretien préventif.\n"
                "Source. I2312 et I5113, notés 3/5 dans DetailInfrastructure_Finalise (1).xlsx ; aucun incident ni programme n’est documenté.")
    for k, c in enumerate(p["cas_tests"]):
        x = M_G + k * 6.2
        d.forme(s, "arrondi", x, CORPS, 6.03, 0.62, [(f"Cas {c['id']} · {c['titre']}", {"gras": True, "taille": 16})], fond="encre", couleur="blanc", nom=f"Cas {c['id']}", marge=(0.18, 0.05))
        d.tableau(s, x, 2.17, [0.6, 5.43], None, [[a, b] for a, b in c["parcours"]], taille=14, haut=0.44, gras={0}, centre={0}, nom=f"Parcours du cas {c['id']}", marge=(0.08, 0.02))
        d.forme(s, "arrondi", x, 5.62, 6.03, 1.2, [(f"{c['avertissement']}", {"taille": 14, "gras": True, "couleur": "encre", "apres": 3}), (c["revele"], {"taille": 14})], fond="accent_clair", nom=f"Enseignement du cas {c['id']}", marge=(0.18, 0.06))

    s = d.diapo(f"{lettres(len(p['etapes']), True)} questions à trancher avec les acteurs avant toute validation", "À dire. Poser ces questions dans l’ordre du parcours, puis demander un exemple récent et la pièce correspondante.\nNoter ce qui n’existe pas : c’est aussi un résultat.\nSource. Guide_entretiens_et_verifications.xlsx, feuille Par_activité ; Revue_du_processus_et_PV.docx pour consigner les réponses.")
    d.tableau(s, M_G, CORPS + 0.02, [1.0, 5.55, 5.68], ["Étape", "Question", "Ce que l’équipe propose d’examiner"], [[e["id"], e["question"], e["propose"]] for e in p["etapes"]], taille=14, haut=0.6, gras={0}, centre={0}, nom="Questions par étape")
    d.enregistrer(FICHIERS["carto_pptx"])
    return FICHIERS["carto_pptx"]


def consolidee(m: Modele):
    p = m.proc
    statuts = m.statuts_communs()
    d = Deck("Cartographie consolidée — Domaine I", "Séance 2 d’intelligence collective", " ; ".join(x.split(" — ")[0].lower() if k else x.split(" — ")[0] for k, x in enumerate(statuts)))
    d.couverture("Cartographie consolidée du domaine I", "Processus unique, interactions et décisions en suspens", statuts,
                 "À dire. Cette version sert de base commune aux deux équipes. Elle part du travail de notre équipe ; la contribution partenaire la complète ou la corrige.\n"
                 f"État. {b.phrase_partenaire(m)}\nSource. projetInfrastructure.pdf, p. 2, séance 2 ; Contributions_partenaire/Modele_contribution_partenaire.xlsx.", partenaire=b.nom_partenaire(m))

    n_i = sum(1 for x in p["interactions_domaines"] if x["fournit"] != "—")
    s = d.diapo(f"Carte des domaines : {['', 'un', 'deux', 'trois', 'quatre', 'cinq', 'six', 'sept'][n_i]} échanges proposés, tous à faire confirmer", "À dire. Le processus PROC-INF est au centre. Les flèches en tirets sont des interactions proposées, que chaque domaine doit confirmer.\n"
                "Prudence. Le fichier P6 de l’exercice précédent a servi de piste. Il ne prouve pas les échanges actuels.\nSource. Last_year_exemple/P6.xlsx, à titre d’exemple ; Seance4_30_10_2025.pptx, diapositives 4 et 6, pour les huit domaines.")
    schemas.domaine(d, s, m)

    s = d.diapo("Interactions à valider : une question par domaine", "À dire. Poser une seule question à chaque domaine et noter la réponse, avec le nom de la personne qui valide.\nLa colonne « Avis » reste vide tant que la réponse n’est pas documentée.\nSource. Fiches_processus.docx, section Interactions à valider ; P6.xlsx pour les codes cités comme pistes.")
    d.tableau(s, M_G, CORPS - 0.05, [0.95, 2.5, 2.95, 4.43, 1.4], ["N°", "Domaine", "Reçu par le processus", "Question à trancher", "Avis"], [[x["id"], f"{x['code']} · {x['domaine']}", x["recoit"], x["question"], "En attente"] for x in p["interactions_domaines"]], taille=14, haut=0.68, gras={0, 1}, centre={4}, nom="Interactions à valider", marge=(0.08, 0.03))

    n_ds = len(p["decisions_en_suspens"])
    s = d.diapo(f"Couloirs : {lettres(len(p['decisions_en_suspens']))} décisions restent à prendre pour fixer le parcours", "À dire. Chaque étiquette DS renvoie à une décision du tableau suivant. Le parcours reste lisible sans ces décisions ; il ne peut pas être validé sans elles.\n"
                "Rappel. R : rapporté par le brouillon, sans pièce. ? : à vérifier. P : proposé.\nSource. Fiches_processus.docx ; PAC_global.xlsx, feuille Décisions_en_suspens.")
    schemas.couloirs(d, s, m, suspens=True)

    s = d.diapo("Décisions en suspens : qui doit trancher quoi", f"À dire. {n_ds} décisions : quatre relèvent du secrétariat général, deux du responsable des infrastructures, et une se partage avec le service informatique.\n"
                "Commencer par DS-01 et DS-05 : sans point d’entrée ni référent HSE, aucune responsabilité n’est claire.\nSource. PAC_global.xlsx, feuille Décisions_en_suspens ; Confrontation_et_matrice_globale.xlsx, feuille Points_à_arbitrer.")
    d.tableau(s, M_G, CORPS - 0.05, [0.95, 0.85, 3.55, 4.18, 2.7], ["N°", "Étape", "Décision à prendre", "Proposition de l’équipe", "Autorité proposée"], [[x["id"], x["etape"], x["sujet"], x["proposition"], x["qui"]] for x in p["decisions_en_suspens"]], taille=14, haut=0.66, gras={0}, centre={1}, nom="Décisions en suspens")

    r = p["raci"]
    noms = {x["id"]: x["nom"].split(" : ")[0] for x in p["roles"]}
    noms.update(DEM="Usagers", INF="Resp. infrastructures", SG="Secrétariat général")
    s = d.diapo("Responsabilités proposées : un seul rôle rend compte à chaque étape", "À dire. Le responsable des infrastructures rend compte de chaque étape. Le point d’entrée réalise l’enregistrement et la clôture ; les intervenants réalisent les travaux.\n"
                f"Lecture. {r['legende']}\nSource. Fiches_processus.docx, section Acteurs et responsabilités.")
    d.tableau(s, M_G, CORPS + 0.02, [3.4] + [1.47] * 6, ["Étape"] + [noms[x] for x in r["roles"]], [[f"**{e['id']}** {e['nom']}"] + [v or "—" for v in r["lignes"][e["id"]]] for e in p["etapes"]], taille=14, haut=0.55, haut_tete=0.6, centre={1, 2, 3, 4, 5, 6},
              fonds=lambda i, j, v: ("E6EFF2" if "A" in str(v) else ("FBEDE1" if v == "R" else None)) if j else None, nom="Matrice des responsabilités")
    d.texte(s, M_G, 6.2, 12.2, 0.6, r["legende"], taille=14, couleur="gris", nom="Légende RACI")

    E = m.part["etapes"]
    n_o = sum(1 for x in E.values() if x["observation"] or x["correction"])
    n_r = sum(1 for x in E.values() if x["reponse"])
    s = d.diapo(f"{lettres(n_o, True)} {textes.accord(n_o, 'étape commentée', 'étapes commentées')} par l’équipe partenaire, {lettres(n_r)} {textes.accord(n_r, 'réponse commune', 'réponses communes')}" if n_o else "Chaque étape attend l’observation de l’équipe partenaire", "À dire. À gauche, notre proposition. Au centre, l’observation de l’équipe partenaire et la correction qu’elle demande. À droite, la réponse commune.\n"
                "Règle. Une ligne vide n’est pas un accord. Une réponse commune exige une contribution identifiée et relue, un auteur et une date.\n"
                "Pour intégrer la contribution : REGENERER.md, section consacrée à l’équipe partenaire.\nSource. Confrontation_et_matrice_globale.xlsx, feuille Processus_partenaire ; Modele_contribution_partenaire.xlsx.")
    obs = lambda x: "\n".join(t for t in (x["observation"], f"Correction : {x['correction']}" if x["correction"] else "") if t) or "Observation attendue"
    d.tableau(s, M_G, CORPS + 0.02, [2.6, 3.9, 3.6, 2.13], ["Étape", "Proposition de notre équipe", "Équipe partenaire", "Réponse commune"], [[f"**{e['id']}** {e['nom']}", e["propose"], obs(E[e["id"]]), E[e["id"]]["reponse"] or "À décider"] for e in p["etapes"]], taille=14, haut=0.64, nom="Comparaison des propositions",
              fonds=lambda a, j, v: "FBEDE1" if v in ("Observation attendue", "À décider") else None)
    d.enregistrer(FICHIERS["carto_c_pptx"])
    return FICHIERS["carto_c_pptx"]


if __name__ == "__main__":
    from commun import TRAVAIL
    from office import exporter_ppt
    m = Modele()
    a, b = equipe(m), consolidee(m)
    print(exporter_ppt([(a, FICHIERS["carto_pdf"], TRAVAIL / "rendus" / "carto"), (b, FICHIERS["carto_c_pdf"], TRAVAIL / "rendus" / "carto_c")], 1600))
