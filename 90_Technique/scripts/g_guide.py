# -*- coding: utf-8 -*-
"""Guide_entretiens_et_verifications.xlsx : questions par critère, par preuve, par activité et par indicateur ; suivi et journal."""
from __future__ import annotations

import xl
from commun import FICHIERS
from modele import Modele
from xl import plage

F = "guide"
NB_ENT = 60
C_REP = ["Réponse obtenue", "Pièce vue", "Interlocuteur", "Date"]
C_JOUR = ["N° d’entretien", "Date", "Lieu ou canal", "Interlocuteur", "Fonction", "Enquêteurs", "Critères abordés", "Ce que la personne déclare", "Ce que l’enquêteur a vu", "Pièces remises ou localisées", "Suite à donner", "Compte rendu relu par la personne"]
C_ACT = ["Date de l’échange", "Réponse", "Pièce obtenue"]


def generer(m: Modele, s):
    s.reinitialiser(F)
    wb = xl.classeur("Guide d’entretiens et de vérifications — Domaine I", "Enquête et validation")
    p1 = {c for e in m.ecarts if e["priorite"] == "P1" for c in e["codes"]}
    v = lambda f, cle: lambda col, **o: (col, lambda x, _: s.valeur(F, f, cle(x), col), {"saisie": True, "brut": True, **o})
    dt = {"fmt": xl.DATE, "centre": True}
    gd = m.guide

    # ------------------------------------------------------------------ par critère
    cri, r = xl.feuille(wb, "Par_critère", "Conduire un entretien : 22 critères",
                        ["Commencez par la question d’ouverture, puis passez aux preuves du critère (feuille Par_preuve). Les interlocuteurs sont proposés, sauf ceux de la feuille Suivi_acteurs."],
                        [9, 30, 34, 28, 48, 24, 9, 40, 12], "petrole", 9)
    cols = [("Critère", lambda c, _: c, {"gras": True}), ("Intitulé", lambda c, _: m.titre(c), {"gras": True}), ("Exigence de la grille", lambda c, _: m.lib[c], {"brut": True}), ("Interlocuteur proposé", lambda c, _: gd["ouvertures"][c]["acteur"]),
            ("Question d’ouverture", lambda c, _: gd["ouvertures"][c]["question"]), ("Preuves à aborder", lambda c, _: m.preuves_de(c)), ("Nombre", lambda c, _: len(m.preuves_de(c)), {"centre": True, "fmt": "0"}),
            ("Ce que l’on sait déjà", lambda c, _: m.struct["criteres"][c]["justification"]), ("Enquêteur", lambda c, _: m.membre(m.parents[m.parents[c]])["nom"])]
    xl.tableau(cri, r, cols, m.criteres)
    xl.finir(cri, r, 2, f"A{r}:I{r + 22}")

    # ------------------------------------------------------------------ par preuve
    pre, r = xl.feuille(wb, "Par_preuve", "Vérifier une preuve : 73 fiches de question",
                        ["Une déclaration ne remplace pas une pièce. Notez séparément la réponse et ce que vous avez vu.", "Priorité 1 : preuves des écarts P1, à demander en premier."],
                        [9, 9, 28, 50, 38, 30, 30, 38, 9, 36, 26, 24, 13], "petrole", 9)
    vp = v("Par_preuve", lambda c: c)
    s.declarer(F, "Par_preuve", C_REP, "Code")
    xl.tableau(pre, r, [("Code", lambda c, _: c, {"gras": True}), ("Critère", lambda c, _: m.refx[c]["code_critere"], {"centre": True}), ("Preuve", lambda c, _: m.titre(c), {"gras": True}), ("Question à poser", lambda c, _: m.fiches[c]["question"]),
                        ("Pièce à demander", lambda c, _: m.fiches[c]["piece"]), ("Où chercher", lambda c, _: m.fiches[c]["ou"]), ("Format de réponse", lambda c, _: m.fiches[c]["format"]), ("Vérification attendue", lambda c, _: m.fiches[c]["verif"]),
                        ("Ordre", lambda c, _: 1 if c in p1 else 2, {"centre": True, "fmt": "0"}), vp("Réponse obtenue"), vp("Pièce vue"), vp("Interlocuteur"), vp("Date", **dt)], m.codes)
    a, b = r + 1, r + 73
    xl.valider(pre, f"M{a}:M{b}", "date", "DATE(2026,12,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    xl.regle(pre, f"I{a}:I{b}", f"I{a}=1", "FAD7B5")
    xl.finir(pre, r, 3, f"A{r}:M{b}", pages_large=2, col_repetees="A:C")

    # ------------------------------------------------------------------ par activité
    act, r = xl.feuille(wb, "Par_activité", "Décrire le processus : questions par étape",
                        [f"Processus étudié : {m.proc['identite']['nom']} (version {m.proc['identite']['version']}).", "Demandez ce qui se fait réellement, puis un exemple récent. Notez les étapes qui n’existent pas."],
                        [8, 26, 32, 50, 32, 32, 40, 36], "petrole", 8)
    et = {e["id"]: e["nom"] for e in m.proc["etapes"]}
    lig = [{**x, "cle": f"{x['etape']}-{k}"} for k, x in enumerate(gd["activites"], 1)]
    s.declarer(F, "Par_activité", ["Réponse et exemple"], "N°")
    xl.tableau(act, r, [("N°", "cle", {"gras": True}), ("Étape", lambda x, _: et[x["etape"]], {"gras": True}), ("Interlocuteur proposé", "acteur"), ("Question à poser", "question"), ("Pièce à demander", "piece"), ("Format de réponse", "reponse"),
                        ("Vérification attendue", "verif"), v("Par_activité", lambda x: x["cle"])("Réponse et exemple")], lig)
    xl.finir(act, r, 1, f"A{r}:H{r + len(lig)}")

    # ------------------------------------------------------------------ données d'indicateur
    kpi, r = xl.feuille(wb, "Données_KPI", "Recueillir les données des indicateurs",
                        ["Demandez toujours le numérateur, le dénominateur, la période et la pièce source. Reportez les valeurs dans Risques_et_indicateurs.xlsx, feuille Journal_mesures."],
                        [7, 34, 46, 38, 36, 34, 30, 22], "petrole", 8)
    ks = [k for k in m.kpi if k["type"] != "calcul"]
    xl.tableau(kpi, r, [("N°", "id", {"gras": True}), ("Indicateur", "nom", {"gras": True}), ("Question à poser", lambda k, _: question_kpi(k)), ("Numérateur", "numerateur"), ("Dénominateur", "denominateur"), ("Pièce source", "source"), ("Interlocuteur proposé", "responsable"), ("Fréquence", "frequence")], ks)
    xl.finir(kpi, r, 2, f"A{r}:H{r + len(ks)}")

    # ------------------------------------------------------------------ acteurs déclarés
    sui, r = xl.feuille(wb, "Suivi_acteurs", "Suivre les sept associations déclarées dans l’état d’avancement",
                        ["Source : Etat_Avancement_N1_rempli.pdf, § 4. La date, le lieu et les propos des échanges n’ont pas été transmis.",
                         "Sept lignes ne signifient pas sept entretiens. Le prénom de Lotamani n’est pas renseigné dans la source."], [18, 28, 9, 9, 28, 9, 12, 44, 34, 14, 36, 28], "accent", 9)
    s.declarer(F, "Suivi_acteurs", C_ACT, "Preuve")
    vs = v("Suivi_acteurs", lambda x: x["preuve"])
    xl.tableau(sui, r, [("Acteur déclaré", "acteur", {"gras": True}), ("Fonction", "fonction"), ("Critère", "critere", {"centre": True}), ("Preuve", "preuve", {"centre": True, "gras": True}), ("Intitulé", lambda x, _: m.titre(x["preuve"])), ("Note sur 5", "note", {"centre": True, "fmt": "0"}),
                        ("Score du critère", lambda x, _: float(m.score(x["critere"], True)), {"centre": True, "fmt": xl.PCT}), ("Question de suivi", "suivi"), ("Pièce à obtenir", "piece"),
                        vs("Date de l’échange", **dt), vs("Réponse"), vs("Pièce obtenue")], gd["acteurs_declares"])
    xl.finir(sui, r, 1)

    # ------------------------------------------------------------------ journal
    jou, _ = xl.feuille(wb, "Journal_entretiens", "Journal des entretiens réalisés",
                        ["Une ligne par échange réel. Séparez ce que la personne déclare de ce que vous avez vu. N’attribuez aucune citation sans relecture par la personne.",
                         "Ne notez aucune donnée personnelle inutile à l’audit."], [12, 13, 20, 24, 24, 24, 18, 44, 40, 34, 30, 16], "accent", 9)
    J0 = 5
    s.declarer(F, "Journal_entretiens", C_JOUR)
    lj = s.lignes(F, "Journal_entretiens")
    xl.entete(jou, J0, C_JOUR, 30)
    for k in range(NB_ENT):
        x = lj[k] if k < len(lj) else {}
        for j, c in enumerate(C_JOUR, 1):
            xl.ecrire(jou, J0 + 1 + k, j, x.get(c), xl.DATE if c == "Date" else None, saisie=True, brut=True)
    xl.valider(jou, f"B{J0 + 1}:B{J0 + NB_ENT}", "date", "DATE(2026,1,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    xl.liste(jou, f"L{J0 + 1}:L{J0 + NB_ENT}", ["Oui", "Non", "En attente"])
    xl.finir(jou, J0, 1, f"A{J0}:L{J0 + NB_ENT}", pages_large=2, col_repetees="A:B")

    # ------------------------------------------------------------------ recodage du questionnaire historique
    rec, r = xl.feuille(wb, "Recodage_questionnaire", "Questionnaire historique : rattachements corrigés",
                        ["Source : Questionnaire_Infrastructures (1).xlsx, document d’une autre promotion. Seules les questions servent d’inspiration ; la pondération et l’échelle sur 10 sont écartées.",
                         "Conservée : même critère. Rattachement corrigé : la question vise un autre critère de la grille actuelle. Écartée : hors du domaine I."], [8, 15, 14, 16, 24, 48, 60], "gris", 7)
    xl.tableau(rec, r, [("Ligne", "l", {"centre": True, "fmt": "0"}), ("Ancien critère", "ancien", {"centre": True}), ("Critère actuel", "crit", {"centre": True, "gras": True}), ("Preuves actuelles", "preuve"), ("Décision", "decision", {"gras": True}), ("Motif", "motif"),
                        ("Question reformulée", lambda q, _: reformule(m, q))], m.questionnaire)
    for t, c in (("Conservée", "DDEFD9"), ("Rattachement corrigé", "FFF0C2"), ("Écartée", "E3E8EA")):
        xl.regle(rec, f"E{r + 1}:E{r + 37}", f'E{r + 1}="{t}"', c)
    q = r + 39
    for i, t in enumerate(("Conservée", "Rattachement corrigé", "Écartée"), q):
        xl.ecrire(rec, i, 4, "Total", centre=True)
        xl.ecrire(rec, i, 5, t, gras=True)
        xl.ecrire(rec, i, 6, f"=COUNTIF({plage('Recodage_questionnaire', 'E', r + 1, r + 37)},E{i})", "0", centre=True)
    xl.finir(rec, r, 1, f"A{r}:G{r + 37}")

    wb._sheets = [wb[x] for x in ("Par_critère", "Par_preuve", "Par_activité", "Données_KPI", "Suivi_acteurs", "Journal_entretiens", "Recodage_questionnaire")]
    xl.lisez_moi(wb, "Guide d’entretiens et de vérifications", "Préparer les entretiens, demander la bonne pièce et garder une trace fiable des réponses.", [f"Outil de travail. {len(lj)} {'échange consigné' if len(lj) < 2 else 'échanges consignés'} dans le journal." if lj else "Outil de travail. Aucun entretien n’y est encore consigné."],
                 [("Par_critère", "22 questions d’ouverture, avec l’interlocuteur proposé."), ("Par_preuve", "73 questions précises : pièce, lieu, format de réponse, vérification."), ("Par_activité", f"{len(lig)} questions pour décrire le processus, étape par étape."), ("Données_KPI", f"{len(ks)} indicateurs à collecter : numérateur, dénominateur et pièce source."),
                  ("Suivi_acteurs", "Sept associations acteur, critère et preuve à compléter."), ("Journal_entretiens", "Compte rendu daté de chaque échange réel."), ("Recodage_questionnaire", "37 anciennes questions rattachées à la grille actuelle.")],
                 ["Avant l’entretien : choisissez trois ou quatre critères, puis préparez les preuves de priorité 1.", "Au début : présentez la mission, la durée prévue et l’usage des réponses. Demandez l’accord pour prendre des notes.",
                  "Pendant : posez une question ouverte, puis demandez un exemple récent et la pièce correspondante.", "À la fin : relisez les points retenus avec la personne et fixez la suite, avec une date.",
                  "Après : remplissez Journal_entretiens le jour même, puis reportez les pièces dans Registre_preuves.xlsx.", "Une pièce sensible se consulte sur place : notez sa référence et sa date, sans la copier."],
                 exemple=(["N° d’entretien", "Date", "Interlocuteur", "Fonction", "Critères abordés", "Ce que la personne déclare", "Ce que l’enquêteur a vu", "Suite à donner"],
                          ["E-01", "06/01/2027", "Nom Prénom", "Agent d’entretien", "I511", "Les pannes sont notées dans un cahier", "Cahier ouvert à la page de décembre, sans colonne de clôture", "Demander un extrait anonymisé avant le 10/01/2027"]))
    return wb


def question_kpi(k) -> str:
    q = {"K05": "Combien de locaux sont soumis à attestation, et combien en ont une valide aujourd’hui ?", "K06": "Combien de personnels ont répondu à l’enquête, et combien se disent satisfaits ?", "K07": "Combien de postes sont affectés, et combien les locaux peuvent-ils en accueillir ?",
         "K08": "Quelle surface pédagogique utile et combien d’étudiants inscrits, à la même date ?", "K09": "Combien d’essais étaient prévus ce trimestre, et combien ont été faits à la date prévue ?", "K10": "Combien d’heures la salle serveurs a-t-elle fonctionné ce mois-ci ?",
         "K11": "Combien d’espaces sont recensés, et combien ont une décision d’affectation et une capacité relevée ?", "K12": "Pour chaque service, le besoin est-il chiffré, la capacité relevée et la décision datée ?", "K13": "Combien d’installations sportives sont recensées, et combien sont accessibles après un parcours sur place ?",
         "K14": "Combien d’interventions préventives étaient prévues, et combien ont été réalisées à l’échéance ?", "K15": "Pouvez-vous fournir un mois de demandes, avec dates d’enregistrement et de clôture, sans nom ?", "K16": "Combien de demandes closes portent une date, un résultat et un visa ?",
         "K17": "Combien de contrôles HSE étaient prévus, et combien ont un rapport daté ?", "K18": "Combien de sanitaires sont en service et combien de personnes sont présentes, par bâtiment ?",
         "K19": "Quelles pièces sont critiques dans l’inventaire daté, et combien ont été vues à l’emplacement indiqué ?", "K20": "Quelles décisions sociales arrivaient à échéance sur la période, et combien ont été exécutées à temps ?"}
    return q[k["id"]]


def reformule(m: Modele, q: dict) -> str:
    import re
    codes = re.findall(r"I\d{4}", q["preuve"])
    if q["decision"] == "Écartée":
        return "Question non reprise."
    if not codes:
        return "Point repris avec les preuves I4212 et I4114, sans code dédié en I2."
    return " ".join(m.fiches[c]["question"] for c in codes[:1]) + (f" (voir aussi {', '.join(codes[1:])})" if len(codes) > 1 else "")


if __name__ == "__main__":
    from saisies import Saisies
    s, m = Saisies(), Modele()
    xl.enregistrer(generer(m, s), FICHIERS[F])
    print("écrit :", FICHIERS[F])
