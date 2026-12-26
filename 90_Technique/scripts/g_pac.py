# -*- coding: utf-8 -*-
"""PAC_equipe.xlsx et PAC_global.xlsx : plan d'actions, étapes, calendrier depuis T0, mesures de réalisation, suivi PDCA, cadre logique, traçabilité."""
from __future__ import annotations

from datetime import datetime

import calcul
import regles as g
import xl
from blocs import lettres, realisation
from commun import FICHIERS, STATUT_COUL, pct
from g_risques import tracabilite
from mesures import C_MES, FEUILLE as F_MES
from modele import Modele
from saisies import _vers_json

PAS = 15          # une colonne du calendrier = 15 jours
NB_PER = 25       # 25 x 15 = 375 jours
C_SUIVI = ["Début réel", "Fin réelle", "Avancement", "Valeur mesurée de l’indicateur", "Raison de l’écart", "Correctif décidé", "Preuve de clôture reçue", "Efficacité vérifiée le", "Phase"]
C_GLOBAL = ["Apport de l’équipe partenaire", "Décision commune", "Autorité et date de décision"]
C_DS = ["Décision prise", "Prise par", "Date"]
ORDRE_TYPE = {"Vérification": "E6EFF2", "Mesure immédiate": "FAD7B5", "Corrective": "FFFFFF", "Projet structurel": "F4F8F9"}


def t0(m: Modele, s, cle: str):
    """T0 : valeur saisie dans le classeur, sinon paramètre du projet, sinon vide."""
    v = s.valeur(cle, "Paramètres", "T0 — date d’approbation du plan", "Valeur")
    if v:
        return v
    d = str(m.par.get("date_approbation_pac") or "")
    return datetime.strptime(d, "%Y-%m-%d") if d else None


def objectif(m: Modele) -> str:
    x, c = m.score("I"), calcul.F(str(m.par["cible"]))
    if x is None:
        return f"Atteindre {pct(c)} au moins, avec des pièces à l’appui."
    return f"Ramener le domaine I de {pct(x)} à {pct(c)} au moins, avec des pièces à l’appui." if x < c else f"Maintenir le domaine I au-dessus de {pct(c)} ({pct(x)} aujourd’hui), avec des pièces à l’appui."


def generer(m: Modele, s, cle: str = "pac"):
    glob = cle == "pac_global"
    s.reinitialiser(cle)
    wb = xl.classeur("Plan d’actions global proposé — Domaine I" if glob else "Plan d’actions correctives proposé — Domaine I", "Séance 2" if glob else "Livrable 5 : PAC")
    n = len(m.actions)
    seul = m.part["cle"] in ("attendue", "a_relire")  # aucune contribution partenaire identifiée et relue

    # ------------------------------------------------------------------ paramètres : T0
    par, r = xl.feuille(wb, "Paramètres", "Date de départ du plan",
                        ["T0 est la date d’approbation du plan. Tant qu’elle est vide, les délais restent exprimés en jours après T0.",
                         "Le 15 janvier 2027 est la date de remise académique. Ce n’est pas la date de lancement du plan."], [40, 18, 60], "accent", 3)
    s.declarer(cle, "Paramètres", ["Valeur"], "Paramètre")
    xl.entete(par, r, ["Paramètre", "Valeur", "Commentaire"])
    xl.ecrire(par, r + 1, 1, "T0 — date d’approbation du plan", gras=True, brut=True)
    xl.ecrire(par, r + 1, 2, t0(m, s, cle), xl.DATE, saisie=True, centre=True)
    xl.ecrire(par, r + 1, 3, "À remplir après l’approbation réelle du plan. Le calendrier affiche alors des dates. À saisir aussi dans " + ("PAC_equipe.xlsx." if glob else "PAC_global.xlsx."))
    xl.valider(par, f"B{r + 1}", "date", "DATE(2026,12,1)", "DATE(2030,12,31)", "Date au format jj/mm/aaaa.")
    f0 = r + 5
    xl.ecrire(par, f0 - 1, 1, "Mentions refusées comme pièce source", gras=True, bordure=False)
    for i, x in enumerate(g.FACTICES, f0):
        xl.ecrire(par, i, 1, x, brut=True, couleur="gris")
    P_FAC = xl.plage("Paramètres", "A", f0, f0 + len(g.FACTICES) - 1)
    xl.finir(par, r, zone=f"A1:C{r + 1}")
    T = f"'Paramètres'!$B${r + 1}"

    # ------------------------------------------------------------------ PAC
    P0 = 6
    pa, pb = P0 + 1, P0 + n
    notes = ["Les pilotes sont proposés, aucun n’est désigné. Le suivi étudiant se limite au contrôle documentaire.",
             "Une action qui dépend d’un constat incertain commence par une vérification. Les délais courent à partir de T0, date d’approbation du plan."]
    if glob:
        notes[0] = "Socle : plan de notre équipe. Les colonnes jaunes attendent l’apport de l’équipe partenaire et la décision commune. " + ("Une décision commune ne peut pas être retenue avant réception et relecture de sa contribution." if seul else "")
    larg = [9, 32, 16, 10, 15, 12, 14, 30, 36, 40, 28, 28, 26, 8, 28, 28, 13, 24, 12, 12, 36, 28, 13, 30, 34]
    pac, _ = xl.feuille(wb, "PAC", "Plan d’actions global proposé pour le domaine I" if glob else "Plan d’actions correctives proposé", notes, larg + ([34, 30, 26, 24] if glob else []), "petrole", 10)
    xl.bandeau(pac, P0 - 1, [("Action", 1, 10), ("Responsabilités proposées", 11, 13), ("Priorité et moyens", 14, 17), ("Calendrier", 18, 20), ("Mesure et clôture", 21, 25)] + ([("Travail commun des deux équipes", 26, 29)] if glob else []))
    date = lambda k: lambda a, i: f'=IF({T}="","T0 + {a[k]} j",{T}+{a[k]})'
    cols = [("N°", "id", {"gras": True}), ("Action", "intitule", {"gras": True}), ("Type", "type"), ("Champs", "champs"), ("Écarts", "ecarts"), ("Risques", "risques"), ("Recommandation", "recommandation"),
            ("Cause visée", "cause"), ("Résultat attendu", "resultat"), ("Étapes", lambda a, _: "\n".join(f"{k}. {e}" for k, e in enumerate(a["etapes"], 1))),
            ("Pilote opérationnel proposé", "pilote"), ("Contributeurs", "contributeurs"), ("Suivi étudiant", "suivi"), ("Priorité", "priorite", {"centre": True, "gras": True}), ("Motif de la priorité", "motif"),
            ("Ressources", "ressources"), ("Dépend de", lambda a, _: a["dependances"] or "—"), ("Délai proposé", "delai"), ("Début", date("debut"), {"fmt": xl.DATE, "centre": True}), ("Fin", date("fin"), {"fmt": xl.DATE, "centre": True}),
            ("Mesure de réalisation", lambda a, _: realisation(m, a)), ("Cible de réalisation", "cible"), ("Indicateurs d’effet", "kpi"), ("Preuve de clôture", "cloture"), ("Vérification de l’efficacité", "efficacite")]
    if glob:
        s.declarer(cle, "PAC", C_GLOBAL, "N°")
        cols += [(c, (lambda c: lambda a, _: s.valeur(cle, "PAC", a["id"], c))(c), {"saisie": True, "brut": True}) for c in C_GLOBAL]
        cols += [("État de la décision", lambda a, i: f'=IF(TRIM(AA{i}&AB{i})="","À prendre",' + ('"Non retenue : contribution partenaire attendue")' if seul else f'IF(OR(TRIM(Z{i}&"")="",TRIM(AA{i}&"")="",TRIM(AB{i}&"")=""),"Incomplète","Inscrite"))'), {"centre": True, "gras": True})]
    xl.tableau(pac, P0, cols, m.actions, 32)
    xl.couleurs_statut(pac, f"N{pa}:N{pb}", ["P1", "P2", "P3"])
    xl.finir(pac, P0, 2, f"A{P0}:{xl.L(len(cols))}{pb}", pages_large=4 if glob else 3, col_repetees="A:B")

    # ------------------------------------------------------------------ étapes
    eta, r = xl.feuille(wb, "Étapes", "Étapes des actions", ["Une ligne par étape, pour préparer les réunions de suivi."], [9, 40, 8, 62, 34, 9, 18], "petrole", 7)
    lignes = [{"a": a, "k": k, "e": e} for a in m.actions for k, e in enumerate(a["etapes"], 1)]
    xl.tableau(eta, r, [("N°", lambda x, _: x["a"]["id"], {"gras": True}), ("Action", lambda x, _: x["a"]["intitule"]), ("Étape", "k", {"centre": True}), ("Ce qu’il faut faire", "e", {"gras": True}),
                        ("Pilote proposé", lambda x, _: x["a"]["pilote"]), ("Priorité", lambda x, _: x["a"]["priorite"], {"centre": True}), ("Délai de l’action", lambda x, _: x["a"]["delai"])], lignes)
    xl.couleurs_statut(eta, f"F{r + 1}:F{r + len(lignes)}", ["P1", "P2", "P3"])
    xl.finir(eta, r, 1, f"A{r}:G{r + len(lignes)}")

    # ------------------------------------------------------------------ calendrier
    cal, _ = xl.feuille(wb, "Calendrier", "Calendrier proposé, en quinzaines à partir de T0",
                        ["Chaque colonne couvre 15 jours. Les durées sont proposées et non validées : aucun chemin critique n’est calculé.",
                         "Le jalon ◆ de PAC-13 marque la fin du diagnostic d’accessibilité (T0 + 60 jours)."], [9, 44, 9, 12, 7, 7, *[4.6] * NB_PER], "petrole", 14)
    C0 = 6
    ca, cb = C0 + 1, C0 + n
    xl.entete(cal, C0, ["N°", "Action", "Priorité", "Dépend de", "Début (j)", "Fin (j)", *[f"J{k * PAS}" for k in range(NB_PER)]], 30)
    for k in range(NB_PER):
        c = xl.ecrire(cal, C0 - 1, 7 + k, f'=IF({T}="","",{T}+{k * PAS})', "dd/mm", centre=True, taille=7, bordure=False, couleur="gris", retour=False)
        cal.cell(C0, 7 + k).font = xl.police(8, True, "blanc")
    for i, a in enumerate(m.actions, ca):
        for j, (v, o) in enumerate(((a["id"], {"gras": True}), (a["intitule"], {}), (a["priorite"], {"centre": True, "gras": True}), (", ".join(a["dependances"]) or "—", {}), (a["debut"], {"centre": True, "fmt": "0"}), (a["fin"], {"centre": True, "fmt": "0"})), 1):
            xl.ecrire(cal, i, j, v, **o)
        for k in range(NB_PER):
            jal = a.get("jalon")
            f = f"=IF(AND($E{i}<{(k + 1) * PAS},$F{i}>{k * PAS}),1,0)"
            if jal and k * PAS < jal <= (k + 1) * PAS:
                f = f"=IF(AND($E{i}<{(k + 1) * PAS},$F{i}>{k * PAS}),2,0)"
            xl.ecrire(cal, i, 7 + k, f, '[=2]"◆";[=1]"";""', centre=True, couleur="blanc", gras=True)
    z = f"G{ca}:{xl.L(6 + NB_PER)}{cb}"
    xl.regle(cal, z, f'AND(G{ca}>0,$C{ca}="P1")', "accent")
    xl.regle(cal, z, f"G{ca}>0", "petrole")
    xl.couleurs_statut(cal, f"C{ca}:C{cb}", ["P1", "P2", "P3"])
    xl.ecrire(cal, cb + 2, 2, "Orange : actions de priorité P1. Bleu pétrole : autres actions.", bordure=False, couleur="gris")
    xl.finir(cal, C0, 2, pages_haut=1)
    xl.ajuster(cal, ca, cb)

    # ------------------------------------------------------------------ suivi PDCA
    sui, _ = xl.feuille(wb, "Suivi_PDCA", "Suivi des actions : prévu, réalisé, écart, correctif",
                        ["Boucle PDCA (séance 3, diapositives 11 et 12) : planifier, réaliser, vérifier, ajuster. À remplir après l’approbation du plan.",
                         "L’écart de délai se calcule seul lorsque T0 et la fin réelle sont renseignés."], [9, 34, 12, 12, 26, 12, 12, 12, 20, 14, 30, 32, 26, 14, 14], "accent", 9)
    U0 = 6
    ua, ub = U0 + 1, U0 + n
    s.declarer(cle, "Suivi_PDCA", C_SUIVI, "N°")
    xl.bandeau(sui, U0 - 1, [("Planifier", 1, 5), ("Réaliser", 6, 9), ("Vérifier", 10, 11), ("Ajuster", 12, 15)])
    v = lambda c: lambda a, _: s.valeur(cle, "Suivi_PDCA", a["id"], c)
    dt = {"saisie": True, "centre": True, "fmt": xl.DATE}
    sa = {"saisie": True, "brut": True}
    xl.tableau(sui, U0, [("N°", "id", {"gras": True}), ("Action", "intitule", {"gras": True}), ("Début prévu", date("debut"), {"fmt": xl.DATE, "centre": True}), ("Fin prévue", date("fin"), {"fmt": xl.DATE, "centre": True}), ("Cible", "cible"),
                         ("Début réel", v("Début réel"), dt), ("Fin réelle", v("Fin réelle"), dt), ("Avancement", v("Avancement"), {"saisie": True, "centre": True, "fmt": xl.PCT0}), ("Valeur mesurée de l’indicateur", v("Valeur mesurée de l’indicateur"), sa),
                         ("Écart de délai (jours)", lambda a, i: f'=IF(AND(ISNUMBER(D{i}),ISNUMBER(G{i})),G{i}-D{i},"ND")', {"centre": True, "gras": True, "fmt": "+0;-0;0"}), ("Raison de l’écart", v("Raison de l’écart"), sa),
                         ("Correctif décidé", v("Correctif décidé"), sa), ("Preuve de clôture reçue", v("Preuve de clôture reçue"), sa), ("Efficacité vérifiée le", v("Efficacité vérifiée le"), dt), ("Phase", v("Phase"), {"saisie": True, "centre": True})], m.actions, 32)
    xl.valider(sui, f"H{ua}:H{ub}", "decimal", 0, 1, "Avancement de 0 % à 100 %.")
    xl.liste(sui, f"O{ua}:O{ub}", ["Planifier", "Réaliser", "Vérifier", "Ajuster", "Close"])
    for c in "FGN":
        xl.valider(sui, f"{c}{ua}:{c}{ub}", "date", "DATE(2026,12,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    xl.finir(sui, U0, 2, f"A{U0}:O{ub}")

    # ------------------------------------------------------------------ mesures de réalisation
    mes, _ = xl.feuille(wb, F_MES, "Mesure de réalisation de chaque action",
                        ["Une action est réalisée quand sa mesure atteint la cible, avec une pièce source datée. ND : dénominateur nul, absent ou inconnu. Un zéro mesuré reste un zéro.",
                         "Copie de lecture : les mesures se saisissent dans PAC_equipe.xlsx et Risques_et_indicateurs.xlsx." if glob else "Lignes jaunes : à saisir ici. Lignes grises : la valeur vient de l’indicateur cité et se saisit dans Risques_et_indicateurs.xlsx."],
                        [9, 34, 40, 38, 10, 32, 13, 14, 13, 32, 11, 13, 34], "accent", 9)
    M0 = 6
    xl.bandeau(mes, M0 - 1, [("Ce qui est compté", 1, 6), ("Mesure", 7, 10), ("Résultat", 11, 13)])
    if not glob:
        s.declarer(cle, F_MES, C_MES, "N°", {a["id"]: {c: _vers_json(m.real[a["id"]][k]) for c, k in zip(C_MES, ("num", "den", "date", "source"))} for a in m.actions if m.real[a["id"]]["kpi"]})
    X = lambda a: m.real[a["id"]]
    xl.tableau(mes, M0, [("N°", "id", {"gras": True}), ("Action", "intitule", {"gras": True}), ("Numérateur : ce qui est fait", lambda a, _: X(a)["libelle_num"]), ("Dénominateur : ce qui est attendu", lambda a, _: X(a)["libelle_den"]),
                         ("Cible", lambda a, _: X(a)["cible"], {"fmt": xl.PCT0, "centre": True}), ("Source prévue", lambda a, _: X(a)["source_prevue"]), *[(c, lambda a, _: None) for c in C_MES],
                         ("Valeur", lambda a, i: f'=IF(AND(ISNUMBER(G{i}),ISNUMBER(H{i}),ISNUMBER(I{i}),{g.x_texte_ok(g.x_norme(f"J{i}"), P_FAC)}),IF(AND(G{i}>=0,H{i}>0),G{i}/H{i},"ND"),"ND")', {"fmt": xl.PCT, "centre": True, "gras": True}),
                         ("État", lambda a, i: f'=IF(ISNUMBER(K{i}),IF(ROUND(K{i},12)>=E{i},"Réalisée","En cours"),"ND")', {"centre": True, "gras": True}),
                         ("Où saisir", lambda a, _: f"Risques_et_indicateurs.xlsx, indicateur {X(a)['kpi']}" if X(a)["kpi"] else "PAC_equipe.xlsx, cette feuille" if glob else "Ici, cellules jaunes")], m.actions, 32)
    ma, mb = M0 + 1, M0 + n
    for i, a in enumerate(m.actions, ma):
        libre = not glob and not X(a)["kpi"]
        for j, k in enumerate(("num", "den", "date", "source"), 7):
            xl.ecrire(mes, i, j, X(a)[k], xl.DATE if k == "date" else None, saisie=libre, centre=k != "source", brut=True, remplissage=None if libre else "F1F3F4")
        if X(a)["kpi"]:  # même valeur que le tableau de bord
            xl.ecrire(mes, i, 11, "ND" if X(a)["valeur"] is None else X(a)["valeur"], xl.PCT, centre=True, gras=True, remplissage="F1F3F4")
        elif not glob:
            xl.valider(mes, f"G{i}:H{i}", "decimal", 0, None, "Nombre positif ou nul.", "greaterThanOrEqual")
            xl.valider(mes, f"I{i}", "date", "DATE(2026,12,1)", "DATE(2035,12,31)", "Date au format jj/mm/aaaa.")
    for t, c in (("Réalisée", "DDEFD9"), ("En cours", "FFF0C2"), ("ND", "E3E8EA")):
        xl.regle(mes, f"L{ma}:L{mb}", f'L{ma}="{t}"', c)
    for i, (t, x) in enumerate((("Actions réalisées", "Réalisée"), ("Actions en cours", "En cours"), ("Actions sans mesure", "ND")), mb + 2):
        xl.ecrire(mes, i, 2, t, gras=True)
        xl.ecrire(mes, i, 3, f'=COUNTIF(L{ma}:L{mb},"{x}")', "0", centre=True, gras=True)
    xl.finir(mes, M0, 2, f"A{M0}:M{mb}", pages_large=2, col_repetees="A:B")

    # ------------------------------------------------------------------ cadre logique
    cad, r = xl.feuille(wb, "Cadre_logique", "Cadre logique du plan",
                        ["Méthode : séance 5, diapositives 20 à 22, et séance 6, diapositives 7 à 11. Chaque résultat correspond à une recommandation."], [17, 54, 38, 42, 52], "gris", 5)
    lg = [("Objectif global", "Offrir des infrastructures disponibles, entretenues et sûres, et pouvoir le démontrer.", "K01, K04", "Scoring RNAQES mis à jour", "La direction approuve le plan et alloue les moyens après étude."),
          ("Objectif spécifique", objectif(m), "K01, K02, K03", "Registre des preuves ; classeur de scoring", "Les services détenteurs donnent accès aux pièces.")]
    hyp = {"REC-01": "Les organismes de contrôle sont disponibles dans les délais.", "REC-02": "Les effectifs et les plans sont tenus à jour.", "REC-03": "Un essai peut se faire hors période de cours.", "REC-04": "Des surfaces peuvent être libérées ou partagées.",
           "REC-05": "Les besoins peuvent être recensés sans donnée nominative.", "REC-06": "Les usagers concernés participent au diagnostic.", "REC-07": "Un point d’entrée unique est désigné.", "REC-08": "Un référent HSE est désigné.", "REC-09": "Un correspondant est désigné dans chaque service."}
    for x in m.recos:
        ks = list(dict.fromkeys(k for a in x["actions"] for k in m.ax[a]["kpi"]))
        lg.append((f"Résultat {x['id']}", x["resultat"], ", ".join(ks), " ; ".join(m.ax[a]["cloture"] for a in x["actions"][:2]), hyp[x["id"]]))
    xl.tableau(cad, r, [("Niveau", lambda x, _: x[0], {"gras": True}), ("Énoncé", lambda x, _: x[1]), ("Indicateurs", lambda x, _: x[2]), ("Sources de vérification", lambda x, _: x[3]), ("Hypothèse à surveiller", lambda x, _: x[4])], lg)
    q = r + len(lg) + 2
    xl.entete(cad, q, ["Résultat", "Activités correspondantes", "Pilotes proposés", "Délai", "Champs"])
    for i, x in enumerate(m.recos, q + 1):
        acts = [m.ax[a] for a in x["actions"]]
        for j, y in enumerate((x["id"], "\n".join(f"{a['id']} : {a['intitule']}" for a in acts), "\n".join(dict.fromkeys(a["pilote"] for a in acts)), "\n".join(f"{a['id']} : {a['delai']}" for a in acts), ", ".join(x["champs"])), 1):
            xl.ecrire(cad, i, j, y, gras=j == 1)
    xl.finir(cad, r)
    xl.ajuster(cad, r + 1)

    tracabilite(wb, m)

    ordre = ["PAC", "Étapes", "Calendrier", F_MES, "Suivi_PDCA", "Paramètres", "Cadre_logique", "Traçabilité"]
    feuilles = [("PAC", f"{n} actions : cause, résultat, étapes, pilote proposé, délai, mesure, preuve de clôture."), ("Étapes", "Étapes détaillées, action par action."),
                ("Calendrier", "Vue de T0 à T0 + 12 mois, en quinzaines."), (F_MES, "Copie de lecture : ce qui prouve qu’une action est faite." if glob else "À remplir : ce qui est fait sur ce qui est attendu, avec une pièce source."), ("Suivi_PDCA", "À remplir : réalisé, écart, raison et correctif."), ("Paramètres", "Date T0 du plan."),
                ("Cadre_logique", "Objectifs, résultats, indicateurs, vérifications et hypothèses."), ("Traçabilité", "Chaîne complète, de la preuve à la preuve de clôture.")]
    if glob:
        ds, r = xl.feuille(wb, "Décisions_en_suspens", "Décisions nécessaires avant l’approbation du plan",
                           ["Ces points bloquent la validation du processus ou le lancement d’une action. Ils se tranchent en séance commune, avec les acteurs."], [9, 10, 40, 48, 40, 34, 26, 14], "accent", 6)
        s.declarer(cle, "Décisions_en_suspens", C_DS, "N°")
        vv = lambda c: lambda d, _: s.valeur(cle, "Décisions_en_suspens", d["id"], c)
        xl.tableau(ds, r, [("N°", "id", {"gras": True}), ("Étape", "etape", {"centre": True}), ("Point à trancher", "sujet", {"gras": True}), ("Proposition de notre équipe", "proposition"), ("Autorité à consulter", "qui"),
                           ("Décision prise", vv("Décision prise"), sa), ("Prise par", vv("Prise par"), sa), ("Date", vv("Date"), dt)], m.proc["decisions_en_suspens"])
        xl.finir(ds, r, 1)
        ordre.insert(1, "Décisions_en_suspens")
        feuilles.insert(1, ("Décisions_en_suspens", f"{len(m.proc['decisions_en_suspens'])} points à trancher en séance commune."))
    wb._sheets = [wb[x] for x in ordre]
    objet = ("Réunir en un seul plan les actions des deux équipes pour le domaine I." if glob else "Proposer des actions reliées aux écarts, aux risques et aux indicateurs du domaine I.")
    statuts = m.statuts_communs() if glob else ["Plan proposé par notre équipe, non approuvé. Pilotes et délais à confirmer."]
    if glob:
        statuts = [*statuts, f"Socle actuel : les {lettres(n)} actions de notre équipe, avec les mêmes identifiants."]
    xl.lisez_moi(wb, "Plan d’actions global du domaine I" if glob else "Plan d’actions correctives de l’équipe", objet, statuts, feuilles,
                 ["Lisez d’abord les actions P1, puis les vérifications qui conditionnent les travaux.", "Après l’approbation du plan, saisissez T0 dans Paramètres : les dates apparaissent partout.",
                  "Chaque trimestre, remplissez Suivi_PDCA et comparez prévu et réalisé." if not glob else "En séance 2, remplissez les colonnes jaunes de PAC et les décisions en suspens.", "Une action se ferme quand sa mesure atteint la cible, avec sa preuve de clôture, puis avec la vérification de son efficacité."],
                 exemple=(["N°", "Début réel", "Fin réelle", "Avancement", "Raison de l’écart", "Correctif décidé", "Phase"], ["PAC-14", "01/02/2027", "22/03/2027", "100 %", "Point d’entrée désigné avec retard", "Relance des services chaque lundi", "Vérifier"]))
    return wb


if __name__ == "__main__":
    from office import en_parallele
    from saisies import Saisies
    s, m = Saisies(), Modele()
    t = [(generer(m, s, c), FICHIERS[c]) for c in ("pac", "pac_global")]
    en_parallele(xl.enregistrer, t)
    print("écrits :", *(p for _, p in t))
