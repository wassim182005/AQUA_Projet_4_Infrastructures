# -*- coding: utf-8 -*-
"""Séance 2 : fiches de processus (identité, responsabilités, sept fiches d'activité, interactions, cas, décisions en suspens)."""
from __future__ import annotations

import blocs as b
import d_sipoc
from blocs import lettres
from commun import COUL, FICHIERS, TRAVAIL
from dx import ETAT_COUL, Doc
from modele import Modele

FIG = TRAVAIL / "figures"


def tab_roles(d: Doc, m: Modele, signet="t_roles") -> None:
    d.tableau([("Rôle", "nom", 4.6, {"gras": True}), ("Mission dans le processus", "mission", 7.6), ("Statut du rôle", "statut", 4.8)], m.proc["roles"], "Acteurs du processus et statut de leur rôle", signet, statut_fond=False)


def tab_raci(d: Doc, m: Modele, signet="t_raci") -> None:
    r = m.proc["raci"]
    noms = {"DEM": "Usagers", "ENT": "Point d’entrée", "INF": "Resp. infra.", "SG": "Secrétariat général", "INT": "Intervenants", "HSE": "Référent HSE"}
    et = {e["id"]: e["nom"] for e in m.proc["etapes"]}
    f = lambda k: lambda x: "clair" if "A" in r["lignes"][x][k] else ("accent_clair" if r["lignes"][x][k] == "R" else None)
    d.tableau([("Étape", lambda x: f"**{x}** {et[x]}", 4.6)] + [(noms[c], (lambda k: lambda x: r["lignes"][x][k] or "—")(k), 2.4 if c == "INT" else 2.0, {"centre": True, "fond": f(k)}) for k, c in enumerate(r["roles"])], list(r["lignes"]), "Répartition des responsabilités proposée", signet, apres=3)
    d.p(r["legende"], "Note")


def tab_voies(d: Doc, m: Modele, signet="t_voies", taille=9) -> None:
    d.tableau([("Voie", lambda v: f"**{v['id']}** · {v['nom']}", 2.9), ("Quand", "quand", 3.6), ("Parcours", "parcours", 4.4), ("Exemple", "exemple", 3.1), ("Règle proposée", "regle", 3.0)], m.proc["voies"], "Trois voies de traitement proposées", signet, taille=taille)


def tab_interactions(d: Doc, m: Modele, signet="t_interactions", avis=True) -> None:
    cols = [("N°", "id", 1.4, {"gras": True}), ("Domaine", lambda x: f"**{x['code']}** · {x['domaine']}", 3.0), ("Reçu par le processus", "recoit", 3.7), ("Fourni par le processus", "fournit", 3.5), ("Question à trancher", "question", 3.9 if avis else 4.8)]
    d.tableau(cols + ([("Avis", lambda x: "En attente", 1.5, {"centre": True})] if avis else []),
              m.proc["interactions_domaines"], "Interactions à valider avec les sept autres domaines", signet)


def tab_suspens(d: Doc, m: Modele, signet="t_suspens", taille=9) -> None:
    d.tableau([("N°", "id", 1.4, {"gras": True}), ("Étape", "etape", 1.3, {"centre": True}), ("Décision à prendre", "sujet", 5.2), ("Proposition de notre équipe", "proposition", 5.4), ("Autorité proposée", "qui", 3.7)], m.proc["decisions_en_suspens"], f"{lettres(len(m.proc['decisions_en_suspens']), True)} décisions en suspens", signet, taille=taille)


def tab_champs_parcours(d: Doc, m: Modele, signet="t_parcours", taille=9) -> None:
    d.tableau([("Champ", lambda x: f"**{x['champ']}** · {m.titre(x['champ'])}", 4.3), ("Déclencheur type", "declencheur", 3.6), ("Voie", "voie", 1.5, {"centre": True}), ("Étapes clés", "etapes", 1.8, {"centre": True}), ("Exemple de parcours", "exemple", 5.8)], m.proc["champs_parcours"],
              "Entrée des cinq champs dans le processus", signet, taille=taille)


def tab_partenaire(d: Doc, m: Modele, signet="t_partenaire", taille=9) -> None:
    """Observations et corrections de la seconde équipe, avec la réponse commune quand elle est recevable."""
    p, et = m.part["etapes"], {e["id"]: e["nom"] for e in m.proc["etapes"]}
    d.tableau([("Étape", lambda x: f"**{x}** {et[x]}", 3.4), ("Observation de l’équipe partenaire", lambda x: p[x]["observation"] or "Aucune", 4.8), ("Correction proposée", lambda x: p[x]["correction"] or "Aucune", 4.2), ("Réponse commune", lambda x: p[x]["reponse"] or "À décider", 4.6)],
              list(et), "Observations de l’équipe partenaire et réponse commune", signet, taille=taille, statut_fond=False)


def tab_cas(d: Doc, m: Modele, signet="t_cas") -> None:
    a, b = m.proc["cas_tests"]
    d.tableau([("Étape", lambda k: a["parcours"][k][0], 1.3, {"centre": True, "gras": True}), (f"Cas A · {a['titre']}", lambda k: a["parcours"][k][1], 8.3), (f"Cas B · {b['titre']}", lambda k: b["parcours"][k][1], 7.4)], list(range(7)), "Deux cas de discussion pour tester le modèle", signet, taille=8.5)


def fiche(d: Doc, m: Modele, e: dict) -> None:
    n = m.etat_etape(e)
    d.titre(f"Fiche {e['id']} : {e['nom'][0].lower() + e['nom'][1:]}", 2)
    d.p(f"**Objectif.** {e['objectif']} **État de l’étape :** {n[0].lower() + n[1:]}.", garder=True, apres=4)
    g = lambda ids, dico, cle: " ; ".join(f"{i} {dico[i][cle]}" for i in ids) or "—"
    d.tableau([("a", lambda x: x[0], 2.9, {"gras": True, "fond": "tres_clair", "couleur": "encre"}), ("b", lambda x: x[1], 5.6), ("c", lambda x: x[2], 2.9, {"gras": True, "fond": "tres_clair", "couleur": "encre"}), ("d", lambda x: x[3], 5.6)],
              [("Déclencheur", e["declencheur"], "Responsable", f"{e['responsable']} ({e['responsable_statut'].lower()})"), ("Information reçue", e["recu"], "Contributeurs", e["contributeurs"]),
               ("Décision", e["decision"], "Destinataire", e["destinataire"]), ("Sortie produite", e["sortie"], "Preuves RNAQES", ", ".join(e["traces"]))], taille=9, tete=False, statut_fond=False, apres=0, bloc=True, colle=True)
    d.tableau([("a", lambda x: x[0], 2.9, {"gras": True, "fond": lambda x: x[2], "couleur": "encre"}), ("b", lambda x: x[1], 14.1)],
              [("Ce qui est rapporté", e["connu"], ETAT_COUL["Rapporté"]), ("Ce qui est incertain", e["incertain"], ETAT_COUL["À vérifier"]), ("Ce qui est proposé", e["propose"], ETAT_COUL["Proposé"]), ("Question à trancher", e["question"], COUL["tres_clair"]),
               ("Risques et mesures", f"{g(e['risques'], m.rx, 'court')}. Indicateurs : {', '.join(e['kpi'])}. Actions : {', '.join(e['actions'])}.", COUL["tres_clair"])], taille=9, tete=False, statut_fond=False, apres=10, bloc=True)


def generer(m: Modele) -> Doc:
    p = m.proc
    i = p["identite"]
    st = m.statuts_communs()
    d = Doc("Fiches de processus", "Séance 2 : fiches du processus unique du domaine I", "Séance 2 · Fiches de processus", " ; ".join(x.split(" — ")[0] for x in st))
    d.couverture("Processus unique du domaine I : identité, activités, responsabilités et interactions", [f"**{x.split(' — ')[0]}** — {x.split(' — ')[1]}" if " — " in x else x for x in st],
                 [("Processus", f"{i['id']}, {i['version']}")], avertissement=None if m.valide and m.part["consolidee"] else ("La seconde équipe et les acteurs n’ont pas encore donné leur avis." if m.part["cle"] == "attendue" else "L’accord des deux équipes et des acteurs n’est pas encore établi.") + " Les décisions en suspens restent visibles dans la dernière section.")

    d.titre("Fiche d’identité du processus", saut=True)
    d.p(f"Un seul processus, **{i['id']}**, couvre les cinq champs du domaine I. Les documents de l’équipe utilisent tous cet identifiant et cet intitulé.")
    d.rubriques([("Intitulé", f"**{i['nom']}**"), ("Finalité", i["finalite"]), ("Début", i["debut"]), ("Fin", i["fin"]), ("Pilote", i["pilote"]), ("Périmètre", i["perimetre"]), ("Hors périmètre", i["hors_perimetre"]),
                 ("Version", i["version"])], 3.4, 10, legende="Identité du processus PROC-INF", signet="t_identite")
    d.p("Le {ref:t_revisions} garde la trace des changements. Un accord des acteurs porte sur une version précise.", garder=True)
    d.tableau([("Version", "version", 2.2, {"gras": True, "centre": True}), ("Date", "date", 3.6), ("Changement", "objet", 11.2)], i["revisions"], "Versions du processus", "t_revisions", statut_fond=False)
    d.p(f"Les fiches distinguent {lettres(len(p['etats']))} états. {b.phrase_etats(m)}. Cette distinction évite de présenter une proposition comme une pratique observée.", garder=True)
    d.tableau([("État", "nom", 2.8, {"gras": True, "fond": lambda x: ETAT_COUL[x["nom"]]}), ("Sens", "sens", 14.2)], list(p["etats"].values()), f"{lettres(len(p['etats']), True)} états possibles pour une étape", "t_etats", statut_fond=False)
    d.titre("Acteurs et responsabilités")
    d.p("Deux acteurs sont déclarés dans l’état d’avancement : le responsable des infrastructures et le secrétaire général. Les autres rôles sont nécessaires au parcours et restent à désigner ou à confirmer ({ref:t_roles}).")
    tab_roles(d, m)
    d.p("Un seul rôle rend compte du résultat à chaque étape, même lorsque plusieurs services interviennent ({ref:t_raci}).", garder=True)
    tab_raci(d, m)
    d.titre("Déroulement et voies")
    d.p("Toutes les demandes entrent par la même étape. La qualification les oriente ensuite vers l’une des trois voies du {ref:t_voies}. Une demande peut changer de voie : une urgence révèle parfois un besoin structurel.")
    tab_voies(d, m)
    d.section(True)
    d.p("Le diagramme en couloirs montre qui agit à chaque étape. Les étiquettes DS signalent les décisions en suspens, détaillées en dernière section.", garder=True)
    d.figure(FIG / "couloirs_ds.png", "Diagramme en couloirs du processus PROC-INF, avec les décisions en suspens", alt_couloirs(m), 25.0, "f_couloirs")

    d.section(False)
    d.titre("Fiches d’activité")
    d.p("Chaque fiche indique ce qui est rapporté, ce qui reste incertain et ce que l’équipe propose. La question à trancher est reprise dans le guide d’entretien.")
    for e in p["etapes"]:
        fiche(d, m, e)

    d.titre("Entrée des champs et interactions à valider")
    d.p("Les cinq champs utilisent le même parcours avec des déclencheurs différents ({ref:t_parcours}).", garder=True)
    tab_champs_parcours(d, m)
    d.p("Le processus échange avec d’autres domaines. Six interactions sont proposées et une septième reste à étudier ({ref:t_interactions}). Aucune n’a encore été confirmée. Le fichier P6 de l’exercice précédent a servi de piste ; il ne prouve pas les échanges actuels.")
    tab_interactions(d, m)
    d.p("Pour valider une interaction, le domaine concerné confirme trois éléments : l’information échangée, la personne qui l’envoie et celle qui la reçoit.")
    d.titre("Essai du processus sur deux cas")
    a, c = p["cas_tests"]
    d.p("Ces deux cas sont fictifs : aucun incident et aucun programme ne sont documentés. Ils servent à éprouver le modèle avec les acteurs.", garder=True)
    tab_cas(d, m)
    d.puces([f"**Cas A.** {a['revele']}", f"**Cas B.** {c['revele']}"])
    d.titre("Décisions en suspens et contribution partenaire")
    d.p("Le processus ne pourra pas être validé tant que ces décisions ne sont pas prises ({ref:t_suspens}). Les deux premières à régler sont DS-01 et DS-05 : sans point d’entrée ni référent HSE, plusieurs responsabilités restent vacantes.")
    tab_suspens(d, m, taille=8.5)
    if any(x["observation"] or x["correction"] for x in m.part["etapes"].values()):
        d.p("L’équipe partenaire a transmis des observations sur les étapes ({ref:t_partenaire}). Une observation sans réponse commune reste ouverte.", garder=True)
        tab_partenaire(d, m)
    else:
        d.encadre("Contribution de l’équipe partenaire", ["Aucune observation reçue à ce jour. Les différences seront inscrites ligne par ligne, avec la décision commune et son motif."], "accent_clair")
    d.p("La revue suit le protocole et le formulaire du document Revue_du_processus_et_PV.docx. Le statut « validé » exige une version identifiée, une date et une pièce qui trace l’accord.")
    return d


def alt_couloirs(m: Modele) -> str:
    return ("Diagramme en six couloirs : usagers, point d’entrée, secrétariat général, responsable des infrastructures, référent HSE, intervenants. " + " ; ".join(f"{e['id']} {e['court'].lower()} ({m.etat_etape(e)[0].lower() + m.etat_etape(e)[1:]})" for e in m.proc["etapes"])
            + ". Après E2, trois voies : S étude et arbitrage, C courant, U mise en sécurité. Après E5, un résultat non conforme revient à E3. E7 ajuste le programme préventif qui alimente E1.")


def ecrire(m, s=None, sortie=None):
    f = sortie or FICHIERS["fiches_docx"]
    generer(m).enregistrer(f)
    return f


if __name__ == "__main__":
    from office import finaliser_word
    f = ecrire(Modele())
    print(f, finaliser_word([(f, FICHIERS["fiches_pdf"])]), "pages")
