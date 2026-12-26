# -*- coding: utf-8 -*-
"""Protocole de revue du processus et formulaire de compte rendu, à remplir par les personnes habilitées."""
from __future__ import annotations

from docx.shared import Cm, Pt

import d_fiches
from commun import FICHIERS
from dx import ETAT_COUL, Doc
from modele import Modele
from partenaire import empreinte_processus

VIDE = {"fond": "saisie"}
CASE = "☐\u00a0"


def hauteur(t, cm: float, debut: int = 1) -> None:
    """Hauteur minimale des lignes à remplir."""
    from docx.enum.table import WD_ROW_HEIGHT_RULE
    for r in t.rows[debut:]:
        r.height, r.height_rule = Cm(cm), WD_ROW_HEIGHT_RULE.AT_LEAST


def generer(m: Modele, s=None) -> Doc:
    p = m.proc
    i = p["identite"]
    st = m.statuts_communs()
    d = Doc("Revue du processus et compte rendu", "Protocole de revue et formulaire de validation du processus PROC-INF", "Revue du processus · Protocole et compte rendu", "Formulaire à remplir pendant la revue")
    d.p(f"{m.par['module']} · {m.par['projet']}", "Subtitle", apres=4)
    d.p("Revue du processus et compte rendu", "Title", taille=24, apres=4)
    d.p(f"{i['id']} · {i['nom']}", "Subtitle", taille=13, apres=6)
    d.encadre("État du document", [f"**{x.split(' — ')[0]}**" + (f" — {x.split(' — ')[1]}" if " — " in x else "") for x in st] +
              ["Ce fichier est un formulaire vierge ; il ne vaut jamais accord. " + ("Aucune trace de revue ne figure au dossier." if not m.valide else f"Un {m.motif_validation} est enregistré séparément.") + " Les personnes présentes remplissent les cases jaunes et signent elles-mêmes."], "accent_clair")

    d.titre("Protocole de revue")
    d.p("La revue sert à vérifier que le processus décrit bien le travail réel. Elle porte sur les faits, pas sur la qualité des personnes.")
    d.titre("Qui participe", 2)
    d.puces(["Le responsable des infrastructures, pilote proposé du processus.", "Le secrétaire général, pour les arbitrages et les ressources.", "Un représentant du service informatique et un intervenant d’entretien.",
             "Un représentant des usagers et, s’il est désigné, le référent HSE.", "Un membre de chacune des deux équipes d’étudiants ; l’une anime, l’autre prend les notes."])
    d.titre("Avant, pendant et après", 2)
    d.tableau([("Moment", lambda x: f"**{x[0]}**", 2.6), ("Ce que l’on fait", lambda x: x[1], 9.6), ("Résultat", lambda x: x[2], 4.8)],
              [("Avant", "Envoyer la fiche SIPOC, le diagramme en couloirs et les sept questions. Demander un exemple récent de demande traitée, sans donnée nominative.", "Chacun arrive avec un cas réel"),
               ("Ouverture", "Lire la finalité, le début, la fin et le périmètre. Noter l’identifiant et la version examinés.", "Une version unique est discutée"),
               ("Parcours", "Suivre l’exemple réel, étape par étape, et le comparer au diagramme. Distinguer ce qui se fait, ce qui se fait parfois et ce qui n’existe pas.", "Remarques inscrites en section 4"),
               ("Décisions", "Traiter les décisions en suspens et les interactions avec les autres domaines.", "Sections 5 et 6 remplies"),
               ("Clôture", "Relire les corrections et les réserves, puis choisir le statut.", "Section 7 datée et signée"),
               ("Après", "Corriger les documents, augmenter le numéro de version et classer la pièce d’accord.", "Version validée identifiée")], "Déroulement de la revue", "t_deroulement", taille=9.5)
    d.titre("Règles de validation", 2)
    d.puces(["Une validation porte sur une version précise. Toute modification ultérieure du parcours ou des rôles demande une nouvelle revue.",
             "Le silence ou l’absence d’un acteur ne vaut pas accord.", "Une réserve est acceptable si elle désigne un responsable et une date de levée.",
             "Le statut « validé » exige une pièce : compte rendu signé, courriel d’accord ou décision."])
    d.p("Après la revue, l’équipe classe le compte rendu signé, puis renseigne la version, son empreinte, la date, les signataires et le chemin de la pièce d’accord dans les paramètres du projet (REGENERER.md, « Enregistrer la validation du processus »). Les documents portent alors leur statut réel.")

    # ------------------------------------------------------------------ questions
    d.titre("Questions par étape")
    d.p("Ces questions préparent la discussion. Le guide d’entretien (Guide_entretiens_et_verifications.xlsx, feuille Par_activité) en propose d’autres, avec la pièce à demander.")
    d.tableau([("Étape", lambda e: f"**{e['id']}** {e['nom']}", 3.2, {"fond": lambda e: ETAT_COUL[p["etats"][e["etat"]]["nom"]]}), ("État", lambda e: m.etat_etape(e), 2.3), ("Ce que l’équipe sait", "connu", 3.6), ("Ce qu’elle propose", "propose", 3.7), ("Question à trancher", lambda e: f"**{e['question']}**", 4.2)],
              p["etapes"], "Points à discuter pour chaque étape", "t_questions", statut_fond=False)
    if any(x["observation"] or x["correction"] for x in m.part["etapes"].values()):
        d.titre("Observations de l’équipe partenaire", 2)
        d.p("Les acteurs examinent aussi ces observations. Elles viennent du classeur de confrontation.", garder=True)
        d_fiches.tab_partenaire(d, m)
    d.titre("Deux cas pour tester le parcours", 2)
    d.p("Si aucun exemple réel n’est disponible, utiliser les deux cas fictifs des fiches de processus : la salle serveurs (I2312), puis une échéance de maintenance préventive (I5113). Préciser dans le compte rendu qu’il s’agit d’un test et non d’un fait observé.")

    # ------------------------------------------------------------------ formulaire
    d.titre("Compte rendu : identification", saut=True)
    d.p("Cases jaunes : à remplir pendant la revue. Écrire « sans objet » plutôt que laisser une case vide. L’empreinte identifie le contenu exact du processus examiné : elle change dès qu’une étape, un rôle ou une règle est modifié.", "Note")
    t = d.rubriques([("Processus soumis à la revue", f"{i['id']} · version {i['version']}\nEmpreinte : {empreinte_processus()}"), ("Date de la revue", ""), ("Lieu ou modalité", ""), ("Animateur", ""), ("Rédacteur du compte rendu", ""), ("Documents examinés", f"{CASE}Fiche SIPOC   {CASE}Diagramme en couloirs\n{CASE}Fiches de processus   {CASE}Autre :")], 5.2, 10.5, apres=8)
    _jaune(d, t, 1, 1)
    hauteur(t, 0.85, 0)
    d.p("Participants", gras=True, couleur="encre", taille=12, garder=True, apres=4)
    t = d.tableau([("Nom et prénom", lambda x: "", 5.0, VIDE), ("Fonction", lambda x: "", 4.6, VIDE), ("Service ou équipe", lambda x: "", 4.2, VIDE), ("Présent ou excusé", lambda x: "", 3.2, VIDE)], list(range(9)), taille=10, bloc=True)
    hauteur(t, 0.85)
    d.titre("Remarques et corrections par étape")
    t = d.tableau([("Étape", lambda e: f"**{e['id']}** {e['nom']}", 3.6, {"fond": "tres_clair"}), ("Conforme au réel ? (oui, en partie, non)", lambda x: "", 2.8, VIDE), ("Remarque ou exemple cité", lambda x: "", 5.2, VIDE), ("Correction demandée", lambda x: "", 5.4, VIDE)], p["etapes"], taille=10, statut_fond=False, bloc=True)
    hauteur(t, 2.55)
    d.titre("Décisions en suspens", saut=True)
    d.p("La proposition vient de notre équipe. Elle n’engage personne tant que la colonne « Décision » est vide.", "Note")
    t = d.tableau([("N°", "id", 1.4, {"gras": True, "fond": "tres_clair"}), ("Sujet et proposition", lambda x: f"**{x['sujet']}**\n{x['proposition']}", 5.6), ("Décision prise", lambda x: "", 5.0, VIDE), ("Décidée par", lambda x: "", 3.0, VIDE), ("Date", lambda x: "", 2.0, VIDE)], p["decisions_en_suspens"], taille=10, bloc=True)
    hauteur(t, 2.45)
    d.titre("Interactions avec les autres domaines")
    t = d.tableau([("N°", "id", 1.5, {"gras": True, "fond": "tres_clair"}), ("Domaine et échange proposé", lambda x: f"**{x['domaine']}**\n{x['recoit']}", 5.7), ("Confirmée, corrigée ou refusée", lambda x: "", 4.0, VIDE), ("Confirmée par", lambda x: "", 3.8, VIDE), ("Date", lambda x: "", 2.0, VIDE)], p["interactions_domaines"], taille=10, bloc=True)
    hauteur(t, 2.3)
    d.titre("Réserves, statut et accord", saut=True)
    d.p("Réserves", gras=True, couleur="encre", taille=12, garder=True, apres=4)
    t = d.tableau([("N°", lambda x: str(x), 1.2, {"centre": True, "fond": "tres_clair"}), ("Réserve", lambda x: "", 7.4, VIDE), ("Responsable de la levée", lambda x: "", 5.0, VIDE), ("Échéance", lambda x: "", 3.4, VIDE)], [1, 2, 3, 4], taille=10, bloc=True)
    hauteur(t, 1.0)
    d.p("Statut retenu à l’issue de la revue (cocher une seule case)", gras=True, couleur="encre", taille=12, garder=True, apres=4)
    t = d.tableau([("Choix", lambda x: "☐", 1.4, {"centre": True, **VIDE}), ("Statut", lambda x: f"**{x[0]}**", 4.8), ("Conséquence", lambda x: x[1], 10.8)],
                  [("Validé sans réserve", "La version examinée devient la version de référence."), ("Validé avec réserves", "La version est utilisable ; chaque réserve a un responsable et une échéance."),
                   ("À revoir", "Les corrections sont faites, puis une nouvelle revue est organisée."), ("Refusé", "Le parcours ne correspond pas au travail réel ; le motif est inscrit dans les remarques.")], taille=10, bloc=True)
    hauteur(t, 0.7)
    d.p("Pièce qui trace l’accord", gras=True, couleur="encre", taille=12, garder=True, apres=4)
    t = d.rubriques([("Nature de la pièce", f"{CASE}Compte rendu signé   {CASE}Courriel d’accord   {CASE}Décision   {CASE}Autre :"), ("Référence et date", ""), ("Lieu de conservation", ""), ("Version et empreinte citées dans la pièce", "")], 5.6, 10.5, apres=8)
    _jaune(d, t, 1)
    hauteur(t, 0.85, 0)
    d.p("Personnes habilitées à valider", gras=True, couleur="encre", taille=12, garder=True, apres=4)
    t = d.tableau([("Nom et prénom", lambda x: "", 5.0, VIDE), ("Fonction", lambda x: "", 4.6, VIDE), ("Date", lambda x: "", 2.6, VIDE), ("Signature", lambda x: "", 4.8, VIDE)], list(range(4)), taille=10, bloc=True)
    hauteur(t, 1.25)
    return d


def _jaune(d: Doc, t, col: int, debut: int = 0) -> None:
    from dx import ombrer
    for r in t.rows[debut:]:
        ombrer(r.cells[col], "saisie")


def ecrire(m, s=None, sortie=None):
    f = sortie or FICHIERS["pv"]
    generer(m, s).enregistrer(f)
    return f


if __name__ == "__main__":
    from commun import TRAVAIL
    from office import finaliser_word
    f = ecrire(Modele())
    print(f, finaliser_word([(f, TRAVAIL / "rendus" / "pv.pdf")]), "pages")
