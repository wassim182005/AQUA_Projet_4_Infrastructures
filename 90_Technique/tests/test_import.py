# -*- coding: utf-8 -*-
"""Import de la contribution partenaire, sur une copie isolée du projet et avec des données fictives."""
from __future__ import annotations

import json
import shutil
import sys
from datetime import date, datetime

import openpyxl

import copie as cp
from outils import AUJ, Bilan, jour

T = Bilan("Import partenaire")
P = cp.creer("import")
CONTRIB = P / "02_Consolidation" / "03_Enquete_et_validation" / "Contributions_partenaire"
CONF = P / "02_Consolidation" / "01_Seance_1" / "Confrontation_et_matrice_globale.xlsx"
DON = P / "90_Technique" / "donnees"
MODELE = CONTRIB / "Modele_contribution_partenaire.xlsx"
CAT = "Rapport officiel"


def octets() -> tuple:
    """État des fichiers à ne pas modifier ; saisies.json n'existe pas encore juste après un clonage."""
    return tuple(x.read_bytes() if x.exists() else None for x in (CONF, DON / "saisies.json", DON / "manifeste.json"))


def remplir(nom: str, version="V1", n=73, modif=None, vide=(), date_c=None, **f) -> str:
    wb = openpyxl.load_workbook(MODELE)
    ws = wb["Équipe_partenaire"]
    val = {"Nom": "Équipe fictive B", "Membres": "Fictif Un ; Fictif Deux", "Date": date_c or jour(6), "Version": version, "Démarche": "Visite fictive", **f}
    for r in range(1, 15):
        for k, v in val.items():
            if str(ws.cell(r, 1).value or "").startswith(k):
                ws.cell(r, 2).value = v
    ws = wb["Preuves"]
    t = next(r for r in range(1, 12) if ws.cell(r, 1).value == "Code de preuve")
    for i in range(n):
        for j, v in enumerate((i % 6, CAT, f"Constat fictif {i}", "Compte rendu fictif"), 4):
            ws.cell(t + 1 + i, j).value = v
    for r in vide:
        for j in range(4, 8):
            ws.cell(t + 1 + r, j).value = None
    we = wb["Processus"]
    te = next(r for r in range(1, 12) if we.cell(r, 1).value == "Étape")
    we.cell(te + 1, 3).value, we.cell(te + 1, 4).value = "Observation fictive E1", "Correction fictive E1"
    wc = wb["Critères"]
    tc = next(r for r in range(1, 12) if wc.cell(r, 1).value == "Critère")
    wc.cell(tc + 1, 3).value = "Partiel"
    if modif:
        modif(wb, t, tc, te)
    wb.save(CONTRIB / nom)
    return nom


def refuse(titre: str, nom: str, motif: str) -> None:
    a = octets()
    code, out = cp.lancer(P, "integrer_partenaire.py", nom)
    T(f"{titre} : refusée", (code, motif in out), (3, True))
    if motif not in out:
        print(out[-600:])
    T(f"{titre} : aucun fichier modifié", octets() == a)


def lire() -> dict:
    wb = openpyxl.load_workbook(CONF, data_only=True)
    c = wb["Confrontation"]
    t = {x.value: x.column for x in c[6]}
    return {"statuts": [c.cell(r, t["Statut"]).value for r in range(7, 80)], "I7": c["I7"].value, "I8": c["I8"].value, "E36": wb["Bilan"]["E36"].value, "etat": wb["Lisez-moi"], "E1": [x.value for x in wb["Processus_partenaire"][next(r for r in range(1, 12) if wb["Processus_partenaire"].cell(r, 1).value == "E1")]][3:5],
            "titre": next(str(x[1].value).replace("\u00a0", " ") for x in wb["Lisez-moi"].iter_rows(max_row=8) if x[0].value == "Statut")}


def saisir(**cel) -> None:
    from office import excel, _abs, _ouvrir

    def t(app):
        wb = _ouvrir(app, CONF, False)
        for c, v in cel.items():
            wb.Worksheets("Confrontation").Range(c.replace("_", ":")).Value = v
        app.CalculateFull()
        wb.Save()
        wb.Close(False)
    excel(t)


def doublon(wb, t, tc, te):
    wb["Preuves"].cell(t + 2, 1).value = "I1111"


def note9(wb, t, tc, te):
    wb["Preuves"].cell(t + 2, 4).value = 9


def main() -> None:
    from regles import serie
    # refus : rien n'est écrit
    refuse("modèle vide", MODELE.name, "ne se remplit pas directement")
    refuse("modèle vide renommé", shutil.copy2(MODELE, CONTRIB / "Vide.xlsx").name, "équipe partenaire non identifiée")
    refuse("identifiant en double", remplir("Doublon.xlsx", modif=doublon), "identifiant en double : I1111")
    refuse("note hors échelle", remplir("Note9.xlsx", modif=note9), "hors de l’échelle")
    refuse("critère manquant", remplir("Critere.xlsx", modif=lambda wb, t, tc, te: wb["Critères"].delete_rows(tc + 3)), "Critères : identifiant manquant")
    refuse("étape inconnue", remplir("Etape.xlsx", modif=lambda wb, t, tc, te: setattr(wb["Processus"].cell(te + 2, 1), "value", "E9")), "Processus : identifiant inconnu : E9")
    refuse("sans version", remplir("SansVersion.xlsx", Version=None), "version du document à préciser")
    refuse("membre de notre équipe", remplir("Nous.xlsx", Membres="Bouba Yacine"), "appartient à notre équipe")

    # contribution partielle : dite partielle, avant et après la relecture
    code, out = cp.lancer(P, "integrer_partenaire.py", remplir("Partielle.xlsx", n=13))
    x = lire()
    T("partielle importée, non relue", (code, "contribution non relue" in x["titre"], x["E36"]), (0, True, "Indéterminé (0/73)"))
    T("observation sur le processus reportée", x["E1"], ["Observation fictive E1", "Correction fictive E1"])
    T("relecture par une personne extérieure refusée", cp.lancer(P, "integrer_partenaire.py", "--confirmer", "Inconnu Total")[0], 3)
    code, out = cp.lancer(P, "integrer_partenaire.py", "--confirmer", "Bouba Yacine")
    T("partielle après --confirmer", (code, "partielle : 13" in out, "partielle : 13" in lire()["titre"]), (0, True, True))
    refuse("même version, autre contenu", remplir("Partielle_bis.xlsx", n=20), "déjà enregistrée avec un autre contenu")

    # 13 décisions saisies dans Excel, enregistrées, puis nouvelle version avec une cellule vidée
    d = serie(date.today())
    saisir(Q7_Q19="Motif fictif", R7_R19="Les deux équipes fictives", S7_S19=d, T7_T19=0, U7_U19=CAT, Y7_Y19=tuple((i % 6,) for i in range(13)))
    code, out = cp.lancer(P, "integrer_partenaire.py", "--confirmer", "Bouba Yacine")
    x = lire()
    T("treize décisions recevables", (code, x["statuts"].count("Décidée"), x["E36"]), (0, 13, "Indéterminé (13/73)"))
    code, out = cp.lancer(P, "integrer_partenaire.py", remplir("Complete.xlsx", version="V2", n=73, vide=[0], date_c=jour(1)))
    x = lire()
    T("nouvelle version : cellule vidée non remplie par l’ancienne", (code, x["I7"], x["I8"]), (0, None, 1))
    T("nouvelle version : aucune décision conservée d’office", x["statuts"].count("Décidée"), 0)
    h = list((DON / "historique_partenaire").glob("*.json"))
    T("ancienne version conservée", (len(h), json.loads(h[0].read_text(encoding="utf-8"))["valeurs"]["Confrontation"]["I1111"]["Note partenaire"]), (1, 0))
    syn = (CONTRIB / "Synthese_Complete.md").read_text(encoding="utf-8")
    T("valeur retirée signalée", "I1111, note partenaire : 0 → vide" in syn and "Décisions communes à reprendre : 13" in syn)
    cp.lancer(P, "integrer_partenaire.py", "--confirmer", "Bouba Yacine")
    x = lire()
    T("après relecture de la V2 : 72 lignes, décisions à reprendre", ("72 codes" in x["titre"], x["statuts"].count("Décidée"), x["statuts"].count("Décision à reprendre : une donnée a changé")), (True, 0, 12))


if __name__ == "__main__":
    try:
        main()
    finally:
        cp.supprimer(P)
    sys.exit(T.fin())
