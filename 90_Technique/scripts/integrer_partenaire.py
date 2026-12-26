# -*- coding: utf-8 -*-
"""Reporte dans la confrontation la contribution de l'équipe partenaire, puis enregistre sa relecture.

Usage : python scripts/integrer_partenaire.py "Contribution.xlsx"          (nom ou chemin du modèle rempli)
        python scripts/integrer_partenaire.py --confirmer "Nom Prénom"     (membre de notre équipe qui a relu)

Une contribution refusée ne modifie aucun fichier. Une nouvelle version remplace entièrement l'ancienne : les
valeurs précédentes sont conservées dans donnees/historique_partenaire/ et les décisions prises sont à reprendre.
"""
from __future__ import annotations

import copy
import sys
from datetime import date, datetime
from pathlib import Path

import openpyxl

import g_confrontation
import partenaire as pt
import regles as g
import xl
from commun import CONTRIB, DONNEES, FICHIERS, MODELE_PARTENAIRE, ecrire_json, nb
from modele import Modele
from saisies import Manifeste, Saisies, _vers_json

F = "confrontation"
HISTORIQUE = DONNEES / "historique_partenaire"


def _table(wb, feuille: str, cle: str, attendus: list[str], err: list[str]) -> list[tuple[str, dict]]:
    """Lignes de la feuille, dans l'ordre. Les doublons, manques et identifiants inconnus sont signalés avant tout regroupement."""
    if feuille not in wb.sheetnames:
        err.append(f"feuille « {feuille} » absente")
        return []
    ws = wb[feuille]
    for r in range(1, 12):
        tete = [g.norme(ws.cell(r, c).value) for c in range(1, ws.max_column + 1)]
        if cle in tete:
            break
    else:
        err.append(f"{feuille} : colonne « {cle} » introuvable")
        return []
    j, lignes = tete.index(cle), []
    for l in ws.iter_rows(min_row=r + 1, values_only=True):
        if g.norme(l[j]):
            lignes.append((g.norme(l[j]), dict(zip(tete, l))))
        elif any(g.norme(x) for x in l):
            err.append(f"{feuille} : une ligne remplie n’a pas d’identifiant")
    ids = [k for k, _ in lignes]
    for nom, x in (("en double", sorted({k for k in ids if ids.count(k) > 1})), ("inconnu", [k for k in dict.fromkeys(ids) if k not in attendus]), ("manquant", [k for k in attendus if k not in ids])):
        if x:
            err.append(f"{feuille} : identifiant {nom} : {', '.join(x)}")
    return lignes


def lire(source: Path, m: Modele) -> dict:
    """Lit et contrôle toute la contribution. Lève ValueError sans rien écrire si elle n'est pas exploitable."""
    wb = openpyxl.load_workbook(source, data_only=True, read_only=False)
    err: list[str] = []
    fic = _table(wb, "Équipe_partenaire", "Rubrique", [g.norme(x) for x in pt.FICHE], err)
    pre = _table(wb, "Preuves", "Code de preuve", m.codes, err)
    cri = _table(wb, "Critères", "Critère", m.criteres, err)
    eta = _table(wb, "Processus", "Étape", [e["id"] for e in m.proc["etapes"]], err)
    wb.close()
    if err:
        raise ValueError(_refus(err))
    fic = {k: fic_[1].get("Valeur") for k, fic_ in zip(pt.FICHE, sorted(fic, key=lambda x: [g.norme(y) for y in pt.FICHE].index(x[0])))}
    motif = pt.fiche({k: {"Valeur": v} for k, v in {**fic, pt.RELU: "Relecture simulée", pt.DATE_R: date.today()}.items()})
    if motif:
        err.append("Équipe_partenaire : " + motif)
    nous = {frozenset(g.norme(f"{x['nom']} {x['prenom']}").casefold().split()) for x in m.par["equipe"]}
    for x in str(fic[pt.MEMBRES] or "").split(";"):
        if frozenset(g.norme(x).casefold().split()) in nous:
            err.append(f"Équipe_partenaire : {g.norme(x)} appartient à notre équipe")
    for c, x in pre:
        n, k = x.get("Note partenaire"), x.get("Catégorie partenaire")
        if g.norme(n) and not g.nombre_ok(n):
            err.append(f"{c} : note {n!r} hors de l’échelle 0 à 5")
        if g.norme(k) and g.liste_ok(k, m.poids) is None:
            err.append(f"{c} : catégorie inconnue « {k} »")
    err += [f"{c} : lecture inconnue « {x['Lecture partenaire']} »" for c, x in cri if g.norme(x.get("Lecture partenaire")) and g.liste_ok(x["Lecture partenaire"], pt.LECTURES) is None]
    if err:
        raise ValueError(_refus(err))
    if not any(g.norme(x.get(c)) for _, x in pre for c in pt.C_PART) and not any(g.norme(x.get(c)) for _, x in eta for c in ("Ce que vous avez observé", "Correction proposée")) and not any(g.norme(x.get("Lecture partenaire")) for _, x in cri):
        raise ValueError(_refus(["aucune note, aucune lecture et aucune remarque : le modèle est vide"]))
    j = lambda v: _vers_json(v) if g.norme(v) else None
    return {"fiche": {k: j(v) for k, v in fic.items()}, "preuves": {c: {k: j(x.get(k)) for k in pt.C_PART} for c, x in pre},
            "criteres": {c: j(x.get("Lecture partenaire")) for c, x in cri},
            "etapes": {c: {pt.C_PRO[0]: j(x.get("Ce que vous avez observé")), pt.C_PRO[1]: j(x.get("Correction proposée"))} for c, x in eta}}


def _refus(err: list[str]) -> str:
    return "Contribution refusée, aucun fichier n’a été modifié :\n  " + "\n  ".join(err)


def actuelle(v: dict) -> dict:
    """Valeurs partenaire déjà présentes dans la confrontation."""
    t = lambda f: v.get(f) or {}
    return {"fiche": {k: t("Équipe_partenaire").get(k, {}).get("Valeur") for k in pt.FICHE}, "preuves": {c: {k: x.get(k) for k in pt.C_PART} for c, x in t("Confrontation").items() if any(x.get(k) is not None for k in pt.C_PART)},
            "criteres": {c: x["Lecture partenaire"] for c, x in t("Matrice_globale").items() if x.get("Lecture partenaire") is not None},
            "etapes": {c: {k: x.get(k) for k in pt.C_PRO[:2]} for c, x in t("Processus_partenaire").items() if any(x.get(k) is not None for k in pt.C_PRO[:2])}}


def _relire(m: Modele) -> Saisies:
    s = Saisies()
    g_confrontation.generer(m, s)  # déclare les cellules de saisie
    s.recolter(F, FICHIERS[F])
    if s.erreurs:
        raise ValueError("Confrontation à corriger avant l’import :\n  " + "\n  ".join(s.erreurs))
    m.lier(s)
    pt.enregistrer(m, s)
    return s


def _ecrire(m: Modele, s: Saisies) -> None:
    """Le classeur est produit à part puis remplacé ; les saisies ne sont enregistrées qu'ensuite."""
    man = Manifeste()
    m.lier(s)
    p = man.destination(FICHIERS[F], remplacer=True)
    xl.enregistrer(g_confrontation.generer(m, s), p)
    s.sauver()
    man.enregistrer(p)
    man.sauver()


def importer(source: Path) -> int:
    m = Modele()
    if source.resolve() == MODELE_PARTENAIRE.resolve():
        raise ValueError("Le modèle vide ne se remplit pas directement : enregistrez-le sous un nouveau nom.")
    n = lire(source, m)
    s = _relire(m)
    v = s.valeurs.setdefault(F, {})
    a = actuelle(v)
    norm = lambda x: g.norme(x).casefold()
    plein = lambda d: {c: x for c, x in d.items() if (any(y is not None for y in x.values()) if isinstance(x, dict) else x is not None)}
    memes = all(plein(a[k]) == plein(n[k]) for k in ("preuves", "criteres", "etapes"))
    avant = bool(plein(a["preuves"]) or plein(a["criteres"]) or plein(a["etapes"]))
    if avant and norm(a["fiche"].get(pt.VERSION)) == norm(n["fiche"][pt.VERSION]):
        if memes and {k: norm(x) for k, x in a["fiche"].items()} == {k: norm(x) for k, x in n["fiche"].items()}:
            print("Cette version est déjà intégrée : rien n’a changé.")
            return 0
        raise ValueError(_refus([f"la version « {n['fiche'][pt.VERSION]} » est déjà enregistrée avec un autre contenu. Demandez une nouvelle référence de version à l’équipe partenaire."]))
    changes, efface = [], []
    for c in m.codes:
        for k in pt.C_PART:
            x, y = a["preuves"].get(c, {}).get(k), n["preuves"][c][k]
            if x is not None and x != y:
                (efface if y is None else changes).append(f"{c}, {k.lower()} : {x} → {'vide' if y is None else y}")
    if avant:
        ecrire_json(HISTORIQUE / f"{datetime.now():%Y-%m-%d_%Hh%M%S}.json", {"remplacee_par": source.name, "valeurs": copy.deepcopy(v)})

    # remplacement complet : aucune valeur de l'ancienne version ne subsiste à côté de la nouvelle
    def poser(feuille: str, cle: str, valeurs: dict) -> None:
        d = v.setdefault(feuille, {}).setdefault(cle, {})
        for k, x in valeurs.items():
            if x is None:
                d.pop(k, None)
            else:
                d[k] = x
        if not d:
            v[feuille].pop(cle)

    for c, x in n["preuves"].items():
        poser("Confrontation", c, {**x, pt.C_VERS: n["fiche"][pt.VERSION] if any(y is not None for y in x.values()) else None, pt.C_SCR[0]: None, pt.C_SCR[1]: None})
    for c, x in n["criteres"].items():
        poser("Matrice_globale", c, {"Lecture partenaire": x})
    for c, x in n["etapes"].items():
        poser("Processus_partenaire", c, x)
    for k, x in n["fiche"].items():
        poser("Équipe_partenaire", k, {"Valeur": x})
    for k in (pt.RELU, pt.DATE_R):  # une nouvelle version n'est jamais réputée relue
        poser("Équipe_partenaire", k, {"Valeur": None})
    dec_avant = m.part["decidees"]
    _ecrire(m, s)
    syn = CONTRIB / f"Synthese_{source.stem}.md"
    syn.write_text(synthese(m, n, source, changes, efface, dec_avant), encoding="utf-8", newline="\n")
    e = m.part
    print(f"{e['recues']} codes renseignés sur 73, {e['divergences']} notes différentes, {len(changes)} valeur(s) remplacée(s), {len(efface)} valeur(s) retirée(s). Synthèse : {syn.name}")
    print('Relisez la contribution, puis lancez : integrer_partenaire.py --confirmer "Nom Prénom"')
    return 0


def synthese(m: Modele, n: dict, source: Path, changes: list[str], efface: list[str], dec_avant: int) -> str:
    e = m.part
    f = lambda x: nb(float(x), 0) if float(x) == int(x) else nb(float(x), 1)
    div = [(c, m.notre[c]["note"], x["note"]) for c, x in e["lignes"].items() if x["ecart"]]
    cat = [(c, m.notre[c]["categorie"], x["categorie"]) for c, x in e["lignes"].items() if x["categorie"] and x["categorie"] != m.notre[c]["categorie"]]
    inc = [(c, x["manque"]) for c, x in e["lignes"].items() if x["recue"] and x["manque"]]
    rem = [(k, x["observation"], x["correction"]) for k, x in e["etapes"].items() if x["observation"] or x["correction"]]
    t = lambda titre, tete, lignes: f"## {titre}\n\n| {' | '.join(tete)} |\n|{'---|' * len(tete)}\n" + "\n".join("| " + " | ".join(str(y or "—").replace("\n", " ").replace("|", "/") for y in l) + " |" for l in lignes) + "\n\n" if lignes else ""
    liste = lambda titre, x: f"## {titre}\n\n" + "\n".join(f"- {y}" for y in x) + "\n\n" if x else ""
    couverture = "complète" if e["recues"] == 73 and not inc else f"partielle, {e['recues'] - len(inc)} lignes complètes sur 73"
    return (f"# Contribution de l’équipe partenaire : synthèse de l’import\n\nFichier lu : {source.name}. Version : {n['fiche'][pt.VERSION]}. Import du {datetime.now():%d/%m/%Y}.\n\n"
            f"- Couverture : {couverture}.\n- Codes renseignés : {e['recues']} sur 73.\n- Notes identiques : {e['identiques']}. Une note identique reste à confirmer par la preuve.\n- Notes différentes : {e['divergences']}.\n- Étapes commentées : {len(rem)} sur {len(m.proc['etapes'])}.\n"
            + (f"- Décisions communes à reprendre : {dec_avant}, car elles portaient sur la version précédente.\n" if dec_avant else "") + "\n"
            + t("Lignes à compléter", ["Code", "Élément manquant"], inc) + t("Notes à trancher", ["Code", "Notre note", "Note partenaire"], [(c, a, f(b)) for c, a, b in div])
            + t("Catégories à trancher", ["Code", "Notre catégorie", "Catégorie partenaire"], cat) + t("Remarques sur le processus", ["Étape", "Observation", "Correction proposée"], rem)
            + liste("Valeurs remplacées par la nouvelle version", changes) + liste("Valeurs retirées par la nouvelle version", efface)
            + "Aucune note n’a été retenue automatiquement. Chaque décision se saisit dans Confrontation_et_matrice_globale.xlsx, après la relecture de la contribution.\n")


def confirmer(nom: str) -> int:
    m = Modele()
    membre = next((f"{x['nom']} {x['prenom']}" for x in m.par["equipe"] if set(g.norme(f"{x['nom']} {x['prenom']}").casefold().split()) == set(g.norme(nom).casefold().split())), None)
    if membre is None:
        print("Indiquez le nom et le prénom du membre de notre équipe qui a relu la contribution.")
        return 3
    s = _relire(m)
    v = s.valeurs.setdefault(F, {})
    if not any(x["recue"] for x in m.part["lignes"].values()):
        print("Aucune ligne partenaire n’est présente dans la confrontation : la relecture ne peut pas être enregistrée.")
        return 3
    fic = v.setdefault("Équipe_partenaire", {})
    fic[pt.RELU], fic[pt.DATE_R] = {"Valeur": membre}, {"Valeur": {"date": date.today().isoformat()}}
    motif = pt.fiche({k: {"Valeur": s.valeur(F, "Équipe_partenaire", k, "Valeur")} for k in pt.FICHE_TOUT})
    if motif:
        print(f"Relecture non enregistrée : {motif}.")
        return 3
    for x in v.get("Confrontation", {}).values():  # la relecture porte sur le contenu présent aujourd'hui
        x.pop(pt.C_SCR[0], None), x.pop(pt.C_SCR[1], None)
    pt.enregistrer(m, s)
    _ecrire(m, s)
    print(f"Relecture enregistrée. {m.part['libelle']}. Lancez generer_tout.py.")
    return 0


def main(args: list[str]) -> int:
    if len(args) == 2 and args[0] == "--confirmer":
        return confirmer(args[1])
    if len(args) != 1 or args[0].startswith("--"):
        print(__doc__)
        return 2
    src = Path(args[0])
    src = src if src.exists() else CONTRIB / args[0]
    if not src.exists():
        print(f"Fichier introuvable : {src}")
        return 2
    try:
        return importer(src)
    except (ValueError, KeyError) as e:
        print(e)
        return 3


if __name__ == "__main__":
    sys.exit(main(sys.argv[1:]))
