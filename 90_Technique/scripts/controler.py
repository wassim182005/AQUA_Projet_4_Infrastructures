# -*- coding: utf-8 -*-
"""Recette : exécute les contrôles et écrit leur résultat réel dans Controles.md.

Usage : python scripts/controler.py                         tous les contrôles, sans modifier les livrables
        python scripts/controler.py --inspecte "Nom Prénom"  enregistre d'abord la relecture visuelle des pages
"""
from __future__ import annotations

import argparse
import hashlib
import html
import re
import sys
import time
import warnings
import zipfile
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from functools import lru_cache
from pathlib import Path

import openpyxl
import pymupdf
from pptx import Presentation

import calcul
import partenaire as pt
import textes
from commun import CONTRIB, DONNEES, FICHIERS, PIECES, PROJET, RACINE, REMISE, SOURCES, SRC_COMMUN, date_fr, ecrire_json, empreinte_code, lire_json, nb, pct, pts, sha256
from modele import CHAMPS, Modele
from office import _abs, _reessayer, en_parallele, essai, verrou
from saisies import Saisies

warnings.simplefilter("ignore")
INI, FIN = DONNEES / "empreintes_sources_initiales.sha256", DONNEES / "empreintes_sources_finales.sha256"
VISUELS = DONNEES / "controles_visuels.json"
RESULTATS = DONNEES / "resultats_controles.json"
ESSAIS = DONNEES / "resultats_essais.json"
SECTIONS = {1: "Sources et livrables", 2: "Codes, notes et noms", 3: "Méthode de calcul", 4: "Classeurs recalculés dans Excel", 5: "Cohérence entre les documents",
            6: "Mise en page et rendus", 7: "Remise commune", 8: "Essais de non-régression"}
XLSX = ["scoring", "registre", "risques", "pac", "confrontation", "pac_global", "guide", "pilotage"]
MD = ["index", "guide_depot", "points", "regenerer"]
A_RELIRE = ["l1_pdf", "sipoc_pdf", "carto_pdf", "risques_pdf", "pac_pdf", "global_pdf", "carto_c_pdf", "fiches_pdf", "pv", "rapport_pdf", "presentation"]
LIGNES: list[tuple[int, str, bool | None, str]] = []
AVANT_APRES = [  # essais du 26 décembre 2026 sur des copies jetables ; les états « après » sont rejoués à chaque contrôle
    ("Registre_preuves.xlsx : seuls Pièces!A6 (I1111) et G6 (2) sont remplis", "Compteurs!G11 et G14 passent de 0 à 1 ; Registre!V6 passe à « Oui »", "Les deux compteurs restent à 0 ; l’entrée affiche ce qui manque"),
    ("Confrontation_et_matrice_globale.xlsx : aucune donnée partenaire, Q7:T79 remplis avec nos notes", "Bilan!B12 = 0 note partenaire, mais Bilan!E36 = 57,86 % comme résultat commun", "0 décision recevable ; score commun indéterminé ; score de notre équipe conservé"),
    ("PAC : PAC-15 et PAC-19 commencent avant la fin de l’action dont elles dépendent", "Débuts à J30 et J60", "Débuts à J45 et J90 ; graphe des dépendances contrôlé à chaque production"),
]


def note(sec: int, nom: str, ok, detail: str = "") -> None:
    LIGNES.append((sec, nom, None if ok is None else bool(ok), detail))


def garde(sec: int, nom: str, f, *a) -> None:
    """Un contrôle interrompu compte comme un échec, avec sa cause."""
    try:
        f(*a)
    except Exception as e:  # noqa: BLE001
        note(sec, nom, False, f"Contrôle interrompu : {type(e).__name__} : {str(e)[:160]}")


def norm(t: str) -> str:
    return re.sub(r"\s+", " ", (t or "").replace("\u00a0", " ").replace("\u202f", " ").replace("\u00ad", "").replace("\u2011", "-")).strip()


def pluriel(n: int, un: str, des: str) -> str:
    return f"{n} {un if n < 2 else des}"


# ------------------------------------------------------------------------------------ lecture
@lru_cache(None)
def classeur(p: Path, valeurs: bool = True):
    return openpyxl.load_workbook(p, data_only=valeurs)


@lru_cache(None)
def texte(p: Path) -> str:
    """Texte complet d'un livrable, notes orales comprises."""
    e = p.suffix.lower()
    if e == ".pdf":
        with pymupdf.open(p) as d:
            return norm(" ".join(x.get_text() for x in d))
    if e == ".docx":
        with zipfile.ZipFile(p) as z:
            xs = [z.read(n).decode("utf-8") for n in z.namelist() if re.match(r"word/(document|header\d*|footer\d*|footnotes)\.xml$", n)]
        return norm(html.unescape(" ".join(re.sub(r"<[^>]+>", "", re.sub(r"</w:p>|<w:tab/>|<w:br/>", " ", re.sub(r"<w:noBreakHyphen/>", "-", re.sub(r"<w:instrText.*?</w:instrText>", "", x, flags=re.S)))) for x in xs)))
    if e == ".pptx":
        with zipfile.ZipFile(p) as z:
            xs = [z.read(n).decode("utf-8") for n in sorted(z.namelist()) if re.match(r"ppt/(slides|notesSlides)/[^/]+\.xml$", n)]
            for n in z.namelist():  # valeurs affichées par les graphiques natifs
                if re.match(r"ppt/charts/chart[^/]*\.xml$", n):
                    xs += [pct(float(v) / (100 if float(v) > 1 else 1)) + "</a:p>" for v in re.findall(r"<c:v>([\d.]+)</c:v>", z.read(n).decode("utf-8"))]
        return norm(html.unescape(" ".join(re.sub(r"<[^>]+>", "", re.sub(r"</a:p>|<a:br/>", " ", x)) for x in xs)))
    if e == ".xlsx":
        return norm(" ".join(str(c) for ws in classeur(p).worksheets for l in ws.iter_rows(values_only=True) for c in l if c is not None))
    return norm(p.read_text(encoding="utf-8"))


def colonne(ws, entete: str) -> tuple[int, int]:
    for l in ws.iter_rows(min_row=1, max_row=12):
        for c in l:
            if c.value == entete:
                return c.row, c.column
    raise ValueError(f"{ws.title} : colonne « {entete} » introuvable")


def table(k: str, feuille: str, cle: str) -> dict[str, dict]:
    ws = classeur(FICHIERS[k])[feuille]
    r, c = colonne(ws, cle)
    tete = [x.value for x in ws[r]]
    return {str(l[c - 1]).strip(): {**dict(zip(tete, l)), "_ligne": i} for i, l in enumerate(ws.iter_rows(min_row=r + 1, values_only=True), r + 1) if l[c - 1]}


# ------------------------------------------------------------------------------------ 1. sources et livrables
def sources() -> None:
    """Recalcule l'empreinte des sources et enregistre l'inventaire final."""
    if not (SOURCES and SOURCES.exists()):
        note(1, "Sources inchangées", None, "Dossier Suggested_Work absent : comparaison impossible depuis ce dossier.")
        return
    ini = dict(reversed(re.split(r"\s+\*?", l.strip(), maxsplit=1)) for l in INI.read_text(encoding="utf-8").splitlines() if l.strip())
    fin = {p.relative_to(RACINE).as_posix(): sha256(p) for p in sorted(SOURCES.rglob("*")) if p.is_file()}
    FIN.write_text("".join(f"{h} *{c}\n" for c, h in fin.items()), encoding="utf-8", newline="\n")
    ecarts = sorted(c for c in set(ini) | set(fin) if ini.get(c) != fin.get(c))
    note(1, "Sources inchangées", not ecarts, f"{len(fin)} fichiers, empreintes SHA-256 identiques à l’inventaire initial" if not ecarts else "Écarts : " + " ; ".join(ecarts))


def reperes(m: Modele) -> None:
    out, manque = {}, []
    for x in m.exigences:
        ko = []
        for k, t, _ in x["reperes"]:
            p = FICHIERS[k]
            if not p.exists():
                ko.append(p.name)
            elif not (t in classeur(p).sheetnames if p.suffix == ".xlsx" else norm(t).lower() in texte(p).lower()):
                ko.append(f"{p.name} : « {t} »")
        out[x["id"]] = {"ok": not ko}
        manque += [f"{x['id']} {z}" for z in ko]
    ecrire_json(RESULTATS, {**(lire_json(RESULTATS, {}) or {}), "reperes": out})
    LIGNES[:] = [l for l in LIGNES if l[1] != "Exigences et destinations"]
    note(1, "Exigences et destinations", not manque, f"{len(out)} exigences, chaque passage ou feuille cité a été retrouvé" if not manque else " ; ".join(manque))


def livrables(m: Modele) -> None:
    pb, n = [], 0
    for k, p in FICHIERS.items():
        if k == "controles":  # écrit à la fin de ce contrôle
            continue
        n += 1
        if not p.exists() or p.stat().st_size < 400:
            pb.append(f"{p.name} absent ou vide")
        elif len(texte(p)) < 200:
            pb.append(f"{p.name} : contenu illisible")
    note(1, "Livrables présents et lisibles", not pb, f"{n} fichiers ouverts et relus" if not pb else " ; ".join(pb))
    vides = []
    for k, p in FICHIERS.items():
        if p.suffix == ".pdf" and p.exists():
            with pymupdf.open(p) as d:
                for i, pg in enumerate(d, 1):
                    corps = pymupdf.Rect(0, 55, pg.rect.width, pg.rect.height - 50)
                    if len(pg.get_text(clip=corps).split()) < 5 and not pg.get_images():
                        vides.append(f"{p.name}, page {i}")
    note(1, "Aucune page blanche dans les PDF", not vides, "Chaque page porte un contenu entre l’en-tête et le pied" if not vides else " ; ".join(vides))
    att = {f"{m.parents[m.parents[c]]}/{m.parents[c]}/{c}" for c in m.criteres}
    trouve = {p.relative_to(PIECES).as_posix() for p in PIECES.glob("*/*/*") if p.is_dir()}
    note(1, "Dossiers de dépôt des preuves", att <= trouve, f"{len(att & trouve)} dossiers sur 22, un par critère")
    s = Saisies()
    dep = [x for x in s.lignes("registre", "Pièces") if x.get("Fichier déposé (chemin relatif)")]
    pb = [str(x["Fichier déposé (chemin relatif)"]) for x in dep if not any((b / str(x["Fichier déposé (chemin relatif)"])).is_file() for b in (PIECES.parent, PIECES))]
    note(1, "Pièces citées dans le registre", not pb, (f"{len(dep)} fichier(s) cité(s) et retrouvé(s)" if dep else "Aucune pièce déposée : le registre n’en cite aucune") if not pb else "Introuvable : " + " ; ".join(pb))


# ------------------------------------------------------------------------------------ 2. codes, notes, noms
def codes(m: Modele) -> None:
    C = set(m.codes)
    vus = {"Scoring": set(table("scoring", "Détail_73_preuves", "Code")), "Registre": set(table("registre", "Registre", "Code de preuve")),
           "Confrontation": set(table("confrontation", "Confrontation", "Code de preuve"))}
    t = texte(FICHIERS["rapport_docx"])
    i = t.rindex("Annexe B")
    vus["Annexe B du rapport"] = set(re.findall(r"\bI\d{4}\b", t[i:]))
    pb = [f"{k} : {len(v ^ C)} écart(s)" for k, v in vus.items() if v != C]
    note(2, "73 codes appariés", len(m.codes) == len(C) == 73 and not pb, "73 codes uniques, identiques dans le scoring, le registre, la confrontation et l’annexe B du rapport" if not pb else " ; ".join(pb))
    d = table("scoring", "Détail_73_preuves", "Code")
    ok = all((d[c]["Critère"], d[c]["Référence"], d[c]["Champ"]) == tuple(m.refx[c][f"code_{n}"] for n in ("critere", "reference", "champ")) for c in C)
    eff = [sum(1 for c in m.codes if c[:2] == x) for x in CHAMPS]
    note(2, "Hiérarchie et effectifs", ok and eff == [13, 14, 13, 14, 19] and (len(m.criteres), len(m.references)) == (22, 12), "5 champs, 12 références, 22 critères ; preuves par champ : " + ", ".join(map(str, eff)))
    b = table("scoring", "Base_initiale", next(x.value for x in next(classeur(FICHIERS["scoring"])["Base_initiale"].iter_rows(min_row=5, max_row=5)) if x.value and "ode" in str(x.value)))
    ws = classeur(FICHIERS["scoring"])["Base_initiale"]
    lus = {str(r[0]): r for r in ws.iter_rows(min_row=6, max_row=78, values_only=True)}
    ok = all(m.base[c]["note"] in r and m.base[c]["categorie"] in r for c, r in ((c, next((x for x in lus.values() if c in x), ())) for c in m.codes)) and bool(b)
    h = (DONNEES / "base_initiale.sha256").read_text(encoding="utf-8").split()[0]
    note(2, "Notes reçues conservées", ok and h == sha256(DONNEES / "base_initiale.csv"), "73 notes et catégories de la feuille Base_initiale identiques à la base du 27 octobre 2026, dont l’empreinte est inchangée")


def noms(m: Modele) -> None:
    act = m.guide["acteurs_declares"]
    t = texte(FICHIERS["l1_docx"]) + texte(FICHIERS["rapport_docx"])
    su = texte(FICHIERS["guide"])
    pb = [f"{a['acteur']} / {a['preuve']}" for a in act if a["acteur"] not in t or a["preuve"] not in su]
    note(2, "Acteurs déclarés", len(act) == 7 and not pb, "7 associations entre acteur, critère et preuve reprises de l’état d’avancement" if not pb else " ; ".join(pb))
    pb = [f"{x['nom']} {x['prenom']} absent de {FICHIERS[k].name}" for x in m.par["equipe"] for k in ("l1_pdf", "global_pdf", "rapport_pdf", "presentation") if f"{x['nom']} {x['prenom']}" not in texte(FICHIERS[k])]
    note(2, "Noms de l’équipe", len(m.par["equipe"]) == 5 and not pb, "5 noms présents dans les diagnostics, le rapport et la présentation" if not pb else " ; ".join(pb))
    anc = SOURCES / "Additional_ressources" / "Rapport_infrastructures (1).pdf" if SOURCES else None
    if anc and anc.exists():
        with pymupdf.open(anc) as d:
            z = re.search(r"Réalisé par\s*:(.*?)Encadré", d[0].get_text(), re.S)
        vieux = [re.split(r"\s+", x.strip(" -"))[0] for x in z[1].splitlines() if x.strip(" -")] if z else []
        pb = sorted({p.name for p in FICHIERS.values() if p.exists() and p != FICHIERS["controles"] for v in vieux if re.search(rf"\b{re.escape(v)}\b", texte(p) + auteurs(p), re.I)})
        note(2, "Anciens auteurs absents", vieux and not pb, f"{len(vieux)} noms relevés sur l’ancien rapport ; aucun dans les livrables" if not pb else "Trouvés dans : " + " ; ".join(pb))
    else:
        note(2, "Anciens auteurs absents", None, "Ancien rapport absent : recherche impossible.")


@lru_cache(None)
def auteurs(p: Path) -> str:
    if p.suffix in (".docx", ".xlsx", ".pptx"):
        with zipfile.ZipFile(p) as z:
            return " ".join(re.sub(r"<[^>]+>", " ", z.read(n).decode("utf-8")) for n in z.namelist() if n.startswith("docProps/") and n.endswith(".xml"))
    if p.suffix == ".pdf":
        with pymupdf.open(p) as d:
            return " ".join(str(v) for v in d.metadata.values() if v)
    return ""


# ------------------------------------------------------------------------------------ 3. calcul
def methode(m: Modele) -> None:
    d = table("scoring", "Détail_73_preuves", "Code")
    pire = max(abs(sum(d[c]["Poids normalisé Wi"] for c in m.preuves_de(k)) - 1) for k in m.criteres)
    note(3, "Poids normalisés", pire < 1e-8, f"Total de 100 % pour chacun des 22 critères ; écart maximal {pire:.1e}")
    sy = table("scoring", "Synthèse", "Code")
    pire = max(abs(sy[k]["Score"] - float(m.score(k))) if isinstance(sy[k]["Score"], (int, float)) and m.score(k) is not None else (0 if m.score(k) is None and not isinstance(sy[k]["Score"], (int, float)) else 1) for k in sy)
    note(3, "Classeur et second calcul", len(sy) == 40 and pire < 1e-8, f"40 scores comparés à un calcul exact indépendant ; écart maximal {pire:.1e}")
    r = m.initial
    ok = abs(float(r["domaine"]["score"]) - 0.5785764907135875) < 1e-12 and [round(float(100 * r["champs"][c]["score"]), 2) for c in CHAMPS] == [65.09, 60, 60, 40, 64.19]
    note(3, "Repères du sujet", ok, "Base initiale : domaine 57,86 % ; champs 65,09, 60,00, 60,00, 40,00 et 64,19 %")
    ws = classeur(FICHIERS["scoring"])["Contrôles"]
    res = [c.value for l in ws.iter_rows() for c in l if c.value in ("Réussi", "Échec", "À régénérer")]
    ex = next(l[2] for l in ws.iter_rows(values_only=True) if l[1] and "Exemple du modèle" in str(l[1]))
    note(3, "Exemple du modèle de scoring", abs(ex - 0.6615384615384615) < 1e-10, f"Résultat du classeur : {nb(100 * ex, 4)} %")
    att = {0: 1, 19.999: 1, 20: 2, 44.999: 2, 45: 3, 69.999: 3, 70: 4, 87.999: 4, 88: 5, 100: 5}
    ok = all(calcul.niveau(calcul.F(str(k)) / 100)[0] == v for k, v in att.items()) and calcul.niveau(None) is None
    note(3, "Seuils exacts", ok and "Échec" not in res and "À régénérer" not in res, f"Bornes 0, 20, 45, 70, 88 et 100 % vérifiées de part et d’autre ; {res.count('Réussi')} contrôles internes du classeur réussis")
    pb = [k for k in sy if isinstance(sy[k]["Score"], (int, float)) and abs(sy[k]["Écart (points)"] - (100 * sy[k]["Score"] - 70)) > 1e-8]
    note(3, "Signe et unité des écarts", not pb and (m.score("I") is None or norm(pts(float(calcul.ecart(m.score("I"))))) in texte(FICHIERS["rapport_docx"])),
         "Écart = score − 70 %, exprimé en points ; signe vérifié sur les 40 lignes et dans le rapport commun")


# ------------------------------------------------------------------------------------ 4. Excel
def formules() -> None:
    nf, pb = 0, []
    for k in XLSX:
        p = FICHIERS[k]
        with zipfile.ZipFile(p) as z:
            if any("externalLink" in n for n in z.namelist()):
                pb.append(f"{p.name} : lien externe")
            if any(n.endswith("vbaProject.bin") for n in z.namelist()):
                pb.append(f"{p.name} : macro")
        f, v = classeur(p, False), classeur(p)
        for ws in f.worksheets:
            for l in ws.iter_rows():
                for c in l:
                    if c.data_type == "f":
                        nf += 1
                        x = v[ws.title][c.coordinate].value
                        if isinstance(x, str) and x.startswith("#") and not (x == "#N/A" and str(c.value).startswith("=IF(") and "NA()" in str(c.value)):
                            pb.append(f"{p.name} {ws.title}!{c.coordinate} {x}")
                        if "#REF!" in str(c.value):
                            pb.append(f"{p.name} {ws.title}!{c.coordinate} référence cassée")
    note(4, "Formules et liens", not pb, f"{nf} formules dans 8 classeurs : aucune erreur, aucune référence cassée, aucun lien externe" if not pb else " ; ".join(pb[:8]))


def _approx(a, b) -> bool:
    if b is None:
        return not isinstance(a, (int, float))
    return isinstance(a, (int, float)) and not isinstance(a, bool) and abs(a - float(b)) < 1e-8


def essais_excel(m: Modele) -> None:
    """Quatre essais sur des copies jetables, en parallèle ; les classeurs remis ne sont pas ouverts."""
    J = datetime(2027, 1, 8)
    avant = {k: sha256(FICHIERS[k]) for k in ("scoring", "registre", "confrontation", "risques")}
    # scoring : note de I1122 portée à 5, puis 0, puis cellule vide
    K = ["I112", "I11", "I1", "I2", "I3", "I4", "I5", "I"]
    sy = table("scoring", "Synthèse", "Code")
    lec = [("Synthèse", f"H{sy[k]['_ligne']}") for k in K]
    wc = classeur(FICHIERS["scoring"], False)["Corrections"]
    lib = next((r for r in range(7, 47) if not wc.cell(r, 2).value), None)
    if lib is None:
        note(4, "Essais dans Excel", None, "Les 40 lignes de correction sont remplies : aucune ligne libre pour essayer une note")
        return
    corr = lambda n: [("Corrections", f"{c}{lib}", v) for c, v in (("B", "I1122"), ("C", "Note"), ("E", n), ("F", "essai"), ("G", "essai"), ("H", "essai"), ("I", J), ("J", "Acceptée"))]
    wb0 = classeur(FICHIERS["scoring"], False)["Base_initiale"]
    lb = next(c for l in wb0.iter_rows() for c in l if c.value == "I1122").row
    vide = [("Corrections", f"{c}{r}", None) for r in range(7, lib + 1) for c in ("B", "C", "E", "F", "G", "H", "I", "J")] + [("Base_initiale", f"D{lb}", None)]
    # registre : code et niveau seuls (ancien défaut), puis lecture sur place complète, puis constat d'absence documenté
    wp = classeur(FICHIERS["registre"], False)["Pièces"]
    l0, _ = colonne(wp, "Code de preuve")
    P = {c.value: c.column_letter for c in wp[l0]}
    der = max(c.column for c in wp[l0] if c.value)
    calc = {P[c] for c in ("État de l’entrée", "Rang retenu")}
    vide_p = [("Pièces", f"{L_}{l0 + 1}:{L_}{l0 + 120}", None) for L_ in (openpyxl.utils.get_column_letter(x) for x in range(1, der + 1)) if L_ not in calc]
    piece = {"Code de preuve": "I5227", "Type d’entrée": "Pièce", "Intitulé de la pièce": "Rapport d’essai", "Nature réelle": "Rapport officiel", "Support": "Papier", "Disponibilité": "Consultable sur place", "Niveau de vérification": 2,
             "Détenteur confirmé": "Service d’essai", "Lieu réel de conservation": "Bureau d’essai", "Vérifié par": "Lecteur Essai", "Date de vérification": datetime(2026, 12, 20), "Référence de la trace": "Compte rendu d’essai 4"}
    absent = {"Code de preuve": "I1122", "Type d’entrée": "Constat d’absence", "Intitulé de la pièce": "Questionnaire d’essai", "Référence de la trace": "Constat d’essai 7", "Authentification de la trace": "Signée", "Vérifié par": "Témoin Essai", "Date de vérification": datetime(2026, 12, 20)}
    saisir = lambda x, r: [("Pièces", f"{P[c]}{r}", v) for c, v in x.items()]
    cp = classeur(FICHIERS["registre"])["Compteurs"]
    lc = {str(l[0].value): l[0].row for l in cp.iter_rows(min_row=1, max_row=30) if l[0].value}
    l_cp = [next(r for t_, r in lc.items() if t_.startswith(x)) for x in ("Codes avec une consultation documentée", "Codes justifiés")]
    l_reg = [("Compteurs", f"G{r}") for r in l_cp]
    # confrontation : identité et notes partenaires vides, 73 décisions remplies avec nos propres notes (ancien défaut)
    co = table("confrontation", "Confrontation", "Code de preuve")
    wc2 = classeur(FICHIERS["confrontation"])["Confrontation"]
    K_ = {c.value: c.column_letter for c in wc2[colonne(wc2, "Code de preuve")[0]] if c.value}
    a1, a2 = min(x["_ligne"] for x in co.values()), max(x["_ligne"] for x in co.values())
    bi, fe = classeur(FICHIERS["confrontation"])["Bilan"], classeur(FICHIERS["confrontation"])["Équipe_partenaire"]
    li = next(r for r in range(1, bi.max_row + 1) if bi.cell(r, 2).value == "I")
    ld = next(r for r in range(1, bi.max_row + 1) if bi.cell(r, 1).value == "Décisions communes recevables")
    efface = [("Confrontation", f"{K_[c]}{a1}:{K_[c]}{a2}", None) for c in (*pt.C_PART, pt.C_VERS, pt.C_EXAM, *pt.C_DEC, *pt.C_SCR)] + [("Équipe_partenaire", f"B{r}", None) for r in range(1, 20) if fe.cell(r, 1).value in pt.FICHE_TOUT]
    dec = [("Confrontation", f"{K_[c]}{co[k]['_ligne']}", v) for k in m.codes for c, v in (("Décision motivée", "Accord d’essai"), ("Autorité", "Les deux équipes"), ("Date de décision", datetime(2026, 12, 20)), ("Note retenue", m.retenues[k]["note"]))]
    l_con = [("Bilan", f"B{ld}"), ("Bilan", f"E{li}"), ("Bilan", f"C{li}")]
    # risques : une mesure pour chaque indicateur du journal, puis dénominateur nul, puis trois demandes
    tb = table("risques", "Tableau_de_bord", "N°")
    mes = [k["id"] for k in m.kpi if k["type"] == "mesure"]
    jr = [("Journal_mesures", f"{c}{r}", None) for r in range(6, 6 + 40) for c in "ABCDEFGH"]
    jm = jr + [("Journal_mesures", f"{c}{r}", v) for r, k in enumerate(mes, 6) for c, v in (("A", k), ("C", J), ("D", 3), ("E", 4), ("F", "essai"))]
    rz = 6 + len(mes)
    plus = [("Journal_mesures", f"{c}{rz}", v) for c, v in (("A", mes[0]), ("C", datetime(2027, 2, 8)), ("D", 0), ("E", 8), ("F", "essai"))]
    nul = [("Journal_mesures", f"E{rz}", 0)]
    dm = [("Extrait_demandes", f"{c}{r}", None) for r in range(6, 26) for c in "ABCDEFGH"]
    for r, (a, b, g, h) in enumerate(((1, 3, "Oui", "Oui"), (1, 6, "Oui", "Non"), (1, 31, "Oui", "Oui"), (4, None, None, None)), 6):
        dm += [("Extrait_demandes", f"B{r}", datetime(2027, 1, a)), ("Extrait_demandes", f"F{r}", datetime(2027, 1, b) if b else None), ("Extrait_demandes", f"G{r}", g), ("Extrait_demandes", f"H{r}", h)]
    l_ris = [("Tableau_de_bord", f"D{tb[k]['_ligne']}") for k in (*mes, "K15", "K16", "K03")]

    sc, rr, cc, kk = en_parallele(essai, [
        (FICHIERS["scoring"], [([], lec), (corr(5), lec), (corr(0), lec), (vide, lec)]),
        (FICHIERS["registre"], [(vide_p, l_reg), (saisir({"Code de preuve": "I1111", "Niveau de vérification": 2}, l0 + 1), l_reg), (vide_p + saisir(piece, l0 + 1), l_reg), (saisir(absent, l0 + 2), l_reg)]),
        (FICHIERS["confrontation"], [(efface, l_con), (dec, l_con)]),
        (FICHIERS["risques"], [(jr, l_ris), (jm, l_ris), (plus, l_ris), (nul, l_ris), (dm, l_ris)])], 3)

    def attendu(n, base=None):
        r = calcul.calculer([{**p, "note": n if p["code_preuve"] == "I1122" else p["note"]} for p in (base or m.retenues).values()], m.poids)
        return [r["criteres"]["I112"]["score"], r["references"]["I11"]["score"], *(r["champs"][c]["score"] for c in CHAMPS), r["domaine"]["score"]]
    f = lambda l: ", ".join(f"{k} {pct(v)}" for k, v in zip(("I112", "I11", "I1", "domaine"), (l[0], l[1], l[2], l[7])))
    base = [m.score(k) for k in K]
    ref = [round(float(100 * attendu(5, m.base)[i]), 2) for i in (0, 1, 2, 7)]
    ok = all(_approx(a, b) for a, b in zip(sc[0], base)) and all(_approx(a, b) for a, b in zip(sc[1], attendu(5))) and ref == [74.55, 67.27, 66.91, 58.22] and sc[1][3:7] == sc[0][3:7]
    note(4, "Essai : note de I1122 portée à 5", ok, f"Sur une copie : {f(sc[1])} ; I2 à I5 inchangés")
    note(4, "Essai : note de I1122 à zéro", all(_approx(a, b) for a, b in zip(sc[2], attendu(0))), f"Le zéro est compté comme une note : {f(sc[2])}")
    v = sc[3]
    note(4, "Essai : note de I1122 vide", all(not isinstance(v[i], (int, float)) for i in (0, 1, 2, 7)) and all(isinstance(v[i], (int, float)) for i in range(3, 7)), f"I112, I11, I1 et le domaine affichent « {v[7]} » ; les autres champs restent calculés")
    q = [tuple(int(x) for x in r) for r in rr]
    note(4, "Essai : code et niveau seuls dans le registre", q[1] == q[0] == (0, 0), f"Seuls un code et un niveau 2 sont saisis : {q[1][0]} consultation et {q[1][1]} code justifié. Avant correction : 1 et 1." if q[1] == q[0] == (0, 0) else f"Lu : {q}")
    note(4, "Essai : pièce lue sur place et absence documentée", q[2:] == [(1, 1), (1, 2)], "Une lecture sur place complète compte ; un constat d’absence signé justifie le code sans augmenter les consultations" if q[2:] == [(1, 1), (1, 2)] else f"Lu : {q}")
    ok = cc[1][0] == 0 and not isinstance(cc[1][1], (int, float)) and _approx(cc[1][2], m.score("I"))
    note(4, "Essai : décisions sans équipe partenaire", ok, f"73 décisions remplies par une seule équipe : {int(cc[1][0])} décision recevable, score commun « {cc[1][1]} », score de notre équipe inchangé. Avant correction : 57,86 % affiché comme résultat commun." if ok else f"Lu : {cc}")
    n = len(mes)
    ok = all(x == "ND" for x in kk[0][:n]) and all(_approx(x, 0.75) for x in kk[1][:n]) and _approx(kk[2][0], 0) and kk[3][0] == "ND" and _approx(kk[4][n], 5) and _approx(kk[4][n + 1], 2 / 3)
    note(4, "Essai : indicateurs", ok, f"{n} taux calculés depuis le journal ; zéro mesuré affiché 0 ; dénominateur nul affiché ND ; médiane des délais et part des traces exactes" if ok else f"Lu : {kk}")
    note(4, "Classeurs intacts après les essais", avant == {k: sha256(FICHIERS[k]) for k in avant}, "Empreintes identiques avant et après : les essais portent sur des copies, supprimées ensuite")


# ------------------------------------------------------------------------------------ 5. cohérence
def coherence(m: Modele, s: Saisies) -> None:
    T = {k: texte(p) for k, p in FICHIERS.items() if p.exists() and k not in ("controles", "regenerer")}
    sc = {k: norm(pct(m.score(k))) for k in ("I", *CHAMPS)}
    doc = ("l1_docx", "l1_pdf", "global_docx", "global_pdf", "rapport_docx", "rapport_pdf", "presentation", "index")
    dit = lambda d, v: v in T[d] or v == "Incomplet" and "indéterminé" in T[d].lower()
    pb = [f"{FICHIERS[d].name} : {k} {v}" for d in doc for k, v in sc.items() if not dit(d, v)]
    pb += [f"{FICHIERS[d].name} : {k}" for d in ("l1_docx", "rapport_docx", "global_docx") for k in m.criteres if k not in T[d] or norm(pct(m.score(k))) not in T[d]]
    note(5, "Mêmes scores partout", not pb, "Scores du domaine, des champs et des 22 critères identiques dans les diagnostics, le rapport, la présentation et l’index" if not pb else " ; ".join(pb[:8]))
    anc = ["57,95", "64,87", "58,70", "41,18"]
    pb = [f"{FICHIERS[k].name} : {a}" for k, t in T.items() if k != "pilotage" for a in anc if re.search(rf"(?<![\d,]){a}(?!\d)", t) and a not in {nb(100 * float(m.score(c))) for c in (*CHAMPS, "I", *m.criteres, *m.references) if m.score(c) is not None}]
    note(5, "Anciens chiffres écartés", not pb, "Présents seulement dans le journal de rapprochement" if not pb else " ; ".join(pb))
    connus = {x["id"] for l in (m.ecarts, m.risques, m.a_instruire, m.kpi, m.actions, m.recos, m.arbitrages, m.exigences) for x in l} | {f"DS-{i:02d}" for i in range(1, 8)}
    pre = "|".join(sorted({re.match(r"[A-Z]+-?", x)[0] for x in connus}, key=len, reverse=True))
    pb, n = set(), 0
    for k, t in T.items():
        for x in re.findall(rf"(?<![\w!-])(?:{pre})\d\d(?!\d)", t):
            n += 1
            if x not in connus and not (k == "pilotage" and x[0] == "K"):  # le pilotage cite des cellules (K74) des classeurs sources
                pb.add(f"{FICHIERS[k].name} : {x}")
    note(5, "Codes de renvoi", not pb, f"{n} renvois à un écart, un risque, une recommandation, une action, un indicateur ou un arbitrage : tous existent" if not pb else " ; ".join(sorted(pb)[:10]))
    err = m.verifier()
    note(5, "Chaîne de l’écart à la preuve de clôture", not err, f"{len(m.ecarts)} écarts, {len(m.risques)} risques, {len(m.recos)} recommandations, {len(m.actions)} actions et {len(m.kpi)} indicateurs reliés sans rupture" if not err else " ; ".join(err[:5]))
    pb = []
    for a in m.actions:
        for k in ("pac", "pac_global", "pac_pdf", "rapport_docx"):
            for champ in ("intitule", "pilote", "delai", "resultat", "cloture"):
                if norm(str(a[champ])).replace(" ", "").lower() not in T[k].replace(" ", "").lower():
                    pb.append(f"{a['id']} {champ} : {FICHIERS[k].name}")
            if a["id"] not in T[k]:
                pb.append(f"{a['id']} absent de {FICHIERS[k].name}")
    note(5, "Plans d’actions identiques", not pb, f"{len(m.actions)} actions : intitulés, responsables proposés, délais, résultats et preuves de clôture repris dans les deux classeurs, la synthèse et le rapport" if not pb else " ; ".join(pb[:8]))
    tb = table("risques", "Tableau_de_bord", "N°")
    lus = {k["id"]: tb[k["id"]]["Valeur"] for k in m.kpi}
    mes = {str(x.get("Indicateur")) for x in s.lignes("risques", "Journal_mesures")}
    pb = [k for k in (x["id"] for x in m.kpi if x["type"] == "mesure") if k not in mes and lus[k] != "ND"]
    nd = sum(v == "ND" for v in lus.values())
    note(5, "Indicateurs inconnus", not pb, f"{len(lus) - nd} indicateurs calculés, {nd} affichés ND ; aucune donnée inconnue remplacée par zéro" if not pb else " ; ".join(pb))
    rr = table("risques", "Registre_risques", "N°")
    pb = [x["id"] for x in m.risques if not any(isinstance(v, (int, float)) and v == x["p"] * x["g"] for v in rr[x["id"]].values()) or x["id"] not in T["rapport_docx"]]
    note(5, "Cotation des risques", not pb, f"{len(m.risques)} criticités du classeur égales à probabilité × gravité et reprises dans le rapport" if not pb else " ; ".join(pb))
    nk, st = m.cpt, m.statuts_communs()
    lieux = ("rapport_docx", "rapport_pdf", "presentation", "global_docx", "fiches_docx", "carto_c_pptx", "index")
    pb = [f"{FICHIERS[k].name}" for k in lieux if not any(norm(x) in T[k] for x in st)]
    interdit = [] if m.part["consolidee"] and m.valide else [FICHIERS[k].name for k in ("rapport_pdf", "presentation", "carto_c_pptx", "global_docx", "index") if re.search(r"Consolidé et validé|Audits consolidés : 73", T[k])]
    note(5, "Statuts réels affichés", not pb and not interdit, " ; ".join(st) if not pb and not interdit else "Statut absent ou trop favorable : " + " ; ".join(pb + interdit))
    cp = {norm(str(l[0])): l[6] for l in classeur(FICHIERS["registre"])["Compteurs"].iter_rows(min_col=1, max_col=7, values_only=True) if l[0] and isinstance(l[6], (int, float))}
    lu = lambda x: next((v for t_, v in cp.items() if t_.startswith(x)), None)
    att = {"Codes de preuve attendus": "attendus", "Codes avec existence signalée": "signales", "Codes avec absence signalée": "absents", "Codes sans information": "non_transmis", "Codes avec information indirecte": "indirects", "Codes avec une consultation documentée": "consultes", "Codes justifiés": "justifies"}
    pb = [f"{x} : {lu(x)} au lieu de {nk[k]}" for x, k in att.items() if lu(x) != nk[k]]
    if nk["signales"] + nk["absents"] + nk["non_transmis"] + nk["indirects"] != nk["attendus"]:
        pb.append("les quatre états d’information ne couvrent pas les 73 codes")
    note(5, "Compteurs de preuves", not pb, f"{nk['attendus']} codes attendus, {nk['notes']} notés ; information : {nk['signales']} existences signalées, {nk['absents']} absences signalées, {nk['indirects']} informations indirectes, {nk['non_transmis']} notes seules ; {nk['consultes']} consultations documentées, {nk['justifies']} codes justifiés" if not pb else " ; ".join(pb))
    kb = {norm(str(l[0])): l[1] for l in classeur(FICHIERS["risques"])["Preuves_K03"].iter_rows(min_col=1, max_col=2, values_only=True) if l[0]}
    me = {k: table(k, "Mesures_de_réalisation", "N°")["PAC-18"] for k in ("pac", "pac_global")}
    v3 = [lu("Codes justifiés"), kb.get("Numérateur : codes justifiés"), round(lus["K03"] * nk["attendus"], 9), *(x["Numérateur mesuré"] for x in me.values())]
    note(5, "K03 identique partout", len(set(v3)) == 1 and v3[0] == nk["justifies"], f"{nk['justifies']} sur {nk['attendus']} dans le registre, le tableau de bord, la feuille Preuves_K03 et la mesure de PAC-18" if len(set(v3)) == 1 else f"Lu : {v3}")
    pb = []
    for a in m.actions:
        x, r = table("pac", "Mesures_de_réalisation", "N°")[a["id"]], m.real[a["id"]]
        if (x["Valeur"] == "ND") != (r["valeur"] is None) or r["valeur"] is not None and not _approx(x["Valeur"], r["valeur"]) or x["État"] != r["etat"]:
            pb.append(a["id"])
    note(5, "Mesure de réalisation des actions", not pb and all(m.real[a["id"]]["libelle_num"] and m.real[a["id"]]["cible"] for a in m.actions), f"{len(m.actions)} actions, chacune avec un numérateur, un dénominateur, une cible et une source ; états du classeur égaux au second calcul" if not pb else " ; ".join(pb))
    pq = {"ancienne formule sur les pièces": r"0 pièce primaire consultée|aucune pièce primaire (?:n’a été )?consultée|sans consulter les documents eux-mêmes", "réception supposée": r"sept entretiens (?:ont été|menés|réalisés)", "validation supposée": r"processus validé par les acteurs"}
    pb = [f"{FICHIERS[k].name} : {n_}" for k, t in T.items() for n_, x in pq.items() if re.search(x, t, re.I)]
    note(5, "Formulations trop affirmatives", not pb, "Aucune affirmation sur des consultations, des entretiens ou une validation que le dossier n’établit pas" if not pb else " ; ".join(pb))
    ds = [x for x in ("15 janvier 2027",) for k in ("index", "points", "presentation") if x not in T[k]]
    note(5, "Échéance de la remise", not ds, "15 janvier 2027 dans l’index, les points à confirmer et la présentation")


def analyses(m: Modele) -> None:
    """Après une correction de note, signale les phrases rédigées qui citent un score devenu ancien."""
    ch = {nb(100 * float(m.score(c, True))) for c in ("I", *CHAMPS, *m.references, *m.criteres) if m.score(c) != m.score(c, True)}
    if not ch:
        return
    out = [f"donnees/{p.name}, ligne {i}" for p in sorted(DONNEES.glob("*.yaml")) if p.name not in ("arbitrages.yaml", "exigences.yaml", "sources.yaml", "parametres.yaml")
           for i, l in enumerate(p.read_text(encoding="utf-8").splitlines(), 1) if any(re.search(rf"(?<!\d){x}(?!\d)", l) for x in ch)]
    if out:
        note(5, "Phrases d’analyse citant un ancien score", None, "Une note a changé. À relire et à corriger si besoin : " + " ; ".join(out))


def liens() -> None:
    pb, n = [], 0
    for p in [FICHIERS[k] for k in MD] + ([FICHIERS["controles"]] if FICHIERS["controles"].exists() else []) + list(CONTRIB.glob("*.md")):
        for x in re.findall(r"\]\(([^)]+)\)", p.read_text(encoding="utf-8")):
            n += 1
            if re.match(r"[a-z]+:|/|\\", x, re.I) or not (p.parent / x.split("#")[0]).exists():
                pb.append(f"{p.name} → {x}")
    for k in ("l1_pdf", "global_pdf", "fiches_pdf", "rapport_pdf", "risques_pdf", "pac_pdf"):
        with pymupdf.open(FICHIERS[k]) as d:
            for pg in d:
                for li in pg.get_links():
                    if li["kind"] == pymupdf.LINK_GOTO:
                        n += 1
                        if not 0 <= li["page"] < d.page_count:
                            pb.append(f"{FICHIERS[k].name} p. {pg.number + 1}")
        if re.search(r"Erreur ?!|Error! |Signet non défini", texte(FICHIERS[k])):
            pb.append(f"{FICHIERS[k].name} : renvoi cassé")
    for k in ("l1_docx", "global_docx", "fiches_docx", "rapport_docx", "pv", "sipoc_docx"):
        with zipfile.ZipFile(FICHIERS[k]) as z:
            x = z.read("word/document.xml").decode("utf-8")
        sig = set(re.findall(r'<w:bookmarkStart[^>]*w:name="([^"]+)"', x))
        ref = set(re.findall(r'(?:REF|PAGEREF)\s+([\w.]+)', x)) | set(re.findall(r'w:anchor="([^"]+)"', x))
        n += len(ref)
        pb += [f"{FICHIERS[k].name} : {y}" for y in ref - sig]
    note(5, "Liens et renvois internes", not pb, f"{n} liens relatifs, signets et entrées de table des matières vérifiés" if not pb else " ; ".join(pb[:8]))


def confidentialite() -> None:
    motif = re.compile(rb"[A-Za-z]:\\+Users|/Users/|file:///|[\w.]+@gmail\.com|x15ac:absPath", re.I)
    qui = re.compile("<cp:lastModifiedBy>(?!Équipe AQUA)[^<]+".encode("utf-8"))
    pb = []
    for p in PROJET.rglob("*"):
        r = p.relative_to(PROJET).as_posix()
        if not p.is_file() or re.search(r"/(\.venv|_travail|_local|versions|__pycache__|\.git)/", r) or p.name in ("controler.py", "office.py"):
            continue
        if p.suffix in (".docx", ".xlsx", ".pptx"):
            with zipfile.ZipFile(p) as z:
                pb += [f"{p.name} : {n}" for n in z.namelist() if n.endswith((".xml", ".rels")) and (motif.search(z.read(n)) or qui.search(z.read(n)))]
        elif p.suffix in (".md", ".yaml", ".csv", ".json", ".py", ".txt") and motif.search(p.read_bytes()):
            pb.append(p.name)
        elif p.suffix == ".pdf" and motif.search(auteurs(p).encode("utf-8")):
            pb.append(p.name)
    note(5, "Aucun chemin local ni adresse personnelle", not pb, "Textes, propriétés et liens de tous les fichiers examinés" if not pb else " ; ".join(pb[:8]))


# ------------------------------------------------------------------------------------ 6. rendus
def pages(m: Modele) -> None:
    pb, det = [], []
    for k in ("l1_pdf", "sipoc_pdf", "carto_pdf", "risques_pdf", "pac_pdf", "global_pdf", "carto_c_pdf", "fiches_pdf", "rapport_pdf"):
        with pymupdf.open(FICHIERS[k]) as d:
            det.append(f"{FICHIERS[k].stem} {d.page_count}")
            for pg in d:
                if len(pg.get_text().strip()) < 60:
                    pb.append(f"{FICHIERS[k].name} p. {pg.number + 1} presque vide")
                r = pg.rect + (-1, -1, 1, 1)
                if any(w[4].strip() and not pymupdf.Rect(w[:4]) in r for w in pg.get_text("words")):
                    pb.append(f"{FICHIERS[k].name} p. {pg.number + 1} : texte hors de la page")
            if k == "sipoc_pdf":
                note(6, "SIPOC sur une page", d.page_count == 1 and all(x in texte(FICHIERS[k]) for x in ("Fournisseurs", "Clients")), f"{d.page_count} page A4")
    note(6, "Pages des PDF", not pb, "Aucune page vide, aucun texte hors page. Nombre de pages : " + ", ".join(det) if not pb else " ; ".join(pb))
    pb = []
    for w, f in (("l1_docx", "l1_pdf"), ("sipoc_docx", "sipoc_pdf"), ("global_docx", "global_pdf"), ("fiches_docx", "fiches_pdf"), ("rapport_docx", "rapport_pdf"), ("carto_pptx", "carto_pdf"), ("carto_c_pptx", "carto_c_pdf")):
        def mots(p):
            if p.suffix == ".pptx":
                return norm(" ".join(sh.text_frame.text for s in Presentation(p).slides for sh in s.shapes if sh.has_text_frame))
            return texte(p)
        a, b = set(re.findall(r"[\wÀ-ÿ]{6,}", mots(FICHIERS[w]))), re.sub(r"[-\s]", "", texte(FICHIERS[f]))
        abs_ = [x for x in a if x not in b]
        if len(abs_) > max(3, 0.01 * len(a)):
            pb.append(f"{FICHIERS[f].name} : {len(abs_)} mots de la source absents ({', '.join(abs_[:4])})")
    note(6, "PDF à jour", not pb, "Le texte de 7 PDF correspond à celui de leur fichier source" if not pb else " ; ".join(pb))


def impression() -> None:
    pb, n = [], 0
    for k in XLSX:
        for ws in classeur(FICHIERS[k], False).worksheets:
            n += 1
            if not ws.sheet_properties.pageSetUpPr or not ws.sheet_properties.pageSetUpPr.fitToPage or int(ws.page_setup.fitToWidth or 1) > 4:
                pb.append(f"{FICHIERS[k].name} / {ws.title}")
            if ws.max_row > 45 and not ws.print_title_rows and int(1 if ws.page_setup.fitToHeight is None else ws.page_setup.fitToHeight) != 1:
                pb.append(f"{FICHIERS[k].name} / {ws.title} : en-tête non répété")
    note(6, "Zones imprimables des classeurs", not pb, f"{n} feuilles : largeur ajustée, en-têtes répétés sur les tableaux longs" if not pb else " ; ".join(pb[:10]))


def diapositives() -> None:
    with verrou("powerpoint"):
        _diapositives()


def _diapositives() -> None:
    import pythoncom
    import pywintypes
    import win32com.client
    pb, det, fl, sans = [], [], 0, []
    for k in ("carto_pptx", "carto_c_pptx", "presentation"):
        pr = Presentation(FICHIERS[k])
        det.append(f"{FICHIERS[k].stem} {len(pr.slides)}")
        for i, s in enumerate(pr.slides, 1):
            if not s.has_notes_slide or len(s.notes_slide.notes_text_frame.text.strip()) < 40:
                sans.append(f"{FICHIERS[k].stem} {i}")
            for sh in s.shapes:
                if sh.left is not None and not getattr(sh, "rotation", 0) and (sh.left < -2 or sh.top < -2 or sh.left + sh.width > pr.slide_width + 2 or sh.top + sh.height > pr.slide_height + 2):
                    pb.append(f"{FICHIERS[k].stem} {i} : {sh.name} hors cadre")
                x = sh._element.xml if sh._element.tag.endswith("cxnSp") else ""
                fl += "headEnd" in x or "tailEnd" in x
    note(6, "Notes orales", not sans, "Chaque diapositive a une note orale : " + ", ".join(det) if not sans else "Absentes : " + " ; ".join(sans))
    pythoncom.CoInitialize()
    try:
        win32com.client.GetActiveObject("PowerPoint.Application")
        deja = True
    except pywintypes.com_error:
        deja = False
    app = win32com.client.DispatchEx("PowerPoint.Application")
    nt = 0
    try:
        for k in ("carto_pptx", "carto_c_pptx", "presentation"):
            d = _reessayer(lambda: app.Presentations.Open(_abs(FICHIERS[k]), ReadOnly=True, Untitled=False, WithWindow=False))
            try:
                for s in d.Slides:
                    for sh in s.Shapes:
                        if sh.HasTable:
                            if sh.Top + sh.Height > d.PageSetup.SlideHeight + 1:
                                pb.append(f"{FICHIERS[k].stem} {s.SlideIndex} : tableau hors cadre")
                        elif sh.HasTextFrame and sh.TextFrame.HasText:
                            nt += 1
                            r = sh.TextFrame.TextRange
                            if r.BoundHeight > sh.Height + 4 and abs(sh.Rotation) < 1 or r.BoundTop + r.BoundHeight > d.PageSetup.SlideHeight + 1:
                                pb.append(f"{FICHIERS[k].stem} {s.SlideIndex} : {sh.Name} déborde de {r.BoundHeight - sh.Height:.0f} pt")
            finally:
                _reessayer(lambda: d.Close())
    finally:
        if not deja:
            app.Quit()
    note(6, "Textes des diapositives", not pb, f"{nt} zones de texte mesurées dans PowerPoint : aucune ne déborde de sa forme ou de la diapositive" if not pb else " ; ".join(pb[:12]))


def empreinte_texte(k: str) -> str:
    return hashlib.sha256(texte(FICHIERS[k]).encode("utf-8")).hexdigest()


def visuel(par: str | None) -> None:
    if par:
        ecrire_json(VISUELS, {k: {"texte": empreinte_texte(k), "par": par, "date": f"{datetime.now():%d/%m/%Y}"} for k in A_RELIRE})
    v = lire_json(VISUELS, {}) or {}
    per = [FICHIERS[k].name for k in A_RELIRE if v.get(k, {}).get("texte") != empreinte_texte(k)]
    qui = " ; ".join(sorted({f"{x['par']}, {x['date']}" for x in v.values()}))
    note(6, "Relecture visuelle page par page", True if not per else None, f"{len(A_RELIRE)} documents relus à l’écran, sens des flèches compris ({qui})" if not per else "À relire après la dernière production : " + ", ".join(per))


# ------------------------------------------------------------------------------------ 7. remise commune
def remise(m: Modele) -> None:
    f = sorted(p.name for p in REMISE.rglob("*") if p.is_file())
    ok = f == sorted(FICHIERS[k].name for k in ("rapport_pdf", "presentation"))
    note(7, "Contenu du dossier de remise", ok, " ; ".join(f))
    st = m.statuts_communs()
    deb = {}
    with pymupdf.open(FICHIERS["rapport_pdf"]) as d:
        deb["rapport"] = norm(d[0].get_text())
    s = Presentation(FICHIERS["presentation"]).slides[0]
    deb["présentation"] = norm(" ".join(x.text_frame.text for x in s.shapes if x.has_text_frame))
    pb = [f"{k} : {x}" for k, t in deb.items() for x in (*st, m.par.groupe) if norm(x) not in t]
    note(7, "Couvertures", not pb, f"Statut réel et « {m.par.groupe} » sur la couverture des deux supports" if not pb else " ; ".join(pb))
    t = texte(FICHIERS["rapport_pdf"]) + texte(FICHIERS["presentation"])
    pb = re.findall(r"[^\s]*(?:90_Technique|donnees/|scripts/|\.yaml)[^\s]*", t)
    note(7, "Lecture autonome", not pb and all(x in t for x in ("RNAQES", "SIPOC", "Annexe B")), "Aucun renvoi à un fichier technique ; méthode, processus, preuves et plan inclus dans les deux supports" if not pb else " ; ".join(pb))
    src = [p.name for p in SRC_COMMUN.iterdir() if p.is_file()]
    note(7, "Source rangée à part", src == [FICHIERS["rapport_docx"].name], " ; ".join(src))


# ------------------------------------------------------------------------------------ 8. essais de non-régression
def essais() -> None:
    """Reprend le dernier résultat de tests/tout.py. Un résultat obtenu avec d'autres programmes ou d'autres données est périmé."""
    r = lire_json(ESSAIS, {}) or {}
    if not r:
        note(8, "Essais de non-régression", None, "Aucun résultat : lancer tests/tout.py")
        return
    frais = r.get("empreinte") == empreinte_code()
    for x in r["fichiers"]:
        note(8, x["nom"], x["echecs"] == 0 and x["reussis"] > 0 if frais else None, f"{x['reussis']} vérifications réussies, {x['echecs']} en échec ({r['date']})" + ("" if frais else " ; résultat périmé, à relancer"))


# ------------------------------------------------------------------------------------ rapport
def ecrire(m: Modele, duree: float) -> int:
    ko = [l for l in LIGNES if l[2] is False]
    nx = [l for l in LIGNES if l[2] is None]
    okn = len(LIGNES) - len(ko) - len(nx)
    cel = lambda t: norm(t).replace("|", "/")
    L = ["# Contrôles de qualité", "", f"Exécution du {datetime.now():%d/%m/%Y à %H:%M} · {round(duree)} secondes · version du {date_fr(str(m.par['date_version']))}", "",
         f"**{okn} contrôles réussis, {pluriel(len(ko), 'échec', 'échecs')}, {pluriel(len(nx), 'contrôle non exécuté', 'contrôles non exécutés')}.**", "",
         "Ces contrôles portent sur les fichiers. Ils ne valident ni les notes, ni les preuves, ni le processus.", ""]
    if ko:
        L += ["## Échecs à corriger", "", "| Contrôle | Constat |", "|---|---|", *(f"| {n} | {cel(d)} |" for _, n, _, d in ko), ""]
    L += [*(["## Avant et après les corrections", "", "| Défaut reproduit dans Excel | Avant | Après |", "|---|---|---|", *(f"| {a} | {b_} | {c} |" for a, b_, c in AVANT_APRES), ""]), "## Contrôles réussis", ""]
    for i, t in SECTIONS.items():
        x = [l for l in LIGNES if l[0] == i and l[2] is True]
        if x:
            L += [f"### {i}. {t}", "", "| Contrôle | Résultat |", "|---|---|", *(f"| {n} | {cel(d)} |" for _, n, _, d in x), ""]
    par, val, k = m.part["consolidee"], m.valide, m.cpt
    L += ["## Contrôles impossibles à exécuter", "", "| Contrôle | Raison |", "|---|---|", *(f"| {n} | {cel(d)} |" for _, n, _, d in nx)]
    if not par:
        L += [f"| Comparaison réelle des deux audits | {m.part['libelle']}. Le mécanisme a été essayé avec des valeurs fictives, sur des copies. |"]
    if k["consultes"] < k["attendus"]:
        L += [f"| Vérification du contenu des preuves | {textes.justification(k)}. {textes.jointes(k)} Aucun contrôle ne porte sur le contenu d’une pièce. |"]
    L += ["| Affichage dans d’autres logiciels | Les fichiers ont été ouverts dans Microsoft Office pour Windows. L’affichage dans une autre suite ou sur un autre appareil n’a pas été essayé. |", "",
          "## Confirmations humaines requises", ""]
    h = []
    if not m.par.get("numero_groupe"):
        h.append("Numéro du groupe : à saisir, puis à reporter par une nouvelle production.")
    if not par:
        h.append("Équipe partenaire : identité, notes, sources et décisions communes.")
    if not val:
        h.append("Processus : revue par les acteurs, trace d’accord liée à la version examinée.")
    h += ["Preuves : existence, contenu, date, détenteur et lieu de conservation de chaque pièce.", f"Contradictions et questions : {sum(1 for a in m.arbitrages if a.get('simulation'))} sujets à lever avec une pièce ; {sum(1 for a in m.arbitrages if a['statut'] == 'À poser à l’enseignant')} questions à l’enseignant, plus la confirmation des 73 preuves.",
          "Plan d’actions : responsables, délais et moyens, à accepter par les services.", "Risques et cibles des indicateurs : cotations et valeurs proposées par l’équipe, à valider."]
    L += [f"- {x}" for x in h] + ["", "Le détail et les personnes à interroger figurent dans [Points_a_confirmer.md](../04_Pilotage/Points_a_confirmer.md). Pour relancer les contrôles, voir [REGENERER.md](REGENERER.md).", ""]
    FICHIERS["controles"].write_text("\n".join(L), encoding="utf-8", newline="\n")
    ecrire_json(RESULTATS, {**(lire_json(RESULTATS, {}) or {}), "date": f"{datetime.now():%Y-%m-%d %H:%M}", "reussis": okn, "echecs": [f"{n} : {d}" for _, n, _, d in ko], "non_executes": [n for _, n, _, _ in nx]})
    print(f"{okn} réussis, {len(ko)} échec(s), {len(nx)} non exécuté(s) — {duree:.0f} s")
    for _, n, _, d in ko:
        print("  ÉCHEC", n, ":", d[:700])
    for _, n, _, d in nx:
        print("  NON EXÉCUTÉ", n, ":", d[:300])
    return len(ko)


def tout(m: Modele | None = None, s: Saisies | None = None, par: str | None = None) -> int:
    t = time.time()
    LIGNES.clear()
    texte.cache_clear(), classeur.cache_clear(), auteurs.cache_clear()
    m, s = m or Modele(), s or Saisies()
    garde(1, "Sources inchangées", sources)
    garde(1, "Exigences et destinations", reperes, m)
    garde(1, "Livrables", livrables, m)
    garde(2, "Codes et notes", codes, m)
    garde(2, "Noms", noms, m)
    garde(3, "Méthode de calcul", methode, m)
    garde(4, "Formules et liens", formules)
    ex = ThreadPoolExecutor(2)  # Excel et PowerPoint travaillent pendant la lecture des documents
    office = [ex.submit(garde, 4, "Essais dans Excel", essais_excel, m), ex.submit(garde, 6, "Diapositives", diapositives)]
    garde(5, "Cohérence", coherence, m, s)
    garde(5, "Phrases d’analyse", analyses, m)
    garde(5, "Liens et renvois internes", liens)
    garde(5, "Confidentialité", confidentialite)
    garde(6, "Pages des PDF", pages, m)
    garde(6, "Zones imprimables", impression)
    garde(6, "Relecture visuelle", visuel, par)
    garde(7, "Remise commune", remise, m)
    garde(8, "Essais", essais)
    for x in office:
        x.result()
    return ecrire(m, time.time() - t)


if __name__ == "__main__":
    ap = argparse.ArgumentParser(description="Contrôle les livrables.")
    ap.add_argument("--inspecte", metavar="NOM", help="enregistre la relecture visuelle faite par cette personne")
    sys.exit(1 if tout(par=ap.parse_args().inspecte) else 0)
