# -*- coding: utf-8 -*-
"""Mise en forme commune des classeurs (openpyxl)."""
from __future__ import annotations

import os
import re
import shutil
import tempfile
from datetime import datetime
from pathlib import Path

from openpyxl import Workbook
from openpyxl.formatting.rule import CellIsRule, FormulaRule
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.worksheet.datavalidation import DataValidation

from commun import COUL, POLICE, STATUT_COUL, fr, parametres

FIN = Side(style="thin", color=COUL["filet"])
CADRE = Border(left=FIN, right=FIN, top=FIN, bottom=FIN)
PCT = "0.00\\ %"
PCT0 = "0\\ %"
PTS = '+0.00;"−"0.00;0.00'
DATE = "dd/mm/yyyy"


def police(taille=10, gras=False, couleur="texte", italique=False, souligne=None):
    return Font(name=POLICE, size=taille, bold=gras, italic=italique, underline=souligne, color=COUL.get(couleur, couleur))


def fond(couleur):
    c = COUL.get(couleur, couleur)
    return PatternFill("solid", start_color=c, end_color=c)


F_SAISIE, F_TETE, F_BANDE, F_CLAIR = fond("saisie"), fond("encre"), fond("clair"), fond("tres_clair")


def classeur(titre: str, sujet: str) -> Workbook:
    wb = Workbook()
    wb.remove(wb.active)
    p = wb.properties
    p.title, p.subject, p.creator = titre, sujet, "Équipe AQUA — Projet 4, Infrastructures & Maintenance"
    p.lastModifiedBy = "Équipe AQUA — Projet 4"
    p.language = "fr-FR"
    p.created = p.modified = datetime.strptime(str(parametres()["date_version"]), "%Y-%m-%d")
    return wb


def feuille(wb: Workbook, nom: str, titre: str, notes: list[str] | str = "", largeurs: list[float] | None = None,
            onglet: str | None = None, fusion: int = 8) -> tuple:
    """Crée une feuille avec titre et notes ; renvoie (feuille, première ligne libre)."""
    ws = wb.create_sheet(nom)
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 100
    if onglet:
        ws.sheet_properties.tabColor = COUL.get(onglet, onglet)
    for i, w in enumerate(largeurs or [], 1):
        ws.column_dimensions[L(i)].width = w
    ws["A1"] = fr(titre)
    ws["A1"].font = police(16, True, "encre")
    ws["A1"].alignment = Alignment(vertical="center")
    ws.row_dimensions[1].height = 26
    r = 2
    for t in ([notes] if isinstance(notes, str) else notes):
        if not t:
            continue
        ws.cell(r, 1, fr(t)).font = police(10, couleur="gris")
        ws.cell(r, 1).alignment = Alignment(wrap_text=True, vertical="top")
        ws.merge_cells(start_row=r, start_column=1, end_row=r, end_column=fusion)
        larg = sum(ws.column_dimensions[L(c)].width or 8.43 for c in range(1, fusion + 1))
        ws.row_dimensions[r].height = 14.5 * max(1, -(-len(t) * 1.02 // larg))
        r += 1
    return ws, r + 1


def entete(ws, ligne: int, noms: list[str], hauteur: float | None = None, col: int = 1, couleur: str = "encre") -> None:
    for i, n in enumerate(noms, col):
        c = ws.cell(ligne, i, fr(n))
        c.font = police(10, True, "blanc")
        c.fill = fond(couleur)
        c.alignment = Alignment(wrap_text=True, vertical="center", horizontal="left")
        c.border = CADRE
    if hauteur:
        ws.row_dimensions[ligne].height = hauteur


def bandeau(ws, ligne: int, groupes: list[tuple[str, int, int]]) -> None:
    """Ligne de regroupement au-dessus des en-têtes : (texte, première colonne, dernière colonne)."""
    for t, a, b in groupes:
        for c in range(a, b + 1):
            x = ws.cell(ligne, c)
            x.fill, x.border = F_BANDE, CADRE
        x = ws.cell(ligne, a, fr(t))
        x.font = police(10, True, "encre")
        x.alignment = Alignment(horizontal="left", vertical="center")
        if b > a:
            ws.merge_cells(start_row=ligne, start_column=a, end_row=ligne, end_column=b)


def ecrire(ws, ligne: int, col: int, v, fmt: str | None = None, gras=False, saisie=False, centre=False, couleur="texte",
           remplissage=None, retour=True, taille=10, bordure=True, italique=False, brut=False):
    if isinstance(v, str) and not v.startswith("=") and not brut:
        v = fr(v)
    c = ws.cell(ligne, col, v)
    c.font = police(taille, gras, couleur, italique)
    c.alignment = Alignment(wrap_text=retour, vertical="top", horizontal="center" if centre else None)
    if bordure:
        c.border = CADRE
    if fmt:
        c.number_format = fmt
    if saisie:
        c.fill = F_SAISIE
    elif remplissage:
        c.fill = fond(remplissage)
    return c


def tableau(ws, ligne: int, cols: list[tuple], lignes: list, hauteur_tete: float | None = None) -> tuple[int, int]:
    """Écrit un tableau. cols : (en-tête, clé ou fonction(x, numéro de ligne), options de ecrire()). Renvoie (première, dernière ligne)."""
    entete(ws, ligne, [c[0] for c in cols], hauteur_tete)
    for i, x in enumerate(lignes, ligne + 1):
        for j, c in enumerate(cols, 1):
            f, o = c[1], (c[2] if len(c) > 2 else {})
            v = f(x, i) if callable(f) else x.get(f, "")
            if isinstance(v, list):
                v = ", ".join(str(y) for y in v)
            ecrire(ws, i, j, v, **o)
    return ligne + 1, ligne + len(lignes)


def noms(cols: list[tuple]) -> dict[str, str]:
    """En-tête de colonne -> lettre de colonne, pour écrire des formules lisibles."""
    return {c[0]: L(j) for j, c in enumerate(cols, 1)}


def plage(feuille: str, col: str, a: int, b: int) -> str:
    return f"'{feuille}'!${col}${a}:${col}${b}"


def sans_bord(ch) -> None:
    """Graphique sans cadre ni ombre."""
    from openpyxl.chart.shapes import GraphicalProperties
    from openpyxl.drawing.line import LineProperties
    ch.style = 2
    ch.graphical_properties = GraphicalProperties(ln=LineProperties(noFill=True))


def lien(ws, ligne: int, col: int, cible: str, texte: str):
    c = ws.cell(ligne, col, texte)
    c.hyperlink = cible
    c.font = police(10, couleur="petrole", souligne="single")
    c.alignment = Alignment(wrap_text=True, vertical="top")
    c.border = CADRE
    return c


def liste(ws, plage: str, valeurs: str | list[str], message: str = "", bloquant: bool = True) -> DataValidation:
    """Liste déroulante. valeurs : liste courte ou référence de plage (« =Paramètres!$A$5:$A$16 »)."""
    f = valeurs if isinstance(valeurs, str) else '"' + ",".join(valeurs) + '"'
    dv = DataValidation(type="list", formula1=f, allow_blank=True, showErrorMessage=True, showInputMessage=bool(message))
    dv.errorTitle, dv.error = "Valeur non prévue", "Choisissez une valeur de la liste."
    dv.errorStyle = "stop" if bloquant else "warning"
    if message:
        dv.promptTitle, dv.prompt = "Saisie", message[:250]
    ws.add_data_validation(dv)
    dv.add(plage)
    return dv


def valider(ws, plage: str, genre: str, mini=None, maxi=None, message: str = "", operateur: str = "between") -> None:
    """genre : decimal, whole ou date."""
    dv = DataValidation(type=genre, operator=operateur, formula1=mini, formula2=maxi, allow_blank=True, showErrorMessage=True, showInputMessage=bool(message))
    dv.errorTitle, dv.error = "Valeur refusée", message[:250] or "Valeur hors des bornes prévues."
    if message:
        dv.promptTitle, dv.prompt = "Saisie", message[:250]
    ws.add_data_validation(dv)
    dv.add(plage)


def couleurs_statut(ws, plage: str, libelles: list[str] | None = None) -> None:
    """Fond de couleur selon le libellé (le libellé reste toujours lisible)."""
    for t in libelles or list(STATUT_COUL):
        ws.conditional_formatting.add(plage, CellIsRule(operator="equal", formula=[f'"{t}"'], fill=PatternFill(bgColor=STATUT_COUL[t])))


def regle(ws, plage: str, formule: str, couleur: str, gras: bool = False, texte: str | None = None) -> None:
    f = Font(bold=gras or None, color=texte) if (gras or texte) else None
    ws.conditional_formatting.add(plage, FormulaRule(formula=[formule], fill=PatternFill(bgColor=COUL.get(couleur, couleur)), font=f))


def ajuster(ws, premiere: int, derniere: int | None = None) -> None:
    """Demande à Excel d'ajuster la hauteur de ces lignes au texte, au moment du recalcul."""
    if not ws.protection.sheet:
        ws.parent.__dict__.setdefault("_ajuster", {})[ws.title] = (premiere, derniere or ws.max_row)


def verifier_formules(wb: Workbook) -> None:
    """Signale une formule mal fermée ou trop longue avant l'ouverture dans Excel, avec son adresse."""
    for ws in wb.worksheets:
        for ligne in ws.iter_rows():
            for c in ligne:
                if isinstance(c.value, str) and c.value.startswith("="):
                    nu = re.sub(r'"[^"]*"', "", c.value)
                    if nu.count("(") != nu.count(")") or '"' in nu or len(c.value) > 8000:
                        raise ValueError(f"Formule incorrecte en {ws.title}!{c.coordinate}")


def enregistrer(wb: Workbook, p) -> None:
    """Écrit le classeur à part, le fait recalculer par Excel, puis remplace le fichier. En cas d'échec, l'ancien reste intact."""
    from office import _dossier_travail, recalculer
    verifier_formules(wb)
    for i, ws in enumerate(wb.worksheets):
        ws.sheet_view.tabSelected = i == 0
    wb.active = 0
    p.parent.mkdir(parents=True, exist_ok=True)
    dossier = Path(tempfile.mkdtemp(prefix="classeur_", dir=_dossier_travail()))
    try:
        t = dossier / p.name
        wb.save(t)
        recalculer(t, wb.__dict__.get("_ajuster", {}))
        shutil.copyfile(t, p.with_name(p.name + ".tmp"))
        os.replace(p.with_name(p.name + ".tmp"), p)
    finally:
        shutil.rmtree(dossier, ignore_errors=True)


def finir(ws, ligne_tete: int | None = None, col_figees: int = 0, filtre: str | None = None, paysage=True, pages_large: int = 1,
          zone: str | None = None, pages_haut: int = 0, col_repetees: str | None = None, papier: int = 9) -> None:
    """Volets figés, filtre, impression A4 (papier=9), en-têtes répétés."""
    if ligne_tete:
        ws.freeze_panes = ws.cell(ligne_tete + 1, col_figees + 1)
        ws.print_title_rows = f"{ligne_tete}:{ligne_tete}"
        ajuster(ws, ligne_tete)
    if col_repetees:
        ws.print_title_cols = col_repetees
    if filtre:
        ws.auto_filter.ref = filtre
    ws.page_setup.orientation = "landscape" if paysage else "portrait"
    ws.page_setup.paperSize = papier
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_setup.fitToWidth, ws.page_setup.fitToHeight = pages_large, pages_haut
    m = ws.page_margins
    m.left = m.right = 0.45
    m.top, m.bottom, m.header, m.footer = 0.55, 0.6, 0.25, 0.3
    ws.oddFooter.left.text = parametres().groupe + " — AQUA, Projet 4"
    ws.oddFooter.center.text = "&A"
    ws.oddFooter.right.text = "Page &P / &N"
    for s in (ws.oddFooter.left, ws.oddFooter.center, ws.oddFooter.right):
        s.size, s.font = 8, POLICE
    if pages_large > 1 and ligne_tete:
        # Tableau imprimé sur plusieurs pages de large : le titre passe dans l'en-tête de page, sinon il serait coupé.
        zone = zone or f"A{ligne_tete}:{L(ws.max_column)}{ws.max_row}"
        ws.oddHeader.left.text = str(ws["A1"].value).replace("&", "&&")
        ws.oddHeader.left.size, ws.oddHeader.left.font = 12, POLICE + ",Bold"
        m.top = 0.7
    if zone:
        ws.print_area = zone


def lisez_moi(wb: Workbook, titre: str, objet: str, statuts: list[str], feuilles: list[tuple[str, str]], consignes: list[str],
              exemple: tuple[list[str], list[str]] | None = None, legende: list[tuple[str, str]] | None = None) -> None:
    """Première feuille : objet, statut, mode d'emploi, contenu, légende."""
    ws = wb.create_sheet("Lisez-moi", 0)
    ws.sheet_view.showGridLines = False
    ws.sheet_properties.tabColor = COUL["encre"]
    ws.column_dimensions["A"].width = 30
    ws.column_dimensions["B"].width = 95
    p = parametres()
    ws["A1"] = fr(titre)
    ws["A1"].font = police(18, True, "encre")
    ws.row_dimensions[1].height = 30
    r = 2

    def bloc(a, b, gras=False, remplissage=None, lignes=None):
        nonlocal r
        x, y = ws.cell(r, 1, fr(a)), ws.cell(r, 2, b if str(b).startswith("=") else fr(b))
        x.font, y.font = police(11, True, "encre"), police(11, gras)
        for c in (x, y):
            c.alignment = Alignment(wrap_text=True, vertical="top")
            if remplissage:
                c.fill = fond(remplissage)
        ws.row_dimensions[r].height = 15.5 * (lignes or max(1, -(-len(str(b)) // 98)))
        r += 1

    bloc("Objet", objet)
    bloc("Module et groupe", f"{p['module']} · {p['projet']} · {p.groupe}")
    bloc("Version", datetime.strptime(str(p["date_version"]), "%Y-%m-%d").strftime("%d/%m/%Y"))
    for i, s in enumerate(statuts):
        bloc("Statut" if i == 0 else "", s, True, "accent_clair")
    r += 1
    for i, c in enumerate(consignes):
        bloc("Mode d’emploi" if i == 0 else "", f"{i + 1}. {c}")
    r += 1
    ws.cell(r, 1, "Contenu").font = police(12, True, "encre")
    r += 1
    entete(ws, r, ["Feuille", "Ce qu’elle contient"])
    r += 1
    for n, d in feuilles:
        lien(ws, r, 1, f"#'{n}'!A1", n)
        ecrire(ws, r, 2, d)
        ws.row_dimensions[r].height = 15 * max(1, -(-len(d) // 105))
        r += 1
    r += 1
    ws.cell(r, 1, "Légende").font = police(12, True, "encre")
    r += 1
    for coul, t in (legende or [("saisie", "Cellule à remplir. Vos saisies sont conservées lors d’une nouvelle génération."),
                                ("blanc", "Donnée source ou formule : ne pas modifier.")]):
        c = ws.cell(r, 1, "")
        c.fill, c.border = fond(coul), CADRE
        ws.cell(r, 2, fr(t)).font = police(10)
        ws.cell(r, 2).alignment = Alignment(wrap_text=True, vertical="top")
        r += 1
    if exemple:
        r += 1
        ws.cell(r, 1, "Exemple de saisie (valeurs fictives, hors calcul)").font = police(12, True, "accent")
        r += 1
        entete(ws, r, ["Colonne", "Exemple de valeur"], couleur="accent")
        r += 1
        for a, b in zip(*exemple):
            ecrire(ws, r, 1, a, gras=True)
            ecrire(ws, r, 2, b, italique=True)
            r += 1
    finir(ws, paysage=False)
    ws.page_setup.fitToHeight = 1
    ajuster(ws, 2)


def hauteur(ws, ligne: int, textes: list[tuple[str, float]], mini: float = 15, interligne: float = 13.2) -> None:
    """Hauteur de ligne estimée d'après la longueur des textes et la largeur des colonnes."""
    n = 1
    for t, larg in textes:
        t = str(t or "")
        n = max(n, sum(max(1, -(-len(x) * 1.08 // max(larg, 1))) for x in t.split("\n")))
    ws.row_dimensions[ligne].height = max(mini, min(409, n * interligne + 3))
