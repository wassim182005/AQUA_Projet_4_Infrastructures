# -*- coding: utf-8 -*-
"""Pilotage de Microsoft Office : recalcul des classeurs, mise à jour des champs Word, exports PDF et PNG.

- Chaque classeur est traité dans une instance d'Excel séparée ; Word a la sienne. Les documents ouverts
  par l'utilisateur ne sont ni touchés ni fermés.
- PowerPoint n'accepte qu'une instance : s'il est déjà ouvert, seule la présentation générée est fermée.
- Si Office refuse un appel (fenêtre d'accueil, application occupée), l'instance lancée ici est arrêtée
  par son numéro de processus, puis l'opération recommence. Aucun choix n'est fait dans les fenêtres d'Office.
- Aucune macro n'est exécutée (AutomationSecurity = 3).
"""
from __future__ import annotations

import msvcrt
import re
import shutil
import subprocess
import tempfile
import threading
import time
import zipfile
from concurrent.futures import ThreadPoolExecutor
from contextlib import contextmanager
from pathlib import Path

import pythoncom
import pywintypes
import win32api
import win32com.client
import win32con
import win32process

ESSAIS = 5
_lancement = threading.Lock()


@contextmanager
def verrou(nom: str, limite: float = 600):
    """Une seule production à la fois sur ce poste : lancement d'une instance, ou PowerPoint, qui n'en accepte qu'une."""
    with open(Path(tempfile.gettempdir()) / f"aqua_projet4_{nom}.verrou", "a+b") as f:
        fin = time.time() + limite
        while True:
            try:
                f.seek(0)
                msvcrt.locking(f.fileno(), msvcrt.LK_NBLCK, 1)
                break
            except OSError:
                if time.time() > fin:
                    raise TimeoutError(f"{nom} reste occupé par une autre production")
                time.sleep(0.2)
        try:
            yield
        finally:
            f.seek(0)
            msvcrt.locking(f.fileno(), msvcrt.LK_UNLCK, 1)


def _abs(p: Path) -> str:
    return str(Path(p).resolve())


def _reessayer(f, essais: int = 14):
    """Office répond parfois « appel rejeté » pendant quelques secondes, surtout sur un poste chargé : on réessaie."""
    for i in range(essais):
        try:
            return f()
        except pywintypes.com_error as e:
            if i == essais - 1 or e.hresult not in (-2147418111, -2147417846):
                raise
            time.sleep(min(2.0, 0.3 * (i + 1)))


def _pids(image: str) -> set[int]:
    r = subprocess.run(["tasklist", "/FI", f"IMAGENAME eq {image}", "/FO", "CSV", "/NH"], capture_output=True, text=True, errors="replace")
    return {int(l.split('","')[1]) for l in r.stdout.splitlines() if l.lower().startswith(f'"{image.lower()}')}


def _arreter(pid: int | None, delai: float = 4.0) -> None:
    """Attend la fin normale de l'instance lancée ici, puis l'arrête si elle reste bloquée."""
    if not pid:
        return
    try:
        h = win32api.OpenProcess(win32con.PROCESS_TERMINATE | win32con.SYNCHRONIZE | win32con.PROCESS_QUERY_LIMITED_INFORMATION, False, pid)
    except pywintypes.error:
        return
    fin = time.time() + delai
    while time.time() < fin:
        if win32process.GetExitCodeProcess(h) != 259:  # 259 : encore actif
            return
        time.sleep(0.15)
    try:
        win32api.TerminateProcess(h, 0)
    except pywintypes.error:
        pass


def _lancer(prog: str, image: str):
    with _lancement, verrou("lancement"):
        avant = _pids(image)
        app = win32com.client.DispatchEx(prog)
        nouveaux = _pids(image) - avant
    return app, (nouveaux.pop() if len(nouveaux) == 1 else None)


def _isole(prog: str, image: str, travail, quitter):
    """Exécute travail(app) dans une instance neuve ; recommence si Office a refusé un appel."""
    derniere = None
    for k in range(ESSAIS):
        pythoncom.CoInitialize()
        app = pid = None
        try:
            app, pid = _lancer(prog, image)
            return travail(app)
        except pywintypes.com_error as e:
            derniere = e
            time.sleep(1 + k)
        finally:
            try:
                if app is not None:
                    quitter(app)
            except Exception:
                pass
            app = None
            _arreter(pid)
            pythoncom.CoUninitialize()
    raise RuntimeError(f"{prog} : échec après {ESSAIS} essais ({derniere})")


# ------------------------------------------------------------------------------------------ Excel
def excel(travail):
    def t(app):
        app.DisplayAlerts = False
        app.AutomationSecurity = 3
        app.AskToUpdateLinks = False
        return travail(app)
    return _isole("Excel.Application", "EXCEL.EXE", t, lambda a: a.Quit())


def _ouvrir(app, p: Path, lecture: bool):
    if len(_abs(p)) > 218:
        raise ValueError(f"Chemin de {len(_abs(p))} caractères, Excel en accepte 218 : placer le dossier du projet plus près de la racine du disque")
    return _reessayer(lambda: app.Workbooks.Open(_abs(p), UpdateLinks=0, ReadOnly=lecture, AddToMru=False))


def nettoyer(p: Path) -> None:
    """Retire du fichier le chemin local et le nom du compte Office, ajoutés par Office à chaque enregistrement."""
    tmp = p.with_name(p.name + ".tmp")
    with zipfile.ZipFile(p) as a, zipfile.ZipFile(tmp, "w", zipfile.ZIP_DEFLATED) as b:
        for i in a.infolist():
            d = a.read(i.filename)
            if i.filename == "xl/workbook.xml":
                d = re.sub(rb"<mc:AlternateContent[^>]*><mc:Choice Requires=\"x15\"><x15ac:absPath.*?</mc:AlternateContent>", b"", d, flags=re.S)
            elif i.filename == "docProps/core.xml":
                d = re.sub(rb"(<cp:lastModifiedBy>).*?(</cp:lastModifiedBy>)", lambda m: m[1] + "Équipe AQUA — Projet 4".encode("utf-8") + m[2], d, flags=re.S)
            elif i.filename == "word/settings.xml":  # Word omet parfois cet attribut obligatoire
                d = re.sub(rb"<w:zoom(?![^>]*w:percent)([^>]*?)/>", rb'<w:zoom\1 w:percent="100"/>', d)
            b.writestr(i.filename, d)
    tmp.replace(p)


def recalculer(p: Path, ajuster: dict[str, tuple[int, int]] | None = None) -> None:
    """Calcule toutes les formules, ajuste la hauteur des lignes demandées et enregistre les valeurs dans le fichier."""
    def t(app):
        wb = _ouvrir(app, p, False)
        _reessayer(lambda: app.CalculateFull())
        for nom, (a, b) in (ajuster or {}).items():
            ws = wb.Worksheets(nom)
            _reessayer(lambda: ws.Range(f"A{a}:A{b}").EntireRow.AutoFit())
            tete = _reessayer(lambda: ws.PageSetup.PrintTitleRows) == f"${a}:${a}"
            for r in range(a, b + 1):  # marge de sécurité pour l'impression, plus large pour un en-tête aux colonnes étroites
                h = _reessayer(lambda: ws.Rows(r).RowHeight)
                if h:
                    _reessayer(lambda: setattr(ws.Rows(r), "RowHeight", min(409, h + (14 if tete and r == a and h > 34 else 3 + 0.05 * max(0, h - 30)))))
        _reessayer(lambda: wb.Save())
        _reessayer(lambda: wb.Close(False))
    excel(t)
    nettoyer(p)


def pdf_classeur(p: Path, sortie: Path) -> None:
    """Aperçu avant impression du classeur entier (contrôle visuel)."""
    def t(app):
        wb = _ouvrir(app, p, True)
        _reessayer(lambda: wb.ExportAsFixedFormat(0, _abs(sortie)))
        _reessayer(lambda: wb.Close(False))
    sortie.parent.mkdir(parents=True, exist_ok=True)
    excel(t)


def essai(p: Path, etapes: list[tuple[list[tuple[str, str, object]], list[tuple[str, str]]]]) -> list[list]:
    """Essai sur une copie jetable : à chaque étape, écrit des valeurs, recalcule et lit des cellules. L'original n'est pas ouvert."""
    dossier = Path(tempfile.mkdtemp(prefix="essai_", dir=_dossier_travail()))
    copie = dossier / p.name
    shutil.copy2(p, copie)

    def t(app):
        wb = _ouvrir(app, copie, False)
        out = []
        for ecritures, lectures in etapes:
            for f, c, v in ecritures:
                ws = _reessayer(lambda: wb.Worksheets(f))
                if _reessayer(lambda: ws.ProtectContents):
                    _reessayer(lambda: ws.Unprotect())
                _reessayer(lambda: ws.Range(c).ClearContents() if v is None else setattr(ws.Range(c), "Value", v))
            _reessayer(lambda: app.CalculateFull())
            out.append([_reessayer(lambda: wb.Worksheets(f).Range(c).Value) for f, c in lectures])
        _reessayer(lambda: wb.Close(False))
        return out
    try:
        return excel(t)
    finally:
        shutil.rmtree(dossier, ignore_errors=True)


def _dossier_travail() -> Path:
    from commun import TRAVAIL
    TRAVAIL.mkdir(parents=True, exist_ok=True)
    return TRAVAIL


def en_parallele(f, taches: list, n: int = 3) -> list:
    """Traite plusieurs fichiers à la fois ; trois instances au plus."""
    with ThreadPoolExecutor(max_workers=n) as ex:
        return list(ex.map(lambda x: f(*x) if isinstance(x, tuple) else f(x), taches))


# ------------------------------------------------------------------------------------------ Word
def finaliser_word(taches: list[tuple[Path, Path | None]]) -> list[int]:
    """Met à jour table des matières, renvois et numéros, enregistre, puis exporte en PDF. Renvoie les nombres de pages."""
    def un(docx: Path, pdf: Path | None) -> int:
        # Word refuse les chemins longs, fréquents sous versions/ : il travaille dans un dossier temporaire court
        court = Path(tempfile.mkdtemp(prefix="aqua_"))
        try:
            n = finaliser(shutil.copy2(docx, court / docx.name), pdf and court / pdf.name)
            nettoyer(court / docx.name)
            for p in (docx, pdf):
                if p is not None:
                    p.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copyfile(court / p.name, p)
            return n
        finally:
            shutil.rmtree(court, ignore_errors=True)

    def finaliser(docx: Path, pdf: Path | None) -> int:
        def t(app):
            app.Visible = False
            app.DisplayAlerts = 0
            app.AutomationSecurity = 3
            d = _reessayer(lambda: app.Documents.Open(_abs(docx), ConfirmConversions=False, ReadOnly=False, AddToRecentFiles=False, Visible=False))
            if d is None:
                raise RuntimeError(f"Word n’a pas ouvert {docx.name}")
            d.Repaginate()
            for _ in range(2):  # la table des matières peut elle-même déplacer des pages
                d.Fields.Update()
                for x in d.TablesOfContents:
                    x.Update()
                d.Repaginate()
            _reessayer(lambda: d.Save())
            n = d.ComputeStatistics(2)
            if pdf is not None:
                _reessayer(lambda: d.ExportAsFixedFormat(_abs(pdf), 17, OpenAfterExport=False, OptimizeFor=0, Range=0, Item=0, IncludeDocProps=True, KeepIRM=False,
                                                         CreateBookmarks=1, DocStructureTags=True, BitmapMissingFonts=True, UseISO19005_1=False))
            _reessayer(lambda: d.Close(False))
            return n
        return _isole("Word.Application", "WINWORD.EXE", t, lambda a: a.Quit(False))
    return en_parallele(un, taches, 2)


# ------------------------------------------------------------------------------------------ PowerPoint
def exporter_ppt(taches: list[tuple[Path, Path | None, Path | None]], largeur: int = 2400) -> list[int]:
    """Pour chaque (pptx, pdf, dossier png) : export PDF et images. Renvoie les nombres de diapositives."""
    with verrou("powerpoint"):
        return _exporter_ppt(taches, largeur)


def _exporter_ppt(taches, largeur: int) -> list[int]:
    pythoncom.CoInitialize()
    try:
        win32com.client.GetActiveObject("PowerPoint.Application")
        deja = True
    except pywintypes.com_error:
        deja = False
    app = win32com.client.DispatchEx("PowerPoint.Application")
    ns = []
    try:
        app.DisplayAlerts = 1
        app.AutomationSecurity = 3
        for pptx, pdf, png in taches:
            pr = _reessayer(lambda: app.Presentations.Open(_abs(pptx), ReadOnly=True, Untitled=False, WithWindow=False))
            try:
                n = pr.Slides.Count
                if pdf is not None:
                    pdf.parent.mkdir(parents=True, exist_ok=True)
                    _reessayer(lambda: pr.SaveAs(_abs(pdf), 32))
                if png is not None:
                    png.mkdir(parents=True, exist_ok=True)
                    h = round(largeur * pr.PageSetup.SlideHeight / pr.PageSetup.SlideWidth)
                    for i in range(1, n + 1):
                        pr.Slides(i).Export(_abs(png / f"diapo_{i:02d}.png"), "PNG", largeur, h)
                ns.append(n)
            finally:
                _reessayer(lambda: pr.Close())
    finally:
        if not deja and app.Presentations.Count == 0:
            _reessayer(lambda: app.Quit())
        app = None
        pythoncom.CoUninitialize()
    return ns


if __name__ == "__main__":
    for nom, image in (("Word", "WINWORD.EXE"), ("Excel", "EXCEL.EXE"), ("PowerPoint", "POWERPNT.EXE")):
        print(nom, ": instances en cours", sorted(_pids(image)))
