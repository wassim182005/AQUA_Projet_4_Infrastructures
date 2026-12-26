# -*- coding: utf-8 -*-
"""Production complète : relit les saisies, recalcule, produit tous les documents, contrôle et enregistre l'état.

Usage : python scripts/generer_tout.py [--remplacer] [--exporter] [--enregistrer-etat]

Rien n'est écrit si une saisie ou une donnée est incohérente. Si une étape échoue, tous les fichiers précédents
sont remis en place : les derniers bons documents ne sont jamais remplacés par une production incomplète.
"""
from __future__ import annotations

import argparse
import shutil
import sys
import time
import traceback
from concurrent.futures import ThreadPoolExecutor

import d_commun
import d_fiches
import d_global
import d_l1
import d_pdf
import d_pv
import d_sipoc
import g_confrontation
import g_guide
import g_md
import g_pac
import g_pilotage
import g_registre
import g_risques
import g_scoring
import p_cartographies
import p_commune
import partenaire
import pieces
import schemas
import xl
from commun import DONNEES, FICHIERS, MODELE_PARTENAIRE, PROJET, TRAVAIL
from modele import Modele
from office import en_parallele, exporter_ppt, finaliser_word
from saisies import Manifeste, Saisies, _vers_json

CLASSEURS = ["scoring", "registre", "risques", "pac", "pac_global", "confrontation", "guide", "pilotage"]
WORD = {"l1_docx": ("l1_pdf", d_l1.ecrire), "sipoc_docx": ("sipoc_pdf", d_sipoc.ecrire), "global_docx": ("global_pdf", d_global.ecrire), "fiches_docx": ("fiches_pdf", d_fiches.ecrire),
        "pv": (None, d_pv.ecrire), "rapport_docx": ("rapport_pdf", d_commun.ecrire)}
PPT = {"carto_pptx": "carto_pdf", "carto_c_pptx": "carto_c_pdf", "presentation": None}


def dire(t: str) -> None:
    print(f"[{time.strftime('%H:%M:%S')}] {t}", flush=True)


def verrouilles() -> list[str]:
    """Fichiers ouverts dans Office : la production s'arrête avant toute écriture."""
    out = []
    for p in [*FICHIERS.values(), MODELE_PARTENAIRE, *d_pdf.DOCX.values()]:
        if p.exists():
            try:
                with open(p, "r+b"):
                    pass
            except PermissionError:
                out.append(str(p.relative_to(PROJET)))
    return out


def classeur(m: Modele, s: Saisies, k: str):
    if k == "scoring":
        return g_scoring.generer(m, s)
    if k == "registre":
        return g_registre.generer(m, s)
    if k == "risques":
        return g_risques.generer(m, s)
    if k in ("pac", "pac_global"):
        return g_pac.generer(m, s, k)
    return {"confrontation": g_confrontation, "guide": g_guide, "pilotage": g_pilotage}[k].generer(m, s)


def recolter(s: Saisies, man: Manifeste) -> int:
    n = 0
    if not s.spec:  # première utilisation : apprendre où se trouvent les cellules de saisie
        m = Modele()
        for k in CLASSEURS:
            classeur(m, s, k)
    for k in CLASSEURS:
        n += s.recolter(k, FICHIERS[k])
    for x in s.journal:
        dire("Attention : " + x)
    if not s.erreurs:
        s.sauver()
    return n


def produits() -> list:
    """Tous les fichiers que la production réécrit."""
    return [*FICHIERS.values(), MODELE_PARTENAIRE, *d_pdf.DOCX.values(), *(DONNEES / n for n in ("saisies.json", "saisies_spec.json", "manifeste.json", "corrections_documentees.csv", "resultats_controles.json", "empreintes_sources_finales.sha256"))]


class Reprise:
    """Copie des fichiers en place, remise telle quelle si la production échoue."""

    def __init__(self) -> None:
        self.d = TRAVAIL / f"reprise_{time.strftime('%Y%m%d_%H%M%S')}"
        self.l = [(p, self.d / p.relative_to(PROJET), p.exists()) for p in produits()]
        for p, c, la in self.l:
            if la:
                c.parent.mkdir(parents=True, exist_ok=True)
                shutil.copy2(p, c)

    def remettre(self) -> list[str]:
        """Renvoie les fichiers qui n'ont pas pu être remis (fichier ouvert, par exemple)."""
        rates = []
        for p, c, la in self.l:
            try:
                if la and (not p.exists() or p.read_bytes() != c.read_bytes()):
                    shutil.copy2(c, p)
                elif not la and p.exists():
                    p.unlink()
            except OSError:
                rates.append(p.relative_to(PROJET).as_posix())
        return rates

    def effacer(self) -> None:
        shutil.rmtree(self.d, ignore_errors=True)


def enregistrer_etat(man: Manifeste) -> None:
    for k, p in FICHIERS.items():
        if p.exists():
            man.enregistrer(p)
    for p in (MODELE_PARTENAIRE, *d_pdf.DOCX.values()):
        if p.exists():
            man.enregistrer(p)
    man.sauver()


def exporter(man: Manifeste) -> None:
    """PDF refaits à partir des fichiers en place. Un document retouché reste signalé comme tel."""
    intacts = [p for p in (*(FICHIERS[a] for a in WORD), *d_pdf.DOCX.values(), *(FICHIERS[b] for _, (b, _) in WORD.items() if b), *(FICHIERS[k] for k in d_pdf.DOCX), *(FICHIERS[b] for b in PPT.values() if b)) if not man.modifie_a_la_main(p)]
    t = [(FICHIERS[a], FICHIERS[b]) for a, (b, _) in WORD.items() if b] + [(d_pdf.DOCX[k], FICHIERS[k]) for k in d_pdf.DOCX]
    en_parallele(lambda a, b: finaliser_word([(a, b)]), t, 3)
    exporter_ppt([(FICHIERS[a], FICHIERS[b], None) for a, b in PPT.items() if b])
    for p in intacts:
        man.enregistrer(p)
    for a, (b, _) in WORD.items():  # le PDF d'un document retouché est un export, pas une retouche
        if b:
            man.enregistrer(FICHIERS[b])
    man.sauver()


def main() -> int:
    ap = argparse.ArgumentParser(description="Produit tous les documents du projet.")
    ap.add_argument("--remplacer", action="store_true", help="remplace aussi les documents retouchés à la main, après archivage")
    ap.add_argument("--exporter", action="store_true", help="refait seulement les PDF à partir des documents en place")
    ap.add_argument("--enregistrer-etat", action="store_true", help="enregistre les empreintes sans rien produire")
    o = ap.parse_args()
    v = verrouilles()
    if v:
        print("Fichiers ouverts dans Office. Fermez-les, puis relancez :\n  " + "\n  ".join(v))
        return 2
    s, man = Saisies(), Manifeste()
    if o.enregistrer_etat:
        recolter(s, man)
        enregistrer_etat(man)
        dire("État enregistré.")
        return 0
    if o.exporter:
        exporter(man)
        dire("PDF exportés. Lancez scripts/controler.py pour les contrôler.")
        return 0

    r = Reprise()
    avant = dict(FICHIERS)
    try:
        code = produire(o, s, man)
    except Exception as e:  # noqa: BLE001
        FICHIERS.update(avant)
        traceback.print_exc(limit=-4)
        rates = r.remettre()
        print(f"\nProduction interrompue : {type(e).__name__} : {e}")
        if rates:
            print(f"Fichiers à remettre à la main depuis {r.d.relative_to(PROJET).as_posix()} :\n  " + "\n  ".join(rates))
        else:
            r.effacer()
            print("Les fichiers précédents ont été remis en place. Corrigez la cause citée ci-dessus (saisie, donnée ou fichier ouvert), puis relancez.")
        return 4
    if code == 3:
        r.remettre()
    r.effacer()
    return code


def produire(o, s: Saisies, man: Manifeste) -> int:
    n = recolter(s, man)
    if s.erreurs:
        print("Saisies refusées. Aucun document n’a été modifié. Corrigez le classeur cité, puis relancez :\n  " + "\n  ".join(s.erreurs))
        return 3
    dire(f"Saisies relues : {n} cellule(s).")
    g_scoring.importer_corrections(s)
    m = Modele(s)
    err = m.verifier()
    if err:
        print("Données incohérentes. Aucun document n’a été modifié :\n  " + "\n  ".join(err))
        return 3
    # trace des vérifications : fichiers déposés, puis relectures et décisions communes
    if s.valeurs.get("registre", {}).get("Pièces"):
        s.valeurs["registre"]["Pièces"] = [{c: _vers_json(v) for c, v in x.items()} for x in pieces.controler_fichiers(s.lignes("registre", "Pièces"), m)]
    partenaire.enregistrer(m, s)
    m.lier(s)
    g_registre.dossiers(m)

    # classeurs : saisies replacées ; un classeur modifié est archivé avant sa mise à jour
    t = []
    for k in CLASSEURS[:-1]:
        t.append((classeur(m, s, k), man.destination(FICHIERS[k], remplacer=True)))
    t.append((g_confrontation.modele_partenaire(m), man.destination(MODELE_PARTENAIRE, remplacer=True)))
    en_parallele(xl.enregistrer, t, 3)
    dire("Classeurs produits.")

    # schémas, présentations, puis documents Word
    schemas.planches(m)
    dire("Schémas produits.")
    sortie = lambda k: man.destination(FICHIERS[k], o.remplacer)
    avant = {k: FICHIERS[k] for k in PPT}
    ppt = []
    for k, pdf in PPT.items():
        FICHIERS[k] = sortie(k)
        ppt.append((FICHIERS[k], None if not pdf else (FICHIERS[pdf] if FICHIERS[k] == avant[k] else FICHIERS[k].with_suffix(".pdf"))))
    p_cartographies.equipe(m), p_cartographies.consolidee(m), p_commune.ecrire(m, s)
    FICHIERS.update(avant)
    word = []
    for k, (pdf, f) in WORD.items():
        d = sortie(k)
        f(m, s, d)
        word.append((d, None if not pdf else (FICHIERS[pdf] if d == FICHIERS[k] else d.with_suffix(".pdf"))))
    ref = dict(d_pdf.DOCX)
    for k, p in ref.items():
        d_pdf.DOCX[k] = man.destination(p, o.remplacer)
        word.append((d_pdf.DOCX[k], FICHIERS[k] if d_pdf.DOCX[k] == p else d_pdf.DOCX[k].with_suffix(".pdf")))
    d_pdf.ecrire(m, s)
    d_pdf.DOCX.update(ref)
    with ThreadPoolExecutor(1) as ex:
        a = ex.submit(exporter_ppt, [(x, y, None) for x, y in ppt if y])
        en_parallele(lambda x, y: finaliser_word([(x, y)]), word, 3)
        a.result()
    dire("Documents Word, présentations et PDF produits.")

    for k, g in g_md.MD.items():
        sortie(k).write_text(g(m, s), encoding="utf-8", newline="\n")
    s.sauver()

    # contrôles : les repères alimentent le classeur de pilotage, contrôlé ensuite avec le reste
    import controler
    controler.reperes(m)
    controler.sources()
    xl.enregistrer(classeur(m, s, "pilotage"), man.destination(FICHIERS["pilotage"], remplacer=True))
    s.sauver()
    echecs = controler.tout(m, s)
    enregistrer_etat(man)
    for x in man.conflits:
        dire("Version manuelle : " + x)
    shutil.rmtree(TRAVAIL / "figures", ignore_errors=True)
    dire(f"Terminé. {'Aucun contrôle en échec.' if not echecs else f'{echecs} contrôle(s) en échec : voir Controles.md.'}")
    return 1 if echecs else 0


if __name__ == "__main__":
    sys.exit(main())
