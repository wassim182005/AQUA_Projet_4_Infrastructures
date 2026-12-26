# -*- coding: utf-8 -*-
"""Conservation des saisies humaines d'une génération à l'autre.

1. Chaque générateur déclare ses cellules de saisie (feuille, colonne clé, colonnes à remplir).
2. Avant de réécrire un classeur, recolter() relit le fichier présent sur le disque et range les
   valeurs saisies dans donnees/saisies.json. Le générateur les replace ensuite.
3. Le manifeste donnees/manifeste.json garde l'empreinte de chaque fichier généré. Un fichier dont
   l'empreinte a changé a été modifié à la main : il est copié dans versions/ avant toute réécriture,
   et un document Word, PowerPoint ou Markdown modifié reste en place (voir proteger()).
"""
from __future__ import annotations

import shutil
from datetime import date, datetime
from pathlib import Path

import openpyxl

from commun import DONNEES, PROJET, VERSIONS, ecrire_json, lire_json, sha256

F_SAISIES = DONNEES / "saisies.json"
F_SPEC = DONNEES / "saisies_spec.json"
F_MANIFESTE = DONNEES / "manifeste.json"


def _vers_json(v):
    if isinstance(v, datetime):
        return {"date": v.strftime("%Y-%m-%d")}
    if isinstance(v, date):
        return {"date": v.isoformat()}
    return v


def _depuis_json(v):
    if isinstance(v, dict) and "date" in v:
        return datetime.strptime(v["date"], "%Y-%m-%d")
    return v


def _vide(v) -> bool:
    return v is None or (isinstance(v, str) and not v.strip())


class Saisies:
    def __init__(self) -> None:
        self.valeurs = lire_json(F_SAISIES, {})
        self.spec = lire_json(F_SPEC, {})
        self.journal: list[str] = []
        self.erreurs: list[str] = []  # identifiants en double, inconnus ou manquants : rien n'est réécrit

    # ------------------------------------------------------------ déclaration par les générateurs
    def declarer(self, fichier: str, feuille: str, colonnes: list[str], cle: str | None = None, defauts: dict | None = None, cles: list[str] | None = None) -> None:
        """cle=None : table libre, chaque ligne remplie est conservée telle quelle. cles : identifiants attendus."""
        self.spec.setdefault(fichier, {})[feuille] = {"cle": cle, "colonnes": colonnes, "defauts": defauts or {}, **({"cles": cles} if cles else {})}

    def reinitialiser(self, fichier: str) -> None:
        self.spec[fichier] = {}

    # ------------------------------------------------------------ lecture par les générateurs
    def valeur(self, fichier: str, feuille: str, cle: str, colonne: str, defaut=None):
        v = self.valeurs.get(fichier, {}).get(feuille, {})
        if isinstance(v, dict) and cle in v and colonne in v[cle]:
            return _depuis_json(v[cle][colonne])
        return defaut

    def lignes(self, fichier: str, feuille: str) -> list[dict]:
        v = self.valeurs.get(fichier, {}).get(feuille, [])
        return [{k: _depuis_json(x) for k, x in ligne.items()} for ligne in v] if isinstance(v, list) else []

    # ------------------------------------------------------------ récolte
    def recolter(self, fichier: str, chemin: Path) -> int:
        if not chemin.exists() or fichier not in self.spec:
            return 0
        n = 0
        wb = openpyxl.load_workbook(chemin)
        for feuille, sp in self.spec[fichier].items():
            if feuille not in wb.sheetnames:
                continue
            ws = wb[feuille]
            attendues = ([sp["cle"]] if sp["cle"] else []) + sp["colonnes"]
            ligne_tete, cols = self._entete(ws, attendues)
            if ligne_tete is None:
                self.journal.append(f"{chemin.name} / {feuille} : en-têtes introuvables, saisies précédentes conservées")
                continue
            if sp["cle"]:
                d: dict[str, dict] = {}
                vus: list[str] = []
                for r in range(ligne_tete + 1, ws.max_row + 1):
                    k = ws.cell(r, cols[sp["cle"]]).value
                    if _vide(k):
                        continue
                    k = str(k).strip()
                    vus.append(k)
                    if k.endswith("(calculé)"):  # ligne de résultat, jamais une saisie
                        continue
                    for c in sp["colonnes"]:
                        v = ws.cell(r, cols[c]).value
                        defaut = sp["defauts"].get(k, {}).get(c)
                        if not _vide(v) and _vers_json(v) != defaut:
                            d.setdefault(k, {})[c] = _vers_json(v)
                            n += 1
                att = sp.get("cles")
                pb = [("en double", sorted({k for k in vus if vus.count(k) > 1}))] + ([("inconnu", [k for k in vus if k not in att]), ("manquant", [k for k in att if k not in vus])] if att else [])
                pb = [f"{chemin.name} / {feuille} : identifiant {t} : {', '.join(x)}" for t, x in pb if x]
                if pb:
                    self.erreurs += pb
                    continue
                self.valeurs.setdefault(fichier, {})[feuille] = d
            else:
                lignes = []
                for r in range(ligne_tete + 1, ws.max_row + 1):
                    x = {c: ws.cell(r, cols[c]).value for c in sp["colonnes"]}
                    x = {c: _vers_json(v) for c, v in x.items() if not _vide(v)}
                    if x:
                        lignes.append(x)
                        n += len(x)
                self.valeurs.setdefault(fichier, {})[feuille] = lignes
        wb.close()
        return n

    @staticmethod
    def _entete(ws, attendues: list[str]):
        for r in range(1, min(ws.max_row, 25) + 1):
            noms = {str(c.value).strip(): c.column for c in ws[r] if not _vide(c.value)}
            if all(a in noms for a in attendues):
                return r, noms
        return None, {}

    def sauver(self) -> None:
        ecrire_json(F_SAISIES, self.valeurs)
        ecrire_json(F_SPEC, self.spec)


# ---------------------------------------------------------------- manifeste et versions
class Manifeste:
    def __init__(self) -> None:
        self.empreintes: dict[str, str] = lire_json(F_MANIFESTE, {})
        self.horodatage = datetime.now().strftime("%Y-%m-%d_%Hh%M%S")
        self.conflits: list[str] = []
        self.gardes: set[Path] = set()  # versions manuelles laissées en place : leur ancienne empreinte reste au manifeste

    @staticmethod
    def _rel(p: Path) -> str:
        return p.relative_to(PROJET).as_posix()

    def modifie_a_la_main(self, p: Path) -> bool:
        r = self._rel(p)
        return p.exists() and r in self.empreintes and sha256(p) != self.empreintes[r]

    def archiver(self, p: Path, dossier: str = "modifie_a_la_main") -> Path:
        cible = VERSIONS / self.horodatage / dossier / self._rel(p)
        cible.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(p, cible)
        return cible

    def destination(self, p: Path, remplacer: bool = False) -> Path:
        """Où écrire un document généré. Un document modifié à la main reste en place :
        la nouvelle version va dans versions/<date>/nouvelle_version/, sauf avec --remplacer."""
        p.parent.mkdir(parents=True, exist_ok=True)
        if not self.modifie_a_la_main(p):
            return p
        self.archiver(p)
        if remplacer:
            self.conflits.append(f"{self._rel(p)} : version manuelle archivée, fichier remplacé")
            return p
        self.gardes.add(p)
        cible = VERSIONS / self.horodatage / "nouvelle_version" / self._rel(p)
        cible.parent.mkdir(parents=True, exist_ok=True)
        self.conflits.append(f"{self._rel(p)} : version manuelle conservée, nouvelle version dans {cible.relative_to(PROJET).as_posix()}")
        return cible

    def enregistrer(self, p: Path) -> None:
        if VERSIONS not in p.parents and p not in self.gardes:
            self.empreintes[self._rel(p)] = sha256(p)

    def sauver(self) -> None:
        ecrire_json(F_MANIFESTE, dict(sorted(self.empreintes.items())))
