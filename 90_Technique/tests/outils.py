# -*- coding: utf-8 -*-
"""Socle des essais de non-régression. Données fictives, copies jetables : aucun document du projet n'est modifié."""
from __future__ import annotations

import sys
import warnings
from datetime import date, datetime, timedelta
from pathlib import Path

warnings.simplefilter("ignore")
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "scripts"))
AUJ = date.today()


class Bilan:
    """Compte les vérifications ; une seule en échec fait échouer le fichier d'essais."""

    def __init__(self, nom: str) -> None:
        self.nom, self.ok, self.ko = nom, 0, []

    def __call__(self, titre: str, obtenu, attendu=True) -> None:
        bon = abs(obtenu - attendu) < 1e-8 if isinstance(attendu, float) and isinstance(obtenu, (int, float)) else obtenu == attendu
        if bon:
            self.ok += 1
        else:
            self.ko.append(f"{titre} : obtenu {obtenu!r}, attendu {attendu!r}")

    def fin(self) -> int:
        for x in self.ko:
            print("  ÉCHEC", x)
        print(f"{self.nom} : {self.ok} réussis, {len(self.ko)} en échec")
        return 1 if self.ko else 0


def jour(n: int) -> datetime:
    """Date située n jours avant aujourd'hui, à minuit."""
    d = AUJ - timedelta(days=n)
    return datetime(d.year, d.month, d.day)


def excel(v):
    """Valeur transmise à Excel : une date devient son numéro de série, sans décalage horaire."""
    import regles
    return regles.serie(v) if isinstance(v, (datetime, date)) else v


def seances(p: Path, etapes, n: int = 1):
    """Écrit, recalcule et lit, étape par étape, sur une copie jetable de p."""
    from office import essai
    return essai(p, [([(f, c, excel(v)) for f, c, v in e], l) for e, l in etapes])
