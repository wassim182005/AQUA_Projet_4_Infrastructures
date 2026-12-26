# -*- coding: utf-8 -*-
"""Copie isolée du projet, pour essayer le parcours complet avec des données fictives."""
from __future__ import annotations

import os
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

TECH = Path(__file__).resolve().parents[1]
PROJET = TECH.parent
EXCLUS = {".venv", "_local", "_travail", "versions", "__pycache__", ".git", "historique_partenaire"}


def creer(nom: str) -> Path:
    """La copie reste sous _travail/ : Suggested_Work/ est retrouvé, en lecture seule, au même endroit."""
    base = TECH / "_travail"
    base.mkdir(exist_ok=True)
    d = Path(tempfile.mkdtemp(prefix=f"{nom[:3]}_", dir=base)) / "P4"   # nom court : Excel refuse un chemin de plus de 218 caractères
    shutil.copytree(PROJET, d, ignore=lambda _, noms: [n for n in noms if n in EXCLUS or n.startswith("~$")])
    return d


def lancer(copie: Path, script: str, *args: str, limite: int = 900) -> tuple[int, str]:
    r = subprocess.run([sys.executable, "-X", "utf8", str(copie / "90_Technique" / "scripts" / script), *args], capture_output=True, text=True, encoding="utf-8", timeout=limite,
                       env={**os.environ, "PYTHONIOENCODING": "utf-8", "PYTHONWARNINGS": "ignore"})
    return r.returncode, r.stdout + r.stderr


def supprimer(copie: Path) -> None:
    shutil.rmtree(copie.parent, ignore_errors=True)
