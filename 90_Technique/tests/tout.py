# -*- coding: utf-8 -*-
"""Lance tous les essais, trois à la fois au plus, et enregistre le résultat lu par scripts/controler.py.

Usage : python tests/tout.py              tous les essais
        python tests/tout.py scoring      ceux dont le nom contient « scoring » (le résultat n'est pas enregistré)
"""
from __future__ import annotations

import re
import subprocess
import sys
import time
from concurrent.futures import ThreadPoolExecutor
from datetime import datetime
from pathlib import Path

ICI = Path(__file__).resolve().parent
sys.path.insert(0, str(ICI.parent / "scripts"))
from commun import DONNEES, TRAVAIL, ecrire_json, empreinte_code  # noqa: E402

# Les plus longs d'abord ; chacun travaille sur ses propres copies.
ESSAIS = [("test_parcours.py", "deux"), ("test_parcours.py", "refus"), ("test_parcours.py", "manquante"), ("test_parcours.py", "dessus"), ("test_confrontation.py",), ("test_registre.py",),
          ("test_mesures.py",), ("test_import.py",), ("test_scoring.py",), ("test_validation.py",)]


def lancer(e: tuple) -> dict:
    t = time.time()
    r = subprocess.run([sys.executable, "-X", "utf8", str(ICI / e[0]), *e[1:]], capture_output=True, text=True, encoding="utf-8", errors="replace", timeout=1800)
    out = r.stdout + r.stderr
    b = re.findall(r"(\d+) réussis, (\d+) en échec", out)
    ok, ko = (sum(int(x[i]) for x in b) for i in (0, 1))
    if r.returncode and not ko or not b:
        ko += 1   # arrêt avant la fin de l'essai
    nom = " ".join(e)
    print(f"{nom} : {ok} réussies, {ko} en échec ({time.time() - t:.0f} s)", flush=True)
    TRAVAIL.mkdir(exist_ok=True)
    (TRAVAIL / f"essai_{nom.replace(' ', '_').replace('.py', '')}.txt").write_text(out, encoding="utf-8")
    if ko:
        print("\n".join("   " + x for x in out.splitlines() if "ÉCHEC" in x) or out[-2500:], flush=True)
    return {"nom": nom, "reussis": ok, "echecs": ko}


def main() -> int:
    filtre = sys.argv[1:]
    choix = [e for e in ESSAIS if not filtre or any(f in " ".join(e) for f in filtre)]
    avant = empreinte_code()
    with ThreadPoolExecutor(3) as x:
        r = list(x.map(lancer, choix))
    if avant != empreinte_code():
        print("Un programme a changé pendant les essais : résultat non enregistré.")
        return 1
    if not filtre:
        ecrire_json(DONNEES / "resultats_essais.json", {"empreinte": avant, "date": f"{datetime.now():%d/%m/%Y à %H:%M}", "fichiers": r})
    ko = sum(x["echecs"] for x in r)
    print(f"Total : {sum(x['reussis'] for x in r)} réussies, {ko} en échec")
    return 1 if ko else 0


if __name__ == "__main__":
    sys.exit(main())
