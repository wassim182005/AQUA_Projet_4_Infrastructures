# -*- coding: utf-8 -*-
"""Accord des acteurs : ni un nom de fichier, ni un booléen, ni un modèle vide, ni une autre version ne suffisent."""
from __future__ import annotations

import shutil
import sys
import tempfile
from pathlib import Path

from outils import Bilan, jour

import partenaire as pt
from commun import FICHIERS, TRAVAIL, lire_yaml, parametres

T = Bilan("Validation du processus")
V = lire_yaml("processus.yaml")["identite"]["version"]
d = Path(tempfile.mkdtemp(prefix="accord_", dir=TRAVAIL.mkdir(parents=True, exist_ok=True) or TRAVAIL))
(d / "accord_fictif.pdf").write_bytes(b"trace fictive")
(d / "vide.pdf").write_bytes(b"")
if FICHIERS["pv"].exists():
    shutil.copy2(FICHIERS["pv"], d / "copie_du_modele.docx")
BON = {"version_examinee": V, "empreinte_examinee": pt.empreinte_processus(), "date": jour(1).strftime("%Y-%m-%d"), "signataires": ["Acteur Fictif, fonction fictive"], "trace_accord": "accord_fictif.pdf"}


def v(**k):
    return pt.validation({"validation_processus": {**BON, **k}}, projet=d)


T("dossier réel : aucune validation", pt.validation(parametres())[0], False)
T("accord complet et fictif", v()[0], True)
for nom, k, motif in (("autre version", {"version_examinee": "V0"}, "la version examinée n’est pas la version en cours"), ("processus modifié", {"empreinte_examinee": "000000000000"}, "le processus a changé depuis l’accord"),
                      ("fichier absent", {"trace_accord": "absent.pdf"}, "pièce d’accord introuvable"), ("fichier vide", {"trace_accord": "vide.pdf"}, "pièce d’accord introuvable"), ("hors du projet", {"trace_accord": "../x.pdf"}, "pièce d’accord introuvable"),
                      ("aucun signataire", {"signataires": []}, "aucun signataire indiqué"), ("signataire factice", {"signataires": ["à compléter"]}, "aucun signataire indiqué"), ("date future", {"date": jour(-2).strftime("%Y-%m-%d")}, "date d’accord non valide"),
                      ("date absente", {"date": ""}, "date d’accord non valide"), ("booléen à la place de la pièce", {"trace_accord": True}, "pièce d’accord introuvable"),
                      ("modèle vide copié", {"trace_accord": "copie_du_modele.docx"}, "la pièce indiquée est un document généré, pas un accord signé")):
    T(nom, v(**k), (False, motif))
avant = pt.lire_yaml
try:  # contenu du processus changé sans nouvelle version
    pt.lire_yaml = lambda n: {**avant(n), "etapes": []} if n == "processus.yaml" else avant(n)
    T("étapes changées, même version", v(), (False, "le processus a changé depuis l’accord"))
finally:
    pt.lire_yaml = avant
shutil.rmtree(d, ignore_errors=True)
sys.exit(T.fin())
