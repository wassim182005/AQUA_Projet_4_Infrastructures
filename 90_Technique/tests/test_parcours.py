# -*- coding: utf-8 -*-
"""Parcours complets de production, sur des copies isolées et avec des données fictives.

Usage : python tests/test_parcours.py deux | manquante | dessus | refus     (une copie par parcours)
"""
from __future__ import annotations

import json
import re
import sys
import zipfile

import openpyxl

import copie as cp
from outils import Bilan, jour

QUOI = sys.argv[1] if len(sys.argv) > 1 else "deux"
T = Bilan(f"Parcours « {QUOI} »")
P = cp.creer(QUOI)
E, C, D = P / "01_Travail_equipe", P / "02_Consolidation", P / "90_Technique" / "donnees"
F = {"scoring": E / "01_Premiere_remise/L1_Diagnostic/Scoring_RNAQES.xlsx", "registre": E / "01_Premiere_remise/L2_Repertoire_preuves/Registre_preuves.xlsx", "risques": E / "03_L4_Risques_et_KPI/Risques_et_indicateurs.xlsx",
     "pac": E / "04_L5_Actions/PAC_equipe.xlsx", "pac_global": C / "02_Seance_2/PAC_global.xlsx", "confrontation": C / "01_Seance_1/Confrontation_et_matrice_globale.xlsx", "guide": C / "03_Enquete_et_validation/Guide_entretiens_et_verifications.xlsx",
     "modele": C / "03_Enquete_et_validation/Contributions_partenaire/Modele_contribution_partenaire.xlsx", "l1": E / "01_Premiere_remise/L1_Diagnostic/Rapport_diagnostic_ecarts.docx", "l1_pdf": E / "01_Premiere_remise/L1_Diagnostic/Rapport_diagnostic_ecarts.pdf",
     "rapport": P / "03_Remise_commune_L3/Rapport_commun_Infrastructures.pdf", "deck": P / "03_Remise_commune_L3/Presentation_commune_Infrastructures.pptx", "index": P / "00_LIRE_EN_PREMIER.md", "points": P / "04_Pilotage/Points_a_confirmer.md", "pac_pdf": E / "04_L5_Actions/Plan_actions_propose.pdf", "global_pdf": C / "01_Seance_1/Diagnostic_global_domaine.pdf"}


def remplir(k: str, feuille: str, cellules: dict, cle: str | None = None) -> None:
    """cellules : {(ligne ou identifiant, en-tête) : valeur}."""
    wb = openpyxl.load_workbook(F[k])
    ws = wb[feuille]
    noms = {c for _, c in cellules}
    r0 = next(r for r in range(1, 26) if noms <= {str(c.value).strip() for c in ws[r] if c.value})
    col = {str(c.value).strip(): c.column for c in ws[r0] if c.value}
    lig = {str(ws.cell(r, col[cle]).value).strip(): r for r in range(r0 + 1, ws.max_row + 1)} if cle else {}
    for (i, c), v in cellules.items():
        ws.cell(lig[i] if cle else r0 + i, col[c]).value = v
    wb.save(F[k])


def texte(k: str) -> str:
    p = F[k]
    if p.suffix == ".pdf":
        import pymupdf
        with pymupdf.open(p) as d:
            t = " ".join(x.get_text() for x in d)
    elif p.suffix == ".pptx":
        with zipfile.ZipFile(p) as z:
            t = " ".join(re.sub(r"<[^>]+>", "", re.sub(r"</a:p>", " ", z.read(n).decode("utf-8"))) for n in sorted(z.namelist()) if re.match(r"ppt/(slides|notesSlides)/[^/]+\.xml$", n))
    else:
        t = p.read_text(encoding="utf-8")
    return re.sub(r"\s+", " ", t.replace("\u00a0", " ").replace("\u202f", " ").replace("\u2011", "-"))


def lignes(k: str, feuille: str) -> list[tuple]:
    return [tuple(None if v == "" else v for v in l) for l in openpyxl.load_workbook(F[k], data_only=True)[feuille].iter_rows(values_only=True)]


def cellule(k: str, feuille: str, ident: str, j: int):
    return next(l[j] for l in lignes(k, feuille) if l[0] == ident or len(l) > 1 and l[1] == ident)


def produire(attendu=(0, 1)) -> str:
    code, out = cp.lancer(P, "generer_tout.py")
    if code not in attendu:
        print(out[-3000:])
    T(f"production terminée (code {code})", code in attendu)
    return out


def preparer() -> None:
    """La copie part des livrables en place ; une première production n'est faite que s'ils datent d'une structure antérieure."""
    wb = openpyxl.load_workbook(F["pac"], read_only=True)
    feuilles = wb.sheetnames
    wb.close()   # en lecture seule, le fichier reste ouvert et bloquerait son remplacement
    if "Mesures_de_réalisation" not in feuilles:
        produire()


def echecs(out: str, admis=()) -> list[str]:
    """Contrôles en échec, hors ceux que les données fictives rendent forcément différents de l'état reçu."""
    return [x.strip()[:300] for x in out.splitlines() if x.strip().startswith("ÉCHEC") and not any(a in x for a in admis)]


def semantique() -> dict:
    """Valeurs de tous les classeurs et textes des documents, sans les horodatages."""
    d = {f"{k}/{ws}": lignes(k, ws) for k in ("scoring", "registre", "risques", "pac", "pac_global", "confrontation", "guide") for ws in openpyxl.load_workbook(F[k]).sheetnames}
    d["risques/Preuves_K03"] = [l for l in d["risques/Preuves_K03"] if l[0] != "Dernière mise à jour réussie"]
    d["risques/Tableau_de_bord"] = [l[:4] + l[5:] if l[0] == "K03" else l for l in d["risques/Tableau_de_bord"]]
    d.update({k: texte(k) for k in ("rapport", "deck", "index", "points", "pac_pdf", "l1_pdf")})
    d["saisies"] = json.loads((D / "saisies.json").read_text(encoding="utf-8"))
    return d


KV = 3   # rang de la colonne Valeur dans Tableau_de_bord


def deux() -> None:
    """Saisies réalistes, deux productions, retouche manuelle."""
    preparer()
    dep = F["registre"].parent / "Pieces" / "I5" / "I52" / "I522" / "I5227_rapport-fictif_2026-11-12_v1.txt"
    dep.parent.mkdir(parents=True, exist_ok=True)
    dep.write_text("Rapport fictif, créé pour un essai", encoding="utf-8")
    com = {"Type d’entrée": "Pièce", "Nature réelle": "Rapport officiel", "Détenteur confirmé": "Service fictif", "Vérifié par": "Lectrice Fictive", "Date de vérification": jour(2)}
    pieces = [{**com, "Code de preuve": "I5227", "Intitulé de la pièce": "Rapport fictif", "Support": "Numérique", "Disponibilité": "Déposée dans le dossier", "Niveau de vérification": 2, "Lieu réel de conservation": "Serveur fictif", "Fichier déposé (chemin relatif)": f"Pieces/I5/I52/I522/{dep.name}"},
              {**com, "Code de preuve": "I2312", "Intitulé de la pièce": "Journal fictif", "Support": "Papier", "Disponibilité": "Consultable sur place", "Niveau de vérification": 2, "Lieu réel de conservation": "Bureau fictif", "Référence de la trace": "Compte rendu fictif 1"},
              {"Code de preuve": "I1122", "Type d’entrée": "Constat d’absence", "Intitulé de la pièce": "Questionnaire fictif", "Référence de la trace": "Constat fictif 2", "Authentification de la trace": "Signée", "Vérifié par": "Témoin Fictif", "Date de vérification": jour(2)},
              {"Code de preuve": "I1111", "Niveau de vérification": 2}]
    remplir("registre", "Pièces", {(i, c): v for i, x in enumerate(pieces, 1) for c, v in x.items()})
    remplir("scoring", "Corrections", {(1, c): v for c, v in {"Code de preuve": "I1122", "Objet": "Note", "Nouvelle valeur": 3, "Justification": "Justification fictive", "Pièce ou source": "Constat fictif 2", "Auteur": "Auteur Fictif", "Date": jour(1), "Statut": "Acceptée"}.items()})
    remplir("risques", "Journal_mesures", {(1, c): v for c, v in {"Indicateur": "K14", "Date de mesure": jour(3), "Numérateur": 18, "Dénominateur": 20, "Pièce source": "Programme fictif"}.items()})
    remplir("risques", "Registre_risques", {("R01", "Probabilité"): 5}, "N°")
    remplir("pac", "Mesures_de_réalisation", {("PAC-01", "Numérateur mesuré"): 6, ("PAC-01", "Dénominateur mesuré"): 12, ("PAC-01", "Date de mesure"): jour(3), ("PAC-01", "Pièce source"): "Tableau fictif"}, "N°")
    remplir("pac", "Suivi_PDCA", {("PAC-14", "Raison de l’écart"): "Raison fictive"}, "N°")
    remplir("guide", "Journal_entretiens", {(1, "N° d’entretien"): "E-01", (1, "Date"): jour(4), (1, "Interlocuteur"): "Personne Fictive"})
    # contribution partenaire partielle, importée puis relue
    wb = openpyxl.load_workbook(F["modele"])
    ws = wb["Équipe_partenaire"]
    for r in range(1, 15):
        for k, v in {"Nom": "Équipe fictive B", "Membres": "Fictif Un ; Fictif Deux", "Date": jour(6), "Version": "V1", "Démarche": "Visite fictive"}.items():
            if str(ws.cell(r, 1).value or "").startswith(k):
                ws.cell(r, 2).value = v
    ws = wb["Preuves"]
    t = next(r for r in range(1, 12) if ws.cell(r, 1).value == "Code de preuve")
    for i in range(20):
        for j, v in enumerate((i % 6, "Rapport officiel", f"Constat fictif {i}", "Compte rendu fictif"), 4):
            ws.cell(t + 1 + i, j).value = v
    we = wb["Processus"]
    te = next(r for r in range(1, 12) if we.cell(r, 1).value == "Étape")
    we.cell(te + 1, 3).value, we.cell(te + 1, 4).value = "Observation fictive partenaire", "Correction fictive partenaire"
    wb.save(F["modele"].with_name("Contribution_fictive.xlsx"))
    T("import", cp.lancer(P, "integrer_partenaire.py", "Contribution_fictive.xlsx")[0], 0)
    T("relecture", cp.lancer(P, "integrer_partenaire.py", "--confirmer", "Bouba Yacine")[0], 0)
    # retouche manuelle d'un rapport Word
    import docx
    d = docx.Document(F["l1"])
    d.add_paragraph("Retouche manuelle fictive.")
    d.save(F["l1"])
    retouche = F["l1"].read_bytes()

    admis = ("Aucun chemin local", "PDF à jour", "Source rangée")
    out = produire()
    e = echecs(out, admis)
    T("première production avec saisies : seul le rapport retouché à la main est signalé comme différent des nouveaux scores", [len(e), "Mêmes scores partout" in e[0] if e else None, {n for n in re.findall(r"[\w-]+\.(?:docx|pdf|pptx|md|xlsx)", e[0])} if e else None], [1, True, {"Rapport_diagnostic_ecarts.docx", "Rapport_diagnostic_ecarts.pdf"}])
    print("  constat", e)
    a = semantique()
    T("retouche manuelle conservée", F["l1"].read_bytes() == retouche)
    T("nouvelle version rangée à part", len(list((P / "90_Technique" / "versions").glob("*/nouvelle_version/**/Rapport_diagnostic_ecarts.docx"))) >= 1)
    # Registre : colonnes P (niveau), V (justifié)
    T("K03", (cellule("registre", "Compteurs", "Codes justifiés (numérateur de l’indicateur K03)", 6), round(cellule("risques", "Tableau_de_bord", "K03", KV) * 73, 6)), (3, 3))
    T("K14", cellule("risques", "Tableau_de_bord", "K14", KV), 0.9)
    T("mesure de PAC-01", cellule("pac", "Mesures_de_réalisation", "PAC-01", 11), "En cours")
    T("cotation revue de R01", 5 in next(l for l in lignes("risques", "Registre_risques") if l[0] == "R01"))
    T("correction de note", a["saisies"]["scoring"]["Corrections"] != {} and "partielle : 20 codes sur 73" in a["index"], True)
    for k in ("rapport", "deck", "points"):
        T(f"{k} : contribution partielle affichée", "partielle : 20 codes sur 73" in a[k])
        T(f"{k} : ancienne mention retirée", "contribution de l’équipe partenaire attendue" in a[k], False)
    T("rapport : preuves à jour", "3 codes justifiés sur 73" in a["rapport"] and "consultation est documentée pour 2 codes" in a["rapport"])
    T("rapport : entrée incomplète non comptée", "4 codes justifiés" in a["rapport"], False)
    T("observation partenaire dans la confrontation", any("Observation fictive partenaire" in str(l) for l in a["confrontation/Processus_partenaire"]))
    T("processus toujours non validé", "validation des acteurs en attente" in a["rapport"])
    out = produire()
    e = echecs(out, admis)
    T("seconde production : seul le rapport retouché à la main est signalé comme différent des nouveaux scores", [len(e), "Mêmes scores partout" in e[0] if e else None, {n for n in re.findall(r"[\w-]+\.(?:docx|pdf|pptx|md|xlsx)", e[0])} if e else None], [1, True, {"Rapport_diagnostic_ecarts.docx", "Rapport_diagnostic_ecarts.pdf"}])
    print("  constat", e)
    b = semantique()
    T("deux productions identiques, hors horodatage", [k for k in a if a[k] != b[k]], [])
    for k in a:
        if a[k] != b[k]:
            print("  différence", k, next((x, y) for x, y in zip(a[k], b[k]) if x != y) if isinstance(a[k], (list, str)) else "")
    T("retouche toujours en place", F["l1"].read_bytes() == retouche)
    T("pièce déposée intacte", dep.read_text(encoding="utf-8"), "Rapport fictif, créé pour un essai")


def corriger(notes: dict) -> None:
    remplir("scoring", "Corrections", {(i, c): v for i, (k, n) in enumerate(notes.items(), 1) for c, v in {"Code de preuve": k, "Objet": "Note", "Nouvelle valeur": n, "Justification": "Justification fictive", "Pièce ou source": "Source fictive", "Auteur": "Auteur Fictif", "Date": jour(1), "Statut": "Acceptée"}.items()})


def perimes(t: str) -> list[str]:
    """57,86 % reste légitime dans l'exemple de calcul et dans l'arbitrage ARB-03 et dans la simulation de la séance 1, qui décrivent la version de départ."""
    restes = [t[max(0, x.start() - 90):x.end()] for x in re.finditer("57,86 %", t)]
    return [x for x in restes if "second calcul" not in x and "moyenne des cinq champs" not in x and "retiennent 0" not in x]


FIGES = ("Aucun champ n’atteint", "aucun champ n’atteint", "Les cinq champs sont sous la cible", "nan", "None")
ADMIS_NOTES = ("Repères du sujet",)


def manquante() -> None:
    """Note suspendue : la chaîne concernée devient incomplète partout, sans arrêt ni valeur inventée."""
    preparer()
    corriger({"I1122": "ND"})
    out = produire()
    T("aucune erreur de calcul", "Traceback" in out, False)
    print("\n".join("  constat " + x for x in echecs(out)))
    sy = {l[1]: l[7] for l in lignes("scoring", "Synthèse") if len(l) > 7 and l[1]}
    T("chaîne incomplète", [isinstance(sy[k], str) for k in ("I112", "I11", "I1", "I", "I2", "I5")], [True, True, True, True, False, False])
    T("tableau de bord : K01 sans valeur", isinstance(cellule("risques", "Tableau_de_bord", "K01", KV), str))
    for k in ("rapport", "deck", "index", "l1_pdf", "global_pdf", "points"):
        t = texte(k)
        T(f"{k} : ancien score du domaine cité seulement comme point de départ", perimes(t), [])
        T(f"{k} : aucune valeur technique", [x for x in ("None", "nan", "Traceback") if re.search(rf"\b{x}\b", t)], [])
    T("aucune contribution partenaire supposée", "contribution de l’équipe partenaire attendue" in texte("index"))
    T("aucun contrôle en échec", echecs(out), [])
    T("rapport : score indéterminé annoncé", re.search(r"indéterminé|incomplet", texte("rapport"), re.I) is not None)
    T("rapport : 72 codes notés", "72 codes" in texte("rapport"))
    T("aucun contrôle interrompu", [x for x in echecs(out) if "interrompu" in x], [])


def dessus() -> None:
    """Toutes les notes à 4 ou 5 : textes, signes et graphiques suivent."""
    preparer()
    codes = [l[0] for l in lignes("registre", "Registre") if re.fullmatch(r"I\d{4}", str(l[0]))]
    corriger({k: 5 if i % 2 else 4 for i, k in enumerate(codes[:39])})   # une ligne de correction reste libre pour les essais de controler.py
    out = produire()
    sy = {l[1]: (l[7], l[8]) for l in lignes("scoring", "Synthèse") if len(l) > 8 and l[1]}
    haut = [k for k in ("I1", "I2", "I3") if sy[k][0] >= 0.7]
    T("trois champs au-dessus de la cible", haut, ["I1", "I2", "I3"])
    T("écart positif", all(sy[k][1] > 0 for k in haut))
    print("\n".join("  constat " + x for x in echecs(out)))
    pct = lambda x: f"{100 * x:.2f}".replace(".", ",") + " %"
    for k in ("rapport", "deck", "index", "l1_pdf", "global_pdf"):
        t = texte(k)
        T(f"{k} : nouveau score du domaine", pct(sy["I"][0]) in t)
        T(f"{k} : affirmations périmées absentes", [x for x in FIGES[:3] if x in t], [])
        T(f"{k} : ancien score du domaine cité seulement comme point de départ", perimes(t), [])
    T("écart signé dans l’index", "+" in next(l for l in F["index"].read_text(encoding="utf-8").splitlines() if l.startswith("| I1 ")))
    T("contrôles : aucun échec", echecs(out, ADMIS_NOTES), [])


def refus() -> None:
    """Saisie incohérente ou production interrompue : les derniers bons fichiers restent en place."""
    octets = lambda: {k: p.read_bytes() for k, p in F.items()}
    d = {}

    def modif(ws):
        ws.cell(d["r"], 1).value = "I1111"
    wb = openpyxl.load_workbook(F["confrontation"])
    ws = wb["Confrontation"]
    d["r"] = next(r for r in range(1, 20) if ws.cell(r, 1).value == "I1112")
    bon = F["confrontation"].read_bytes()
    modif(ws)
    wb.save(F["confrontation"])
    a, sa = octets(), (D / "saisies.json").read_bytes() if (D / "saisies.json").exists() else None
    code, out = cp.lancer(P, "generer_tout.py")
    T("identifiant en double refusé", (code, "identifiant en double : I1111" in out), (3, True))
    T("aucun fichier modifié", [k for k, v in octets().items() if v != a[k]], [])
    T("saisies conservées", ((D / "saisies.json").read_bytes() if (D / "saisies.json").exists() else None) == sa)
    F["confrontation"].write_bytes(bon)
    # panne pendant la rédaction des documents Word, après la production des classeurs
    p = P / "90_Technique" / "scripts" / "d_commun.py"
    t = p.read_text(encoding="utf-8")
    p.write_text(t.replace("def ecrire(m, s, sortie=None):\n", "def ecrire(m, s, sortie=None):\n    raise RuntimeError('panne fictive')\n"), encoding="utf-8")
    a = octets()
    code, out = cp.lancer(P, "generer_tout.py")
    T("production interrompue signalée", (code, "panne fictive" in out, "remis en place" in out), (4, True, True))
    T("fichiers précédents remis en place", [k for k, v in octets().items() if v != a[k]], [])
    p.write_text(t, encoding="utf-8")
    out = produire()
    T("production suivante normale", echecs(out), [])
    produire()
    T("aucune saisie inventée par les relectures", [(k, f) for k, v in json.loads((D / "saisies.json").read_text(encoding="utf-8")).items() for f, x in v.items() if x], [])
    T("contribution partenaire toujours attendue", "contribution de l’équipe partenaire attendue" in texte("index"))


if __name__ == "__main__":
    try:
        {"deux": deux, "manquante": manquante, "dessus": dessus, "refus": refus}[QUOI]()
    finally:
        if "--garder" in sys.argv:
            print("  copie gardée :", P)
        else:
            cp.supprimer(P)
    sys.exit(T.fin())
