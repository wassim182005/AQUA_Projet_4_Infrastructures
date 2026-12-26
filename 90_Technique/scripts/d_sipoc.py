# -*- coding: utf-8 -*-
"""Livrable 3 : fiche SIPOC du processus PROC-INF, sur une seule page A4 paysage."""
from __future__ import annotations

from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT
from docx.shared import Pt

from commun import FICHIERS
from dx import ETAT_COUL, Doc, ombrer, rvb
from modele import Modele


def corps(d: Doc, m: Modele, taille: float = 9.5) -> None:
    """Tableau à cinq colonnes ; les sept macro-activités portent la couleur et le nom de leur état."""
    p = m.proc
    s = p["sipoc"]
    et = p["etapes"]
    cols = [("Fournisseurs", 4.8), ("Entrées", 5.4), ("Processus : macro-activités", 7.0), ("Sorties", 4.8), ("Clients", 4.4)]
    t = d.tableau([(n, lambda x: "", w) for n, w in cols], et, taille=taille + 0.5, apres=5, bloc=True)
    for i, e in enumerate(et, 1):
        c = t.rows[i].cells[2]
        d.rediger(c.paragraphs[0], f"**{e['id']}** {e['nom']}", taille=taille + 0.5)
        r = c.paragraphs[0].add_run("   " + m.etat_etape(e).replace(" ", "\u00a0" if len(m.etat_etape(e)) < 15 else " "))
        r.italic, r.font.size, r.font.color.rgb = True, Pt(taille - 1), rvb("gris")
        ombrer(c, ETAT_COUL[p["etats"][e["etat"]]["nom"]])
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.CENTER
    for j, cle in ((0, "fournisseurs"), (1, "entrees"), (3, "sorties"), (4, "clients")):
        c = t.cell(1, j).merge(t.cell(len(et), j))
        for q in list(c.paragraphs)[1:]:
            q._p.getparent().remove(q._p)
        for k, v in enumerate(s[cle]):
            q = c.paragraphs[0] if k == 0 else c.add_paragraph()
            q.style = d.d.styles["Cellule"]
            q.paragraph_format.space_after = Pt(4)
            q.paragraph_format.keep_with_next = True
            d.rediger(q, v, taille=taille + 0.5)


def generer(m: Modele) -> Doc:
    p = m.proc
    i = p["identite"]
    statut = "Processus validé : voir le compte rendu de revue" if m.valide else "Processus proposé — validation des acteurs en attente"
    d = Doc("Fiche SIPOC", "Livrable 3 : fiche SIPOC du processus PROC-INF", "Livrable 3 · Fiche SIPOC", statut, paysage=True, marges=(1.6, 1.6, 1.4, 1.6), taille=10)
    d.d.sections[0].different_first_page_header_footer = False
    d.p(f"Fiche SIPOC · {i['nom']}", "Title", taille=17, apres=3)
    d.p(f"**{i['id']}**, version {i['version']} · {i['finalite']}", taille=11, apres=7)
    d.tableau([("Début", lambda x: i["debut"], 5.4), ("Fin", lambda x: i["fin"], 5.0), ("Pilote", lambda x: i["pilote"], 4.2), ("Périmètre", lambda x: i["perimetre"], 6.4), ("Hors périmètre", lambda x: i["hors_perimetre"], 5.6)], [1], taille=10.5, apres=9)
    corps(d, m, 11)
    e = p["etats"]
    d.p("**Lecture des états.** " + " ".join(f"{x['nom']} : {x['sens'][0].lower() + x['sens'][1:]}" for k, x in e.items() if k != "O" or any(y["etat"] == "O" for y in p["etapes"])) + " En E1, seul un suivi informel est rapporté ; la demande numérotée est proposée.", taille=10.5, apres=4)
    d.p("**Boucles.** Un résultat non conforme en E5 renvoie à E3. La revue E7 ajuste le programme préventif, qui alimente E1. Une urgence passe d’abord par la mise en sécurité, puis rejoint E4 ; un besoin structurel passe par une étude et un arbitrage avant E3.", taille=10.5, apres=4)
    d.p("**Codes.** Les codes entre parenthèses désignent les preuves RNAQES attendues ; ils n’attestent pas l’existence des pièces. Le détail de chaque étape figure dans la cartographie et dans les fiches de processus.", taille=10.5, apres=0)
    return d


def ecrire(m, s=None, sortie=None):
    f = sortie or FICHIERS["sipoc_docx"]
    generer(m).enregistrer(f)
    return f


if __name__ == "__main__":
    from office import finaliser_word
    f = ecrire(Modele())
    print(f, finaliser_word([(f, FICHIERS["sipoc_pdf"])]), "page(s)")
