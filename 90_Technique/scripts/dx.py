# -*- coding: utf-8 -*-
"""Mise en forme commune des documents Word (python-docx) : styles, couverture, légendes, renvois, tableaux, annexes."""
from __future__ import annotations

import re
from datetime import datetime
from pathlib import Path

from docx import Document
from docx.enum.section import WD_ORIENT, WD_SECTION
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.table import WD_CELL_VERTICAL_ALIGNMENT, WD_TABLE_ALIGNMENT
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING, WD_TAB_ALIGNMENT, WD_TAB_LEADER
from docx.oxml import OxmlElement, parse_xml
from docx.oxml.ns import nsdecls, qn
from docx.shared import Cm, Pt, RGBColor

from commun import COUL, POLICE, STATUT_COUL, date_fr, fr, parametres

JETON = re.compile(r"(\*\*.+?\*\*|\{ref:[\w-]+\}|\{i:.+?\})")
CODE = re.compile(r"\b(?:PAC|REC|ARB|INT|PROC|DS|EC|RI)-(?=\d|INF)")
ETAT_COUL = {"Observé": "DDEFD9", "Rapporté": "E6EFF2", "À vérifier": "F1F3F4", "Proposé": "FBEDE1"}
FONDS = {**STATUT_COUL, **ETAT_COUL, "Partiel": "FFF0C2", "Manquant": "F3B7B2", "Conforme": "DDEFD9", "Non vérifiable": "E3E8EA"}


def rvb(nom: str) -> RGBColor:
    return RGBColor.from_string(COUL.get(nom, nom))


def _el(balise: str, **attrs):
    e = OxmlElement(balise)
    for k, v in attrs.items():
        e.set(qn(k.replace("_", ":")), str(v))
    return e


def champ(par, instruction: str, texte: str = "1", gras=None, taille=None, couleur=None):
    """Champ Word (PAGE, SEQ, REF, TOC…) avec un résultat provisoire que Word met à jour."""
    runs = []
    for genre, contenu in (("begin", None), ("instr", instruction), ("separate", None), ("texte", texte), ("end", None)):
        r = par.add_run()
        if genre == "instr":
            t = _el("w:instrText")
            t.set(qn("xml:space"), "preserve")
            t.text = f" {contenu} "
            r._r.append(t)
        elif genre == "texte":
            r.text = contenu
        else:
            r._r.append(_el("w:fldChar", w_fldCharType=genre))
        if gras is not None:
            r.bold = gras
        if taille:
            r.font.size = Pt(taille)
        if couleur:
            r.font.color.rgb = rvb(couleur)
        runs.append(r)
    return runs


def _remplir(r, t: str) -> None:
    """Écrit le texte d'un run ; le trait d'union des codes (PAC-07) devient insécable."""
    pos = 0
    for k in CODE.finditer(t):
        r.add_text(t[pos:k.end() - 1])
        r._r.append(_el("w:noBreakHyphen"))
        pos = k.end()
    if t[pos:]:
        r.add_text(t[pos:])


def ombrer(cellule, couleur: str) -> None:
    pr = cellule._tc.get_or_add_tcPr()
    for x in pr.findall(qn("w:shd")):
        pr.remove(x)
    shd = _el("w:shd", w_val="clear", w_color="auto", w_fill=COUL.get(couleur, couleur))
    # ordre imposé par le schéma : tcW, gridSpan, vMerge, tcBorders, shd, noWrap, tcMar, …, vAlign
    suite = [qn(f"w:{n}") for n in ("noWrap", "tcMar", "textDirection", "tcFitText", "vAlign", "hideMark")]
    pos = next((i for i, x in enumerate(pr) if x.tag in suite), len(pr))
    pr.insert(pos, shd)


class Doc:
    def __init__(self, titre: str, sujet: str, court: str, statut: str, paysage: bool = False, marges=(2.0, 2.0, 2.0, 2.0), taille: float = 10.5) -> None:
        """marges : haut, droite, bas, gauche, en cm. court : titre d'en-tête. statut : rappel en pied de page."""
        self.d = Document()
        self.p_ = parametres()
        self.titre_doc, self.court, self.statut = titre, court, statut
        self.taille = taille
        self._sid = 100
        self._sections = 0
        s = self.d.sections[0]
        self.marges = marges
        self._page(s, paysage)
        self._styles()
        self._reglages(titre, sujet)
        self._entete_pied(s)

    # ------------------------------------------------------------------ page et styles
    def _page(self, s, paysage: bool) -> None:
        L, H = (Cm(29.7), Cm(21.0)) if paysage else (Cm(21.0), Cm(29.7))
        s.orientation = WD_ORIENT.LANDSCAPE if paysage else WD_ORIENT.PORTRAIT
        s.page_width, s.page_height = L, H
        s.top_margin, s.right_margin, s.bottom_margin, s.left_margin = (Cm(x) for x in self.marges)
        s.header_distance, s.footer_distance = Cm(0.9), Cm(0.8)

    @property
    def largeur(self) -> float:
        """Largeur utile de la section courante, en cm."""
        s = self.d.sections[-1]
        return (s.page_width - s.left_margin - s.right_margin) / 360000

    def _styles(self) -> None:
        st = self.d.styles
        n = st["Normal"]
        n.font.name, n.font.size, n.font.color.rgb = POLICE, Pt(self.taille), rvb("texte")
        rf = n.element.get_or_add_rPr().get_or_add_rFonts()
        for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
            rf.set(qn(a), POLICE)
        n.paragraph_format.space_after, n.paragraph_format.space_before = Pt(6), Pt(0)
        n.paragraph_format.line_spacing = 1.08
        n.paragraph_format.widow_control = True
        # langue du document
        rpr = st.element.find(qn("w:docDefaults")).find(qn("w:rPrDefault")).find(qn("w:rPr"))
        for x in rpr.findall(qn("w:lang")):
            rpr.remove(x)
        rpr.append(_el("w:lang", w_val="fr-FR", w_eastAsia="fr-FR", w_bidi="ar-SA"))

        def style(nom, base=None, taille=None, gras=None, coul=None, avant=None, apres=None, suivant=None, garder=None, ital=None, inter=None):
            try:
                x = st[nom]
            except KeyError:
                x = st.add_style(nom, WD_STYLE_TYPE.PARAGRAPH)
            if base:
                x.base_style = st[base]
            f = x.font
            f.name = POLICE
            r = x.element.get_or_add_rPr().get_or_add_rFonts()
            for a in list(r.attrib):
                if "Theme" in a:
                    del r.attrib[a]
            for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
                r.set(qn(a), POLICE)
            if taille:
                f.size = Pt(taille)
            if gras is not None:
                f.bold = gras
            if ital is not None:
                f.italic = ital
            if coul:
                f.color.rgb = rvb(coul)
            pf = x.paragraph_format
            if avant is not None:
                pf.space_before = Pt(avant)
            if apres is not None:
                pf.space_after = Pt(apres)
            if garder is not None:
                pf.keep_with_next = garder
            if inter:
                pf.line_spacing = inter
            if suivant:
                x.next_paragraph_style = st[suivant]
            return x

        style("Heading 1", None, 18, True, "encre", 22, 8, "Normal", True)
        style("Heading 2", None, 13.5, True, "encre", 14, 4, "Normal", True)
        style("Heading 3", None, 11.5, True, "petrole", 10, 3, "Normal", True)
        t = style("Titre sans numéro", "Heading 1", 18, True, "encre", 0, 8, "Normal", True)
        t.element.get_or_add_pPr().append(_el("w:outlineLvl", w_val="0"))
        style("Title", None, 30, True, "encre", 0, 6)
        for b in st["Title"].element.iter(qn("w:pBdr")):
            b.getparent().remove(b)
            break
        style("Subtitle", None, 15, False, "gris", 0, 10, ital=False)
        for nom in ("Title", "Subtitle"):  # le modèle par défaut écarte les lettres
            rp = st[nom].element.get_or_add_rPr()
            for b in ("w:spacing", "w:kern"):
                for x in rp.findall(qn(b)):
                    rp.remove(x)
        style("Caption", None, 9.5, True, "encre", 10, 4, "Normal")
        style("Légende de figure", "Caption", 9.5, True, "encre", 4, 12, "Normal", False)
        style("Note", "Normal", 9, False, "gris", 2, 8)
        style("Cellule", "Normal", 9, None, None, 1, 1, inter=1.0)
        style("Chapeau", "Normal", 12, None, None, 0, 8, inter=1.12)
        for nom in ("List Bullet", "List Number"):
            style(nom, None, self.taille, None, None, 0, 3)
        for i, (av, ap, g) in enumerate(((5, 2, True), (0, 1, False)), 1):
            x = style(f"toc {i}", "Normal", 10.5 if i == 1 else 10, g, "encre" if i == 1 else None, av, ap)
            x.element.attrib.pop(qn("w:customStyle"), None)
            x.paragraph_format.left_indent = Cm(0.6 * (i - 1))
            x.paragraph_format.tab_stops.add_tab_stop(Cm(21.0 - self.marges[1] - self.marges[3]), WD_TAB_ALIGNMENT.RIGHT, WD_TAB_LEADER.DOTS)
        self._numerotation()

    def _numerotation(self) -> None:
        """Numérotation native des titres 1 et 2, listes à puces et listes numérotées redémarrables."""
        num = self.d.part.numbering_part.element
        self._abs = max([int(x.get(qn("w:abstractNumId"))) for x in num.findall(qn("w:abstractNum"))] + [0]) + 1
        niveaux = "".join(
            f'<w:lvl w:ilvl="{i}"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:pStyle w:val="{sid}"/><w:suff w:val="space"/><w:lvlText w:val="{t}"/><w:lvlJc w:val="left"/>'
            f'<w:pPr><w:ind w:left="0" w:firstLine="0"/></w:pPr></w:lvl>'
            for i, (sid, t) in enumerate((("Heading1", "%1."), ("Heading2", "%1.%2"))))
        puce = ('<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="bullet"/><w:pStyle w:val="ListBullet"/><w:lvlText w:val="•"/><w:lvlJc w:val="left"/>'
                '<w:pPr><w:ind w:left="397" w:hanging="284"/></w:pPr><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:color w:val="2F7A8C"/></w:rPr></w:lvl>')
        liste = ('<w:lvl w:ilvl="0"><w:start w:val="1"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>'
                 '<w:pPr><w:ind w:left="454" w:hanging="341"/></w:pPr><w:rPr><w:b/><w:color w:val="17414F"/></w:rPr></w:lvl>')
        defs = [("multilevel", niveaux), ("singleLevel", puce), ("singleLevel", liste)]
        premier = num.find(qn("w:num"))
        for k, (genre, lv) in enumerate(defs):
            x = parse_xml(f'<w:abstractNum {nsdecls("w")} w:abstractNumId="{self._abs + k}"><w:multiLevelType w:val="{genre}"/>{lv}</w:abstractNum>')
            premier.addprevious(x) if premier is not None else num.append(x)
        self._num_titres = self._nouveau_num(self._abs)
        self._num_puces = self._nouveau_num(self._abs + 1)
        for nom, niv, nid in (("Heading 1", 0, self._num_titres), ("Heading 2", 1, self._num_titres), ("List Bullet", 0, self._num_puces), ("Titre sans numéro", 0, 0)):
            ppr = self.d.styles[nom].element.get_or_add_pPr()
            for v in ppr.findall(qn("w:numPr")):
                ppr.remove(v)
            np = _el("w:numPr")
            if niv:
                np.append(_el("w:ilvl", w_val=niv))
            np.append(_el("w:numId", w_val=nid))
            ppr._insert_numPr(np)

    def _nouveau_num(self, abstrait: int, redemarrer: bool = False) -> int:
        num = self.d.part.numbering_part.element
        nid = max([int(x.get(qn("w:numId"))) for x in num.findall(qn("w:num"))] + [0]) + 1
        reprise = '<w:lvlOverride w:ilvl="0"><w:startOverride w:val="1"/></w:lvlOverride>' if redemarrer else ""
        num.append(parse_xml(f'<w:num {nsdecls("w")} w:numId="{nid}"><w:abstractNumId w:val="{abstrait}"/>{reprise}</w:num>'))
        return nid

    def _reglages(self, titre: str, sujet: str) -> None:
        c = self.d.core_properties
        c.title, c.subject, c.author = titre, sujet, "Équipe AQUA — Projet 4, Infrastructures & Maintenance"
        c.last_modified_by, c.language, c.comments, c.keywords = "Équipe AQUA — Projet 4", "fr-FR", "", "AQUA ; RNAQES ; domaine I"
        c.created = c.modified = datetime.strptime(str(self.p_["date_version"]), "%Y-%m-%d")
        s = self.d.settings.element
        comp = s.find(qn("w:compat"))
        if comp is None:
            comp = _el("w:compat")
            suite = [qn(f"w:{n}") for n in ("docVars", "rsids", "attachedSchema", "themeFontLang", "clrSchemeMapping", "doNotIncludeSubdocsInStats", "shapeDefaults", "decimalSymbol", "listSeparator")]
            pos = next((x for x in s if x.tag in suite or x.tag.endswith("}mathPr")), None)
            pos.addprevious(comp) if pos is not None else s.append(comp)
        for x in comp.findall(qn("w:compatSetting")):
            comp.remove(x)
        comp.append(_el("w:compatSetting", w_name="compatibilityMode", w_uri="http://schemas.microsoft.com/office/word", w_val="15"))

    def _entete_pied(self, s) -> None:
        larg = s.page_width - s.left_margin - s.right_margin
        s.different_first_page_header_footer = self._sections == 0
        s.header.is_linked_to_previous = s.footer.is_linked_to_previous = False
        for zone, gauche, droite in ((s.header, self.court, self.p_.groupe + " · AQUA, Projet 4"), (s.footer, self.statut, None)):
            p = zone.paragraphs[0]
            for r in list(p.runs):
                r._r.getparent().remove(r._r)
            p.style = self.d.styles["Note"]
            p.paragraph_format.tab_stops.clear_all()
            p.paragraph_format.tab_stops.add_tab_stop(larg, WD_TAB_ALIGNMENT.RIGHT)
            p.paragraph_format.space_after = Pt(0)
            a = p.add_run(fr(gauche) + "\t")
            a.font.size, a.font.color.rgb = Pt(8.5), rvb("gris")
            if droite:
                b = p.add_run(fr(droite))
                b.font.size, b.font.color.rgb = Pt(8.5), rvb("gris")
            else:
                x = p.add_run("Page\u00a0")
                x.font.size, x.font.color.rgb = Pt(8.5), rvb("gris")
                champ(p, "PAGE", "1", taille=8.5, couleur="gris")
                x = p.add_run(" / ")
                x.font.size, x.font.color.rgb = Pt(8.5), rvb("gris")
                champ(p, "NUMPAGES", "1", taille=8.5, couleur="gris")
        self._sections += 1

    def section(self, paysage: bool) -> None:
        """Nouvelle section, en portrait ou en paysage, sur une nouvelle page."""
        s = self.d.add_section(WD_SECTION.NEW_PAGE)
        self._page(s, paysage)
        self._entete_pied(s)

    # ------------------------------------------------------------------ texte
    def rediger(self, par, texte: str, gras=None, couleur=None, taille=None):
        """Texte avec **gras**, {i:italique} et {ref:signet}."""
        for morceau in JETON.split(texte):
            if not morceau:
                continue
            if morceau.startswith("{ref:"):
                for r in champ(par, f"REF {morceau[5:-1]} \\h", "…"):
                    if taille:
                        r.font.size = Pt(taille)
                continue
            g, i = gras, None
            if morceau.startswith("**"):
                morceau, g = morceau[2:-2], True
            elif morceau.startswith("{i:"):
                morceau, i = morceau[3:-1], True
            r = par.add_run()
            _remplir(r, fr(morceau))
            r.bold, r.italic = g, i
            if couleur:
                r.font.color.rgb = rvb(couleur)
            if taille:
                r.font.size = Pt(taille)
        return par

    def p(self, texte: str, style: str | None = None, **kw):
        par = self.d.add_paragraph(style=style)
        self.rediger(par, texte, **{k: v for k, v in kw.items() if k in ("gras", "couleur", "taille")})
        if kw.get("garder"):
            par.paragraph_format.keep_with_next = True
        if kw.get("centre"):
            par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if kw.get("apres") is not None:
            par.paragraph_format.space_after = Pt(kw["apres"])
        if kw.get("avant") is not None:
            par.paragraph_format.space_before = Pt(kw["avant"])
        return par

    def titre(self, texte: str, niveau: int = 1, numero: bool = True, saut: bool = False):
        par = self.d.add_paragraph(style=f"Heading {niveau}" if numero or niveau > 1 else "Titre sans numéro")
        self.rediger(par, texte)
        if saut:
            par.paragraph_format.page_break_before = True
            av = par._p.getprevious()   # l'espace laissé après un tableau ne doit pas créer à lui seul une page blanche
            if av is not None and av.tag == qn("w:p") and not av.xpath(".//w:t | .//w:drawing | ./w:pPr/w:sectPr"):
                for x in av.xpath("./w:pPr/w:spacing"):
                    x.set(qn("w:line"), "20")
        return par

    def puces(self, lignes: list[str]) -> None:
        for t in lignes:
            self.rediger(self.d.add_paragraph(style="List Bullet"), t)

    def numeros(self, lignes: list[str]) -> None:
        nid = self._nouveau_num(self._abs + 2, True)
        for t in lignes:
            par = self.d.add_paragraph(style="List Number")
            ppr = par._p.get_or_add_pPr()
            np = _el("w:numPr")
            np.append(_el("w:ilvl", w_val=0))
            np.append(_el("w:numId", w_val=nid))
            ppr._insert_numPr(np)
            self.rediger(par, t)

    def saut(self) -> None:
        from docx.enum.text import WD_BREAK
        self.d.add_paragraph().add_run().add_break(WD_BREAK.PAGE)

    def tdm(self, titre: str = "Table des matières", niveaux: str = "1-2", saut: bool = True) -> None:
        par = self.d.add_paragraph(style="Normal")
        r = par.add_run(titre)
        r.bold, r.font.size, r.font.color.rgb = True, Pt(18), rvb("encre")
        par.paragraph_format.page_break_before = saut
        par.paragraph_format.keep_with_next = True
        par.paragraph_format.space_before = Pt(0 if saut else 20)
        par.paragraph_format.space_after = Pt(8)
        champ(self.d.add_paragraph(), f'TOC \\o "{niveaux}" \\h \\z \\u', "Mettre à jour la table dans Word (F9).")

    # ------------------------------------------------------------------ légendes et renvois
    def legende(self, genre: str, texte: str, signet: str | None = None, dessous: bool = False):
        par = self.d.add_paragraph(style="Légende de figure" if dessous else "Caption")
        if not dessous:
            par.paragraph_format.keep_with_next = True
        self._sid += 1
        if signet:
            par._p.append(_el("w:bookmarkStart", w_id=self._sid, w_name=signet))
        par.add_run(genre + "\u00a0")
        champ(par, f"SEQ {genre} \\* ARABIC", "1")
        if signet:
            par._p.append(_el("w:bookmarkEnd", w_id=self._sid))
        par.add_run(fr(" — " + texte))
        return par

    def figure(self, image: Path, texte: str, alt: str, largeur: float | None = None, signet: str | None = None, source: str | None = None) -> None:
        par = self.d.add_paragraph()
        par.alignment = WD_ALIGN_PARAGRAPH.CENTER
        par.paragraph_format.keep_with_next = True
        par.paragraph_format.space_after = Pt(2)
        par.paragraph_format.line_spacing_rule = WD_LINE_SPACING.SINGLE
        forme = par.add_run().add_picture(str(image), width=Cm(min(largeur or self.largeur, self.largeur)))
        dp = forme._inline.docPr
        dp.set("descr", alt)
        dp.set("title", texte[:120])
        leg = self.legende("Figure", texte, signet, dessous=True)
        leg.alignment = WD_ALIGN_PARAGRAPH.CENTER
        if source:
            leg.paragraph_format.space_after = Pt(2)
            leg.paragraph_format.keep_with_next = True
            n = self.p(source, "Note", centre=True)
            n.paragraph_format.space_after = Pt(10)

    # ------------------------------------------------------------------ tableaux
    def cellule(self, c, valeur, gras=None, centre=False, couleur=None, fond=None, taille=None) -> None:
        lignes = [str(x) for x in valeur] if isinstance(valeur, (list, tuple)) else str("" if valeur is None else valeur).split("\n")
        for i, t in enumerate(lignes):
            par = c.paragraphs[0] if i == 0 else c.add_paragraph()
            par.style = self.d.styles["Cellule"]
            if centre:
                par.alignment = WD_ALIGN_PARAGRAPH.CENTER
            self.rediger(par, t, gras=gras, couleur=couleur, taille=taille)
        c.vertical_alignment = WD_CELL_VERTICAL_ALIGNMENT.TOP
        if fond:
            ombrer(c, fond)

    def tableau(self, cols: list[tuple], lignes: list, legende: str | None = None, signet: str | None = None, taille: float = 9,
                tete: bool = True, total: bool = False, apres: float = 8, statut_fond: bool = True, insecable: bool = True, bloc: bool | None = None, colle: bool = False) -> object:
        """cols : (en-tête, clé ou fonction(x), largeur en cm, options). Options : gras, centre, fond (couleur ou fonction(valeur)), neutre (aucune couleur d'état).
        bloc : garde tout le tableau sur une page (par défaut, jusqu'à huit lignes). colle : le garde aussi avec ce qui suit."""
        if legende:
            self.legende("Tableau", legende, signet)
        larg = [c[2] for c in cols]
        k = self.largeur / sum(larg)
        larg = [x * k for x in larg]
        t = self.d.add_table(rows=0, cols=len(cols))
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        pr = t._tbl.tblPr
        for b in ("w:tblBorders", "w:tblCellMar", "w:tblLayout"):
            for x in pr.findall(qn(b)):
                pr.remove(x)
        bords = "".join(f'<w:{c} w:val="single" w:sz="4" w:space="0" w:color="{COUL["filet"]}"/>' for c in ("top", "left", "bottom", "right", "insideH", "insideV"))
        marge = "".join(f'<w:{c} w:w="{v}" w:type="dxa"/>' for c, v in (("top", 28), ("left", 70), ("bottom", 28), ("right", 70)))
        for x in (f'<w:tblBorders {nsdecls("w")}>{bords}</w:tblBorders>', f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>', f'<w:tblCellMar {nsdecls("w")}>{marge}</w:tblCellMar>'):
            look = pr.find(qn("w:tblLook"))
            look.addprevious(parse_xml(x)) if look is not None else pr.append(parse_xml(x))
        for g, w in zip(t._tbl.tblGrid.findall(qn("w:gridCol")), larg):
            g.set(qn("w:w"), str(round(w * 567)))

        def rangee(entete=False):
            r = t.add_row()
            trpr = r._tr.get_or_add_trPr()
            if insecable or entete:
                trpr.append(_el("w:cantSplit"))
            if entete:
                trpr.append(_el("w:tblHeader"))
            for c, w in zip(r.cells, larg):
                c.width = Cm(w)
            return r

        if tete:
            r = rangee(True)
            for c, col in zip(r.cells, cols):
                self.cellule(c, col[0], gras=True, centre=len(col) > 3 and col[3].get("centre", False), couleur="blanc", fond="encre", taille=taille)
        for i, x in enumerate(lignes):
            r = rangee()
            fin = total and i == len(lignes) - 1
            for c, col in zip(r.cells, cols):
                o = col[3] if len(col) > 3 else {}
                v = col[1](x) if callable(col[1]) else x.get(col[1], "")
                if isinstance(v, list):
                    v = ", ".join(str(y) for y in v)
                f = o.get("fond")
                f = f(x) if callable(f) else f
                if f is None and statut_fond and isinstance(v, str) and not o.get("neutre"):
                    f = FONDS.get(v)
                self.cellule(c, v, gras=True if (fin or o.get("gras")) else None, centre=o.get("centre", False), couleur=o.get("couleur"),
                             fond="clair" if fin and not f else f, taille=o.get("taille", taille))
        if len(lignes) <= 8 if bloc is None else bloc:
            for r in t.rows if colle else t.rows[:-1]:
                for c in r.cells:
                    for par in c.paragraphs:
                        par.paragraph_format.keep_with_next = True
        if apres is not None:
            self._espace(apres, colle)
        return t

    def rubriques(self, lignes: list[tuple[str, str]], gauche: float = 3.6, taille: float = 9.5, apres: float = 8, legende: str | None = None, signet: str | None = None) -> object:
        """Tableau à deux colonnes : rubrique en gras, contenu."""
        return self.tableau([("Rubrique", lambda x: x[0], gauche, {"gras": True, "fond": "tres_clair", "couleur": "encre"}), ("Contenu", lambda x: x[1], self.largeur - gauche)],
                            lignes, legende, signet, taille=taille, tete=False, apres=apres, statut_fond=False, bloc=True)

    def encadre(self, titre: str | None, lignes: list[str], fond: str = "clair", apres: float = 8, puces: bool = False, taille: float | None = None) -> None:
        """Bloc mis en avant par un fond uni (sans filet ni bande)."""
        self._espace(5)
        t = self.d.add_table(rows=1, cols=1)
        t.alignment = WD_TABLE_ALIGNMENT.CENTER
        t.autofit = False
        pr = t._tbl.tblPr
        m = "".join(f'<w:{c} w:w="{v}" w:type="dxa"/>' for c, v in (("top", 110), ("left", 170), ("bottom", 110), ("right", 170)))
        look = pr.find(qn("w:tblLook"))
        for x in (f'<w:tblLayout {nsdecls("w")} w:type="fixed"/>', f'<w:tblCellMar {nsdecls("w")}>{m}</w:tblCellMar>'):
            for v in pr.findall(qn("w:tblLayout")) if "tblLayout" in x else []:
                pr.remove(v)
            look.addprevious(parse_xml(x)) if look is not None else pr.append(parse_xml(x))
        t._tbl.tblGrid.findall(qn("w:gridCol"))[0].set(qn("w:w"), str(round(self.largeur * 567)))
        c = t.rows[0].cells[0]
        t.rows[0]._tr.get_or_add_trPr().append(_el("w:cantSplit"))
        c.width = Cm(self.largeur)
        ombrer(c, fond)
        premier = True
        if titre:
            par = c.paragraphs[0]
            self.rediger(par, titre, gras=True, couleur="encre", taille=(taille or self.taille) + 0.5)
            par.paragraph_format.space_after = Pt(3)
            premier = False
        for i, x in enumerate(lignes):
            par = c.paragraphs[0] if premier else c.add_paragraph()
            premier = False
            if puces:
                par.style = self.d.styles["List Bullet"]
            self.rediger(par, x, taille=taille)
            par.paragraph_format.space_after = Pt(0 if i == len(lignes) - 1 else 3)
        self._espace(apres)

    def _espace(self, points: float, colle: bool = False) -> None:
        """Paragraphe vide de hauteur fixe, pour espacer deux blocs."""
        q = self.d.add_paragraph()
        q.paragraph_format.keep_with_next = colle
        q.paragraph_format.space_after = Pt(0)
        q.paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
        q.paragraph_format.line_spacing = Pt(max(points, 1))

    # ------------------------------------------------------------------ équations
    def equation(self, *morceaux: str) -> None:
        """Équation native Word. Morceaux : « a_b » indice, « a/b » fraction (séparateur ⁄), texte simple sinon."""
        def r(t):
            return f'<m:r><w:rPr><w:rFonts w:ascii="Cambria Math" w:hAnsi="Cambria Math"/></w:rPr><m:t xml:space="preserve">{t}</m:t></m:r>'

        def atome(t):
            if "_" in t:
                a, b = t.split("_", 1)
                return f"<m:sSub><m:e>{r(a)}</m:e><m:sub>{r(b)}</m:sub></m:sSub>"
            return r(t)

        def terme(t):
            if "⁄" in t:
                a, b = t.split("⁄", 1)
                return f"<m:f><m:num>{suite(a)}</m:num><m:den>{suite(b)}</m:den></m:f>"
            return suite(t)

        def suite(t):
            return "".join(atome(x) for x in re.split(r"(?<=\s)|(?=\s)", t) if x)

        x = "".join(terme(t) for t in morceaux)
        par = self.d.add_paragraph()
        par.paragraph_format.space_after = Pt(6)
        par._p.append(parse_xml(f'<m:oMathPara xmlns:m="http://schemas.openxmlformats.org/officeDocument/2006/math" {nsdecls("w")}><m:oMathParaPr><m:jc m:val="left"/></m:oMathParaPr><m:oMath>{x}</m:oMath></m:oMathPara>'))

    # ------------------------------------------------------------------ couverture
    def couverture(self, sous_titre: str, statuts: list[str], infos: list[tuple[str, str]] | None = None, auteurs: bool = True, avertissement: str | None = None) -> None:
        self.p(f"{self.p_['module']} · {self.p_['projet']}", "Subtitle", apres=70)
        self.p(self.titre_doc, "Title")
        self.p(sous_titre, "Subtitle", apres=24)
        self.encadre("État du document", statuts, "accent_clair", apres=16)
        lignes = [("Groupe", self.p_.groupe), ("Référentiel", f"{self.p_['referentiel']}, {self.p_['domaine']}"), ("Version", date_fr(str(self.p_["date_version"]))), *(infos or [])]
        self.rubriques(lignes, 4.0, 10, apres=14)
        if auteurs:
            self.p("Auteurs", gras=True, couleur="encre", taille=12, garder=True, apres=4)
            self.tableau([("Nom", "nom", 3.2, {"gras": True}), ("Prénom", "prenom", 3.6), ("Responsabilité déclarée", "role", 10.2)], self.p_["equipe"], taille=9.5, apres=8)
        if avertissement:
            self.p(avertissement, "Note")

    def enregistrer(self, p: Path) -> None:
        p.parent.mkdir(parents=True, exist_ok=True)
        fin = self.d.paragraphs[-1] if self.d.paragraphs else None
        if fin is not None and not fin.text and fin.paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY:
            fin.paragraph_format.line_spacing = Pt(1)  # le paragraphe qui suit le dernier tableau ne doit pas ouvrir une page
        self.d.save(p)
