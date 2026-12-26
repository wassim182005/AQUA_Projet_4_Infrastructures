# -*- coding: utf-8 -*-
"""Mise en forme commune des présentations (python-pptx, 16:9) : thème, dispositions, textes, formes, connecteurs attachés, graphiques natifs."""
from __future__ import annotations

import copy
import re
from datetime import datetime
from pathlib import Path

from lxml import etree
from pptx import Presentation
from pptx.chart.data import CategoryChartData
from pptx.dml.color import RGBColor
from pptx.enum.chart import XL_CHART_TYPE, XL_LABEL_POSITION, XL_TICK_LABEL_POSITION, XL_TICK_MARK
from pptx.enum.dml import MSO_LINE_DASH_STYLE, MSO_THEME_COLOR
from pptx.enum.shapes import MSO_SHAPE
from pptx.enum.text import MSO_ANCHOR, MSO_AUTO_SIZE, PP_ALIGN
from pptx.opc.constants import RELATIONSHIP_TYPE as RT
from pptx.oxml import parse_xml
from pptx.oxml.ns import nsdecls, qn
from pptx.util import Emu, Inches, Pt

from commun import COUL, POLICE, STATUT_COUL, fr, parametres

THEME = {"dk1": COUL["texte"], "lt1": COUL["blanc"], "dk2": COUL["encre"], "lt2": COUL["clair"], "accent1": COUL["petrole"], "accent2": COUL["accent"],
         "accent3": COUL["gris"], "accent4": "8DB4BF", "accent5": "E0A458", "accent6": "A8443A", "hlink": COUL["petrole"], "folHlink": COUL["gris"]}
TC = MSO_THEME_COLOR
SCHEMA = {"texte": TC.TEXT_1, "blanc": TC.BACKGROUND_1, "encre": TC.TEXT_2, "clair": TC.BACKGROUND_2, "petrole": TC.ACCENT_1, "accent": TC.ACCENT_2, "gris": TC.ACCENT_3}
JETON = re.compile(r"(\*\*.+?\*\*)")
M_G = 0.55  # marge latérale
HAUT, DROITE, BAS, GAUCHE = 0, 3, 2, 1  # points d'attache des connecteurs


def teinte(cible, nom: str) -> None:
    """Affecte une couleur du thème (ou une valeur hexadécimale hors thème)."""
    if nom in SCHEMA:
        cible.theme_color = SCHEMA[nom]
    else:
        cible.rgb = RGBColor.from_string(COUL.get(nom, nom))


class Deck:
    def __init__(self, titre: str, sujet: str, statut: str, largeur: float = 13.333, hauteur: float = 7.5) -> None:
        self.prs = Presentation()
        self.p_ = parametres()
        self.W, self.H, self.statut = largeur, hauteur, statut
        self.prs.slide_width, self.prs.slide_height = Inches(largeur), Inches(hauteur)
        self._theme()
        self._dispositions()
        c = self.prs.core_properties
        c.title, c.subject, c.author = titre, sujet, "Équipe AQUA — Projet 4, Infrastructures & Maintenance"
        c.last_modified_by, c.language, c.keywords, c.comments = "Équipe AQUA — Projet 4", "fr-FR", "AQUA ; RNAQES ; domaine I", ""
        c.created = c.modified = datetime.strptime(str(self.p_["date_version"]), "%Y-%m-%d")

    # ------------------------------------------------------------------ thème et dispositions
    def _theme(self) -> None:
        part = self.prs.slide_master.part.part_related_by(RT.THEME)
        x = etree.fromstring(part.blob)
        a = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
        x.set("name", "AQUA Infrastructures")
        cs = x.find(f".//{a}clrScheme")
        cs.set("name", "AQUA")
        for k, v in THEME.items():
            e = cs.find(a + k)
            for f in list(e):
                e.remove(f)
            etree.SubElement(e, a + "srgbClr").set("val", v)
        fs = x.find(f".//{a}fontScheme")
        fs.set("name", "AQUA")
        for g in ("majorFont", "minorFont"):
            fs.find(a + g).find(a + "latin").set("typeface", POLICE)
        part._blob = etree.tostring(x, xml_declaration=True, encoding="UTF-8", standalone=True)

    def _dispositions(self) -> None:
        noms = {"Title Slide": "Couverture", "Title Only": "Titre et contenu libre", "Title and Content": "Titre et texte"}
        for l in list(self.prs.slide_layouts):
            if l.name in noms:
                l.name = noms[l.name]
            else:
                self.prs.slide_layouts.remove(l)
        self.L = {l.name: l for l in self.prs.slide_layouts}
        for porteur in (self.prs.slide_master, *self.prs.slide_layouts):
            couv = getattr(porteur, "name", "") == "Couverture"
            for ph in porteur.placeholders:
                t = ph.placeholder_format.type
                nom = str(t)
                if "TITLE" in nom and "SUBTITLE" not in nom:
                    self._poser(ph, *((M_G + 0.2, 1.55, 7.2, 2.1) if couv else (M_G, 0.38, self.W - 2 * M_G, 0.95)))
                elif "SUBTITLE" in nom:
                    self._poser(ph, M_G + 0.2, 3.75, 7.2, 0.9)
                elif "SLIDE_NUMBER" in nom:
                    self._poser(ph, self.W - M_G - 0.9, self.H - 0.42, 0.9, 0.28)
                elif "FOOTER" in nom:
                    self._poser(ph, M_G, self.H - 0.42, self.W - 2 * M_G - 1.1, 0.28)
                elif "DATE" in nom:
                    ph._element.getparent().remove(ph._element)
                else:
                    self._poser(ph, M_G, 1.6, self.W - 2 * M_G, self.H - 2.3)
        # styles de texte du masque
        st = self.prs.slide_master._element.find(qn("p:txStyles"))
        t = st.find(qn("p:titleStyle")).find(qn("a:lvl1pPr"))
        t.set("algn", "l")
        d = t.find(qn("a:defRPr"))
        d.set("sz", "2800")
        d.set("b", "1")
        for f in d.findall(qn("a:solidFill")):
            d.remove(f)
        d.insert(0, parse_xml(f'<a:solidFill {nsdecls("a")}><a:schemeClr val="tx2"/></a:solidFill>'))
        b = st.find(qn("p:bodyStyle"))
        for i, sz in enumerate((2000, 1800, 1600, 1600, 1600), 1):
            x = b.find(qn(f"a:lvl{i}pPr"))
            if x is not None:
                x.find(qn("a:defRPr")).set("sz", str(sz))
        for porteur in (self.prs.slide_master, *self.prs.slide_layouts):
            for ph in porteur.placeholders:
                nom = str(ph.placeholder_format.type)
                bp = ph._element.txBody.find(qn("a:bodyPr"))
                for k in ("lIns", "rIns", "tIns", "bIns"):
                    bp.set(k, "0")
                if "TITLE" in nom and "SUBTITLE" not in nom:
                    bp.set("anchor", "b" if getattr(porteur, "name", "") == "Couverture" else "t")
                    for f in list(bp):
                        bp.remove(f)
                    etree.SubElement(bp, qn("a:normAutofit"))
                if "FOOTER" in nom or "SLIDE_NUMBER" in nom:
                    bp.set("anchor", "ctr")
                    ls = ph._element.txBody.find(qn("a:lstStyle"))
                    for f in list(ls):
                        ls.remove(f)
                    al = "r" if "SLIDE_NUMBER" in nom else "l"
                    ls.append(parse_xml(f'<a:lvl1pPr {nsdecls("a")} algn="{al}"><a:defRPr sz="1100"><a:solidFill><a:schemeClr val="accent3"/></a:solidFill></a:defRPr></a:lvl1pPr>'))
        # couverture sur fond foncé
        c = self.L["Couverture"]
        c.background.fill.solid()
        c.background.fill.fore_color.theme_color = TC.TEXT_2
        for ph in c.placeholders:
            nom = str(ph.placeholder_format.type)
            if "FOOTER" in nom or "SLIDE_NUMBER" in nom:
                ph._element.getparent().remove(ph._element)
                continue
            ls = ph._element.txBody.find(qn("a:lstStyle"))
            for f in list(ls):
                ls.remove(f)
            sz, col = ("2000", "lt2") if "SUBTITLE" in nom else ("4000", "bg1")
            ls.append(parse_xml(f'<a:lvl1pPr {nsdecls("a")} marL="0" indent="0" algn="l"><a:buNone/><a:defRPr sz="{sz}" b="{0 if "SUBTITLE" in nom else 1}"><a:solidFill><a:schemeClr val="{"bg2" if col == "lt2" else col}"/></a:solidFill></a:defRPr></a:lvl1pPr>'))

    @staticmethod
    def _poser(sh, x, y, w, h) -> None:
        sh.left, sh.top, sh.width, sh.height = Inches(x), Inches(y), Inches(w), Inches(h)

    # ------------------------------------------------------------------ diapositives
    def diapo(self, titre: str | None, notes: str | None = None, disposition: str = "Titre et contenu libre"):
        s = self.prs.slides.add_slide(self.L[disposition])
        if titre is not None:
            s.shapes.title.text_frame.text = fr(titre)
        if disposition != "Couverture":
            for ph in self.L[disposition].placeholders:  # pied de page et numéro, visibles sur la diapositive
                nom = str(ph.placeholder_format.type)
                if "FOOTER" in nom or "SLIDE_NUMBER" in nom:
                    e = copy.deepcopy(ph._element)
                    s.shapes._spTree.append(e)
                    if "FOOTER" in nom:
                        tb = e.find(qn("p:txBody"))
                        for p in tb.findall(qn("a:p")):
                            tb.remove(p)
                        tb.append(parse_xml(f'<a:p {nsdecls("a")}><a:r><a:rPr lang="fr-FR"/><a:t>{_xml(fr(f"{self.p_.groupe} · AQUA, Projet 4 · {self.statut}"))}</a:t></a:r></a:p>'))
        if notes:
            s.notes_slide.notes_text_frame.text = fr(notes)
        return s

    # ------------------------------------------------------------------ textes et formes
    def ecrire(self, tf, lignes, taille=16, couleur="texte", gras=False, align=None, apres=4, puces=False, interligne=None) -> None:
        """lignes : texte ou liste ; un élément peut être (texte, {taille, couleur, gras, apres, align}). **…** met en gras."""
        lignes = [lignes] if isinstance(lignes, (str, tuple)) else lignes
        for i, l in enumerate(lignes):
            t, o = l if isinstance(l, tuple) else (l, {})
            p = tf.paragraphs[0] if i == 0 else tf.add_paragraph()
            al = o.get("align", align) or "gauche"
            if al:
                p.alignment = {"centre": PP_ALIGN.CENTER, "droite": PP_ALIGN.RIGHT, "gauche": PP_ALIGN.LEFT}[al]
            p.space_after = Pt(o.get("apres", apres) if i < len(lignes) - 1 else 0)
            if interligne:
                p.line_spacing = interligne
            if o.get("puce", puces):
                pr = p._p.get_or_add_pPr()
                pr.set("marL", "200025")
                pr.set("indent", "-200025")
                for x in (f'<a:buClr {nsdecls("a")}><a:schemeClr val="accent1"/></a:buClr>', f'<a:buFont {nsdecls("a")} typeface="Arial"/>', f'<a:buChar {nsdecls("a")} char="•"/>'):
                    pr.append(parse_xml(x))
            for k, bout in enumerate(str(t).split("\n")):
                if k:
                    p.add_line_break()
                for m in JETON.split(bout):
                    if not m:
                        continue
                    r = p.add_run()
                    r.text = fr(m[2:-2] if m.startswith("**") else m)
                    f = r.font
                    f.size, f.bold = Pt(o.get("taille", taille)), True if m.startswith("**") else o.get("gras", gras)
                    if o.get("italique"):
                        f.italic = True
                    teinte(f.color, o.get("couleur", couleur))
                    r._r.get_or_add_rPr().set("lang", "fr-FR")

    def texte(self, s, x, y, w, h, lignes, nom: str | None = None, ancre="haut", **kw):
        b = s.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = b.text_frame
        tf.word_wrap, tf.auto_size = True, MSO_AUTO_SIZE.NONE
        tf.margin_left = tf.margin_right = tf.margin_top = tf.margin_bottom = 0
        tf.vertical_anchor = {"haut": MSO_ANCHOR.TOP, "milieu": MSO_ANCHOR.MIDDLE, "bas": MSO_ANCHOR.BOTTOM}[ancre]
        self.ecrire(tf, lignes, **kw)
        if nom:
            b.name = nom
        return b

    def forme(self, s, genre, x, y, w, h, lignes=None, fond: str | None = "clair", trait: str | None = None, epais=1.25, tirets=False, nom=None, marge=(0.12, 0.08), ancre="milieu", alt: str | None = None, **kw):
        g = {"rect": MSO_SHAPE.RECTANGLE, "arrondi": MSO_SHAPE.ROUNDED_RECTANGLE, "losange": MSO_SHAPE.DIAMOND, "rond": MSO_SHAPE.OVAL, "chevron": MSO_SHAPE.CHEVRON,
             "borne": MSO_SHAPE.FLOWCHART_TERMINATOR, "pentagone": MSO_SHAPE.PENTAGON}.get(genre, genre)
        f = s.shapes.add_shape(g, Inches(x), Inches(y), Inches(w), Inches(h))
        st = f._element.find(qn("p:style"))
        if st is not None:
            f._element.remove(st)
        if genre == "arrondi":
            f.adjustments[0] = min(0.5, 0.07 / min(w, h))
        if fond:
            f.fill.solid()
            teinte(f.fill.fore_color, fond)
        else:
            f.fill.background()
        if trait:
            f.line.width = Pt(epais)
            teinte(f.line.color, trait)
            if tirets:
                f.line.dash_style = MSO_LINE_DASH_STYLE.DASH
        else:
            f.line.fill.background()
        tf = f.text_frame
        tf.word_wrap = True
        tf.margin_left = tf.margin_right = Inches(marge[0])
        tf.margin_top = tf.margin_bottom = Inches(marge[1])
        tf.vertical_anchor = {"haut": MSO_ANCHOR.TOP, "milieu": MSO_ANCHOR.MIDDLE, "bas": MSO_ANCHOR.BOTTOM}[ancre]
        if lignes:
            self.ecrire(tf, lignes, **kw)
        if nom:
            f.name = nom
        if alt:
            f._element.find(".//" + qn("p:cNvPr")).set("descr", alt)
        return f

    # ------------------------------------------------------------------ connecteurs attachés
    def relier(self, s, a, pa: int, b, pb: int, forme: str = "droit", couleur="gris", epais=1.75, tirets=False, reglages: tuple = (), nom=None, pointe=True, pointe_debut=False):
        """Relie le point pa de a au point pb de b. forme : droit, coude2 (L), coude3 (Z ou U), coude4.
        reglages : position absolue, en pouces, des segments intermédiaires (x pour un segment vertical, y pour un horizontal)."""
        x1, y1 = _attache(a, pa)
        x2, y2 = _attache(b, pb)
        e = f"""<p:cxnSp {nsdecls('p', 'a')}><p:nvCxnSpPr><p:cNvPr id="0" name="{_xml(nom or 'Flèche')}"/><p:cNvCxnSpPr><a:stCxn id="{a.shape_id}" idx="{pa}"/><a:endCxn id="{b.shape_id}" idx="{pb}"/></p:cNvCxnSpPr><p:nvPr/></p:nvCxnSpPr>
        <p:spPr>{_geometrie(x1, y1, x2, y2, pa, forme, reglages)}<a:ln w="{round(epais * 12700)}">{_remplissage(couleur)}{'<a:prstDash val="dash"/>' if tirets else ''}<a:round/>{'<a:headEnd type="triangle" w="med" len="med"/>' if pointe_debut else ''}{'<a:tailEnd type="triangle" w="med" len="med"/>' if pointe else ''}</a:ln></p:spPr></p:cxnSp>"""
        x = parse_xml(e)
        x.find(".//" + qn("p:cNvPr")).set("id", str(max(int(v.get("id")) for v in s.shapes._spTree.iter(qn("p:cNvPr"))) + 1))
        s.shapes._spTree.append(x)
        return x

    # ------------------------------------------------------------------ tableaux
    def tableau(self, s, x, y, larg: list[float], tete: list[str] | None, lignes: list[list], taille=14, haut_tete=0.4, haut=0.4, centre: set[int] = frozenset(), gras: set[int] = frozenset(),
                fonds=None, nom="Tableau", marge=(0.08, 0.04)):
        n = len(lignes) + (1 if tete else 0)
        g = s.shapes.add_table(n, len(larg), Inches(x), Inches(y), Inches(sum(larg)), Inches(0.1))
        g.name = nom
        t = g.table
        pr = t._tbl.tblPr
        for k in ("bandRow", "firstRow"):
            pr.set(k, "0")
        if tete:
            pr.set("firstRow", "1")
        sid = pr.find(qn("a:tableStyleId"))
        if sid is not None:
            sid.text = "{5940675A-B579-460E-94D1-54222C63F5DA}"  # « Aucun style, grille du tableau »
        for c, w in zip(t.columns, larg):
            c.width = Inches(w)
        tout = ([tete] if tete else []) + lignes
        for i, l in enumerate(tout):
            entete = bool(tete) and i == 0
            t.rows[i].height = Inches(haut_tete if entete else (haut[i - (1 if tete else 0)] if isinstance(haut, (list, tuple)) else haut))
            for j, v in enumerate(l):
                c = t.cell(i, j)
                c.margin_left = c.margin_right = Inches(marge[0])
                c.margin_top = c.margin_bottom = Inches(marge[1])
                c.vertical_anchor = MSO_ANCHOR.MIDDLE
                self.ecrire(c.text_frame, v if v not in (None, "") else " ", taille=taille, couleur="blanc" if entete else "texte", gras=entete or j in gras, align="centre" if j in centre else None, apres=1)
                f = "encre" if entete else (fonds(i - (1 if tete else 0), j, v) if fonds else None)
                if f is None and isinstance(v, str):
                    f = STATUT_COUL.get(v)
                if f:
                    c.fill.solid()
                    teinte(c.fill.fore_color, f)
                else:
                    c.fill.background()
                tcpr = c._tc.get_or_add_tcPr()
                for k, b in enumerate(("lnL", "lnR", "lnT", "lnB")):
                    ln = parse_xml(f'<a:{b} {nsdecls("a")} w="6350"><a:solidFill><a:srgbClr val="{COUL["filet"]}"/></a:solidFill></a:{b}>')
                    tcpr.insert(k, ln)
        return g

    # ------------------------------------------------------------------ graphiques natifs
    def barres(self, s, x, y, w, h, categories: list[str], valeurs: list[float], cible: float | None = None, couleurs: list[str] | None = None, fmt='0.00\\ "%"', maxi=100, horizontal=False,
               taille=14, nom="Graphique", alt="", nom_serie="Score", ecart=60, nom_cible="Cible"):
        d = CategoryChartData(number_format=fmt)
        d.categories = [fr(c) for c in categories]
        d.add_series(nom_serie, valeurs)
        if cible is not None:
            d.add_series(nom_cible, [cible] * len(valeurs))
        g = s.shapes.add_chart(XL_CHART_TYPE.BAR_CLUSTERED if horizontal else XL_CHART_TYPE.COLUMN_CLUSTERED, Inches(x), Inches(y), Inches(w), Inches(h), d)
        g.name = nom
        g._element.find(".//" + qn("p:cNvPr")).set("descr", alt)
        ch = g.chart
        ch.has_legend = ch.has_title = False
        ch.font.size = Pt(taille)
        teinte(ch.font.color, "texte")
        pl = ch.plots[0]
        pl.gap_width = ecart
        ser = pl.series[0]
        ser.format.fill.solid()
        teinte(ser.format.fill.fore_color, "petrole")
        ser.invert_if_negative = False
        for i, c in enumerate(couleurs or []):
            if c and c != "petrole":
                pt = ser.points[i]
                pt.format.fill.solid()
                teinte(pt.format.fill.fore_color, c)
        dl = ser.data_labels
        dl.show_value, dl.number_format, dl.number_format_is_linked = True, fmt, False
        dl.position = XL_LABEL_POSITION.INSIDE_END if cible is not None else XL_LABEL_POSITION.OUTSIDE_END
        dl.font.size, dl.font.bold = Pt(taille), True
        teinte(dl.font.color, "blanc" if cible is not None else "texte")
        va, ca = ch.value_axis, ch.category_axis
        va.minimum_scale, va.maximum_scale = 0, maxi
        va.has_major_gridlines = va.has_minor_gridlines = False
        va.visible = False
        ca.has_major_gridlines = False
        ca.major_tick_mark = XL_TICK_MARK.NONE
        ca.format.line.width = Pt(1)
        teinte(ca.format.line.color, "gris_clair")
        ca.tick_labels.font.size = Pt(taille)
        ca.tick_label_position = XL_TICK_LABEL_POSITION.LOW
        if horizontal:
            ca.reverse_order = True
        if cible is not None:
            _serie_en_ligne(ch)
        return g

    # ------------------------------------------------------------------ couverture
    def couverture(self, titre: str, sous_titre: str, statuts: list[str], notes: str, auteurs=True, partenaire: str = "Nom et membres à compléter"):
        s = self.diapo(titre, notes, "Couverture")
        s.placeholders[1].text_frame.text = fr(sous_titre)
        self.texte(s, M_G + 0.2, 0.55, 7.2, 0.4, f"{self.p_['module']} · {self.p_['projet']}", taille=16, couleur="clair", nom="Module")
        self.texte(s, M_G + 0.2, 6.55, 7.2, 0.4, f"{self.p_.groupe} · version du {_date(self.p_)}", taille=16, couleur="clair", nom="Groupe et version")
        self.forme(s, "arrondi", M_G + 0.2, 4.85, 7.2, 1.15, [(t, {"gras": True}) for t in statuts], fond="accent_clair", couleur="encre", taille=16, nom="Statut", marge=(0.2, 0.1), apres=4)
        if auteurs:
            f = self.forme(s, "arrondi", 8.45, 1.55, 4.3, 4.45, None, fond="blanc", nom="Auteurs", marge=(0.3, 0.25), ancre="haut")
            l = [("Auteurs", {"gras": True, "taille": 18, "couleur": "encre", "apres": 8})]
            l += [(f"**{m['nom']}** {m['prenom']}\n{_role_court(m)}", {"taille": 14, "apres": 7}) for m in self.p_["equipe"]]
            self.ecrire(f.text_frame, l)
            self.texte(s, 8.45, 6.15, 4.3, 0.75, f"Équipe partenaire : {partenaire[0].lower() + partenaire[1:] if partenaire.startswith('Nom et') else partenaire}", taille=14, couleur="clair", nom="Équipe partenaire")
        return s

    def enregistrer(self, p: Path) -> None:
        p.parent.mkdir(parents=True, exist_ok=True)
        self.prs.save(p)


# ---------------------------------------------------------------------- outils internes
def _date(p) -> str:
    return datetime.strptime(str(p["date_version"]), "%Y-%m-%d").strftime("%d/%m/%Y")


def _role_court(m: dict) -> str:
    return "Chef de projet ; audit du champ I5" if m["champ"] == "I5" else f"Audit du champ {m['champ']}"


def _xml(t: str) -> str:
    return t.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;").replace('"', "&quot;")


def _remplissage(c: str) -> str:
    noms = {"texte": "tx1", "blanc": "bg1", "encre": "tx2", "clair": "bg2", "petrole": "accent1", "accent": "accent2", "gris": "accent3"}
    return f'<a:solidFill><a:schemeClr val="{noms[c]}"/></a:solidFill>' if c in noms else f'<a:solidFill><a:srgbClr val="{COUL.get(c, c)}"/></a:solidFill>'


def _attache(f, i: int) -> tuple[float, float]:
    x, y, w, h = f.left / 914400, f.top / 914400, f.width / 914400, f.height / 914400
    return {HAUT: (x + w / 2, y), GAUCHE: (x, y + h / 2), BAS: (x + w / 2, y + h), DROITE: (x + w, y + h / 2)}[i]


def _geometrie(x1, y1, x2, y2, depart: int, forme: str, reglages: tuple) -> str:
    """Position, retournements et ajustements d'un connecteur prédéfini d'Office."""
    E = lambda v: round(v * 914400)
    mini = 1 / 72
    horizontal = depart in (GAUCHE, DROITE)
    if forme == "droit":
        fh, fv = x2 < x1, y2 < y1
        return (f'<a:xfrm{" flipH=\"1\"" if fh else ""}{" flipV=\"1\"" if fv else ""}><a:off x="{E(min(x1, x2))}" y="{E(min(y1, y2))}"/><a:ext cx="{E(abs(x2 - x1))}" cy="{E(abs(y2 - y1))}"/></a:xfrm>'
                '<a:prstGeom prst="straightConnector1"><a:avLst/></a:prstGeom>')
    if horizontal:
        # repère direct : le premier segment est horizontal
        w, h = max(abs(x2 - x1), mini), max(abs(y2 - y1), mini)
        fh, fv = x2 < x1, y2 < y1
        sx, sy = (-1 if fh else 1), (-1 if fv else 1)
        adj = []
        for k, r in enumerate(reglages):
            v = (r - x1) * sx / w if k % 2 == 0 else (r - y1) * sy / h
            adj.append(round(v * 100000))
        xf = f'<a:xfrm{" flipH=\"1\"" if fh else ""}{" flipV=\"1\"" if fv else ""}><a:off x="{E(min(x1, x2))}" y="{E(min(y1, y2))}"/><a:ext cx="{E(w)}" cy="{E(h)}"/></a:xfrm>'
    else:
        # premier segment vertical : forme tournée d'un quart de tour (90°) puis retournée si besoin
        dx, dy = x2 - x1, y2 - y1
        w, h = max(abs(dy), mini), max(abs(dx), mini)  # étendue avant rotation : longueur = vertical
        cx, cy = (x1 + x2) / 2, (y1 + y2) / 2
        # Après rotation de 90° : l'axe local +x pointe vers le bas, l'axe local +y vers la gauche.
        fh, fv = dy < 0, dx > 0
        adj = []
        for k, r in enumerate(reglages):
            if k % 2 == 0:
                v = (r - y1) * (-1 if fh else 1) / w
            else:
                v = (r - x1) * (1 if fv else -1) / h
            adj.append(round(v * 100000))
        xf = f'<a:xfrm rot="5400000"{" flipH=\"1\"" if fh else ""}{" flipV=\"1\"" if fv else ""}><a:off x="{E(cx - w / 2)}" y="{E(cy - h / 2)}"/><a:ext cx="{E(w)}" cy="{E(h)}"/></a:xfrm>'
    n = {"coude2": 2, "coude3": 3, "coude4": 4, "coude5": 5}[forme]
    av = "".join(f'<a:gd name="adj{i}" fmla="val {v}"/>' for i, v in enumerate(adj, 1))
    return f'{xf}<a:prstGeom prst="bentConnector{n}"><a:avLst>{av}</a:avLst></a:prstGeom>'


def _serie_en_ligne(ch) -> None:
    """Transforme la seconde série (cible) en ligne horizontale tiretée, sur les mêmes axes : graphique combiné natif."""
    C = "http://schemas.openxmlformats.org/drawingml/2006/chart"
    q = lambda t: f"{{{C}}}{t}"
    zone = ch._chartSpace.find(f".//{q('plotArea')}")
    bar = zone.find(q("barChart"))
    ser = bar.findall(q("ser"))[1]
    bar.remove(ser)
    for t in ("invertIfNegative", "dLbls", "spPr"):
        for x in ser.findall(q(t)):
            ser.remove(x)
    sp = etree.fromstring(f'<c:spPr xmlns:c="{C}" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main"><a:ln w="28575" cap="flat"><a:solidFill><a:schemeClr val="accent2"/></a:solidFill><a:prstDash val="dash"/><a:round/></a:ln></c:spPr>')
    mk = etree.fromstring(f'<c:marker xmlns:c="{C}"><c:symbol val="none"/></c:marker>')
    tx = ser.find(q("tx"))
    tx.addnext(sp)
    sp.addnext(mk)
    sm = etree.SubElement(ser, q("smooth"))
    sm.set("val", "0")
    li = etree.Element(q("lineChart"))
    for t, v in (("grouping", "standard"), ("varyColors", "0")):
        etree.SubElement(li, q(t)).set("val", v)
    li.append(ser)
    etree.SubElement(li, q("marker")).set("val", "1")
    for a in bar.findall(q("axId")):
        etree.SubElement(li, q("axId")).set("val", a.get("val"))
    bar.addnext(li)
