"""
Étape 4 — Génération & Export
==============================
Applique les styles, la double pagination, le sommaire et la page de garde
sur le Document python-docx à partir des blocs corrigés.

C'est essentiellement la logique de memoformat_engine.py v1,
refactorisée pour accepter les blocs normalisés de l'étape 3.
"""
from __future__ import annotations

import io
import os
import re
import shutil
import subprocess
import time
from typing import Any

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

MAXW = int(Cm(15.5))


# ---------------------------------------------------------------------------
# Styles
# ---------------------------------------------------------------------------
def _style(doc, name: str):
    try:
        return doc.styles[name]
    except KeyError:
        s = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s.base_style = doc.styles["Normal"]
        return s


def _font(s, name: str, size: float, bold=None, italic=None):
    f = s.font
    f.name, f.size = name, Pt(size)
    f.color.rgb = RGBColor(0, 0, 0)
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    rf = s.element.get_or_add_rPr().find(qn("w:rFonts"))
    if rf is not None:
        for a in ("w:asciiTheme", "w:hAnsiTheme", "w:eastAsiaTheme", "w:cstheme"):
            rf.attrib.pop(qn(a), None)
        rf.set(qn("w:cs"), name)
        rf.set(qn("w:eastAsia"), name)


def _pf(s, al=AL.LEFT, before=0, after=0, ls=1.0, left=0, first=0, keep=False, pb=False):
    f = s.paragraph_format
    f.alignment = al
    f.space_before = Pt(before)
    f.space_after = Pt(after)
    f.line_spacing = ls
    f.left_indent = Cm(left)
    f.first_line_indent = Cm(first)
    f.keep_with_next = keep
    f.page_break_before = pb


def apply_styles(doc, font: str, size: float):
    n = doc.styles["Normal"]
    _font(n, font, size)
    _pf(n, AL.JUSTIFY, 0, 6, 1.5, first=1.25)
    for lvl, (sz, al, sb, sa) in {
        1: (size + 2, AL.CENTER, 0, 12),
        2: (size + 1, AL.LEFT, 12, 6),
        3: (size, AL.LEFT, 10, 4),
    }.items():
        s = _style(doc, f"Heading {lvl}")
        _font(s, font, sz, bold=True, italic=(lvl == 3))
        s.font.all_caps = lvl == 1
        ppr = s.element.pPr
        if ppr is not None:
            for e in ppr.findall(qn("w:numPr")):
                ppr.remove(e)
        _pf(s, al, sb, sa, 1.15, keep=True, pb=(lvl == 1))

    c = _style(doc, "Caption")
    _font(c, font, size - 1, bold=True, italic=False)
    _pf(c, AL.CENTER, 6, 12, 1.0)

    for i, nm in enumerate(("toc 1", "toc 2", "toc 3", "table of figures")):
        s = _style(doc, nm)
        _font(s, font, size, bold=(i == 0))
        _pf(s, AL.LEFT, 0, 4, 1.15, left=(0.6 * i if i < 3 else 0))

    tt = _style(doc, "Texte tableau")
    _font(tt, font, size - 1)
    _pf(tt, AL.LEFT, 2, 2, 1.0)

    tl = _style(doc, "Titre liminaire")
    _font(tl, font, size + 2, bold=True)
    _pf(tl, AL.CENTER, 0, 18, 1.15, pb=True)


# ---------------------------------------------------------------------------
# Champs Word
# ---------------------------------------------------------------------------
def _fc(p, kind: str):
    r = p.add_run()
    e = OxmlElement("w:fldChar")
    e.set(qn("w:fldCharType"), kind)
    r._r.append(e)


def _fld(p, instr: str, shown: str = ""):
    _fc(p, "begin")
    r = p.add_run()
    it = OxmlElement("w:instrText")
    it.set(qn("xml:space"), "preserve")
    it.text = f" {instr} "
    r._r.append(it)
    _fc(p, "separate")
    p.add_run(shown)
    _fc(p, "end")


# ---------------------------------------------------------------------------
# Application des blocs corrigés sur le Document
# ---------------------------------------------------------------------------
RE_CAP = re.compile(r'^(figure|fig\.?|graphique|tableau|table)\s*\d*\s*[:.–—-]\s*(.+)$', re.I)


def _strip(p, keep_ind: bool = False):
    ppr = p._p.pPr
    if ppr is not None:
        tags = ("w:spacing", "w:jc", "w:contextualSpacing", "w:pageBreakBefore")
        if not keep_ind:
            tags += ("w:ind",)
        for tag in tags:
            for e in ppr.findall(qn(tag)):
                ppr.remove(e)
    for r in p.runs:
        rpr = r._r.rPr
        if rpr is not None:
            for tag in ("w:rFonts", "w:sz", "w:szCs", "w:color"):
                for e in rpr.findall(qn(tag)):
                    rpr.remove(e)


def _legende(doc, p, m, langue: str) -> str:
    seq = "Tableau" if m.group(1).lower() in ("tableau", "table") else "Figure"
    lab = ("Table" if langue == "en" else "Tableau") if seq == "Tableau" else "Figure"
    txt = m.group(2).strip()
    for r in list(p.runs):
        r._r.getparent().remove(r._r)
    p.add_run(lab + " ")
    _fld(p, f"SEQ {seq} \\* ARABIC", "1")
    p.add_run(" : " + txt)
    p.style = _style(doc, "Caption")
    return "fig" if seq == "Figure" else "tab"


def apply_blocks(doc, blocks: list[dict], drop_ids: set[int], langue: str, rap: dict):
    """
    Applique les blocs corrigés sur les paragraphes du Document python-docx.
    """
    id_set = set(drop_ids)
    para_map = {b["source_para_idx"]: b for b in blocks if b["source_para_idx"] >= 0}

    for idx, para in enumerate(list(doc.paragraphs)):
        # Supprimer les sauts de page inline
        for br in para._p.xpath('.//w:br[@w:type="page"]'):
            br.getparent().remove(br)

        b = para_map.get(idx)
        if b is None:
            continue

        if b["id"] in id_set:
            para._p.getparent().remove(para._p)
            continue

        text  = para.text.strip()
        has_media = bool(para._p.xpath(".//w:drawing | .//w:pict"))

        if not text and not has_media:
            para._p.getparent().remove(para._p)
            continue

        btype = b["type"]
        level = b["level"]

        if btype == "heading" and level:
            para.style = _style(doc, f"Heading {level}")
            rap["titres"][level - 1] += 1
        elif btype == "caption":
            m = RE_CAP.match(text)
            if m and len(text) < 220:
                rap[_legende(doc, para, m, langue)] += 1
            else:
                para.style = _style(doc, "Caption")
        elif not para.style.name.lower().startswith(("list", "liste")):
            para.style = doc.styles["Normal"]

        _strip(para, keep_ind=bool(para._p.xpath("./w:pPr/w:numPr")))

        if has_media and not text:
            para.alignment = AL.CENTER
            para.paragraph_format.first_line_indent = Cm(0)
            para.paragraph_format.keep_with_next = True


def apply_tables(doc, rap: dict):
    for t in doc.tables:
        rap["tableaux"] += 1
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    p.style = doc.styles["Texte tableau"]
                    _strip(p)

    for inl in doc.element.body.iter(qn("wp:inline")):
        rap["images"] += 1
        ext = inl.find(qn("wp:extent"))
        cx, cy = int(ext.get("cx")), int(ext.get("cy"))
        if cx > MAXW:
            k = MAXW / cx
            ext.set("cx", str(int(cx * k)))
            ext.set("cy", str(int(cy * k)))
            for a in inl.iter(qn("a:ext")):
                if a.get("cx"):
                    a.set("cx", str(int(cx * k)))
                    a.set("cy", str(int(cy * k)))

    flottants = len(doc.element.body.findall(".//" + qn("wp:anchor")))
    if flottants:
        rap["alertes"].append(f"{flottants} image(s) flottante(s) non réajustée(s) : à vérifier.")
    if rap["images"] > rap["fig"]:
        rap["alertes"].append(f"{rap['images'] - rap['fig']} image(s) sans légende « Figure n : … ».")
    if rap["tableaux"] > rap["tab"]:
        rap["alertes"].append(f"{rap['tableaux'] - rap['tab']} tableau(x) sans légende « Tableau n : … ».")


# ---------------------------------------------------------------------------
# Page de garde officielle (Norme camerounaise)
# ---------------------------------------------------------------------------
def _shd(cell, color_hex: str):
    tcPr = cell._tc.get_or_add_tcPr()
    for e in tcPr.findall(qn("w:shd")):
        tcPr.remove(e)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), color_hex)
    tcPr.append(shd)


def _cell_margins(cell, top=140, bottom=140, left=180, right=180):
    tcPr = cell._tc.get_or_add_tcPr()
    tcMar = OxmlElement("w:tcMar")
    for side, w in (("top", top), ("bottom", bottom), ("left", left), ("right", right)):
        m = OxmlElement(f"w:{side}")
        m.set(qn("w:w"), str(w))
        m.set(qn("w:type"), "dxa")
        tcMar.append(m)
    tcPr.append(tcMar)


def _clean_borders(tbl):
    tp = tbl._tbl.tblPr
    for b in tp.findall(qn("w:tblBorders")):
        tp.remove(b)
    b = OxmlElement("w:tblBorders")
    for e in ("top", "left", "bottom", "right", "insideH", "insideV"):
        x = OxmlElement(f"w:{e}")
        x.set(qn("w:val"), "none")
        b.append(x)
    tp.append(b)


def _box(tbl, color="1B365D", fill="2A75D3"):
    tp = tbl._tbl.tblPr
    for b in tp.findall(qn("w:tblBorders")):
        tp.remove(b)
    b = OxmlElement("w:tblBorders")
    for e in ("top", "left", "bottom", "right"):
        x = OxmlElement(f"w:{e}")
        for k, v in (("val", "single"), ("sz", "18"), ("space", "0"), ("color", color)):
            x.set(qn(f"w:{k}"), v)
        b.append(x)
    tp.append(b)
    if fill:
        for row in tbl.rows:
            for cell in row.cells:
                _shd(cell, fill)
                _cell_margins(cell, top=180, bottom=180, left=220, right=220)


def build_cover(doc, m: dict, logo, logo_ent, langue: str):
    T = lambda fr, en: fr if langue == "fr" else en

    def fmt(p, sz=11, b=False, i=False, al=AL.CENTER, before=0, after=0, txt="", color_rgb=None):
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.line_spacing = 1.0
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        p.alignment = al
        if txt:
            r = p.add_run(txt)
            r.bold, r.italic = b, i
            r.font.size = Pt(sz)
            if color_rgb is not None:
                r.font.color.rgb = color_rgb
        return p

    # 1. En-tête bilingue officiel (2 colonnes élégantes)
    min_fr = m.get("ministere") or "MINISTÈRE DE L'ENSEIGNEMENT SUPÉRIEUR"
    min_en = m.get("ministere_en") or "MINISTRY OF HIGHER EDUCATION"
    univ_fr = m.get("universite") or "CENTRE DE FORMATION PROFESSIONNELLE"
    filiere = m.get("filiere") or ""
    specialite = m.get("specialite") or ""

    L = [
        ("RÉPUBLIQUE DU CAMEROUN", 1, 0, 9, RGBColor(27, 54, 93)),
        ("Paix – Travail – Patrie", 0, 1, 8, RGBColor(90, 90, 90)),
        ("*****", 0, 0, 8, None),
        (min_fr.upper(), 1, 0, 8, None),
        ("*****", 0, 0, 8, None),
        (univ_fr.upper(), 1, 0, 8, None),
    ]
    R = [
        ("REPUBLIC OF CAMEROON", 1, 0, 9, RGBColor(27, 54, 93)),
        ("Peace – Work – Fatherland", 0, 1, 8, RGBColor(90, 90, 90)),
        ("*****", 0, 0, 8, None),
        (min_en.upper(), 1, 0, 8, None),
        ("*****", 0, 0, 8, None),
        (univ_fr.upper(), 1, 0, 8, None),
    ]

    t_head = doc.add_table(rows=1, cols=2)
    _clean_borders(t_head)
    for cell, lines in zip(t_head.rows[0].cells, (L, R)):
        for k, item in enumerate([x for x in lines if x[0]]):
            tx, bd, it, sz, col = item
            fmt(cell.paragraphs[0] if k == 0 else cell.add_paragraph(), sz, bd, it, txt=tx, color_rgb=col)

    # 2. Logos (Établissement à gauche, Entreprise à droite)
    t_logos = doc.add_table(rows=1, cols=2)
    _clean_borders(t_logos)
    for cell, img, al_logo in zip(t_logos.rows[0].cells, (logo, logo_ent), (AL.CENTER, AL.CENTER)):
        p = fmt(cell.paragraphs[0], 10, before=16, after=16, al=al_logo)
        if img:
            p.add_run().add_picture(img, width=Cm(3.2))

    # 3. Type de document (ex: RAPPORT DE STAGE ACADÉMIQUE)
    doc_type = m.get("type") or "RAPPORT DE STAGE ACADÉMIQUE"
    fmt(doc.add_paragraph(), 19, True, al=AL.CENTER, before=24, after=16,
        txt=doc_type.upper(), color_rgb=RGBColor(27, 54, 93))

    # 4. Cartouche / Boîte de thème (Fond bleu vif, texte blanc majuscules)
    theme_text = m.get("theme", "THÈME DU PROJET").upper()
    box = doc.add_table(rows=1, cols=1)
    _box(box, color="1E569A", fill="2A75D3")
    p_box = box.rows[0].cells[0].paragraphs[0]
    fmt(p_box, 14, True, al=AL.CENTER, before=10, after=10, txt=theme_text, color_rgb=RGBColor(255, 255, 255))

    # 5. Sous-titre contextuel
    subtitle = m.get("sous_titre")
    if not subtitle and m.get("entreprise"):
        subtitle = f"Stage académique effectué au sein de l'entreprise {m['entreprise']} en vue de l'obtention du diplôme"
    if subtitle:
        fmt(doc.add_paragraph(), 10.5, False, True, al=AL.CENTER, before=16, after=22, txt=subtitle)

    # 6. Candidat
    fmt(doc.add_paragraph(), 11, True, al=AL.CENTER, before=22, after=4,
        txt=T("Rédigé en vue d’être présenté par :", "Written and presented by:"))
    etu = m.get("etudiant", "NOM DE L'ÉTUDIANT").upper()
    if m.get("matricule"):
        etu += f" (Mle : {m['matricule']})"
    fmt(doc.add_paragraph(), 14, True, al=AL.CENTER, before=4, after=6, txt=etu, color_rgb=RGBColor(27, 54, 93))

    if filiere:
        fmt(doc.add_paragraph(), 11, True, al=AL.CENTER, before=3, after=3,
            txt=f"{T('Filière', 'Field')} : {filiere}")
    if specialite:
        fmt(doc.add_paragraph(), 11, True, al=AL.CENTER, before=3, after=8,
            txt=f"{T('Spécialité', 'Specialty')} : {specialite}")
    elif m.get("niveau"):
        fmt(doc.add_paragraph(), 11, False, al=AL.CENTER, before=3, after=8,
            txt=f"{T('Niveau', 'Level')} : {m['niveau']}")

    # 7. Bloc encadreurs (Sous l'encadrement de)
    has_acad = bool(m.get("encadreur_acad", "").strip())
    has_pro = bool(m.get("encadreur_pro", "").strip())
    if has_acad or has_pro:
        fmt(doc.add_paragraph(), 11.5, True, al=AL.CENTER, before=24, after=8,
            txt=T("Sous l’encadrement :", "Under the supervision of:"), color_rgb=RGBColor(27, 54, 93))
        t_enc = doc.add_table(rows=1, cols=2)
        _clean_borders(t_enc)

        # Académique (Gauche)
        p_ac = t_enc.rows[0].cells[0].paragraphs[0]
        fmt(p_ac, 10, True, al=AL.CENTER, before=2, after=3, txt=T("Académique de :", "Academic supervisor:"))
        if has_acad:
            fmt(t_enc.rows[0].cells[0].add_paragraph(), 11, True, al=AL.CENTER, txt=m["encadreur_acad"])

        # Professionnel (Droite)
        p_pr = t_enc.rows[0].cells[1].paragraphs[0]
        fmt(p_pr, 10, True, al=AL.CENTER, before=2, after=3, txt=T("Professionnel de :", "Professional supervisor:"))
        if has_pro:
            fmt(t_enc.rows[0].cells[1].add_paragraph(), 11, True, al=AL.CENTER, txt=m["encadreur_pro"])

    # 8. Ruban bas de page (Année académique)
    annee_val = m.get("annee", "2025-2026")
    annee_tbl = doc.add_table(rows=1, cols=1)
    _clean_borders(annee_tbl)
    _shd(annee_tbl.rows[0].cells[0], "2A75D3")
    _cell_margins(annee_tbl.rows[0].cells[0], top=140, bottom=140, left=200, right=200)
    fmt(doc.add_paragraph(), 6, before=20, after=0)  # espacement respiratoire
    p_an = annee_tbl.rows[0].cells[0].paragraphs[0]
    fmt(p_an, 11.5, True, al=AL.CENTER, before=3, after=3,
        txt=f"{T('Année académique', 'Academic year')} : {annee_val}", color_rgb=RGBColor(255, 255, 255))


# ---------------------------------------------------------------------------
# TOC & sections
# ---------------------------------------------------------------------------
def build_toc(doc, rap: dict, langue: str):
    T = lambda fr, en: fr if langue == "fr" else en
    ph = T(
        "Clic droit > Mettre à jour le champ pour afficher la table.",
        "Right-click > Update field to display.",
    )

    def bloc(titre, instr):
        doc.add_paragraph(titre, style=_style(doc, "Titre liminaire"))
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        _fld(p, instr, ph)

    bloc(T("SOMMAIRE", "TABLE OF CONTENTS"), 'TOC \\o "1-3" \\h \\z \\u')
    if rap["fig"]:
        bloc(T("LISTE DES FIGURES", "LIST OF FIGURES"), 'TOC \\h \\z \\c "Figure"')
    if rap["tab"]:
        bloc(T("LISTE DES TABLEAUX", "LIST OF TABLES"), 'TOC \\h \\z \\c "Tableau"')


def _brk():
    p = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    ppr.append(OxmlElement("w:sectPr"))
    p.append(ppr)
    return p


def _add_p_border(p, side="bottom", color="CCCCCC", sz="4"):
    pPr = p._p.get_or_add_pPr()
    pBdr = pPr.find(qn("w:pBdr"))
    if pBdr is None:
        pBdr = OxmlElement("w:pBdr")
        pPr.append(pBdr)
    for b in pBdr.findall(qn(f"w:{side}")):
        pBdr.remove(b)
    border = OxmlElement(f"w:{side}")
    border.set(qn("w:val"), "single")
    border.set(qn("w:sz"), sz)
    border.set(qn("w:space"), "4")
    border.set(qn("w:color"), color)
    pBdr.append(border)


def _set_right_tab(p, pos_cm=15.5):
    pPr = p._p.get_or_add_pPr()
    tabs = pPr.find(qn("w:tabs"))
    if tabs is None:
        tabs = OxmlElement("w:tabs")
        pPr.append(tabs)
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:pos"), str(int(Cm(pos_cm))))
    tabs.append(tab)


def apply_sections(doc, meta: dict):
    for s in doc.sections:
        s.page_width = Cm(21)
        s.page_height = Cm(29.7)
        s.left_margin = Cm(3)
        s.right_margin = s.top_margin = s.bottom_margin = Cm(2.5)
        s.header_distance = s.footer_distance = Cm(1.25)
        s.gutter = Cm(0)

    # Section 0 : Page de couverture uniquement
    if len(doc.sections) > 0:
        s0 = doc.sections[0]
        s0.header.is_linked_to_previous = False
        s0.footer.is_linked_to_previous = False
        for p in s0.header.paragraphs:
            for r in list(p.runs): r._r.getparent().remove(r._r)
        for p in s0.footer.paragraphs:
            for r in list(p.runs): r._r.getparent().remove(r._r)

        sectPr0 = s0._sectPr
        for old in sectPr0.findall(qn("w:pgBorders")):
            sectPr0.remove(old)
        pgBorders = OxmlElement("w:pgBorders")
        pgBorders.set(qn("w:offsetFrom"), "page")
        for side in ("top", "left", "bottom", "right"):
            b = OxmlElement(f"w:{side}")
            b.set(qn("w:val"), "double")
            b.set(qn("w:sz"), "18")        # double trait 2.25 pt
            b.set(qn("w:space"), "22")     # espacement par rapport au bord
            b.set(qn("w:color"), "1B365D") # bleu institutionnel
            pgBorders.append(b)
        sectPr0.append(pgBorders)

    # Section 1 : Pages liminaires (Dédicace, Résumé, Sommaire...)
    if len(doc.sections) > 1:
        s1 = doc.sections[1]
        s1.header.is_linked_to_previous = False
        for p in s1.header.paragraphs:
            for r in list(p.runs): r._r.getparent().remove(r._r)

        s1.footer.is_linked_to_previous = False
        p1 = s1.footer.paragraphs[0]
        for r in list(p1.runs): r._r.getparent().remove(r._r)
        p1.alignment = AL.CENTER
        p1.paragraph_format.first_line_indent = Cm(0)
        p1.paragraph_format.line_spacing = 1.0
        _fld(p1, "PAGE", "i")
        pg1 = OxmlElement("w:pgNumType")
        pg1.set(qn("w:fmt"), "lowerRoman")
        pg1.set(qn("w:start"), "1")
        s1._sectPr.find(qn("w:pgMar")).addnext(pg1)

    # Section 2 : Corps du document (à partir de l'Introduction Générale)
    if len(doc.sections) > 2:
        s2 = doc.sections[2]
        etudiant = meta.get("etudiant", "")
        univ = meta.get("universite", "CFPMNP / ISN")
        doc_type = meta.get("type", "RAPPORT DE STAGE")

        # En-tête : Établissement | Type de document à gauche + filet inférieur
        s2.header.is_linked_to_previous = False
        p_head = s2.header.paragraphs[0]
        for r in list(p_head.runs): r._r.getparent().remove(r._r)
        p_head.alignment = AL.LEFT
        p_head.paragraph_format.first_line_indent = Cm(0)
        _set_right_tab(p_head, 15.5)
        _add_p_border(p_head, side="bottom", color="B0B0B0", sz="4")

        r_h1 = p_head.add_run(f"{univ} — {doc_type}")
        r_h1.font.size = Pt(8.5)
        r_h1.font.italic = True
        r_h1.font.color.rgb = RGBColor(100, 100, 100)

        # Pied de page : "Rédigé et présenté par : ..." à gauche + "Page X" à droite + filet supérieur
        s2.footer.is_linked_to_previous = False
        p_foot = s2.footer.paragraphs[0]
        for r in list(p_foot.runs): r._r.getparent().remove(r._r)
        p_foot.alignment = AL.LEFT
        p_foot.paragraph_format.first_line_indent = Cm(0)
        p_foot.paragraph_format.line_spacing = 1.0
        _set_right_tab(p_foot, 15.5)
        _add_p_border(p_foot, side="top", color="B0B0B0", sz="4")

        if etudiant:
            r_f1 = p_foot.add_run(f"Rédigé et présenté par : {etudiant}")
            r_f1.font.size = Pt(8.5)
            r_f1.font.color.rgb = RGBColor(100, 100, 100)

        r_tab = p_foot.add_run("\tPage ")
        r_tab.font.size = Pt(8.5)
        r_tab.font.color.rgb = RGBColor(100, 100, 100)
        _fld(p_foot, "PAGE", "1")

        pg2 = OxmlElement("w:pgNumType")
        pg2.set(qn("w:fmt"), "decimal")
        pg2.set(qn("w:start"), "1")
        s2._sectPr.find(qn("w:pgMar")).addnext(pg2)


# ---------------------------------------------------------------------------
# Façade principale
# ---------------------------------------------------------------------------
def build_document(
    parsed: dict,
    blocks: list[dict],
    visual_report: dict,
    out_path: str,
    meta: dict,
    font: str,
    size: float,
    logo=None,
    logo_ent=None,
    langue: str = "fr",
) -> dict:
    """
    Assemble le document final et le sauvegarde.
    Retourne le rapport d'analyse (titres, figures, alertes…).
    """
    doc   = parsed["docx"]
    body  = doc.element.body
    rap   = {
        "titres": [0, 0, 0], "fig": 0, "tab": 0,
        "images": 0, "tableaux": 0, "alertes": [],
        "docling_available": parsed.get("docling_available", False),
    }
    rap["alertes"].extend(visual_report.get("alerts", []))

    # Nettoyer les sectPr inline et anciens sommaires Word
    for sp in body.xpath(".//w:p/w:pPr/w:sectPr"):
        sp.getparent().remove(sp)
    fin = body.find(qn("w:sectPr"))
    if fin is None:
        fin = OxmlElement("w:sectPr")
        body.append(fin)
    for ch in list(fin):
        fin.remove(ch)
    for sdt in body.findall(qn("w:sdt")):
        if any("TOC" in (x.text or "") for x in sdt.iter(qn("w:instrText"))):
            body.remove(sdt)

    # Appliquer styles globaux
    apply_styles(doc, font, size)

    # Appliquer les blocs corrigés
    drop_ids = set(parsed.get("drop_ids", []))
    apply_blocks(doc, blocks, drop_ids, langue, rap)
    apply_tables(doc, rap)

    # Identifier l'ancre Introduction
    intro_para = None
    for b in blocks:
        if b.get("id") == parsed.get("intro_block_id"):
            idx = b.get("source_para_idx", -1)
            if idx >= 0:
                try:
                    intro_para = doc.paragraphs[idx]
                except IndexError:
                    pass
            break

    if intro_para is None:
        rap["alertes"].append(
            "Aucune « Introduction générale » détectée : "
            "la numérotation arabe démarre au 1er titre du manuscrit."
        )

    # Insérer la page de garde
    first = body[0]
    cover_elements: list = []
    _tmp_start = len(body) - 1
    build_cover(doc, meta, logo, logo_ent, langue)
    cover_elements = list(body)[_tmp_start:-1]
    for e in cover_elements:
        first.addprevious(e)
    first.addprevious(_brk())

    # Insérer TOC avant l'introduction (ou avant le premier paragraphe)
    anchor = intro_para._p if intro_para is not None else first
    _tmp_start2 = len(body) - 1
    build_toc(doc, rap, langue)
    toc_elements = list(body)[_tmp_start2:-1]
    for e in toc_elements:
        anchor.addprevious(e)
    anchor.addprevious(_brk())

    # Pagination multi-sections & En-têtes/Pieds de page normalisés
    apply_sections(doc, meta)

    # Forcer la mise à jour des champs à l'ouverture
    uf = OxmlElement("w:updateFields")
    uf.set(qn("w:val"), "true")
    doc.settings.element.append(uf)

    doc.core_properties.title  = meta.get("theme", "")
    doc.core_properties.author = meta.get("etudiant", "")
    doc.save(out_path)
    return rap


# ---------------------------------------------------------------------------
# Export PDF (LibreOffice)
# ---------------------------------------------------------------------------
def export_pdf(docx_path: str, outdir: str, port: int = 2002) -> tuple[str | None, str]:
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    if not soffice:
        return None, "LibreOffice introuvable : PDF non généré."

    import os
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")
    try:
        import uno
        from com.sun.star.beans import PropertyValue
    except ImportError:
        subprocess.run(
            [soffice, "--headless", "--convert-to", "pdf", "--outdir", outdir, docx_path],
            check=True, timeout=180,
        )
        return pdf, "PDF généré (sommaire NON mis à jour — module uno absent)."

    proc = subprocess.Popen([
        soffice, "--headless", "--norestore",
        f"--accept=socket,host=localhost,port={port};urp;",
    ])
    try:
        local = uno.getComponentContext()
        res = local.ServiceManager.createInstanceWithContext(
            "com.sun.star.bridge.UnoUrlResolver", local
        )
        ctx = None
        for _ in range(40):
            try:
                ctx = res.resolve(
                    f"uno:socket,host=localhost,port={port};urp;StarOffice.ComponentContext"
                )
                break
            except Exception:
                time.sleep(1)
        if ctx is None:
            return None, "Connexion à LibreOffice impossible."
        desk = ctx.ServiceManager.createInstanceWithContext("com.sun.star.frame.Desktop", ctx)
        pv = lambda n, v: PropertyValue(Name=n, Value=v)
        d = desk.loadComponentFromURL(
            uno.systemPathToFileUrl(os.path.abspath(docx_path)),
            "_blank", 0, (pv("Hidden", True),),
        )
        for _ in range(2):
            idx2 = d.getDocumentIndexes()
            for i in range(idx2.getCount()):
                idx2.getByIndex(i).update()
        d.storeToURL(
            uno.systemPathToFileUrl(os.path.abspath(pdf)),
            (pv("FilterName", "writer_pdf_Export"),),
        )
        d.close(True)
        return pdf, "PDF généré, sommaire mis à jour."
    finally:
        proc.terminate()
