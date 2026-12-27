"""
Étape 4 — Génération & Export
==============================
Applique les styles officiels camerounais, la page de garde plein A4,
la double pagination (romain pour liminaires / arabe à partir de l'introduction),
les en-têtes thématiques et pieds de page normalisés, le sommaire dynamique
et la normalisation des tableaux et images.
"""
from __future__ import annotations

import os
import re
import shutil
import subprocess
import tempfile
import time
from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.style import WD_STYLE_TYPE
from docx.enum.text import WD_ALIGN_PARAGRAPH as AL
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm, Pt, RGBColor

MAXW = int(Cm(15.5))  # 21 - 3 - 2.5 cm

RE_CAP = re.compile(
    r'^(figure|fig\.?|graphique|tableau|table|photo|planche|sch[eé]ma|carte)\s*\d*\s*[:.\-–—]\s*(.+)$',
    re.I,
)
RE_HAS_PREFIX = re.compile(
    r'^(?:CHAPITRE|CHAPTER|PARTIE|PART|SECTION|[IVX]{1,5}\s*[:.\)\-–]|\d+[.\)\-]|[A-Z]\s*[:.\)\-])',
    re.I,
)


# ---------------------------------------------------------------------------
# Helpers XML Styles & Paragraphes
# ---------------------------------------------------------------------------
def _style(doc, name: str):
    try:
        return doc.styles[name]
    except KeyError:
        s = doc.styles.add_style(name, WD_STYLE_TYPE.PARAGRAPH)
        s.base_style = doc.styles["Normal"]
        return s


def _font(s, name: str, size: float, bold=None, italic=None, underline=None, color=RGBColor(0, 0, 0)):
    f = s.font
    f.name, f.size = name, Pt(size)
    f.color.rgb = color
    if bold is not None:
        f.bold = bold
    if italic is not None:
        f.italic = italic
    if underline is not None:
        f.underline = underline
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


def _add_p_shading(p, fill_hex: str):
    pPr = p._p.get_or_add_pPr()
    for e in pPr.findall(qn("w:shd")):
        pPr.remove(e)
    shd = OxmlElement("w:shd")
    shd.set(qn("w:val"), "clear")
    shd.set(qn("w:color"), "auto")
    shd.set(qn("w:fill"), fill_hex)
    pPr.append(shd)


def _add_p_border(p, side="bottom", color="1B365D", sz="8", space="4"):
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
    border.set(qn("w:space"), space)
    border.set(qn("w:color"), color)
    pBdr.append(border)


def _set_right_tab(p, pos_cm=15.5):
    pPr = p._p.get_or_add_pPr()
    tabs = pPr.find(qn("w:tabs"))
    if tabs is None:
        tabs = OxmlElement("w:tabs")
        pPr.append(tabs)
    for t in list(tabs):
        tabs.remove(t)
    tab = OxmlElement("w:tab")
    tab.set(qn("w:val"), "right")
    tab.set(qn("w:pos"), str(int(Cm(pos_cm))))
    tabs.append(tab)


def apply_styles(doc, font: str, size: float):
    n = doc.styles["Normal"]
    _font(n, font, size)
    _pf(n, AL.JUSTIFY, 0, 6, 1.5, first=1.25)

    heading_formats = {
        1: (size + 2, AL.CENTER, 0, 14, RGBColor(27, 54, 93)),
        2: (size + 1, AL.LEFT, 14, 6, RGBColor(0, 0, 0)),
        3: (size, AL.LEFT, 10, 4, RGBColor(0, 0, 0)),
    }
    for lvl in range(4, 10):
        heading_formats[lvl] = (max(size - 0.5 * (lvl - 3), 9), AL.LEFT, 8, 3, RGBColor(0, 0, 0))
    for lvl, (sz, al, sb, sa, col) in heading_formats.items():
        s = _style(doc, f"Heading {lvl}")
        _font(s, font, sz, bold=True, italic=(lvl == 3), underline=False, color=col)
        s.font.all_caps = (lvl == 1)
        ppr = s.element.pPr
        if ppr is not None:
            for e in ppr.findall(qn("w:numPr")):
                ppr.remove(e)
        _pf(s, al, sb, sa, 1.15, keep=True, pb=(lvl == 1))

    c = _style(doc, "Caption")
    _font(c, font, size - 1, bold=True, italic=False)
    _pf(c, AL.CENTER, 6, 12, 1.0)

    toc_styles = [f"toc {lvl}" for lvl in range(1, 10)] + ["table of figures"]
    for i, nm in enumerate(toc_styles):
        s = _style(doc, nm)
        level = i + 1 if i < 9 else 0
        _font(s, font, max(size - 0.5 * max(level - 3, 0), 9), bold=(level == 1))
        _pf(s, AL.LEFT, 0, 4, 1.15, left=(0.5 * (level - 1) if level else 0))

    tt = _style(doc, "Texte tableau")
    _font(tt, font, max(size - 2, 9.5))
    _pf(tt, AL.LEFT, 2, 2, 1.05)

    tl = _style(doc, "Titre liminaire")
    _font(tl, font, size + 2, bold=True, color=RGBColor(27, 54, 93))
    _pf(tl, AL.CENTER, 0, 16, 1.15, pb=True)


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
# Nettoyage & Application des blocs corrigés
# ---------------------------------------------------------------------------
def _strip(p, keep_ind: bool = False, is_heading: bool = False):
    ppr = p._p.pPr
    if ppr is not None:
        tags = ["w:spacing", "w:jc", "w:contextualSpacing", "w:pageBreakBefore", "w:shd", "w:pBdr"]
        if not keep_ind:
            tags.append("w:ind")
        for tag in tags:
            for e in ppr.findall(qn(tag)):
                ppr.remove(e)
        if is_heading:
            rpr_p = ppr.find(qn("w:rPr"))
            if rpr_p is not None:
                for tag in ("w:rFonts", "w:sz", "w:szCs", "w:color", "w:u", "w:b", "w:i", "w:highlight"):
                    for e in rpr_p.findall(qn(tag)):
                        rpr_p.remove(e)
    for r in p.runs:
        rpr = r._r.rPr
        if rpr is not None:
            r_tags = ["w:rFonts", "w:sz", "w:szCs", "w:color", "w:highlight", "w:shd"]
            if is_heading:
                r_tags.extend(["w:b", "w:bCs", "w:i", "w:iCs", "w:u", "w:caps"])
            for tag in r_tags:
                for e in rpr.findall(qn(tag)):
                    rpr.remove(e)


def _flatten_textbox_para(para, clean_text: str):
    """Remplace les shapes/WordArt d'un paragraphe par un simple run texte propre."""
    for child in list(para._p):
        if not child.tag.endswith("}pPr"):
            para._p.remove(child)
    para.add_run(clean_text)


def _legende(doc, p, m, langue: str) -> str:
    raw_kind = m.group(1).lower()
    if raw_kind in ("tableau", "table"):
        seq = "Tableau"
        lab = "Table" if langue == "en" else "Tableau"
    else:
        seq = "Figure"
        lab = "Figure"
    txt = m.group(2).strip()
    # Purger TOUT contenu enfant sauf w:pPr (y compris <w:fldSimple> hérités !)
    for child in list(p._p):
        if not child.tag.endswith("}pPr"):
            p._p.remove(child)
    ppr = p._p.pPr
    if ppr is not None:
        for np in ppr.findall(qn("w:numPr")):
            ppr.remove(np)
    p.add_run(lab + " ")
    _fld(p, f"SEQ {seq} \\* ARABIC", "1")
    p.add_run(" : " + txt)
    p.style = _style(doc, "Caption")
    return "fig" if seq == "Figure" else "tab"


def _purge_old_cover_tables(body, first_kept_p):
    """Supprime tous les tableaux et SDT situés avant le premier élément conservé."""
    if first_kept_p is None:
        return
    for child in list(body):
        if child is first_kept_p:
            break
        if child.tag.endswith("}tbl") or child.tag.endswith("}sdt"):
            body.remove(child)


def apply_blocks(doc, blocks: list[dict], drop_ids: set[int], langue: str, rap: dict):
    """
    1. Supprime réellement tous les paragraphes dans drop_ids.
    2. Aplatit les TextBoxes WordArt de titres/légendes/dédicaces.
    3. Applique les styles finaux sur chaque paragraphe conservé.
    """
    id_set = set(drop_ids)
    para_map = {b["source_para_idx"]: b for b in blocks if b["source_para_idx"] >= 0}

    for idx, para in enumerate(list(doc.paragraphs)):
        # Suppression des blocs purgés (ancienne couverture, anciens sommaires, lignes TOC)
        if idx in id_set:
            parent = para._p.getparent()
            if parent is not None:
                parent.remove(para._p)
            continue

        # Supprimer les sauts de page inline manuels
        for br in para._p.xpath('.//w:br[@w:type="page"]'):
            br.getparent().remove(br)

        b = para_map.get(idx)
        if b is None:
            # Paragraphe vide hors blocks
            if not para.text.strip() and not para._p.xpath(".//w:drawing | .//w:pict"):
                parent = para._p.getparent()
                if parent is not None:
                    parent.remove(para._p)
            continue

        btype = b["type"]
        level = b["level"]
        from_tb = b.get("meta", {}).get("from_textbox", False)

        # Supprimer les formes purement décoratives sans texte ni image
        if btype == "shape":
            parent = para._p.getparent()
            if parent is not None:
                parent.remove(para._p)
            continue

        # Si le texte venait d'une TextBox WordArt, aplatir la forme en texte propre
        if from_tb and b["text"]:
            _flatten_textbox_para(para, b["text"])

        text = para.text.strip()
        has_media = bool(para._p.xpath(".//*[local-name()='blip' or local-name()='imagedata']"))

        if not text and not has_media:
            parent = para._p.getparent()
            if parent is not None:
                parent.remove(para._p)
            continue

        if btype == "heading" and level:
            # Si le texte commence déjà par une numérotation explicite, supprimer w:numPr pour éviter doublon
            if RE_HAS_PREFIX.match(text):
                ppr = para._p.pPr
                if ppr is not None:
                    for np in ppr.findall(qn("w:numPr")):
                        ppr.remove(np)
            para.style = _style(doc, f"Heading {level}")
            _strip(para, keep_ind=False, is_heading=True)
            if level == 1:
                _add_p_border(para, side="bottom", color="2A75D3", sz="8", space="6")
            rap["titres"][level - 1] += 1

        elif btype == "dedication":
            para.style = doc.styles["Normal"]
            _strip(para, keep_ind=False, is_heading=True)
            para.alignment = AL.CENTER
            para.paragraph_format.first_line_indent = Cm(0)
            para.paragraph_format.space_before = Pt(36)
            para.paragraph_format.space_after = Pt(12)
            for r in para.runs:
                r.italic = True
                r.bold = True

        elif btype == "caption":
            m = RE_CAP.match(text)
            if m and len(text) < 220:
                rap[_legende(doc, para, m, langue)] += 1
            else:
                para.style = _style(doc, "Caption")
            _strip(para, keep_ind=False, is_heading=False)

        else:
            if not para.style.name.lower().startswith(("list", "liste")):
                para.style = doc.styles["Normal"]
            _strip(para, keep_ind=bool(para._p.xpath("./w:pPr/w:numPr")), is_heading=False)

        if has_media and not text:
            para.alignment = AL.CENTER
            para.paragraph_format.first_line_indent = Cm(0)
            para.paragraph_format.keep_with_next = True


def _ensure_table_borders_and_width(tbl):
    tp = tbl._tbl.tblPr
    # Contraindre largeur max à 15.5 cm (8789 dxa)
    tblW = tp.find(qn("w:tblW"))
    if tblW is not None:
        try:
            if tblW.get(qn("w:type")) == "dxa" and int(tblW.get(qn("w:w"), "0")) > 8800:
                tblW.set(qn("w:w"), "8788")
        except ValueError:
            pass

    # Ajouter bordures sobres si aucune bordure n'est définie
    if tp.find(qn("w:tblBorders")) is None:
        b = OxmlElement("w:tblBorders")
        for side in ("top", "left", "bottom", "right", "insideH", "insideV"):
            x = OxmlElement(f"w:{side}")
            for k, v in (("val", "single"), ("sz", "4"), ("space", "0"), ("color", "555555")):
                x.set(qn(f"w:{k}"), v)
            b.append(x)
        look = tp.find(qn("w:tblLook"))
        look.addprevious(b) if look is not None else tp.append(b)


def apply_tables(doc, rap: dict):
    for t in doc.tables:
        rap["tableaux"] += 1
        _ensure_table_borders_and_width(t)
        for row in t.rows:
            for c in row.cells:
                for p in c.paragraphs:
                    p.style = doc.styles["Texte tableau"]
                    _strip(p, keep_ind=False, is_heading=False)

    for inl in doc.element.body.iter(qn("wp:inline")):
        if inl.xpath(".//*[local-name()='blip']"):
            rap["images"] += 1
        ext = inl.find(qn("wp:extent"))
        if ext is not None:
            cx, cy = int(ext.get("cx", "0")), int(ext.get("cy", "0"))
            if cx > MAXW and cx > 0:
                k = MAXW / cx
                ext.set("cx", str(int(cx * k)))
                ext.set("cy", str(int(cy * k)))
                for a in inl.iter(qn("a:ext")):
                    if a.get("cx"):
                        a.set("cx", str(int(cx * k)))
                        a.set("cy", str(int(cy * k)))

    flottants = sum(
        1 for anc in doc.element.body.findall(".//" + qn("wp:anchor"))
        if anc.xpath(".//*[local-name()='blip']")
    )
    if flottants:
        rap["alertes"].append(f"{flottants} image(s) flottante(s) non réajustée(s) : à vérifier.")
    if rap["images"] > rap["fig"]:
        rap["alertes"].append(f"{rap['images'] - rap['fig']} image(s) sans légende « Figure n : … ».")
    if rap["tableaux"] > rap["tab"]:
        rap["alertes"].append(f"{rap['tableaux'] - rap['tab']} tableau(x) sans légende « Tableau n : … ».")


# ---------------------------------------------------------------------------
# Page de garde officielle (Norme camerounaise plein A4)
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
    for e in tcPr.findall(qn("w:tcMar")):
        tcPr.remove(e)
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
                _cell_margins(cell, top=220, bottom=220, left=240, right=240)


def build_cover(doc, m: dict, logo, logo_ent, langue: str, font: str = "Times New Roman"):
    T = lambda fr, en: fr if langue == "fr" else en

    def fmt(p, sz=11, b=False, i=False, al=AL.CENTER, before=0, after=0, txt="", color_rgb=None):
        pf = p.paragraph_format
        pf.first_line_indent = Cm(0)
        pf.line_spacing = 1.05
        pf.space_before = Pt(before)
        pf.space_after = Pt(after)
        p.alignment = al
        if txt:
            r = p.add_run(txt)
            r.bold, r.italic = b, i
            r.font.name = font
            r.font.size = Pt(sz)
            if color_rgb is not None:
                r.font.color.rgb = color_rgb
        return p

    # 1. En-tête républicain bilingue
    min_fr = m.get("ministere") or "MINISTÈRE DE L'ENSEIGNEMENT SUPÉRIEUR"
    min_en = m.get("ministere_en") or "MINISTRY OF HIGHER EDUCATION"
    univ_fr = m.get("universite") or "INSTITUT UNIVERSITAIRE"
    filiere = m.get("filiere") or ""
    specialite = m.get("specialite") or ""

    L = [
        ("RÉPUBLIQUE DU CAMEROUN", 1, 0, 9.5, RGBColor(27, 54, 93)),
        ("Paix – Travail – Patrie", 0, 1, 8.5, RGBColor(80, 80, 80)),
        ("*****", 0, 0, 8, None),
        (min_fr.upper(), 1, 0, 8.5, None),
        ("*****", 0, 0, 8, None),
        (univ_fr.upper(), 1, 0, 8.5, None),
    ]
    R = [
        ("REPUBLIC OF CAMEROON", 1, 0, 9.5, RGBColor(27, 54, 93)),
        ("Peace – Work – Fatherland", 0, 1, 8.5, RGBColor(80, 80, 80)),
        ("*****", 0, 0, 8, None),
        (min_en.upper(), 1, 0, 8.5, None),
        ("*****", 0, 0, 8, None),
        (univ_fr.upper(), 1, 0, 8.5, None),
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
    for cell, img in zip(t_logos.rows[0].cells, (logo, logo_ent)):
        p = fmt(cell.paragraphs[0], 10, before=18, after=18, al=AL.CENTER)
        if img:
            p.add_run().add_picture(img, width=Cm(3.0))

    # 3. Type de document
    doc_type = m.get("type") or "RAPPORT DE STAGE ACADÉMIQUE"
    fmt(doc.add_paragraph(), 20, True, al=AL.CENTER, before=28, after=18,
        txt=doc_type.upper(), color_rgb=RGBColor(27, 54, 93))

    # 4. Cartouche thème (bleu vif, texte blanc)
    theme_text = (m.get("theme") or "THÈME DU RAPPORT").upper()
    box = doc.add_table(rows=1, cols=1)
    _box(box, color="1B365D", fill="2A75D3")
    p_box = box.rows[0].cells[0].paragraphs[0]
    fmt(p_box, 14, True, al=AL.CENTER, before=8, after=8, txt=theme_text, color_rgb=RGBColor(255, 255, 255))

    # 5. Sous-titre contextuel
    subtitle = m.get("sous_titre")
    if not subtitle and m.get("entreprise"):
        subtitle = f"Stage académique effectué au sein de l'entreprise {m['entreprise']} en vue de l'obtention du diplôme"
    if subtitle:
        fmt(doc.add_paragraph(), 11, False, True, al=AL.CENTER, before=22, after=26, txt=subtitle)

    # 6. Candidat
    fmt(doc.add_paragraph(), 11.5, True, al=AL.CENTER, before=24, after=6,
        txt=T("Rédigé en vue d’être présenté par :", "Written and presented by:"))
    etu = (m.get("etudiant") or "NOM DE L'ÉTUDIANT").upper()
    if m.get("matricule"):
        etu += f" (Mle : {m['matricule']})"
    fmt(doc.add_paragraph(), 14.5, True, al=AL.CENTER, before=4, after=10, txt=etu, color_rgb=RGBColor(27, 54, 93))

    if filiere:
        fmt(doc.add_paragraph(), 11.5, True, al=AL.CENTER, before=4, after=4,
            txt=f"{T('Filière', 'Field')} : {filiere}")
    if specialite:
        fmt(doc.add_paragraph(), 11.5, True, al=AL.CENTER, before=4, after=10,
            txt=f"{T('Spécialité', 'Specialty')} : {specialite}")
    elif m.get("niveau"):
        fmt(doc.add_paragraph(), 11.5, False, al=AL.CENTER, before=4, after=10,
            txt=f"{T('Niveau', 'Level')} : {m['niveau']}")

    # 7. Encadreurs
    has_acad = bool(m.get("encadreur_acad", "").strip())
    has_pro = bool(m.get("encadreur_pro", "").strip())
    if has_acad or has_pro:
        fmt(doc.add_paragraph(), 12, True, al=AL.CENTER, before=30, after=12,
            txt=T("Sous l’encadrement :", "Under the supervision of:"), color_rgb=RGBColor(27, 54, 93))
        t_enc = doc.add_table(rows=1, cols=2)
        _clean_borders(t_enc)

        p_ac = t_enc.rows[0].cells[0].paragraphs[0]
        fmt(p_ac, 10.5, True, al=AL.CENTER, before=2, after=4, txt=T("Académique de :", "Academic supervisor:"))
        if has_acad:
            fmt(t_enc.rows[0].cells[0].add_paragraph(), 11, True, al=AL.CENTER, txt=m["encadreur_acad"])

        p_pr = t_enc.rows[0].cells[1].paragraphs[0]
        fmt(p_pr, 10.5, True, al=AL.CENTER, before=2, after=4, txt=T("Professionnel de :", "Professional supervisor:"))
        if has_pro:
            fmt(t_enc.rows[0].cells[1].add_paragraph(), 11, True, al=AL.CENTER, txt=m["encadreur_pro"])

    # 8. Ruban bas de page (Année académique positionnée en pied de couverture)
    fmt(doc.add_paragraph(), 8, before=62, after=0)
    annee_val = m.get("annee", "2025-2026")
    annee_tbl = doc.add_table(rows=1, cols=1)
    _clean_borders(annee_tbl)
    _shd(annee_tbl.rows[0].cells[0], "2A75D3")
    _cell_margins(annee_tbl.rows[0].cells[0], top=140, bottom=140, left=200, right=200)
    p_an = annee_tbl.rows[0].cells[0].paragraphs[0]
    fmt(p_an, 12, True, al=AL.CENTER, before=3, after=3,
        txt=f"{T('Année académique', 'Academic year')} : {annee_val}", color_rgb=RGBColor(255, 255, 255))


# ---------------------------------------------------------------------------
# TOC & Sections
# ---------------------------------------------------------------------------
def build_toc(doc, rap: dict, langue: str):
    T = lambda fr, en: fr if langue == "fr" else en
    ph = T(
        "Clic droit > Mettre à jour le champ pour afficher la table.",
        "Right-click > Update field to display.",
    )

    def bloc(titre, instr, first_block: bool = False):
        p_t = doc.add_paragraph(titre, style=_style(doc, "Titre liminaire"))
        if first_block:
            # Premier élément après saut de section : ne pas ajouter de saut de page redondant
            p_t.paragraph_format.page_break_before = False
        _add_p_border(p_t, side="bottom", color="2A75D3", sz="8", space="6")
        p = doc.add_paragraph()
        p.paragraph_format.first_line_indent = Cm(0)
        _fld(p, instr, ph)

    bloc(T("SOMMAIRE", "TABLE OF CONTENTS"), 'TOC \\o "1-2" \\h \\z \\u', first_block=True)
    if rap["fig"]:
        bloc(T("LISTE DES FIGURES", "LIST OF FIGURES"), 'TOC \\h \\z \\c "Figure"')
    if rap["tab"]:
        bloc(T("LISTE DES TABLEAUX", "LIST OF TABLES"), 'TOC \\h \\z \\c "Tableau"')


def build_final_toc(doc, langue: str):
    """Ajoute en fin de document la table détaillée des niveaux de titre Word 1–9."""
    titre = "TABLE DES MATIÈRES" if langue == "fr" else "TABLE OF CONTENTS"
    p_t = doc.add_paragraph(titre, style=_style(doc, "Titre liminaire"))
    _add_p_border(p_t, side="bottom", color="2A75D3", sz="8", space="6")
    p = doc.add_paragraph()
    p.paragraph_format.first_line_indent = Cm(0)
    instruction = 'TOC \\o "1-9" \\h \\z \\u'
    placeholder = (
        "Clic droit > Mettre à jour le champ pour afficher la table."
        if langue == "fr"
        else "Right-click > Update field to display."
    )
    _fld(p, instruction, placeholder)


def _brk():
    p = OxmlElement("w:p")
    ppr = OxmlElement("w:pPr")
    ppr.append(OxmlElement("w:sectPr"))
    p.append(ppr)
    return p


def _clear_hf(hf):
    hf.is_linked_to_previous = False
    for p in list(hf.paragraphs):
        for r in list(p.runs):
            r._r.getparent().remove(r._r)


def _apply_footer_bar(section, doc, etudiant: str, fmt: str, font: str, with_label: bool = True):
    section.footer.is_linked_to_previous = False
    # Vider entièrement le pied de page existant (y compris tableaux résiduels)
    ftr_el = section.footer._element
    for ch in list(ftr_el):
        ftr_el.remove(ch)

    # Tableau sans bordures latérales/bas, avec bordure haute #1B365D -> alignement gauche/droite parfait
    tbl = section.footer.add_table(rows=1, cols=2, width=Cm(15.5))
    tp = tbl._tbl.tblPr
    for b in tp.findall(qn("w:tblBorders")):
        tp.remove(b)
    b = OxmlElement("w:tblBorders")
    top_b = OxmlElement("w:top")
    for k, v in (("val", "single"), ("sz", "12"), ("space", "0"), ("color", "1B365D")):
        top_b.set(qn(f"w:{k}"), v)
    b.append(top_b)
    for side in ("left", "bottom", "right", "insideH", "insideV"):
        x = OxmlElement(f"w:{side}")
        x.set(qn("w:val"), "none")
        b.append(x)
    tp.append(b)

    c_left, c_right = tbl.rows[0].cells[0], tbl.rows[0].cells[1]
    c_left.width = Cm(12.5)
    c_right.width = Cm(3.0)
    _cell_margins(c_left, top=60, bottom=0, left=0, right=40)
    _cell_margins(c_right, top=60, bottom=0, left=40, right=0)

    p_left = c_left.paragraphs[0]
    p_left.style = doc.styles["Normal"]
    p_left.alignment = AL.LEFT
    p_left.paragraph_format.first_line_indent = Cm(0)
    p_left.paragraph_format.space_before = Pt(0)
    p_left.paragraph_format.space_after = Pt(0)
    p_left.paragraph_format.line_spacing = 1.0
    if with_label and etudiant:
        r_f = p_left.add_run(f"Rédigé et présenté par : {etudiant}")
        r_f.font.name = font
        r_f.font.size = Pt(8.5)
        r_f.font.color.rgb = RGBColor(60, 60, 60)

    p_right = c_right.paragraphs[0]
    p_right.style = doc.styles["Normal"]
    p_right.alignment = AL.RIGHT
    p_right.paragraph_format.first_line_indent = Cm(0)
    p_right.paragraph_format.space_before = Pt(0)
    p_right.paragraph_format.space_after = Pt(0)
    p_right.paragraph_format.line_spacing = 1.0
    r_p = p_right.add_run("Page ")
    r_p.font.name = font
    r_p.font.size = Pt(8.5)
    r_p.font.bold = True
    r_p.font.color.rgb = RGBColor(27, 54, 93)
    _fld(p_right, "PAGE", "1" if fmt == "decimal" else "i")
    for r in p_right.runs:
        r.font.name = font
        r.font.size = Pt(8.5)

    for old in section._sectPr.findall(qn("w:pgNumType")):
        section._sectPr.remove(old)
    pg = OxmlElement("w:pgNumType")
    pg.set(qn("w:fmt"), fmt)
    pg.set(qn("w:start"), "1")
    section._sectPr.find(qn("w:pgMar")).addnext(pg)


def apply_sections(doc, meta: dict, font: str = "Times New Roman"):
    for s in doc.sections:
        s.page_width = Cm(21)
        s.page_height = Cm(29.7)
        s.left_margin = s.right_margin = s.top_margin = s.bottom_margin = Cm(2.5)
        s.header_distance = s.footer_distance = Cm(1.25)
        s.gutter = Cm(0)

    etudiant = (meta.get("etudiant") or "").strip()
    theme_hdr = (meta.get("theme") or f"{meta.get('universite', '')} — {meta.get('type', 'RAPPORT DE STAGE')}").strip().upper()

    # Section 0 : Page de garde uniquement (aucun numéro, aucun en-tête/pied, double bordure)
    if len(doc.sections) > 0:
        s0 = doc.sections[0]
        _clear_hf(s0.header)
        _clear_hf(s0.footer)
        sectPr0 = s0._sectPr
        for old in sectPr0.findall(qn("w:pgBorders")):
            sectPr0.remove(old)
        pgBorders = OxmlElement("w:pgBorders")
        pgBorders.set(qn("w:offsetFrom"), "page")
        for side in ("top", "left", "bottom", "right"):
            b = OxmlElement(f"w:{side}")
            b.set(qn("w:val"), "double")
            b.set(qn("w:sz"), "18")
            b.set(qn("w:space"), "22")
            b.set(qn("w:color"), "1B365D")
            pgBorders.append(b)
        sectPr0.append(pgBorders)

    # Section 1 : Pages liminaires (Sommaire, Dédicace, Remerciements, Résumé...) en romain i, ii...
    if len(doc.sections) > 1:
        s1 = doc.sections[1]
        _clear_hf(s1.header)
        _apply_footer_bar(s1, doc, etudiant, fmt="lowerRoman", font=font, with_label=True)

    # Section 2 : Corps du document (à partir de l'Introduction Générale) en arabe 1, 2...
    if len(doc.sections) > 2:
        s2 = doc.sections[2]
        _clear_hf(s2.header)
        p_head = s2.header.paragraphs[0]
        p_head.style = doc.styles["Normal"]
        p_head.alignment = AL.CENTER
        p_head.paragraph_format.first_line_indent = Cm(0)
        p_head.paragraph_format.space_before = Pt(3)
        p_head.paragraph_format.space_after = Pt(3)
        p_head.paragraph_format.line_spacing = 1.05
        _add_p_shading(p_head, "1B365D")
        r_h = p_head.add_run(f" {theme_hdr} ")
        r_h.font.name = font
        r_h.font.size = Pt(8.0)
        r_h.font.bold = True
        r_h.font.color.rgb = RGBColor(255, 255, 255)

        _apply_footer_bar(s2, doc, etudiant, fmt="decimal", font=font, with_label=True)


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
    doc = parsed["docx"]
    body = doc.element.body
    rap = {
        "titres": [0] * 9,
        "fig": 0,
        "tab": 0,
        "images": 0,
        "tableaux": 0,
        "alertes": [],
        "docling_available": parsed.get("docling_available", False),
        "converted_to_inline": visual_report.get("converted_to_inline", 0),
    }
    rap["alertes"].extend(visual_report.get("alerts", []))

    # Nettoyer les sectPr inline et anciens sommaires Word (SDT)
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

    # Purger les tableaux/SDT de l'ancienne couverture avant suppression des paragraphes
    _purge_old_cover_tables(body, parsed.get("first_kept_p"))

    # Appliquer styles globaux
    apply_styles(doc, font, size)

    # Récupérer la référence XML directe de l'ancre Introduction AVANT suppression
    intro_p_elem = parsed.get("intro_para_elem")

    # Appliquer les blocs corrigés & supprimer drop_ids
    drop_ids = set(parsed.get("drop_ids", set()))
    apply_blocks(doc, blocks, drop_ids, langue, rap)
    apply_tables(doc, rap)

    # Premier élément restant du manuscrit (après suppression cover/sommaire)
    first_remaining = next(
        (el for el in body if el.tag.endswith("}p") or el.tag.endswith("}tbl")),
        body[0],
    )

    # Vérifier si intro_p_elem est bien toujours présent dans body
    if intro_p_elem is None or intro_p_elem.getparent() is not body:
        intro_p_elem = None
        rap["alertes"].append(
            "Aucune « Introduction générale » détectée : la numérotation arabe démarre au début du corps."
        )

    # 1. Insérer Page de Garde + Saut de section #1 tout au début (Section 0 -> Section 1)
    _s0 = len(body) - 1
    build_cover(doc, meta, logo, logo_ent, langue, font=font)
    cover_elements = list(body)[_s0:-1]
    for e in cover_elements:
        first_remaining.addprevious(e)
    first_remaining.addprevious(_brk())

    # 2. Insérer SOMMAIRE / LISTES en tout début des liminaires (Section 1, page i !)
    _s1 = len(body) - 1
    build_toc(doc, rap, langue)
    toc_elements = list(body)[_s1:-1]
    for e in toc_elements:
        first_remaining.addprevious(e)

    # 3. Insérer Saut de section #2 juste avant l'Introduction Générale (Section 1 -> Section 2)
    anchor_body = intro_p_elem if intro_p_elem is not None else first_remaining
    anchor_body.addprevious(_brk())
    # Éviter un saut de page redondant après le saut de section sur le 1er paragraphe du corps
    if anchor_body.tag.endswith("}p"):
        pPr = anchor_body.find(qn("w:pPr"))
        if pPr is not None:
            pbb = OxmlElement("w:pageBreakBefore")
            pbb.set(qn("w:val"), "0")
            for old_pbb in pPr.findall(qn("w:pageBreakBefore")):
                pPr.remove(old_pbb)
            pPr.append(pbb)

    # 4. Appliquer marges, bordures couverture, en-têtes & pieds de page sur les 3 sections
    apply_sections(doc, meta, font=font)
    build_final_toc(doc, langue)

    # 5. Forcer la mise à jour des champs à l'ouverture dans Word
    uf = OxmlElement("w:updateFields")
    uf.set(qn("w:val"), "true")
    doc.settings.element.append(uf)

    doc.core_properties.title = meta.get("theme", "")
    doc.core_properties.author = meta.get("etudiant", "")
    doc.save(out_path)
    return rap


# ---------------------------------------------------------------------------
# Export PDF (LibreOffice avec détection Windows)
# ---------------------------------------------------------------------------
def _find_soffice() -> str | None:
    cmd = shutil.which("soffice") or shutil.which("libreoffice")
    if cmd:
        return cmd
    for candidate in (
        r"C:\Program Files\LibreOffice\program\soffice.exe",
        r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    ):
        if os.path.exists(candidate):
            return candidate
    return None


def export_pdf(docx_path: str, outdir: str, port: int = 2002) -> tuple[str | None, str]:
    soffice = _find_soffice()
    if not soffice:
        return None, "LibreOffice introuvable : PDF non généré."

    Path(outdir).mkdir(parents=True, exist_ok=True)
    pdf = os.path.join(outdir, os.path.splitext(os.path.basename(docx_path))[0] + ".pdf")

    with tempfile.TemporaryDirectory(ignore_cleanup_errors=True) as lo_prof:
        user_install = f"-env:UserInstallation={Path(lo_prof).as_uri()}"
        try:
            import uno
            from com.sun.star.beans import PropertyValue
        except ImportError:
            subprocess.run(
                [soffice, "--headless", user_install, "--convert-to", "pdf", "--outdir", outdir, docx_path],
                check=True,
                timeout=180,
            )
            if not os.path.exists(pdf):
                return None, "LibreOffice s'est terminé sans produire de PDF."
            return pdf, "PDF généré (sommaire NON mis à jour — module uno absent)."

        proc = subprocess.Popen([
            soffice, "--headless", "--norestore", user_install,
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
            try:
                proc.wait(timeout=5)
            except Exception:
                proc.kill()
