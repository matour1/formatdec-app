"""
Étape 2 — Analyse Visuelle & Ancrage des Flottants
=================================================
1. Ignore les éléments déjà marqués pour suppression (ancienne couverture / vieux sommaires).
2. Distingue les vraies images (a:blip / v:imagedata) des formes décoratives ou TextBoxes.
3. Convertit les images flottantes simples (<wp:anchor> contenant une image sans groupe/textbox)
   en images ancrées dans le flux (<wp:inline>) redimensionnées <= MAXW (15,5 cm).
4. Apparie les images avec leur légende la plus proche et rapporte uniquement les vraies anomalies.
"""
from __future__ import annotations

from copy import deepcopy
from lxml import etree
from docx.oxml import OxmlElement
from docx.oxml.ns import qn
from docx.shared import Cm

MAXW = int(Cm(15.5))
MAX_CAPTION_DISTANCE = 3

WP_NS = "http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing"
A_NS  = "http://schemas.openxmlformats.org/drawingml/2006/main"


def _convert_anchor_to_inline(anchor) -> bool:
    """
    Convertit un <wp:anchor> contenant une image unique simple en <wp:inline>.
    Ne touche pas aux groupes de formes (<wpg:wgp>) ni aux zones de texte (<wps:txbx>).
    Retourne True si converti avec succès.
    """
    # Gardes de sécurité : ne pas convertir les schémas multi-formes ou textboxes
    if anchor.xpath(".//*[local-name()='txbxContent' or local-name()='wgp']"):
        return False
    if not anchor.xpath(".//*[local-name()='blip']"):
        return False

    extent = anchor.find(qn("wp:extent"))
    docPr  = anchor.find(qn("wp:docPr"))
    graphic = anchor.find(qn("a:graphic"))
    if extent is None or graphic is None:
        return False

    inline = OxmlElement("wp:inline")
    for attr in ("distT", "distB", "distL", "distR"):
        inline.set(attr, "0")

    new_ext = deepcopy(extent)
    cx = int(new_ext.get("cx", "0"))
    cy = int(new_ext.get("cy", "0"))
    if cx > MAXW and cx > 0:
        k = MAXW / cx
        new_ext.set("cx", str(int(cx * k)))
        new_ext.set("cy", str(int(cy * k)))
        for a_ext in graphic.iter(qn("a:ext")):
            if a_ext.get("cx"):
                a_ext.set("cx", str(int(cx * k)))
                a_ext.set("cy", str(int(cy * k)))

    inline.append(new_ext)

    effect_ext = anchor.find(qn("wp:effectExtent"))
    if effect_ext is not None:
        inline.append(deepcopy(effect_ext))

    if docPr is not None:
        inline.append(deepcopy(docPr))

    cNvGraphicFramePr = anchor.find(qn("wp:cNvGraphicFramePr"))
    if cNvGraphicFramePr is not None:
        inline.append(deepcopy(cNvGraphicFramePr))

    inline.append(deepcopy(graphic))

    parent = anchor.getparent()
    if parent is not None:
        parent.replace(anchor, inline)
        return True
    return False


def anchor_floats(parsed: dict) -> dict:
    """
    Analyse et ancre les images flottantes uniquement sur les paragraphes conservés.
    """
    docx     = parsed["docx"]
    blocks   = parsed["blocks"]
    drop_ids = set(parsed.get("drop_ids", set()))
    alerts: list[str] = []

    caption_idxs = [
        b["source_para_idx"]
        for b in blocks
        if b["type"] == "caption" and b["source_para_idx"] >= 0
    ]

    converted_count = 0
    remaining_floats = 0
    float_report = []

    for i, para in enumerate(docx.paragraphs):
        if i in drop_ids:
            continue

        anchors = para._p.findall(".//" + qn("wp:anchor"))
        if not anchors:
            continue

        for anchor in list(anchors):
            has_img = bool(anchor.xpath(".//*[local-name()='blip']"))
            if not has_img:
                # Simple forme / ligne / WordArt : pas une image flottante à alerter
                continue

            if _convert_anchor_to_inline(anchor):
                converted_count += 1
            else:
                remaining_floats += 1
                nearest = min(caption_idxs, key=lambda ci: abs(ci - i), default=None)
                dist = abs(nearest - i) if nearest is not None else None
                paired = nearest if (dist is not None and dist <= MAX_CAPTION_DISTANCE) else None
                float_report.append({
                    "para_idx": i,
                    "type": "image",
                    "caption_idx": paired,
                    "distance": dist,
                })

    if remaining_floats:
        alerts.append(
            f"{remaining_floats} image(s)/schéma(s) complexe(s) flottant(s) conservé(s) tel quel (vérifier le placement)."
        )

    return {
        "floats": float_report,
        "converted_to_inline": converted_count,
        "alerts": alerts,
    }
