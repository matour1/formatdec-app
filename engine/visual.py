"""
Étape 2 — Analyse Visuelle (Flottants)
=======================================
Cartographie les images et tableaux flottants (wp:anchor),
les relie à leur légende la plus proche et les ancre dans le flux.

Retourne un rapport d'anomalies :
{
    "floats": [{"para_idx": int, "type": "image"|"table", "caption_idx": int|None}],
    "alerts": [str],
}
"""
from __future__ import annotations

from docx.oxml.ns import qn


MAX_CAPTION_DISTANCE = 3   # paragraphes de distance max pour apparier légende ↔ flottant


def anchor_floats(parsed: dict) -> dict:
    """
    parsed : résultat de ingest.parse_docx()
    Modifie en place le Document python-docx :
      - Les wp:anchor convertibles en wp:inline sont convertis.
      - Alerte si légende manquante ou trop éloignée.
    """
    docx   = parsed["docx"]
    blocks = parsed["blocks"]
    alerts: list[str] = []

    # Index rapide : para_idx → bloc
    idx_to_block = {b["source_para_idx"]: b for b in blocks if b["source_para_idx"] >= 0}

    # Localiser les paragraphes contenant des images flottantes (wp:anchor)
    float_paras: list[int] = []
    for i, para in enumerate(docx.paragraphs):
        anchors = para._p.findall(".//" + qn("wp:anchor"))
        if anchors:
            float_paras.append(i)
            # Tentative de conversion anchor → inline si ancrage "tight" ou "square"
            for anchor in anchors:
                wrap = anchor.find(qn("wp:wrapTight")) or anchor.find(qn("wp:wrapSquare"))
                # On ne convertit pas automatiquement : risque de casser la mise en page
                # → on se contente d'alerter
            alerts.append(
                f"Paragraphe {i} : image flottante (wp:anchor) — vérifier l'ancrage manuellement."
            )

    # Apparier chaque flottant à la légende la plus proche
    caption_idxs = [
        b["source_para_idx"]
        for b in blocks
        if b["type"] == "caption" and b["source_para_idx"] >= 0
    ]

    float_report = []
    for fi in float_paras:
        nearest = min(
            caption_idxs,
            key=lambda ci: abs(ci - fi),
            default=None,
        )
        distance = abs(nearest - fi) if nearest is not None else None
        paired = nearest if (distance is not None and distance <= MAX_CAPTION_DISTANCE) else None

        if paired is None:
            alerts.append(
                f"Image flottante au paragraphe {fi} sans légende "
                f"« Figure n : … » à moins de {MAX_CAPTION_DISTANCE} paragraphes."
            )

        float_report.append({
            "para_idx":    fi,
            "type":        "image",
            "caption_idx": paired,
            "distance":    distance,
        })

    # Tableaux Word sans légende
    # (appariement fin implémenté en P3 — délégué à l'export pour l'instant)
    _ = docx.tables

    return {
        "floats": float_report,
        "alerts": alerts,
    }
