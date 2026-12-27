"""
MemoFormat CM — Façade principale (v2)
=======================================
Pipeline hybride en 4 étapes :
  1. ingest.py   — Docling parsing + sanitization + python-docx
  2. visual.py   — Ancrage flottants (wp:anchor -> wp:inline)
  3. semantic.py — Correction Gemini 3.8/3.5 Flash (blocs ambigus uniquement)
  4. export.py   — Génération python-docx (3 sections, couverture, TOC, headers/footers)
"""
from __future__ import annotations

from engine.ingest   import parse_docx, INTROS
from engine.visual   import anchor_floats
from engine.semantic import correct_headings
from engine.export   import build_document, export_pdf   # noqa: F401 (réexport)


def formater(
    src: str,
    out: str,
    meta: dict,
    font: str = "Times New Roman",
    size: float = 12,
    logo=None,
    logo_ent=None,
    langue: str = "fr",
    api_key: str | None = None,
) -> dict:
    """
    Formate le manuscrit brut (.docx) et le sauvegarde dans `out`.
    """
    # Étape 1 — Ingestion & Sanitization
    parsed = parse_docx(src)

    # Étape 2 — Analyse visuelle & ancrage des flottants
    visual = anchor_floats(parsed)

    # Étape 3 — Correction sémantique (blocs ambigus uniquement)
    sem_stats: dict = {}
    blocks = correct_headings(parsed["blocks"], api_key=api_key, stats=sem_stats)

    # Si Gemini a reclassé un bloc ambigu en Introduction Générale, mettre à jour l'ancre
    if parsed.get("intro_para_elem") is None:
        for b in blocks:
            if b["type"] == "heading" and b["level"] == 1 and b.get("norm") in INTROS:
                parsed["intro_para_elem"] = b.get("para_elem")
                parsed["intro_block_id"] = b["id"]
                break

    # Étape 4 — Génération & Export
    rap = build_document(
        parsed=parsed,
        blocks=blocks,
        visual_report=visual,
        out_path=out,
        meta=meta,
        font=font,
        size=size,
        logo=logo,
        logo_ent=logo_ent,
        langue=langue,
    )
    rap["semantic"] = sem_stats
    return rap
