"""
MemoFormat CM — Façade principale (v2)
=======================================
Pipeline hybride en 4 étapes :
  1. ingest.py   — Docling parsing + fallback python-docx
  2. visual.py   — Ancrage flottants
  3. semantic.py — Correction Gemini (blocs ambigus uniquement)
  4. export.py   — Génération python-docx

Usage :
    from memoformat_engine import formater, export_pdf
    rap = formater(src_path, out_path, meta, font, size, logo, logo_ent, langue, api_key)
"""
from __future__ import annotations

import io
from pathlib import Path

from engine.ingest   import parse_docx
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

    Paramètres
    ----------
    src       : chemin du .docx source
    out       : chemin de destination
    meta      : dict de métadonnées (voir app.py)
    font      : police à appliquer (Times New Roman, Arial, Calibri…)
    size      : corps du texte en points
    logo      : BytesIO du logo établissement (optionnel)
    logo_ent  : BytesIO du logo entreprise (optionnel)
    langue    : "fr" ou "en"
    api_key   : clé Google AI Studio (si None, lue depuis GOOGLE_API_KEY)

    Retourne
    --------
    dict : rapport d'analyse {titres, fig, tab, images, tableaux, alertes, docling_available}
    """
    # Étape 1 — Parsing
    parsed = parse_docx(src)

    # Étape 2 — Analyse visuelle
    visual = anchor_floats(parsed)

    # Étape 3 — Correction sémantique
    blocks = correct_headings(parsed["blocks"], api_key=api_key)

    # Étape 4 — Génération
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

    return rap
