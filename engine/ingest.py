"""
Étape 1 — Ingestion & Parsing
==============================
Utilise Docling pour l'analyse structurelle (DocLayNet, TableFormer)
couplé nativement à python-docx pour une manipulation sans perte.

Chaque bloc est normalisé :
{
    "id": int,
    "type": "heading" | "body" | "caption" | "table" | "figure" | "list" | "unknown",
    "level": int | None,       # 1/2/3 pour heading, None sinon
    "text": str,
    "confidence": float,       # 0.0–1.0 (1.0 = certitude absolue)
    "source_para_idx": int,    # index exact dans docx.paragraphs
    "is_ambiguous": bool,      # True → soumis à Gemini 3.8 Flash
    "meta": dict,              # métadonnées Docling / styles d'origine
}
"""
from __future__ import annotations

import re
import unicodedata
from pathlib import Path
from typing import Any

# ---------------------------------------------------------------------------
# Constantes métier académiques (Cameroun & standards universitaires)
# ---------------------------------------------------------------------------
H1_KNOWN = {
    "DEDICACE", "DEDICACES", "REMERCIEMENTS", "AVANT-PROPOS", "AVANT PROPOS",
    "RESUME", "ABSTRACT", "SIGLES ET ABREVIATIONS",
    "LISTE DES SIGLES ET ABREVIATIONS", "LISTE DES SIGLE ET ABREVIATIONS",
    "LISTE DES SIGLES ET DES ABREVIATIONS", "LISTE DES ABREVIATIONS",
    "INTRODUCTION", "INTRODUCTION GENERALE", "GENERAL INTRODUCTION",
    "CONCLUSION", "CONCLUSION GENERALE", "GENERAL CONCLUSION",
    "BIBLIOGRAPHIE", "REFERENCES", "REFERENCES BIBLIOGRAPHIQUES", "WEBOGRAPHIE",
    "ANNEXE", "ANNEXES", "ACKNOWLEDGEMENTS", "DEDICATION", "TABLE DE MATIERES",
}

DROP_SECTIONS = {
    "SOMMAIRE", "TABLE DES MATIERES", "TABLE DE MATIERES", "LISTE DES FIGURES", "LISTE DES TABLEAUX",
    "TABLE OF CONTENTS", "LIST OF FIGURES", "LIST OF TABLES",
}

INTROS = {"INTRODUCTION", "INTRODUCTION GENERALE", "GENERAL INTRODUCTION"}

RE_PARTIE  = re.compile(r'^(PREMIERE|DEUXIEME|TROISIEME|QUATRIEME|[1234]E)\s+PARTIE\b', re.I)
RE_CHAP    = re.compile(r'^(CHAPITRE|CHAPTER|PARTIE|PART)\s+([IVXLC]+|\d+|PREMIER|UN|DEUX|TROIS|QUATRE)\b', re.I)
RE_SECTION = re.compile(r'^SECTION\s+(\d+|[IVX]+)\b', re.I)
RE_ROM     = re.compile(r'^[IVX]{1,5}[.\)\-]\s+\S')
RE_LET     = re.compile(r'^[A-Z][.)]\s+\S')
RE_D3      = re.compile(r'^\d+\.\d+\.\d+\.?\s+\S')
RE_D2      = re.compile(r'^\d+\.\d+\.?\s+\S')
RE_NUM     = re.compile(r'^\d{1,2}[.)]\s+\S')
RE_CAP     = re.compile(r'^(figure|fig\.?|graphique|tableau|table)\s*\d*\s*[:.–—-]\s*(.+)$', re.I)

CONFIDENCE_KNOWN = 1.0
CONFIDENCE_REGEX = 0.85
CONFIDENCE_STYLE = 0.90
CONFIDENCE_AMBIG = 0.50


def _norm(s: str) -> str:
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().upper()
    s = re.sub(r"\s+", " ", s).strip(" :.-")
    # Déduplication si le texte a été doublé (ex. DEDICACEDEDICACE -> DEDICACE)
    if len(s) >= 6 and len(s) % 2 == 0:
        half = len(s) // 2
        if s[:half] == s[half:]:
            s = s[:half]
    return s


def _all_bold(para) -> bool:
    runs = [r for r in para.runs if r.text.strip()]
    return bool(runs) and all(bool(r.bold) for r in runs)


def _classify_block(para, text: str, norm: str, docling_meta: dict | None = None) -> tuple[str, int | None, float, bool]:
    """
    Détermine (type, niveau, confiance, is_ambiguous).
    """
    style_name = (para.style.name or "").lower() if para.style else ""
    m_style = re.match(r"(heading|titre)\s*(\d)", style_name, re.I)

    # 1. Légendes de figures / tableaux
    cap_match = RE_CAP.match(text)
    if cap_match and len(text) < 220:
        return "caption", None, CONFIDENCE_REGEX, False

    # 2. Titres prédéfinis H1 (dédicace, résumé, intro, etc.)
    if norm in H1_KNOWN:
        return "heading", 1, CONFIDENCE_KNOWN, False

    # 3. Grandes Parties et Chapitres (H1)
    if RE_PARTIE.match(text) or RE_CHAP.match(text):
        return "heading", 1, CONFIDENCE_REGEX, False

    # 4. Sections de chapitres (H2)
    if RE_SECTION.match(text):
        return "heading", 2, CONFIDENCE_REGEX, False

    # 5. Styles Word natifs Heading 1-3
    if m_style:
        lvl = min(int(m_style.group(2)), 3)
        return "heading", lvl, CONFIDENCE_STYLE, False

    # 6. Détections Docling si présent
    if docling_meta:
        d_label = str(docling_meta.get("label", "")).lower()
        if "section_header" in d_label:
            raw_lvl = docling_meta.get("level")
            lvl = int(raw_lvl) if (raw_lvl and 1 <= int(raw_lvl) <= 3) else 1
            return "heading", lvl, CONFIDENCE_STYLE, False

    # 7. Règles de filtrage : un titre ne doit pas être un paragraphe long ni se terminer par un point
    if len(text) <= 120 and len(text.split()) <= 18 and not text.endswith((",", ";")):
        if not text.endswith("."):
            if RE_D3.match(text):
                return "heading", 3, CONFIDENCE_REGEX, False
            if RE_D2.match(text):
                return "heading", 2, CONFIDENCE_REGEX, False
            if RE_ROM.match(text):
                return "heading", 2, CONFIDENCE_REGEX, False
            if RE_LET.match(text):
                return "heading", 3, CONFIDENCE_REGEX, False
            if RE_NUM.match(text) and _all_bold(para):
                return "heading", 3, CONFIDENCE_REGEX, False

        # Paragraphe court entièrement en gras sans point final -> cas typique ambigu à soumettre à Gemini
        if _all_bold(para) and len(text.split()) <= 10 and not text.endswith("."):
            return "heading", None, CONFIDENCE_AMBIG, True

    # 7. Corps de texte par défaut
    return "body", None, CONFIDENCE_KNOWN, False


# ---------------------------------------------------------------------------
# Extraction et parsing principal
# ---------------------------------------------------------------------------
def parse_docx(path: str | Path) -> dict[str, Any]:
    """
    Parse le document .docx via Docling (si disponible) + python-docx.
    Retourne la structure complète exploitable par les étapes 2, 3 et 4.
    """
    path = Path(path)
    from docx import Document as DocxDoc
    docx = DocxDoc(str(path))

    docling_items_map = {}
    docling_available = False

    try:
        from docling.document_converter import DocumentConverter
        converter = DocumentConverter()
        res = converter.convert(str(path))
        docling_available = True
        # Cartographier les textes extraits par Docling avec leur label
        for item, lvl in res.document.iterate_items():
            t = getattr(item, "text", "") or ""
            t = t.strip()
            if t:
                docling_items_map[t] = {
                    "label": getattr(item, "label", None),
                    "level": lvl,
                    "type": type(item).__name__,
                }
    except Exception:
        docling_available = False

    blocks = []
    intro_id = None
    drop_ids = []
    skip_mode = False

    for idx, para in enumerate(docx.paragraphs):
        text = para.text.strip()
        has_media = bool(para._p.xpath(".//w:drawing | .//w:pict"))

        if not text and not has_media:
            continue

        norm = _norm(text)
        d_meta = docling_items_map.get(text)

        # Gestion des sections dynamiques à supprimer (sommaires préexistants)
        if norm in DROP_SECTIONS:
            skip_mode = True
        elif skip_mode and norm in H1_KNOWN:
            skip_mode = False

        if skip_mode:
            drop_ids.append(idx)

        btype, level, conf, is_ambig = _classify_block(para, text, norm, d_meta)

        if has_media and not text:
            btype, level, conf = "figure", None, CONFIDENCE_KNOWN
            is_ambig = False

        # Identifier le point de bascule vers le corps (Introduction)
        if btype == "heading" and level == 1 and norm in INTROS and intro_id is None:
            intro_id = idx

        blocks.append({
            "id": idx,
            "type": btype,
            "level": level,
            "text": text,
            "confidence": conf,
            "source_para_idx": idx,
            "is_ambiguous": is_ambig,
            "meta": {
                "style": para.style.name if para.style else "Normal",
                "docling": d_meta,
            },
        })

    return {
        "blocks": blocks,
        "intro_block_id": intro_id,
        "drop_ids": drop_ids,
        "docling_available": docling_available,
        "docx": docx,
    }
