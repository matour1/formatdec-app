"""
Étape 1 — Ingestion & Parsing
==============================
Analyse structurelle (Docling + python-docx) avec :
1. Extraction du texte direct ET des titres/légendes enfermés dans des TextBoxes WordArt.
2. Purge primaire des anciennes pages de garde (paragraphes + tableaux initiaux)
   et des anciens sommaires / tables des matières statiques (début et fin).
3. Classification contextuelle H1/H2/H3 adaptée aux normes camerounaises
   (Parties/Chapitres/Sections ou numérotation romaine directe I-/I.1/I.1.1).
4. Marquage ciblé des blocs ambigus pour arbitrage par Gemini 3.8/3.5 Flash.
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
    "DEDICACE", "DEDICACES", "DEDICATION",
    "REMERCIEMENT", "REMERCIEMENTS", "ACKNOWLEDGEMENTS",
    "AVANT-PROPOS", "AVANT PROPOS",
    "SIGLES ET ABREVIATIONS", "LISTE DES SIGLES", "LISTE DES ABREVIATIONS",
    "LISTE DES ABBREVIATIONS", "LISTEDESABREVIATIONS",
    "LISTE D'ABREVIATION", "LISTE D'ABREVIATIONS", "LISTE D ABREVIATION",
    "LISTE DES SIGLES ET ABREVIATIONS", "LISTE DES SIGLE ET ABREVIATIONS",
    "LISTE DES SIGLES ET DES ABREVIATIONS", "LISTES DES SIGLES ET ACCRONYMES",
    "LISTE DES SIGLES ET ACRONYMES", "LISTE D'ANNEXES", "LISTE D ANNEXES",
    "RESUME", "ABSTRACT",
    "INTRODUCTION", "INTRODUCTION GENERALE", "GENERAL INTRODUCTION",
    "CONCLUSION", "CONCLUSION GENERALE", "GENERAL CONCLUSION",
    "BIBLIOGRAPHIE", "REFERENCES", "REFERENCES BIBLIOGRAPHIQUES",
    "REFERENCE BIBLIOGRAPHIQUE", "REFERENCESBIBLIOGRAPHIQUES",
    "SOURCES ET REFERENCES BIBLIOGRAPHIQUE", "SOURCES ET REFERENCES BIBLIOGRAPHIQUES",
    "WEBOGRAPHIE", "ANNEXE", "ANNEXES",
}

DROP_SECTIONS = {
    "SOMMAIRE",
    "TABLE DES MATIERES", "TABLE DE MATIERES", "TABLEDE MATIERES", "TABLE OF CONTENTS",
    "LISTE DES FIGURES", "LISTE DE FIGURES", "LIST OF FIGURES",
    "LISTE DES TABLEAUX", "LISTE DE TABLEAUX", "LISTES DES TABLEAUX", "LIST OF TABLES",
    "LISTE DES FIGURES ET TABLEAUX",
    "LISTE DES PHOTOS", "LISTE DES IMAGES", "LISTE DES PLANCHES",
}

INTROS = {"INTRODUCTION", "INTRODUCTION GENERALE", "GENERAL INTRODUCTION"}

LIMINARY_HEADINGS = {
    "DEDICACE", "DEDICACES", "DEDICATION",
    "REMERCIEMENT", "REMERCIEMENTS", "ACKNOWLEDGEMENTS",
    "AVANT-PROPOS", "AVANT PROPOS",
    "SIGLES ET ABREVIATIONS", "LISTE DES SIGLES", "LISTE DES ABREVIATIONS",
    "LISTE DES ABBREVIATIONS", "LISTEDESABREVIATIONS",
    "LISTE D'ABREVIATION", "LISTE D'ABREVIATIONS", "LISTE D ABREVIATION",
    "LISTE DES SIGLES ET ABREVIATIONS", "LISTE DES SIGLE ET ABREVIATIONS",
    "LISTE DES SIGLES ET DES ABREVIATIONS", "LISTES DES SIGLES ET ACCRONYMES",
    "LISTE DES SIGLES ET ACRONYMES", "LISTE D'ANNEXES", "LISTE D ANNEXES",
    "RESUME", "ABSTRACT",
}

LIMINARY_FIRST_TRIGGERS = LIMINARY_HEADINGS | DROP_SECTIONS | INTROS

COVER_KEYWORDS = {
    "RAPPORT", "MEMOIRE", "STAGE", "REDIGE", "PRESENTE", "ENCADREMENT",
    "SUPERVISEUR", "FILIERE", "SPECIALITE", "THEME", "SOUS LA DIRECTION",
    "UNIVERSITE", "INSTITUT", "MINISTERE", "REPUBLIQUE", "ACADEMIQUE",
    "MATRICULE", "ANNEE ACADEMIQUE", "MASTER", "LICENCE", "DQP", "BTS", "DOCTORAT",
    "OPTION",
}

# Lignes de sommaires/tables statiques (tab + page, pointillés + page, Erreur ! Signet)
RE_TOC_LINE = re.compile(
    r'(?:\t|\.{3,}|…)\s*(?:[ivxlc]+|\d+|erreur\s*!.*)$',
    re.I,
)

RE_PARTIE   = re.compile(r'^(PREMIERE|DEUXIEME|TROISIEME|QUATRIEME|[1234](?:E|ERE|EME)?)\s+PARTIE\b', re.I)
RE_CHAP     = re.compile(r'^(CHAPITRE|CHAPITRRE|CHAPTER)\s+([IVXLC]+|\d+|PREMIER|UN|DEUX|TROIS|QUATRE)\b', re.I)
RE_SECTION  = re.compile(r'^SECTION\s+([IVX]+(?:\s+I)?|\d+)\b', re.I)
RE_ROM_SUB2 = re.compile(r'^[IVX]{1,4}[.\-]\d+[.\-]\d+[\.\)\-]?\s*\S')
RE_ROM_SUB  = re.compile(r'^[IVX]{1,4}[.\-]\d+[\.\)\-]?\s*\S')
RE_ROM      = re.compile(r'^[IVX]{1,5}\s*[:.\)\-–]\s*\S')
RE_LET      = re.compile(r'^[A-Z]\s*[:.\)\-–]\s*\S', re.I)
RE_HONORIFIC = re.compile(r'^(?:M(?:me|lle|e)?|Dr|Pr)\.\s+', re.I)
RE_D3       = re.compile(r'^\d+\.\d+\.\d+\.?\s*\S')
RE_D2       = re.compile(r'^\d+[.\-]\d+[\.\)\-]?\s*\S')
RE_NUM      = re.compile(r'^\d{1,2}\s*[:.\)\-–]\s*\S')
RE_CAP      = re.compile(
    r'^(figure|fig\.?|graphique|tableau|table|photo|planche|sch[eé]ma|carte)\s*\d*\s*[:.\-–—]\s*(.+)$',
    re.I,
)
RE_DEDICATION = re.compile(
    r'^(?:a|à)\s+(?:ma\s+familles?|mes\s+(?:chers\s+)?parents|la\s+famille|mon\s+p[èe]re|ma\s+m[èe]re|ma\s+grand-m[èe]re|toute\s+ma\s+famille)\b',
    re.I,
)
RE_DOTS_IN_TOC = re.compile(r'(?:\.{4,}|…{2,})')

CONFIDENCE_KNOWN = 1.0
CONFIDENCE_STYLE = 0.90
CONFIDENCE_REGEX = 0.85
CONFIDENCE_AMBIG = 0.50


def _dedup_repeated(s: str) -> str:
    """Supprime les duplications d'artefacts WordArt/Choice-Fallback (2x, 3x, 4x)."""
    s = re.sub(r"\s+", " ", s).strip()
    if len(s) < 6:
        return s
    for k in (4, 3, 2):
        if len(s) % k == 0:
            chunk = s[: len(s) // k]
            if chunk * k == s:
                return chunk.strip()
        # Variante avec espace séparateur entre répétitions
        parts = s.split(" ")
        if len(parts) >= k and len(parts) % k == 0:
            step = len(parts) // k
            first = parts[:step]
            if all(parts[j * step : (j + 1) * step] == first for j in range(1, k)):
                return " ".join(first).strip()
    return s


def _norm(s: str) -> str:
    s = _dedup_repeated(s)
    s = unicodedata.normalize("NFKD", s).encode("ascii", "ignore").decode().upper()
    s = re.sub(r"\s+", " ", s).strip(" :.-–—")
    s = _dedup_repeated(s)
    return s


def extract_para_text(para) -> tuple[str, bool]:
    """
    Extrait le texte d'un paragraphe :
    - Si texte direct non vide, retourne (texte_direct, False).
    - Sinon, si c'est une TextBox WordArt isolée (len(txbxs) == 1), extrait et
      déduplique son texte. Si le bloc contient aussi une image/groupe décoratif,
      n'aplatit que si le texte extrait est un titre/légende/dédicace reconnu.
    """
    direct = para.text.strip()
    if direct:
        return re.sub(r"\s+", " ", direct).strip(), False

    txbxs = para._p.xpath(".//*[local-name()='txbxContent'][not(ancestor::*[local-name()='Fallback'])]")
    if len(txbxs) != 1:
        return "", False

    parts = []
    for wp in txbxs[0].xpath("./*[local-name()='p']"):
        s = "".join(wp.xpath(".//*[local-name()='t']/text()")).strip()
        s = _dedup_repeated(s)
        if s:
            parts.append(s)

    if not parts:
        return "", False

    joined = _dedup_repeated(" ".join(parts))
    has_img = bool(para._p.xpath(".//*[local-name()='blip' or local-name()='imagedata']"))
    has_grp = bool(para._p.xpath(".//*[local-name()='wgp' or local-name()='group']"))
    if has_img or has_grp:
        norm = _norm(joined)
        is_known_banner = (
            norm in H1_KNOWN
            or norm in DROP_SECTIONS
            or bool(RE_PARTIE.match(joined))
            or bool(RE_CHAP.match(joined))
            or bool(RE_SECTION.match(joined))
            or bool(RE_CAP.match(joined))
            or bool(RE_DEDICATION.match(joined))
        )
        if not is_known_banner:
            return "", False

    return joined, True


def _all_bold(para) -> bool:
    runs = [r for r in para.runs if r.text.strip()]
    return bool(runs) and all(bool(r.bold) for r in runs)


def _is_toc_like(para, text: str) -> bool:
    style_name = (para.style.name or "").lower() if para.style else ""
    if style_name.startswith("toc") or "table of figures" in style_name:
        return True
    if RE_TOC_LINE.search(text):
        return True
    if RE_DOTS_IN_TOC.search(text):
        return True
    return False


def _classify_block(
    para,
    text: str,
    norm: str,
    from_textbox: bool,
    doc_has_chap: bool,
    doc_has_section: bool,
    docling_meta: dict | None = None,
) -> tuple[str, int | None, float, bool]:
    """
    Détermine (type, niveau, confiance, is_ambiguous).
    """
    style_name = (para.style.name or "").lower() if para.style else ""
    m_style = re.match(r"(heading|titre)\s*(\d)", style_name, re.I)
    has_num_pr = bool(para._p.xpath("./w:pPr/w:numPr"))

    # 1. Légendes (Figure, Tableau, Photo, Planche, Graphique...)
    cap_match = RE_CAP.match(text)
    if cap_match and len(text) < 220 and not RE_TOC_LINE.search(text):
        return "caption", None, CONFIDENCE_REGEX, False

    # 2. Texte de dédicace ("A MA FAMILLE", "A MES PARENTS"...)
    if RE_DEDICATION.match(text) and len(text.split()) <= 15:
        return "dedication", None, CONFIDENCE_KNOWN, False

    # 3. Titres prédéfinis H1 (Dédicace, Remerciements, Avant-propos, Résumé, Intro, Conclusion, Biblio)
    if norm in H1_KNOWN:
        return "heading", 1, CONFIDENCE_KNOWN, False

    # 4. Grandes Parties & Chapitres -> H1
    if RE_PARTIE.match(text) or RE_CHAP.match(text):
        return "heading", 1, CONFIDENCE_REGEX, False

    # 5. Sections -> H2
    if RE_SECTION.match(text):
        return "heading", 2, CONFIDENCE_REGEX, False

    # 6. Sous-titres hiérarchiques explicites
    if len(text) <= 130 and len(text.split()) <= 20 and not text.endswith((",", ";")):
        no_dot = not text.endswith(".")
        if RE_ROM_SUB2.match(text):
            return "heading", 4, CONFIDENCE_REGEX, False
        if RE_ROM_SUB.match(text):
            lvl = 2 if (not doc_has_chap and not doc_has_section) else 3
            return "heading", lvl, CONFIDENCE_REGEX, False
        if RE_ROM.match(text) and no_dot:
            if not doc_has_chap and not doc_has_section:
                lvl = 1
            elif not doc_has_section:
                lvl = 2
            else:
                lvl = 3
            return "heading", lvl, CONFIDENCE_REGEX, False
        if RE_D3.match(text) and no_dot and not has_num_pr:
            return "heading", 5, CONFIDENCE_REGEX, False
        if RE_D2.match(text) and no_dot and not has_num_pr:
            return "heading", 4, CONFIDENCE_REGEX, False
        # Les civilités (« M. Dupont », « Dr. X ») ne sont pas des titres
        # alphabétiques de plan (A. / B. / C.).
        if RE_LET.match(text) and no_dot and not RE_HONORIFIC.match(text):
            return "heading", 4, CONFIDENCE_REGEX, False
        if RE_NUM.match(text) and no_dot and not has_num_pr:
            return "heading", 3, CONFIDENCE_REGEX, False

    # 7. Styles Word natifs Heading 1-4 (avec garde contre les phrases mises en Titre 1 par erreur !)
    if m_style:
        lvl = min(int(m_style.group(2)), 9)
        if len(text) > 120 or len(text.split()) > 18 or text.endswith((".", ",", ";", "?", "!")):
            return "body", None, CONFIDENCE_KNOWN, False
        if lvl == 1 and len(text.split()) <= 15:
            # Si style Heading 1 sans mot-clé chapitre/partie/liminaire -> vérifier via Gemini
            return "heading", lvl, CONFIDENCE_AMBIG, True
        return "heading", lvl, CONFIDENCE_STYLE, False

    # 8. Détection Docling si disponible
    if docling_meta:
        d_label = str(docling_meta.get("label", "")).lower()
        if "section_header" in d_label and len(text.split()) <= 14 and not text.endswith((".", ",", ";", ":")):
            return "heading", 2, CONFIDENCE_STYLE, False

    # 9. Cas ambigus courts à arbitrer par Gemini
    # (paragraphes courts en gras / majuscules sans ponctuation finale, hors listes à puces)
    if (
        len(text) <= 95
        and 1 <= len(text.split()) <= 12
        and not text.endswith((".", ",", ";", ":", "?", "!"))
        and not text.startswith(("-", "•", "*"))
    ):
        is_list_item = bool(para._p.xpath("./w:pPr/w:numPr")) or "list" in style_name
        if from_textbox:
            return "heading", None, CONFIDENCE_AMBIG, True
        if (_all_bold(para) or text.isupper()) and not is_list_item:
            return "heading", None, CONFIDENCE_AMBIG, True

    return "body", None, CONFIDENCE_KNOWN, False


def _remove_old_cover_tables(docx, first_kept_p) -> int:
    """Identifie les tableaux situés avant le premier élément conservé (ancienne couverture)."""
    if first_kept_p is None:
        return 0
    body = docx.element.body
    removed = 0
    for child in list(body):
        if child is first_kept_p:
            break
        if child.tag.endswith("}tbl"):
            body.remove(child)
            removed += 1
    return removed


# ---------------------------------------------------------------------------
# Parsing principal
# ---------------------------------------------------------------------------
def parse_docx(path: str | Path, use_docling: bool = False) -> dict[str, Any]:
    """
    Parse le document .docx via python-docx (+ Docling activé pour PDF ou si demandé).
    Purge les anciennes couvertures et tables statiques.
    """
    path = Path(path)
    from docx import Document as DocxDoc

    docx = DocxDoc(str(path))

    # -- Tentative Docling (activée pour PDF ou si use_docling=True et taille <= 10 Mo) --
    docling_items_map: dict[str, dict] = {}
    docling_available = False
    if (use_docling or path.suffix.lower() == ".pdf") and path.stat().st_size <= 10 * 1024 * 1024:
        try:
            from docling.document_converter import DocumentConverter

            converter = DocumentConverter()
            res = converter.convert(str(path))
            docling_available = True
            for item, lvl in res.document.iterate_items():
                t = (getattr(item, "text", "") or "").strip()
                if t:
                    docling_items_map[t] = {
                        "label": getattr(item, "label", None),
                        "level": lvl,
                        "type": type(item).__name__,
                    }
        except Exception:
            docling_available = False

    # -- Pré-extraction des textes (direct + TextBoxes sans images) -------
    para_infos: list[tuple[str, bool, bool]] = []
    for para in docx.paragraphs:
        txt, from_tb = extract_para_text(para)
        has_img = bool(para._p.xpath(".//*[local-name()='blip' or local-name()='imagedata']"))
        para_infos.append((txt, from_tb, has_img))

    # -- 1. Détection primaire de l'ancienne couverture -------------------
    drop_ids: set[int] = set()
    idx_first_liminary: int | None = None
    for idx, (txt, _tb, _img) in enumerate(para_infos):
        if not txt:
            continue
        norm = _norm(txt)
        if norm in LIMINARY_FIRST_TRIGGERS or RE_DEDICATION.match(txt):
            idx_first_liminary = idx
            break

    first_kept_p = None
    if idx_first_liminary is not None and idx_first_liminary > 0:
        pre_words = " ".join(para_infos[i][0].upper() for i in range(idx_first_liminary) if para_infos[i][0])
        if any(w in pre_words for w in COVER_KEYWORDS):
            for i in range(idx_first_liminary):
                drop_ids.add(i)
            first_kept_p = docx.paragraphs[idx_first_liminary]._p

    # -- 2. Purge des anciens sommaires / tables statiques (début & fin) --
    skip_mode = False
    for idx, para in enumerate(docx.paragraphs):
        if idx in drop_ids:
            continue
        txt, from_tb, has_img = para_infos[idx]
        if not txt and not has_img:
            continue

        norm = _norm(txt)
        toc_like = _is_toc_like(para, txt)

        if norm in DROP_SECTIONS:
            skip_mode = True
            drop_ids.add(idx)
            continue

        if skip_mode:
            if toc_like:
                drop_ids.add(idx)
                continue
            # Sortie de skip_mode uniquement sur un vrai titre NON-TOC ou un long paragraphe
            is_real_exit_h1 = (
                (norm in H1_KNOWN and norm not in DROP_SECTIONS)
                or RE_CHAP.match(txt)
                or RE_PARTIE.match(txt)
                or RE_DEDICATION.match(txt)
            )
            is_long_body = len(txt.split()) > 25 and not toc_like
            if is_real_exit_h1 or is_long_body:
                skip_mode = False
            else:
                drop_ids.add(idx)
                continue

        # Ligne isolée de sommaire (ex: style toc 1..3 ou tab + page) hors skip_mode
        if toc_like and norm not in H1_KNOWN:
            drop_ids.add(idx)
            continue

    # -- Pré-scan des conventions hiérarchiques du document ---------------
    doc_has_chap = any(
        RE_CHAP.match(para_infos[i][0])
        for i in range(len(para_infos))
        if i not in drop_ids and para_infos[i][0]
    )
    doc_has_section = any(
        RE_SECTION.match(para_infos[i][0])
        for i in range(len(para_infos))
        if i not in drop_ids and para_infos[i][0]
    )

    # -- 3. Construction des blocs classifiés -----------------------------
    blocks: list[dict[str, Any]] = []
    intro_block_id: int | None = None
    intro_para_elem = None
    first_body_heading_elem = None
    seen_chap = False

    for idx, para in enumerate(docx.paragraphs):
        if idx in drop_ids:
            continue
        txt, from_tb, has_img = para_infos[idx]
        has_drawing = bool(para._p.xpath(".//*[local-name()='drawing' or local-name()='pict']"))

        if not txt and not has_img and not has_drawing:
            drop_ids.add(idx)
            continue

        norm = _norm(txt)
        d_meta = docling_items_map.get(txt)

        if has_img and not txt:
            btype, level, conf, is_ambig = "figure", None, CONFIDENCE_KNOWN, False
        elif not txt and has_drawing:
            # Forme décorative sans image ni texte (ex: trait de séparation)
            btype, level, conf, is_ambig = "shape", None, CONFIDENCE_KNOWN, False
        else:
            btype, level, conf, is_ambig = _classify_block(
                para, txt, norm, from_tb, doc_has_chap, doc_has_section, d_meta
            )

        # Invariant hiérarchique :
        # 1) "INTRODUCTION" / "CONCLUSION" isolé à l'intérieur d'un chapitre -> H2/H3, pas H1
        if btype == "heading" and norm in ("INTRODUCTION", "CONCLUSION") and seen_chap:
            # Garder H1 seulement si c'est la conclusion finale tout à la fin du rapport
            if norm == "INTRODUCTION" or idx < len(docx.paragraphs) * 0.75:
                level = 2 if not doc_has_section else 3

        if RE_CHAP.match(txt) or RE_PARTIE.match(txt):
            seen_chap = True

        # 2) Si le document utilise des CHAPITRES, un sous-titre interne non-chapitre/non-liminaire
        # ne doit pas casser la hiérarchie en H1 (ex: "I. Cadre conceptuel" mis en Titre 1 par erreur)
        is_structural_h1 = (
            norm in H1_KNOWN
            or bool(RE_PARTIE.match(txt))
            or bool(RE_CHAP.match(txt))
        )
        if btype == "heading" and level == 1 and doc_has_chap and not is_structural_h1:
            level = 2

        is_liminary = (norm in LIMINARY_HEADINGS) or (btype == "dedication")

        if btype == "heading" and level == 1 and norm in INTROS and intro_block_id is None:
            intro_block_id = idx
            intro_para_elem = para._p

        if (
            btype == "heading"
            and level == 1
            and not is_liminary
            and norm not in INTROS
            and first_body_heading_elem is None
        ):
            first_body_heading_elem = para._p

        blocks.append({
            "id": idx,
            "type": btype,
            "level": level,
            "text": txt,
            "norm": norm,
            "confidence": conf,
            "source_para_idx": idx,
            "para_elem": para._p,
            "is_ambiguous": is_ambig,
            "is_liminary": is_liminary,
            "meta": {
                "style": para.style.name if para.style else "Normal",
                "from_textbox": from_tb,
                "has_img": has_img,
                "docling": d_meta,
            },
        })

    # Fallback ancre Introduction : si aucune intro explicite, prendre le 1er H1 du corps
    if intro_para_elem is None:
        intro_para_elem = first_body_heading_elem

    return {
        "blocks": blocks,
        "intro_block_id": intro_block_id,
        "intro_para_elem": intro_para_elem,
        "first_kept_p": first_kept_p,
        "drop_ids": drop_ids,
        "doc_has_chap": doc_has_chap,
        "doc_has_section": doc_has_section,
        "docling_available": docling_available,
        "docx": docx,
    }
