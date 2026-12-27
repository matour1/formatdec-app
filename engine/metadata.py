"""
Auto-extraction déterministe des métadonnées de page de garde (.docx).

Conçu pour pré-remplir le formulaire utilisateur (front-end / Streamlit)
sans appel LLM, afin de respecter la contrainte économique du SaaS.
"""
from __future__ import annotations

import re
from pathlib import Path
from typing import Any

from docx import Document

from engine.ingest import (
    COVER_KEYWORDS,
    LIMINARY_FIRST_TRIGGERS,
    RE_DEDICATION,
    _norm,
    extract_para_text,
)

# ---------------------------------------------------------------------------
# Expressions régulières métier (couvertures MINESUP / MINEFOP / DQP / BTS)
# ---------------------------------------------------------------------------
RE_YEAR = re.compile(r"\b(20\d{2})\s*[-–/]\s*(20\d{2})\b")
RE_TYPE = re.compile(
    r"\b(M[ÉE]MOIRE\s+DE\s+FIN\s+D['’][ÉE]TUDES(?:\s+[^\n,:]{0,40})?"
    r"|RAPPORT\s+DE\s+STAGE(?:\s+ACAD[ÉE]MIQUE|\s+PROFESSIONNEL|\s+DE\s+FIN\s+D['’][ÉE]TUDES)?)\b",
    re.I,
)
RE_MINISTERE = re.compile(r"\bMINIST[ÈE]RE\b.*", re.I)
RE_MINISTERE_EN = re.compile(r"\bMINISTRY\b.*", re.I)
RE_UNIV = re.compile(
    r"\b(UNIVERSIT[ÉE]|INSTITUT|[ÉE]COLE\s+(?:SUP[ÉE]RIEURE|POLYTECHNIQUE|NORMALE|NATIONALE)|"
    r"CENTRE\s+DE\s+FORMATION|IUT|ENSP|ENSET|CFPMNP|HIGHER\s+INSTITUTE|UNIVERSITY)\b.*",
    re.I,
)
RE_FILIERE = re.compile(r"(?:FILI[ÈE]RE|SP[ÉE]CIALIT[ÉE]|OPTION)\s*[:\-–]\s*(.+)", re.I)
RE_NIVEAU = re.compile(
    r"\b(MASTER\s*(?:1|2|I|II)?|LICENCE(?:\s+PRO(?:FESSIONNELLE)?)?|BTS|DQP|HND|CQP|ING[ÉE]NIEUR|DOCTORAT|BACHELOR)\b",
    re.I,
)
RE_THEME_LABEL = re.compile(r"^(?:TH[ÈE]ME|SUJET|TOPIC)\s*[:\-–]?\s*(.*)$", re.I)
RE_STUDENT_LABEL = re.compile(
    r"(?:R[ÉE]DIG[ÉE]\s+ET\s+PR[ÉE]SENT[ÉE]\s+PAR|PR[ÉE]SENT[ÉE]\s+PAR|R[ÉE]DIG[ÉE]\s+PAR|PAR)\s*[:\-–]?\s*(.*)$",
    re.I,
)
RE_MATRICULE = re.compile(r"(?:MATRICULE|MLE)\s*[:\-–.]?\s*([A-Z0-9\-/]{4,25})", re.I)
RE_ENC_ACAD = re.compile(
    r"(?:ENCADREUR|SUPERVISEUR|ENCADREMENT)\s+ACAD[ÉE]MIQUE\s*(?:DE)?\s*[:\-–]?\s*(.*)$",
    re.I,
)
RE_ENC_PRO = re.compile(
    r"(?:ENCADREUR|SUPERVISEUR|ENCADREMENT)\s+PROFESSIONNEL\s*(?:DE)?\s*[:\-–]?\s*(.*)$"
    r"|MA[ÎI]TRE\s+DE\s+STAGE\s*[:\-–]?\s*(.*)$",
    re.I,
)
RE_ENTREPRISE = re.compile(
    r"(?:ENTREPRISE\s+D['’]ACCUEIL|STRUCTURE\s+D['’]ACCUEIL|EFFECTU[ÉE]\s+[ÀA]|AU\s+SEIN\s+DE(?:\s+L['’]ENTREPRISE)?)\s*[:\-–]?\s*(.+)",
    re.I,
)


def _clean_value(s: str) -> str:
    return re.sub(r"\s+", " ", s).strip(" \t:.-–—\"«»")


def _extract_cover_lines(docx: Document) -> tuple[list[str], bool]:
    """Collecte les lignes (paragraphes + cellules de tableaux) avant le premier liminaire."""
    first_liminary_elem = None
    pre_para_texts: list[str] = []

    for para in docx.paragraphs:
        txt, _tb = extract_para_text(para)
        if txt:
            norm = _norm(txt)
            if norm in LIMINARY_FIRST_TRIGGERS or RE_DEDICATION.match(txt):
                first_liminary_elem = para._p
                break
            pre_para_texts.append(txt)

    if first_liminary_elem is None:
        # Document sans liminaire clair : limiter l'inspection aux 35 premiers paragraphes
        candidate_lines = pre_para_texts[:35]
    else:
        candidate_lines = []
        body = docx.element.body
        for child in body:
            if child is first_liminary_elem:
                break
            if child.tag.endswith("}p"):
                txt = "".join(child.xpath(".//*[local-name()='t']/text()")).strip()
                txt = re.sub(r"\s+", " ", txt)
                if txt:
                    candidate_lines.append(txt)
            elif child.tag.endswith("}tbl"):
                for cell in child.xpath(".//*[local-name()='tc']"):
                    ctext = " ".join(
                        re.sub(r"\s+", " ", "".join(p.xpath(".//*[local-name()='t']/text()"))).strip()
                        for p in cell.xpath("./*[local-name()='p']")
                    ).strip()
                    if ctext:
                        candidate_lines.append(ctext)

    # Déduplication simple en préservant l'ordre
    deduped: list[str] = []
    for line in candidate_lines:
        if not deduped or deduped[-1] != line:
            deduped.append(line)

    joined_upper = " ".join(deduped).upper()
    detected = any(kw in joined_upper for kw in COVER_KEYWORDS)
    return deduped, detected


def extract_cover_meta(source: str | Path | Any) -> dict[str, Any]:
    """
    Extrait les métadonnées de couverture probables d'un manuscrit `.docx`.

    Retourne :
      {
        "detected": bool,
        "meta": { ... champs trouvés ... },
        "raw_lines": [ ... lignes analysées ... ]
      }
    """
    docx = Document(str(source) if isinstance(source, (str, Path)) else source)
    lines, detected = _extract_cover_lines(docx)
    meta: dict[str, str] = {}

    if not lines:
        return {"detected": False, "meta": meta, "raw_lines": []}

    i = 0
    while i < len(lines):
        line = lines[i]
        next_line = lines[i + 1] if i + 1 < len(lines) else ""

        # Année académique
        if "annee" not in meta:
            m = RE_YEAR.search(line)
            if m:
                meta["annee"] = f"{m.group(1)}-{m.group(2)}"

        # Type de document
        if "type" not in meta:
            m = RE_TYPE.search(line)
            if m:
                meta["type"] = _clean_value(m.group(1)).upper()

        # Ministère FR / EN
        if "ministere" not in meta and RE_MINISTERE.search(line):
            meta["ministere"] = _clean_value(RE_MINISTERE.search(line).group(0))
        if "ministere_en" not in meta and RE_MINISTERE_EN.search(line):
            meta["ministere_en"] = _clean_value(RE_MINISTERE_EN.search(line).group(0))

        # Université / Institut
        if "universite" not in meta and RE_UNIV.search(line):
            meta["universite"] = _clean_value(RE_UNIV.search(line).group(0))

        # Filière / Spécialité
        if "filiere" not in meta:
            m = RE_FILIERE.search(line)
            if m:
                meta["filiere"] = _clean_value(m.group(1))

        # Niveau académique
        if "niveau" not in meta:
            m = RE_NIVEAU.search(line)
            if m:
                meta["niveau"] = _clean_value(m.group(1))

        # Matricule
        if "matricule" not in meta:
            m = RE_MATRICULE.search(line)
            if m:
                meta["matricule"] = _clean_value(m.group(1))

        # Thème / Sujet (valeur sur la même ligne ou la suivante)
        if "theme" not in meta:
            m = RE_THEME_LABEL.match(line)
            if m:
                val = _clean_value(m.group(1)) or _clean_value(next_line)
                if val:
                    meta["theme"] = val
                    if not m.group(1).strip() and next_line:
                        i += 1
                        i += 1
                        continue

        # Étudiant
        if "etudiant" not in meta:
            m = RE_STUDENT_LABEL.search(line)
            if m and any(k in line.upper() for k in ("R", "PR", "PAR")):
                # Éviter de matcher "par" au milieu d'un titre ordinaire
                if line.upper().startswith(("PAR", "RÉDIG", "REDIG", "PRÉSENT", "PRESENT")) or "PRÉSENTÉ PAR" in line.upper() or "PRESENTE PAR" in line.upper():
                    val = _clean_value(m.group(1)) or _clean_value(next_line)
                    if val:
                        # Retirer un éventuel matricule inline
                        val = re.sub(r"\(\s*(?:mle|matricule).*?\)", "", val, flags=re.I).strip()
                        if val:
                            meta["etudiant"] = val
                            if not m.group(1).strip() and next_line:
                                i += 1

        # Encadreur académique
        if "encadreur_acad" not in meta:
            m = RE_ENC_ACAD.search(line)
            if m:
                val = _clean_value(m.group(1)) or _clean_value(next_line)
                if val:
                    meta["encadreur_acad"] = val
                    if not m.group(1).strip() and next_line:
                        i += 1

        # Encadreur professionnel
        if "encadreur_pro" not in meta:
            m = RE_ENC_PRO.search(line)
            if m:
                raw = m.group(1) or m.group(2) or ""
                val = _clean_value(raw) or _clean_value(next_line)
                if val:
                    meta["encadreur_pro"] = val
                    if not raw.strip() and next_line:
                        i += 1

        # Entreprise d'accueil
        if "entreprise" not in meta:
            m = RE_ENTREPRISE.search(line)
            if m:
                val = _clean_value(m.group(1))
                if val and len(val) <= 100:
                    meta["entreprise"] = val

        i += 1

    return {
        "detected": detected,
        "meta": meta,
        "raw_lines": lines[:40],
    }
