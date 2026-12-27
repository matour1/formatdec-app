"""Régression de mise en forme sur le rapport DQP déjà mis en forme.

Le document source reste en lecture seule. La sortie est écrite sous
`tests/outputs_dqp/` (les fichiers DOCX sont ignorés par Git).
"""
from pathlib import Path
import sys

from docx import Document

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from memoformat_engine import formater
from engine.ingest import parse_docx


SOURCE = Path(r"C:\Users\rey\OneDrive\Desktop\RAPPORT DE STAGE DQP 1 .docx")


def run_test():
    if not SOURCE.exists():
        raise FileNotFoundError(f"Rapport DQP introuvable : {SOURCE}")

    meta = {
        "type": "RAPPORT DE STAGE DQP",
        "theme": "Rapport de stage DQP",
        "etudiant": "Rapport DQP",
        "annee": "2025-2026",
    }

    parsed = parse_docx(SOURCE)
    honorific_lines = [b for b in parsed["blocks"] if b["text"].startswith("M. ZIVO Desmond")]
    assert len(honorific_lines) == 1, "La ligne de remerciement de M. ZIVO est introuvable"
    assert honorific_lines[0]["type"] != "heading", (
        "L’abréviation ‘M.’ d’un nom est confondue avec un titre de liste"
    )

    out_dir = ROOT / "tests" / "outputs_dqp"
    out_dir.mkdir(parents=True, exist_ok=True)
    out = out_dir / "rapport_dqp_formate.docx"
    report = formater(
        src=str(SOURCE),
        out=str(out),
        meta=meta,
        font="Times New Roman",
        size=12,
        langue="fr",
    )

    assert out.exists(), "Le document DQP de sortie n'a pas été créé"
    doc = Document(str(out))
    headings = {
        p.text.strip()
        for p in doc.paragraphs
        if p.style and p.style.name in ("Heading 1", "Heading 2", "Heading 3")
    }
    expected = (
        "PREMIERE PARTIE : PRESENTATION DE L’ENTREPRISE ET DEROULEMENT DU STAGE",
        "CHAPITRE III : CAHIER DES CHARGES ET PLANIFICATION",
        "CHAPITRE IV : CONCEPTION ET RÉALISATION",
        "CONCLUSION",
        "RÉFÉRENCES BIBLIOGRAPHIQUES",
    )
    for title in expected:
        assert title in headings, f"Titre DQP non détecté ou non conservé : {title}"

    assert len(doc.sections) == 3, f"Attendu 3 sections, obtenu {len(doc.sections)}"
    for section in doc.sections:
        margins = (section.left_margin, section.right_margin, section.top_margin, section.bottom_margin)
        assert all(abs(value - 900000) <= 18000 for value in margins), (
            f"Marges différentes de 2,5 cm : {[round(value / 360000, 2) for value in margins]}"
        )
    assert report["titres"][0] >= 10, f"Trop peu de titres majeurs détectés : {report['titres']}"
    assert report["titres"][3] > 0, "Les subdivisions décimales ne sont pas sorties en H4"
    toc_instructions = [
        node.text or ""
        for paragraph in doc.paragraphs
        for node in paragraph._p.xpath(".//w:instrText")
        if "TOC" in (node.text or "")
    ]
    outline_tocs = [instruction for instruction in toc_instructions if r"TOC \o" in instruction]
    assert outline_tocs and r'TOC \o "1-2"' in outline_tocs[0]
    assert outline_tocs[-1].find(r'TOC \o "1-9"') >= 0
    assert doc.paragraphs[-2].text.strip() == "TABLE DES MATIÈRES"

    print("Test DQP réussi :", report["titres"], "titres H1-H9")


if __name__ == "__main__":
    run_test()
