"""Tests des titres numérotés de niveau 3 et des subdivisions alphabétiques."""
from pathlib import Path
import sys

from docx import Document

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from engine.ingest import _classify_block, _norm


def run_test():
    cases = (
        ("1. Historique", 3),
        ("12) Organisation", 3),
        ("1.1 Présentation", 4),
        ("1.1.1 Détails techniques", 5),
        ("a. Première étape", 4),
        ("b) Deuxième étape", 4),
    )
    for text, expected_level in cases:
        para = Document().add_paragraph(text)
        result = _classify_block(para, text, _norm(text), False, True, True)
        assert result[0:2] == ("heading", expected_level), f"Mauvaise classification de {text!r}: {result}"

    list_para = Document().add_paragraph("1. Élément de liste", style="List Paragraph")
    list_para.style = "List Paragraph"
    num_pr = list_para._p.get_or_add_pPr()
    from docx.oxml import OxmlElement
    num_pr.append(OxmlElement("w:numPr"))
    text = list_para.text
    result = _classify_block(list_para, text, _norm(text), False, True, True)
    assert result[0] != "heading", f"Un élément de liste a été classé comme titre : {result}"
    print("Test numérotation H3 réussi")


if __name__ == "__main__":
    run_test()
