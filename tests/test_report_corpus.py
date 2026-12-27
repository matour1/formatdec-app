"""Smoke test de remise en forme du corpus de rapports sources non mis en forme."""
from pathlib import Path
import sys

from docx import Document

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from memoformat_engine import formater


CORPUS = Path(r"C:\Users\rey\OneDrive\Desktop\RAPPORT")
OUTPUTS = ROOT / "tests" / "outputs_corpus_final"


def _is_complete_report(path: Path) -> bool:
    name = path.name.casefold()
    if "couverture" in name or name.startswith(("premiere de", "cover")):
        return False
    try:
        nonempty = sum(bool(p.text.strip()) for p in Document(str(path)).paragraphs)
    except Exception:
        return False
    return nonempty >= 100


def run_test():
    if not CORPUS.is_dir():
        raise FileNotFoundError(f"Dossier de rapports introuvable : {CORPUS}")

    sources = [p for p in sorted(CORPUS.rglob("*.docx")) if _is_complete_report(p)]
    if not sources:
        raise AssertionError(f"Aucun rapport complet trouvé dans {CORPUS}")

    OUTPUTS.mkdir(parents=True, exist_ok=True)
    failures = []
    for index, src in enumerate(sources, 1):
        out = OUTPUTS / f"{index:02d}_rapport.docx"
        try:
            report = formater(
                src=str(src),
                out=str(out),
                meta={
                    "type": "RAPPORT DE STAGE",
                    "theme": "Rapport de stage",
                    "etudiant": "Test local",
                    "annee": "2025-2026",
                },
                font="Times New Roman",
                size=12,
                langue="fr",
            )
            assert out.exists(), "DOCX de sortie absent"
            doc = Document(str(out))
            assert len(doc.sections) == 3, f"Attendu 3 sections, obtenu {len(doc.sections)}"
            for section in doc.sections:
                margins = (
                    section.left_margin,
                    section.right_margin,
                    section.top_margin,
                    section.bottom_margin,
                )
                assert all(abs(value - 900000) <= 18000 for value in margins), (
                    f"Marges différentes de 2,5 cm : {[round(value / 360000, 2) for value in margins]}"
                )
            assert report["titres"][0] > 0, "Aucun titre majeur détecté"
            toc_instructions = [
                node.text or ""
                for paragraph in doc.paragraphs
                for node in paragraph._p.xpath(".//w:instrText")
                if "TOC" in (node.text or "")
            ]
            outline_tocs = [instruction for instruction in toc_instructions if r"TOC \o" in instruction]
            assert outline_tocs and r'TOC \o "1-2"' in outline_tocs[0], (
                f"Sommaire initial doit limiter les niveaux à 1-2 : {outline_tocs}"
            )
            assert outline_tocs[-1].find(r'TOC \o "1-9"') >= 0, (
                f"Table finale doit inclure les niveaux 1-9 : {outline_tocs}"
            )
            assert doc.paragraphs[-2].text.strip() == "TABLE DES MATIÈRES", (
                "La table détaillée doit terminer le document"
            )
            leftovers = [
                p.text.strip()[:80]
                for p in doc.paragraphs
                if p.style and p.style.name.lower().startswith("toc")
            ]
            assert not leftovers, f"Styles d'ancien sommaire restants : {leftovers[:3]}"
            print("OK", src.relative_to(CORPUS), report["titres"])
        except Exception as exc:
            failures.append((str(src.relative_to(CORPUS)), str(exc)))
            print("FAIL", src.relative_to(CORPUS), type(exc).__name__, str(exc)[:160])

    print(f"Bilan corpus : {len(sources) - len(failures)}/{len(sources)} réussis")
    assert not failures, f"Échecs du corpus : {failures}"


if __name__ == "__main__":
    run_test()
