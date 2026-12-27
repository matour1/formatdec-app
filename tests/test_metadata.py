"""Tests unitaires et d'intégration pour l'auto-extraction des métadonnées de couverture."""
from __future__ import annotations

import io
import sys
from pathlib import Path

from docx import Document
from fastapi.testclient import TestClient

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from api.main import app
from engine.metadata import extract_cover_meta


def _build_cover_docx_bytes() -> bytes:
    doc = Document()
    doc.add_paragraph("Ministère de l'Enseignement Supérieur")
    doc.add_paragraph("Ministry of Higher Education")
    doc.add_paragraph("Université de Yaoundé I")
    doc.add_paragraph("RAPPORT DE STAGE ACADÉMIQUE")
    doc.add_paragraph("Thème :")
    doc.add_paragraph("Conception d'une plateforme SaaS de mise en forme académique")
    doc.add_paragraph("Filière : Génie Informatique")
    doc.add_paragraph("Niveau : Master 2")
    doc.add_paragraph("Rédigé et présenté par : KAMGA Jean-Paul (Mle : 21YI0458)")
    doc.add_paragraph("Encadreur académique : Pr. TCHOUANFE Paul")
    doc.add_paragraph("Encadreur professionnel : M. NDONGO Marc")
    doc.add_paragraph("Entreprise d'accueil : Digital Solutions Cameroun")
    doc.add_paragraph("Année académique : 2025-2026")
    doc.add_paragraph("INTRODUCTION GÉNÉRALE")
    doc.add_paragraph("Ceci est le corps du rapport.")

    buf = io.BytesIO()
    doc.save(buf)
    return buf.getvalue()


def run_tests() -> None:
    docx_bytes = _build_cover_docx_bytes()

    # 1. Test direct de la fonction extract_cover_meta
    res = extract_cover_meta(io.BytesIO(docx_bytes))
    assert res["detected"] is True, res
    meta = res["meta"]
    assert meta["ministere"] == "Ministère de l'Enseignement Supérieur", meta
    assert meta["ministere_en"] == "Ministry of Higher Education", meta
    assert meta["universite"] == "Université de Yaoundé I", meta
    assert meta["type"] == "RAPPORT DE STAGE ACADÉMIQUE", meta
    assert meta["theme"] == "Conception d'une plateforme SaaS de mise en forme académique", meta
    assert meta["filiere"] == "Génie Informatique", meta
    assert meta["niveau"] == "Master 2", meta
    assert meta["etudiant"] == "KAMGA Jean-Paul", meta
    assert meta["matricule"] == "21YI0458", meta
    assert meta["encadreur_acad"] == "Pr. TCHOUANFE Paul", meta
    assert meta["encadreur_pro"] == "M. NDONGO Marc", meta
    assert meta["entreprise"] == "Digital Solutions Cameroun", meta
    assert meta["annee"] == "2025-2026", meta

    # 2. Test endpoint FastAPI POST /api/v1/extract-meta
    client = TestClient(app)
    r = client.post(
        "/api/v1/extract-meta",
        files={
            "file": (
                "cover.docx",
                docx_bytes,
                "application/vnd.openxmlformats-officedocument.wordprocessingml.document",
            )
        },
    )
    assert r.status_code == 200, r.text
    body = r.json()
    assert body["detected"] is True
    assert body["meta"]["etudiant"] == "KAMGA Jean-Paul"
    assert body["meta"]["annee"] == "2025-2026"

    # 3. Rejet d'un fichier non-.docx
    r_bad = client.post(
        "/api/v1/extract-meta",
        files={"file": ("doc.pdf", b"%PDF-1.4", "application/pdf")},
    )
    assert r_bad.status_code == 400, r_bad.text

    print("Test auto-extraction métadonnées réussi !")


if __name__ == "__main__":
    run_tests()
