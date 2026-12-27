"""Tests d'intégration autonomes pour l'API FastAPI v1."""
from __future__ import annotations

import io
import json
import sys
from pathlib import Path

from docx import Document
from fastapi.testclient import TestClient

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from api.main import app


def run_tests() -> None:
    client = TestClient(app)

    # 1. Health check
    r = client.get("/health")
    assert r.status_code == 200, r.text
    body = r.json()
    assert body["status"] == "ok"
    assert body["pdf_export_enabled"] is False

    # 2. Rejet des fichiers non-.docx
    r_bad = client.post(
        "/api/v1/jobs",
        files={"file": ("rapport.pdf", b"%PDF-1.4", "application/pdf")},
    )
    assert r_bad.status_code == 400, r_bad.text

    # 3. Flux complet sur le manuscrit de test synthétique
    src = ROOT / "tests" / "manuscrit_brut_test.docx"
    assert src.exists(), f"Source introuvable : {src}"

    meta = {
        "type": "MÉMOIRE DE FIN D'ÉTUDES",
        "universite": "Université de Yaoundé I",
        "theme": "Test API MemoFormat CM",
        "etudiant": "KAMGA Jean-Paul",
        "annee": "2025-2026",
    }

    with src.open("rb") as fh:
        r_create = client.post(
            "/api/v1/jobs",
            files={"file": ("manuscrit_brut_test.docx", fh, "application/vnd.openxmlformats-officedocument.wordprocessingml.document")},
            data={"meta": json.dumps(meta), "font": "Times New Roman", "size": "12", "langue": "fr"},
        )
    assert r_create.status_code == 202, r_create.text
    job_id = r_create.json()["job_id"]

    # Avec TestClient, les BackgroundTasks sont exécutées avant le retour de la réponse
    r_status = client.get(f"/api/v1/jobs/{job_id}")
    assert r_status.status_code == 200, r_status.text
    data = r_status.json()
    assert data["status"] == "done", data
    assert data["download_url"] == f"/api/v1/jobs/{job_id}/download"
    assert data["report"]["titres"][0] >= 5

    # Téléchargement & vérification structurelle du .docx retourné
    r_dl = client.get(data["download_url"])
    assert r_dl.status_code == 200, r_dl.text
    assert "wordprocessingml.document" in r_dl.headers["content-type"]
    doc = Document(io.BytesIO(r_dl.content))
    assert len(doc.sections) == 3, f"Attendu 3 sections, obtenu {len(doc.sections)}"
    assert doc.core_properties.title == meta["theme"]
    assert doc.core_properties.author == meta["etudiant"]

    # Suppression du job
    r_del = client.delete(f"/api/v1/jobs/{job_id}")
    assert r_del.status_code == 204, r_del.text
    assert client.get(f"/api/v1/jobs/{job_id}").status_code == 404

    print("Test API FastAPI v1 réussi !")


if __name__ == "__main__":
    run_tests()
