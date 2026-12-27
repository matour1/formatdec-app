"""Point d'entrée FastAPI pour MemoFormat CM (v1 — .docx uniquement).

L'export PDF est temporairement en pause (mise à jour dynamique des champs
TOC / listes non active sans UNO).
"""
from __future__ import annotations

import json
import os
import tempfile
from pathlib import Path

from fastapi import BackgroundTasks, FastAPI, File, Form, HTTPException, Response, UploadFile, status
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse

from api.jobs import JobStore
from api.schemas import CoverMetadataResponse, HealthResponse, JobResponse, JobStatus
from engine.metadata import extract_cover_meta
from memoformat_engine import formater

DOCX_MIME = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
MAX_UPLOAD_BYTES = int(os.environ.get("MEMOFORMAT_MAX_UPLOAD_MB", "25")) * 1024 * 1024

ALLOWED_ORIGINS = [
    origin.strip()
    for origin in os.environ.get("MEMOFORMAT_CORS_ORIGINS", "*").split(",")
    if origin.strip()
]

app = FastAPI(
    title="MemoFormat CM API",
    description=(
        "API de mise en forme académique automatique (.docx) selon les normes "
        "universitaires camerounaises (MINESUP / MINEFOP / DQP)."
    ),
    version="1.0.0",
)

app.add_middleware(
    CORSMiddleware,
    allow_origins=ALLOWED_ORIGINS,
    allow_credentials=False,
    allow_methods=["*"],
    allow_headers=["*"],
)

store = JobStore()


def _validate_docx_upload(upload: UploadFile, content: bytes) -> None:
    ext = Path(upload.filename or "").suffix.lower()
    if ext != ".docx":
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Format non supporté : seuls les fichiers .docx sont acceptés en v1.",
        )
    if not content:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Le fichier .docx envoyé est vide.",
        )
    if len(content) > MAX_UPLOAD_BYTES:
        raise HTTPException(
            status_code=status.HTTP_413_REQUEST_ENTITY_TOO_LARGE,
            detail=f"Fichier trop volumineux (limite : {MAX_UPLOAD_BYTES // (1024 * 1024)} Mo).",
        )


def _process_job(
    job_id: str,
    meta: dict,
    font: str,
    size: float,
    langue: str,
    logo_path: Path | None,
    logo_ent_path: Path | None,
) -> None:
    rec = store.get(job_id)
    if rec is None:
        return
    store.update(job_id, status=JobStatus.processing)
    try:
        rap = formater(
            src=str(rec.input_path),
            out=str(rec.output_path),
            meta=meta,
            font=font,
            size=size,
            logo=str(logo_path) if logo_path else None,
            logo_ent=str(logo_ent_path) if logo_ent_path else None,
            langue=langue,
            api_key=os.environ.get("GOOGLE_API_KEY") or os.environ.get("GEMINI_API_KEY"),
        )
        store.update(job_id, status=JobStatus.done, report=rap)
    except Exception as exc:
        store.update(job_id, status=JobStatus.failed, error=str(exc))


@app.get("/health", response_model=HealthResponse, tags=["system"])
def health() -> HealthResponse:
    return HealthResponse(pdf_export_enabled=False)


@app.post("/api/v1/extract-meta", response_model=CoverMetadataResponse, tags=["metadata"])
async def extract_meta_endpoint(
    file: UploadFile = File(..., description="Manuscrit brut au format .docx"),
) -> CoverMetadataResponse:
    content = await file.read()
    _validate_docx_upload(file, content)
    with tempfile.NamedTemporaryFile(suffix=".docx", delete=False) as tmp:
        tmp.write(content)
        tmp_path = Path(tmp.name)
    try:
        result = extract_cover_meta(tmp_path)
    finally:
        tmp_path.unlink(missing_ok=True)
    return CoverMetadataResponse(**result)


@app.post(
    "/api/v1/jobs",
    response_model=JobResponse,
    status_code=status.HTTP_202_ACCEPTED,
    tags=["jobs"],
)
async def create_job(
    background_tasks: BackgroundTasks,
    file: UploadFile = File(..., description="Manuscrit brut au format .docx"),
    meta: str = Form("{}", description="Métadonnées de page de garde en JSON"),
    font: str = Form("Times New Roman"),
    size: float = Form(12.0),
    langue: str = Form("fr"),
    logo: UploadFile | None = File(None),
    logo_ent: UploadFile | None = File(None),
) -> JobResponse:
    content = await file.read()
    _validate_docx_upload(file, content)

    try:
        meta_dict = json.loads(meta) if meta.strip() else {}
        if not isinstance(meta_dict, dict):
            raise ValueError("meta doit être un objet JSON.")
    except (json.JSONDecodeError, ValueError) as exc:
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail=f"Métadonnées JSON invalides : {exc}",
        ) from exc

    if langue not in ("fr", "en"):
        raise HTTPException(
            status_code=status.HTTP_400_BAD_REQUEST,
            detail="Paramètre 'langue' invalide : valeurs acceptées 'fr' ou 'en'.",
        )

    rec = store.create(file.filename or "document.docx")
    rec.input_path.write_bytes(content)

    logo_path: Path | None = None
    if logo and logo.filename:
        logo_bytes = await logo.read()
        if logo_bytes:
            logo_path = rec.workdir / f"logo{Path(logo.filename).suffix.lower() or '.png'}"
            logo_path.write_bytes(logo_bytes)

    logo_ent_path: Path | None = None
    if logo_ent and logo_ent.filename:
        logo_ent_bytes = await logo_ent.read()
        if logo_ent_bytes:
            logo_ent_path = rec.workdir / f"logo_ent{Path(logo_ent.filename).suffix.lower() or '.png'}"
            logo_ent_path.write_bytes(logo_ent_bytes)

    background_tasks.add_task(
        _process_job,
        rec.job_id,
        meta_dict,
        font,
        size,
        langue,
        logo_path,
        logo_ent_path,
    )
    return rec.to_response()


@app.get("/api/v1/jobs/{job_id}", response_model=JobResponse, tags=["jobs"])
def get_job(job_id: str) -> JobResponse:
    rec = store.get(job_id)
    if rec is None:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Job introuvable.")
    return rec.to_response()


@app.get("/api/v1/jobs/{job_id}/download", tags=["jobs"])
def download_job(job_id: str) -> FileResponse:
    rec = store.get(job_id)
    if rec is None:
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Job introuvable.")
    if rec.status == JobStatus.failed:
        raise HTTPException(
            status_code=status.HTTP_409_CONFLICT,
            detail=f"Le traitement a échoué : {rec.error}",
        )
    if rec.status != JobStatus.done or not rec.output_path.exists():
        raise HTTPException(
            status_code=status.HTTP_409_CONFLICT,
            detail=f"Le document n'est pas encore prêt (statut : {rec.status.value}).",
        )
    return FileResponse(
        path=str(rec.output_path),
        media_type=DOCX_MIME,
        filename=rec.filename,
    )


@app.delete("/api/v1/jobs/{job_id}", status_code=status.HTTP_204_NO_CONTENT, tags=["jobs"])
def delete_job(job_id: str) -> Response:
    if not store.delete(job_id):
        raise HTTPException(status_code=status.HTTP_404_NOT_FOUND, detail="Job introuvable.")
    return Response(status_code=status.HTTP_204_NO_CONTENT)
