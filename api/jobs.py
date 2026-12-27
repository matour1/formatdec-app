"""Gestionnaire de jobs en mémoire + stockage disque temporaire.

Conçu pour être remplacé facilement par Redis / Celery en production
sans modifier les routes HTTP dans `api/main.py`.
"""
from __future__ import annotations

import os
import shutil
import tempfile
import threading
import uuid
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

from api.schemas import JobReport, JobResponse, JobStatus

JOBS_ROOT = Path(
    os.environ.get("MEMOFORMAT_JOBS_DIR")
    or Path(tempfile.gettempdir()) / "memoformat_jobs"
)


def _utcnow() -> datetime:
    return datetime.now(timezone.utc)


@dataclass
class JobRecord:
    job_id: str
    filename: str
    workdir: Path
    input_path: Path
    output_path: Path
    status: JobStatus = JobStatus.pending
    created_at: datetime = field(default_factory=_utcnow)
    updated_at: datetime = field(default_factory=_utcnow)
    report: dict[str, Any] | None = None
    error: str | None = None

    def to_response(self) -> JobResponse:
        download_url = (
            f"/api/v1/jobs/{self.job_id}/download"
            if self.status == JobStatus.done and self.output_path.exists()
            else None
        )
        return JobResponse(
            job_id=self.job_id,
            status=self.status,
            filename=self.filename,
            created_at=self.created_at,
            updated_at=self.updated_at,
            download_url=download_url,
            report=JobReport(**self.report) if self.report else None,
            error=self.error,
        )


class JobStore:
    def __init__(self, root: Path = JOBS_ROOT) -> None:
        self.root = root
        self.root.mkdir(parents=True, exist_ok=True)
        self._lock = threading.Lock()
        self._jobs: dict[str, JobRecord] = {}

    def create(self, filename: str) -> JobRecord:
        job_id = uuid.uuid4().hex
        workdir = self.root / job_id
        workdir.mkdir(parents=True, exist_ok=True)
        safe_stem = Path(filename).stem or "document"
        rec = JobRecord(
            job_id=job_id,
            filename=f"{safe_stem}_formate.docx",
            workdir=workdir,
            input_path=workdir / "source.docx",
            output_path=workdir / "output.docx",
        )
        with self._lock:
            self._jobs[job_id] = rec
        return rec

    def get(self, job_id: str) -> JobRecord | None:
        with self._lock:
            return self._jobs.get(job_id)

    def update(
        self,
        job_id: str,
        *,
        status: JobStatus,
        report: dict[str, Any] | None = None,
        error: str | None = None,
    ) -> JobRecord | None:
        with self._lock:
            rec = self._jobs.get(job_id)
            if rec is None:
                return None
            rec.status = status
            rec.updated_at = _utcnow()
            if report is not None:
                rec.report = report
            if error is not None:
                rec.error = error
            return rec

    def delete(self, job_id: str) -> bool:
        with self._lock:
            rec = self._jobs.pop(job_id, None)
        if rec is None:
            return False
        shutil.rmtree(rec.workdir, ignore_errors=True)
        return True
