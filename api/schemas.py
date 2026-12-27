"""Schémas Pydantic pour l'API MemoFormat CM v1."""
from __future__ import annotations

from datetime import datetime
from enum import Enum
from typing import Any

from pydantic import BaseModel, Field


class JobStatus(str, Enum):
    pending = "pending"
    processing = "processing"
    done = "done"
    failed = "failed"


class HealthResponse(BaseModel):
    status: str = "ok"
    version: str = "1.0.0"
    pdf_export_enabled: bool = False


class JobReport(BaseModel):
    docling_available: bool = False
    titres: list[int] = Field(default_factory=list)
    fig: int = 0
    tab: int = 0
    images: int = 0
    tableaux: int = 0
    alertes: list[str] = Field(default_factory=list)
    semantic: dict[str, Any] = Field(default_factory=dict)


class JobResponse(BaseModel):
    job_id: str
    status: JobStatus
    filename: str
    created_at: datetime
    updated_at: datetime
    download_url: str | None = None
    report: JobReport | None = None
    error: str | None = None


class CoverMetadataResponse(BaseModel):
    detected: bool = False
    meta: dict[str, str] = Field(default_factory=dict)
    raw_lines: list[str] = Field(default_factory=list)
