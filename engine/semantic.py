"""
Étape 3 — Correction Sémantique (Gemini 3.8 / 3.5 Flash)
==========================================================
N'envoie à l'API QUE les blocs marqués is_ambiguous=True, avec leur contexte immédiat.
Gère le fallback automatique (gemini-3.8-flash -> gemini-3.7-flash -> gemini-3.5-flash)
en cas de pic de charge (503) et trace le coût/tokens exact.
"""
from __future__ import annotations

import json
import os
from typing import Any

GEMINI_MODELS = ("gemini-3.8-flash", "gemini-3.5-flash", "gemini-3.7-flash")
MAX_AMBIG_PER_CALL = 35
REQUEST_TIMEOUT_MS = 15000

RESPONSE_SCHEMA = {
    "type": "ARRAY",
    "items": {
        "type": "OBJECT",
        "required": ["id", "type", "level"],
        "properties": {
            "id":    {"type": "INTEGER"},
            "type":  {"type": "STRING", "enum": ["heading", "body", "caption", "list", "unknown"]},
            "level": {"type": "INTEGER", "nullable": True},
        },
    },
}

SYSTEM_PROMPT = """\
Tu es un expert en mise en forme de mémoires et rapports de stage universitaires \
au Cameroun. On te soumet une liste de blocs ambigus extraits d'un manuscrit brut \
(souvent des lignes courtes en gras, majuscules ou issues d'encadrés).
Pour chaque bloc, indique :
- "type" : "heading" si c'est un véritable titre de section/sous-section, "caption" si \
c'est une légende de figure/tableau, "list" si c'est un élément d'énumération, "body" sinon.
- "level" : 1 (titre majeur / chapitre / partie), 2 (section / sous-chapitre), \
3 (sous-section / sous-partie), ou null si ce n'est pas un titre.
Règles strictes :
- Une phrase se terminant par ":" qui introduit une puce (ex: "La caissière :") ou une \
simple étiquette d'énumération n'est PAS un titre (mets "body" ou "list", level=null).
- Un titre de chapitre ou titre liminaire (DÉDICACE, REMERCIEMENTS, AVANT-PROPOS, \
RÉSUMÉ, ABSTRACT, INTRODUCTION, CONCLUSION, BIBLIOGRAPHIE) est niveau 1.
- Un titre thématique court (ex: "HISTORIQUE ET EVOLUTION", "OBJECTIFS", "MISSIONS", \
"FONCTIONNEMENT", "PRESENTATION") est généralement niveau 2 ou 3 selon le contexte avant/après.
Réponds UNIQUEMENT en JSON conforme au schéma.
"""


def correct_headings(
    blocks: list[dict],
    api_key: str | None = None,
    stats: dict | None = None,
) -> list[dict]:
    """
    Corrige les blocs ambigus via Gemini.
    Dégradation gracieuse sans erreur si clé absente ou SDK manquant.
    """
    api_key = api_key or os.environ.get("GOOGLE_API_KEY") or os.environ.get("GEMINI_API_KEY")
    ambiguous = [b for b in blocks if b.get("is_ambiguous")]

    if stats is not None:
        stats.update({
            "ambiguous_count": len(ambiguous),
            "gemini_calls": 0,
            "tokens_in": 0,
            "tokens_out": 0,
            "model_used": None,
            "estimated_cost_usd": 0.0,
        })

    if not ambiguous or not api_key:
        return blocks

    try:
        from google import genai
        from google.genai import types
    except ImportError:
        return blocks

    client = genai.Client(
        api_key=api_key,
        http_options=types.HttpOptions(timeout=REQUEST_TIMEOUT_MS),
    )
    corrected_map: dict[int, dict] = {}

    for start in range(0, len(ambiguous), MAX_AMBIG_PER_CALL):
        batch = ambiguous[start : start + MAX_AMBIG_PER_CALL]
        payload = [
            {
                "id": b["id"],
                "text": b["text"][:200],
                "ctx_before": _ctx(blocks, b["id"], -1),
                "ctx_after": _ctx(blocks, b["id"], +1),
            }
            for b in batch
        ]

        for model_name in GEMINI_MODELS:
            try:
                response = client.models.generate_content(
                    model=model_name,
                    contents=json.dumps(payload, ensure_ascii=False),
                    config=types.GenerateContentConfig(
                        system_instruction=SYSTEM_PROMPT,
                        response_mime_type="application/json",
                        response_schema=RESPONSE_SCHEMA,
                        temperature=0.0,
                        max_output_tokens=1024,
                    ),
                )
                corrections: list[dict] = json.loads(response.text)
                for c in corrections:
                    corrected_map[c["id"]] = c

                if stats is not None and getattr(response, "usage_metadata", None):
                    tin = response.usage_metadata.prompt_token_count or 0
                    tout = response.usage_metadata.candidates_token_count or 0
                    stats["gemini_calls"] += 1
                    stats["tokens_in"] += tin
                    stats["tokens_out"] += tout
                    stats["model_used"] = model_name
                    # Estimation tarif Flash (~0.10$/M in, ~0.40$/M out)
                    stats["estimated_cost_usd"] += (tin * 0.10 + tout * 0.40) / 1_000_000
                break
            except Exception:
                continue

    for b in blocks:
        if b["id"] in corrected_map:
            c = corrected_map[b["id"]]
            new_type = c.get("type", b["type"])
            new_lvl = c.get("level")
            if new_type == "heading" and new_lvl not in (1, 2, 3):
                new_lvl = 2
            if new_type != "heading":
                new_lvl = None
            b["type"] = new_type
            b["level"] = new_lvl
            b["is_ambiguous"] = False
            b["confidence"] = 0.95
            b["meta"]["gemini_corrected"] = True

    return blocks


def _ctx(blocks: list[dict], block_id: int, offset: int) -> str:
    pos = next((i for i, b in enumerate(blocks) if b["id"] == block_id), None)
    if pos is None:
        return ""
    target = pos + offset
    if 0 <= target < len(blocks):
        return blocks[target]["text"][:80]
    return ""
