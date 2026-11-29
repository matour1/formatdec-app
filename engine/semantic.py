"""
Étape 3 — Correction Sémantique (Gemini 3.8 Flash)
====================================================
N'envoie à l'API QUE les blocs marqués is_ambiguous=True.

Coût cible : ~1 000 tokens in / 300 tokens out pour un document de 50 pages
(soit ~0,001 $ avec gemini-2.0-flash).

Retourne la liste de blocs avec les champs corrigés.
"""
from __future__ import annotations

import json
import os
from typing import Any

GEMINI_MODEL = "gemini-2.0-flash"
MAX_AMBIG_PER_CALL = 30   # Regrouper en 1 seul appel pour limiter la latence


# ---------------------------------------------------------------------------
# Schéma de réponse attendu de Gemini
# ---------------------------------------------------------------------------
RESPONSE_SCHEMA = {
    "type": "array",
    "items": {
        "type": "object",
        "required": ["id", "type", "level"],
        "properties": {
            "id":    {"type": "integer"},
            "type":  {"type": "string", "enum": ["heading", "body", "caption", "list", "unknown"]},
            "level": {"type": ["integer", "null"], "enum": [1, 2, 3, None]},
        },
    },
}

SYSTEM_PROMPT = """\
Tu es un expert en mise en forme de mémoires et rapports de stage universitaires \
au Cameroun. On te soumet une liste de blocs de texte extraits d'un manuscrit brut.
Pour chaque bloc, indique :
- "type" : "heading" si c'est un titre de section, "body" sinon (ou "caption"/"list").
- "level" : 1 (titre de chapitre ou section majeure), 2 (sous-section), \
3 (sous-sous-section), ou null si ce n'est pas un titre.
Règles :
- Un titre de niveau 1 est généralement en MAJUSCULES ou annonce un chapitre/partie.
- Un titre de niveau 2 commence souvent par une numérotation décimale (ex: 1.1, II., A.).
- Un titre de niveau 3 est une sous-section plus fine (ex: 1.1.1, A.1).
- Si tu n'es pas sûr, mets type="body" et level=null.
Réponds UNIQUEMENT avec le JSON demandé, sans commentaire ni markdown.
"""


def correct_headings(blocks: list[dict], api_key: str | None = None) -> list[dict]:
    """
    Corrige les blocs ambigus via Gemini.
    Si google-genai est absent ou qu'aucune clé API n'est disponible,
    retourne les blocs inchangés (dégradation gracieuse).
    """
    api_key = api_key or os.environ.get("GOOGLE_API_KEY") or os.environ.get("GEMINI_API_KEY")

    ambiguous = [b for b in blocks if b.get("is_ambiguous")]
    if not ambiguous or not api_key:
        return blocks   # dégradation gracieuse : pas d'appel LLM

    try:
        from google import genai
        from google.genai import types
    except ImportError:
        return blocks   # google-genai absent → fallback silencieux

    client = genai.Client(api_key=api_key)

    # Regrouper en lots si nécessaire
    corrected_map: dict[int, dict] = {}
    for start in range(0, len(ambiguous), MAX_AMBIG_PER_CALL):
        batch = ambiguous[start : start + MAX_AMBIG_PER_CALL]
        payload = [
            {
                "id":   b["id"],
                "text": b["text"][:300],   # tronquer pour limiter les tokens
                "ctx_before": _ctx(blocks, b["id"], -1),
                "ctx_after":  _ctx(blocks, b["id"], +1),
            }
            for b in batch
        ]

        try:
            response = client.models.generate_content(
                model=GEMINI_MODEL,
                contents=json.dumps(payload, ensure_ascii=False),
                config=types.GenerateContentConfig(
                    system_instruction=SYSTEM_PROMPT,
                    response_mime_type="application/json",
                    response_schema=RESPONSE_SCHEMA,
                    temperature=0.0,
                    max_output_tokens=512,
                ),
            )
            corrections: list[dict] = json.loads(response.text)
            for c in corrections:
                corrected_map[c["id"]] = c
        except Exception:
            pass   # échec partiel → on garde les blocs tels quels

    # Appliquer les corrections
    for b in blocks:
        if b["id"] in corrected_map:
            c = corrected_map[b["id"]]
            b["type"]         = c.get("type", b["type"])
            b["level"]        = c.get("level", b["level"])
            b["is_ambiguous"] = False
            b["confidence"]   = 0.95
            b["meta"]["gemini_corrected"] = True

    return blocks


def _ctx(blocks: list[dict], block_id: int, offset: int) -> str:
    """Texte du bloc voisin (tronqué à 80 caractères)."""
    target_id = block_id + offset
    for b in blocks:
        if b["id"] == target_id:
            return b["text"][:80]
    return ""
