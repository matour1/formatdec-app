"""engine/ — Pipeline hybride MemoFormat CM v2.

Étape 1 : ingest.py    — Docling parsing → arbre sémantique
Étape 2 : visual.py    — Ancrage flottants
Étape 3 : semantic.py  — Correction Gemini (blocs ambigus)
Étape 4 : export.py    — Génération python-docx

La façade memoformat_engine.formater() reste inchangée pour l'UI.
"""
from .ingest import parse_docx
from .visual import anchor_floats
from .semantic import correct_headings
from .export import build_document
