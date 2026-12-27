# AGENTS.md — Guide de reprise technique (MemoFormat CM)

Ce document contient toutes les informations d'architecture, invariants métier, commandes de vérification et priorités de développement pour permettre à un autre agent IA de reprendre **MemoFormat CM** immédiatement sans contexte conversationnel préalable.

---

## 1. Contexte et contrainte économique

- **Nom du projet** : **MemoFormat CM** (SaaS de mise en forme académique automatique selon les normes universitaires camerounaises : MINESUP BTS, MINEFOP, DQP).
- **Cible** : Étudiants de l'enseignement supérieur au Cameroun (rapports de stage, mémoires de fin d'études, puis CV et documents administratifs).
- **Contrainte économique impérative** : Maintenir le coût de traitement sous **~0,03 $ (~225 FCFA)** par document de ~50 pages.
  - **Règle stricte** : **Ne jamais envoyer tout le texte brut au LLM.** Extraire l'arbre structurel de manière déterministe d'abord, puis n'envoyer que les blocs ambigus (`is_ambiguous`) à Gemini avec sortie structurée (JSON Schema).

---

## 2. Architecture du dépôt

```text
memoformat/
├── app.py                                   # Prototype UI Streamlit
├── memoformat_engine.py                     # Façade principale : formater(...) et ré-export export_pdf(...)
├── requirements.txt                         # Dépendances Python
├── AGENTS.md                                # Ce guide de reprise pour agents IA
├── README.md                                # Documentation utilisateur / développeur
├── docs/
│   └── STRUCTURE_RAPPORTS_CAMEROUN_RECHERCHE.md  # Normes et décisions d'audit corpus
├── engine/
│   ├── __init__.py
│   ├── ingest.py                            # Étape 1 : parsing DOCX/XML + classification H1-H9 + sanitization
│   ├── visual.py                            # Étape 2 : ancrage et contrainte des flottants/images
│   ├── semantic.py                          # Étape 3 : correction sémantique optionnelle via Gemini
│   └── export.py                            # Étape 4 : styles, sections XML, sommaire/TDM, export LibreOffice PDF
└── tests/
    ├── generate_test_manuscript.py          # Générateur du manuscrit brut synthétique
    ├── test_engine.py                       # Test d'intégration autonome sur manuscrit synthétique
    ├── test_numbered_headings.py            # Tests unitaires de classification numérotée et listes
    ├── test_dqp_report.py                   # Test de non-régression sur rapport DQP réel (fichier local)
    └── test_report_corpus.py                # Benchmark sur corpus local de 13 rapports réels
```

---

## 3. Pipeline hybride en 4 étapes

Point d'entrée unique : [`memoformat_engine.py`](memoformat_engine.py) (`formater(src, out, meta, font='Times New Roman', size=12, logo=None, logo_ent=None, langue='fr', api_key=None)`).

### Étape 1 — Ingestion & Parsing ([`engine/ingest.py`](engine/ingest.py))
- Fonction : `parse_docx(path, use_docling=False)`
- **Pourquoi `use_docling=False` par défaut pour `.docx`** : La manipulation XML native (`python-docx` + `lxml`) est déterministe, rapide et préserve la correspondance exacte avec les nœuds XML (`para_elem`). Docling reste prévu pour le parsing des manuscrits `.pdf` en entrée.
- **Sanitization préalable** :
  - Détecte et marque pour suppression l'ancienne page de garde (`drop_ids`, `first_kept_p`) si présente avant le début du contenu utile.
  - Filtre les anciens sommaires statiques, tables des matières, listes de figures/tableaux existantes (`skip_mode`) pour éviter les doublons et erreurs de classification.
- **Classification hiérarchique H1–H9** :
  - Regex principales : `RE_PARTIE`, `RE_CHAP`, `RE_SECTION`, `RE_ROM`, `RE_ROM_SUB`, `RE_ROM_SUB2`, `RE_LET`, `RE_D3`, `RE_D2`, `RE_NUM`, `RE_CAP`, `RE_DEDICATION`.
  - Exclusion explicite des titres honorifiques comme `M.` (`RE_HONORIFIC`) pour éviter qu'un nom propre (`M. ZIVO Desmond`) soit promu titre.
  - Exclusion des styles `List Paragraph` afin de ne pas confondre les listes numérotées avec des titres.
  - Marque les paragraphes douteux avec `is_ambiguous` pour l'étape 3.

### Étape 2 — Analyse Visuelle ([`engine/visual.py`](engine/visual.py))
- Fonction : `anchor_floats(parsed)`
- Convertit les dessins flottants `wp:anchor` simples (contenant `a:blip` sans `txbxContent` ni `wpg:wgp`) en `wp:inline` centrés et bornés à `MAXW = int(Cm(15.5))` pour éviter les débordements hors marges lors du reformatage.

### Étape 3 — Correction Sémantique ([`engine/semantic.py`](engine/semantic.py))
- Fonction : `correct_headings(blocks, api_key=None, stats=None)`
- Ordre de repli des modèles : `GEMINI_MODELS = ("gemini-3.8-flash", "gemini-3.5-flash", "gemini-3.7-flash")` via `google-genai` avec `REQUEST_TIMEOUT_MS = 15000` (`types.HttpOptions(timeout=REQUEST_TIMEOUT_MS)`) et réponse JSON structurée.
- **Important** : `gemini-2.0-flash` et `gemini-2.5-flash` ont retourné des erreurs 404 sur les clés récentes ; conserver la liste `GEMINI_MODELS` actuelle ou vérifier avant changement.
- Dégradation gracieuse : en l'absence de clé API (`api_key`, `GOOGLE_API_KEY`, `GEMINI_API_KEY`) ou en cas d'erreur réseau/quota, le moteur continue sans crash en mode heuristique pur.

### Étape 4 — Génération & Export ([`engine/export.py`](engine/export.py))
- Fonctions : `build_document(...)` et `export_pdf(docx_path, outdir, port=2002)`.
- **Structure XML stricte en 3 sections** :
  1. **Section 1** : Page de garde plein A4 générée depuis `meta` (sans numérotation).
  2. **Section 2** : Pages liminaires (dédicace, remerciements, résumé, `SOMMAIRE` avec champ `TOC \o "1-2"`, `LISTE DES FIGURES`, `LISTE DES TABLEAUX`) avec barre d'en-tête ombrée et pagination romaine.
  3. **Section 3** : Corps du document avec pagination arabe continue à partir de l'introduction, styles hiérarchiques `Heading 1` à `Heading 9`, normalisation des tableaux/images (`MAXW = int(Cm(15.5))`), pied de page 2 colonnes sans bordures (`_apply_footer_bar`) avec filet supérieur `#1B365D`, et table finale `TABLE DES MATIÈRES` (`build_final_toc`, champ `TOC \o "1-9"`).
- **Marges uniformes** : `2.5 cm` sur les 4 côtés (`Cm(2.5)`).
- **Spécificité Windows pour LibreOffice (`export_pdf`)** :
  - `_find_soffice()` détecte `soffice` dans le `PATH` ou dans `C:\Program Files\LibreOffice\program\soffice.exe`.
  - **Invariant critique** : Sur Windows, `soffice --headless --convert-to pdf` sans profil utilisateur isolé peut retourner le code 0 sans écrire aucun PDF en cas de verrouillage de profil. `export_pdf` passe donc systématiquement `-env:UserInstallation=<file-URI>` pointant vers un `tempfile.TemporaryDirectory(ignore_cleanup_errors=True)`.

---

## 4. Règles strictes pour les agents

1. **Sécurité / Secrets** : Ne jamais écrire, logger ou commiter de clé API (Gemini, etc.) dans le code source, les tests ou la documentation. Toujours passer la clé via variable d'environnement ou paramètre UI à l'exécution.
2. **Ne pas casser les invariants XML / Word** :
   - Préserver les 3 sections XML, les marges de 2,5 cm, l'absence d'anciens styles `toc*` résiduels, le Sommaire `TOC \o "1-2"` au début et `TABLE DES MATIÈRES` `TOC \o "1-9"` à la fin.
   - Ne jamais altérer le texte original des paragraphes lors des corrections sémantiques.
3. **Environnement Windows / PowerShell** :
   - Shell par défaut : Windows PowerShell 5.1 (utiliser `;` et non `&&` si non supporté, vérifier `$LASTEXITCODE`).
   - Python du projet : `.venv\Scripts\python.exe`.
4. **Tests et fichiers locaux externes** :
   - `tests/test_engine.py` et `tests/test_numbered_headings.py` sont **100 % autonomes** (aucune dépendance externe).
   - `tests/test_dqp_report.py` et `tests/test_report_corpus.py` pointent vers le corpus local de l'utilisateur (`C:\Users\rey\OneDrive\Desktop\RAPPORT...`). Ne pas supprimer ces tests ; en environnement sans ces fichiers locaux, utiliser les deux tests autonomes ou fournir des fixtures locales.

---

## 5. Commandes de développement et de test

```powershell
# Vérification syntaxique rapide
.\.venv\Scripts\python.exe -m py_compile memoformat_engine.py app.py engine\ingest.py engine\visual.py engine\semantic.py engine\export.py

# Tests autonomes (toujours exécutables dans le repo)
.\.venv\Scripts\python.exe tests\test_engine.py
.\.venv\Scripts\python.exe tests\test_numbered_headings.py

# Tests sur corpus réel local (requiert C:\Users\rey\OneDrive\Desktop\RAPPORT...)
.\.venv\Scripts\python.exe tests\test_dqp_report.py
.\.venv\Scripts\python.exe tests\test_report_corpus.py

# Lancer le prototype Streamlit
.\.venv\Scripts\streamlit.exe run app.py
```

Si `tests\manuscrit_brut_test.docx` est absent (ex. après un clone propre car `*.docx` est ignoré par Git), le régénérer d'abord :

```powershell
.\.venv\Scripts\python.exe tests\generate_test_manuscript.py
```

---

## 6. Prochaines priorités de développement (Backlog)

1. **Audit visuel systématique des PDF générés** :
   - Utiliser `export_pdf` + `pypdfium2` pour inspecter page par page les rendus (page de garde pleine page, coupures de tableaux, alignement des figures et légendes, en-têtes/pieds de page, pagination romaine vs arabe) sur le corpus réel.
2. **Ingestion complète des manuscrits `.pdf` via Docling** :
   - Aujourd'hui seule l'entrée `.docx` est traitée de bout en bout. Implémenter le pipeline `.pdf` -> Docling (`DocLayNet` / `TableFormer`) -> reconstruction structurée `.docx`.
3. **Auto-extraction des métadonnées de couverture** :
   - Extraire automatiquement depuis l'ancienne page de garde détectée les champs `meta` (université, filière, thème, étudiant, encadreurs, année) afin de pré-remplir le formulaire utilisateur.
4. **API Backend asynchrone (FastAPI + Celery / Redis)** :
   - Exposer le moteur `formater` / `export_pdf` derrière une API FastAPI avec tâches asynchrones pour l'intégration front-end (Laravel / Next.js) et flux de paiement Mobile Money (MTN MoMo / Orange Money).
5. **Couverture et mise en forme avancée** :
   - Affiner la détection des cas limites de listes/sous-titres sans casser les 13 rapports du corpus de référence (`docs/STRUCTURE_RAPPORTS_CAMEROUN_RECHERCHE.md`).
