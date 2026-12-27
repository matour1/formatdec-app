# MemoFormat CM

Moteur d'automatisation de mise en forme académique conçu pour les étudiants de l'enseignement supérieur au Cameroun (rapports de stage, mémoires de fin d'études, normes MINESUP / MINEFOP / DQP).

---

## Fonctionnalités actuelles

- **Pipeline hybride en 4 étapes** :
  1. **Ingestion & Sanitization ([`engine/ingest.py`](engine/ingest.py))** : extraction XML native via `python-docx` et `lxml`, suppression des anciennes couvertures et sommaires statiques, détection hiérarchique **H1–H9**, protection contre les faux titres (listes, formules honorifiques type `M.`).
  2. **Analyse visuelle ([`engine/visual.py`](engine/visual.py))** : conversion et centrage des images flottantes (`wp:anchor` → `wp:inline`) dans la largeur imprimable (`15,5 cm`).
  3. **Correction sémantique optionnelle ([`engine/semantic.py`](engine/semantic.py))** : résolution des blocs ambigus via **Google Gemini** (`gemini-3.8-flash` avec repli sur `gemini-3.5-flash` / `gemini-3.7-flash`) en sortie JSON structurée, sans envoyer le document complet.
  4. **Génération & Export ([`engine/export.py`](engine/export.py))** : page de garde A4, 3 sections Word XML (couverture / liminaires en chiffres romains / corps en chiffres arabes), marges uniformes `2,5 cm`, `SOMMAIRE` (`1–2`), `LISTE DES FIGURES`, `LISTE DES TABLEAUX`, `TABLE DES MATIÈRES` (`1–9`), pied de page normalisé et export PDF via LibreOffice.
- **Interface prototype ([`app.py`](app.py))** : application Streamlit permettant de charger un `.docx`, saisir les métadonnées de couverture et télécharger le `.docx` et le `.pdf` formatés.

---

## Installation

Prérequis : Python 3.10+ (testé avec Python 3.14 sur Windows) et [LibreOffice](https://www.libreoffice.org/) pour l'export PDF.

```powershell
# Créer et activer l'environnement virtuel
python -m venv .venv
.\.venv\Scripts\Activate.ps1

# Installer les dépendances
pip install -r requirements.txt
```

Pour activer la correction sémantique par IA (optionnelle), définir `GOOGLE_API_KEY` ou renseigner la clé dans l'onglet *Paramètres avancés* de l'interface Streamlit.

---

## Utilisation

### Interface Streamlit

```powershell
.\.venv\Scripts\streamlit.exe run app.py
```

### Utilisation programmatique

```python
from memoformat_engine import formater, export_pdf

rapport = formater(
    src="manuscrit.docx",
    out="sortie_formatee.docx",
    meta={
        "type": "RAPPORT DE STAGE",
        "ministere": "Ministère de l'Enseignement Supérieur",
        "universite": "Université de Yaoundé I",
        "filiere": "Génie Informatique",
        "niveau": "Master 2",
        "theme": "Titre du mémoire ou rapport",
        "etudiant": "NOM Prénom",
        "matricule": "21YI0458",
        "encadreur_acad": "Pr. Nom Académique",
        "encadreur_pro": "M. Nom Professionnel",
        "entreprise": "Entreprise d'accueil",
        "annee": "2025-2026",
    },
)

pdf_path, message = export_pdf("sortie_formatee.docx", "./exports")
```

---

## Tests

```powershell
# Régénérer le manuscrit de test synthétique si absent
.\.venv\Scripts\python.exe tests\generate_test_manuscript.py

# Suite autonome (hors fichiers locaux privés)
.\.venv\Scripts\python.exe tests\test_engine.py
.\.venv\Scripts\python.exe tests\test_numbered_headings.py

# Suite sur corpus réel local (C:\Users\rey\OneDrive\Desktop\RAPPORT...)
.\.venv\Scripts\python.exe tests\test_dqp_report.py
.\.venv\Scripts\python.exe tests\test_report_corpus.py
```

---

## Déploiement API (Docker)

Copier `.env.example` vers `.env` (renseigner `GOOGLE_API_KEY` si besoin et `MEMOFORMAT_CORS_ORIGINS`), puis lancer :

```powershell
Copy-Item .env.example .env
docker compose up --build -d
```

Vérifier l'état du service : `http://localhost:8000/health` (documentation Swagger sur `http://localhost:8000/docs`).

> Note : l'export PDF est temporairement en pause en v1 (`pdf_export_enabled: false`).

---

## Documentation complémentaire

- Reprise technique pour agents IA : [`AGENTS.md`](AGENTS.md)
- Recherche et règles de structure camerounaises : [`docs/STRUCTURE_RAPPORTS_CAMEROUN_RECHERCHE.md`](docs/STRUCTURE_RAPPORTS_CAMEROUN_RECHERCHE.md)
