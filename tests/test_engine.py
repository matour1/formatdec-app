"""Test suite pour le moteur MemoFormat CM (v2)."""
import os
import sys
from pathlib import Path
from docx import Document

# Assurer l'accès au paquet racine
ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from memoformat_engine import formater

def run_test():
    src = ROOT / "tests" / "manuscrit_brut_test.docx"
    out = ROOT / "tests" / "manuscrit_formate_output.docx"
    
    if not src.exists():
        raise FileNotFoundError(f"Source de test introuvable : {src}")
    
    meta = {
        "type": "MÉMOIRE DE FIN D'ÉTUDES",
        "ministere": "Ministère de l'Enseignement Supérieur",
        "ministere_en": "Ministry of Higher Education",
        "universite": "Université de Yaoundé I",
        "filiere": "Informatique et Systèmes d'Information",
        "niveau": "Master 2",
        "theme": "Automatisation intelligente de la mise en page académique selon les normes camerounaises",
        "etudiant": "KAMGA Jean-Paul",
        "matricule": "21YI0458",
        "encadreur_acad": "Pr. TCHOUANFE Paul (Professeur Titulaire)",
        "encadreur_pro": "M. NDONGO Marc (Directeur Technique)",
        "entreprise": "Digital Solutions Cameroun",
        "annee": "2025-2026"
    }
    
    print("▶ Lancement du formatage...")
    rap = formater(
        src=str(src),
        out=str(out),
        meta=meta,
        font="Times New Roman",
        size=12,
        langue="fr"
    )
    
    print("✅ Formatage terminé avec succès.")
    print("--- Rapport d'analyse ---")
    print(f"Docling actif : {rap.get('docling_available')}")
    print(f"Titres détectés (H1, H2, H3) : {rap['titres']}")
    print(f"Figures : {rap['fig']} (Images : {rap['images']})")
    print(f"Tableaux légendés : {rap['tab']} (Tableaux totaux : {rap['tableaux']})")
    print(f"Alertes : {rap['alertes']}")
    
    # Vérifications d'intégrité
    assert out.exists(), "Le fichier de sortie n'a pas été créé !"
    doc = Document(str(out))
    
    # Vérifier le nombre de sections (Section 1: garde, Section 2: liminaires/sommaire, Section 3: corps)
    assert len(doc.sections) >= 3, f"Attendu au moins 3 sections, obtenu {len(doc.sections)}"
    
    # Vérifier que le titre et auteur sont injectés dans les propriétés
    assert doc.core_properties.title == meta["theme"]
    assert doc.core_properties.author == meta["etudiant"]
    
    # Vérifier qu'au moins 5 titres H1 ont été détectés
    h1_count = rap['titres'][0]
    assert h1_count >= 5, f"Trop peu de titres H1 détectés ({h1_count})"
    
    print("\n🎉 TOUS LES TESTS D'INTÉGRITÉ ONT RÉUSSI !")

if __name__ == "__main__":
    run_test()
