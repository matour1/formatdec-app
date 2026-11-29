"""Campagne de crash-tests sur les vrais rapports de C:\\Users\\rey\\OneDrive\\Desktop\\RAPPORT."""
import sys
import time
from pathlib import Path
from docx import Document

ROOT = Path(__file__).resolve().parent.parent
sys.path.insert(0, str(ROOT))

from memoformat_engine import formater

REAL_REPORTS_DIR = Path(r"C:\Users\rey\OneDrive\Desktop\RAPPORT")
OUTPUTS_DIR = ROOT / "tests" / "outputs"

# Sélection d'échantillons variés :
# 1. RAPPORT DE STAGE la blanche.docx (~900 Ko)
# 2. MOMO/RAPPORT DE STAGE ACADEMIQUE MOMO.docx
# 3. cirielle rapport/rapport de Cyrielle_122944-1.docx
# 4. zang rapport/RAPPORT ZANG.docx
TARGETS = [
    REAL_REPORTS_DIR / "RAPPORT DE STAGE  la blanche.docx",
    REAL_REPORTS_DIR / "MOMO" / "RAPPORT DE STAGE ACADEMIQUE MOMO.docx",
    REAL_REPORTS_DIR / "cirielle rapport" / "rapport de Cyrielle_122944-1.docx",
    REAL_REPORTS_DIR / "memoire tcheuffa.docx",
]

def test_file(src_path: Path):
    if not src_path.exists():
        print(f"⚠️ Fichier introuvable : {src_path}")
        return False

    out_name = f"formate_{src_path.stem}.docx"
    out_path = OUTPUTS_DIR / out_name
    # Si le fichier est ouvert dans Word par l'utilisateur, utiliser un nom alternatif
    try:
        if out_path.exists():
            with open(out_path, "a"): pass
    except PermissionError:
        out_name = f"formate_{src_path.stem}_v2.docx"
        out_path = OUTPUTS_DIR / out_name
    
    print(f"\n=======================================================")
    print(f"📄 TEST SUR RAPPORT RÉEL : {src_path.name}")
    print(f"Taille fichier : {src_path.stat().st_size / 1024:.1f} Ko")
    print(f"Chemin source  : {src_path}")
    print(f"Chemin sortie  : {out_path}")
    print(f"=======================================================")

    meta = {
        "type": "RAPPORT DE STAGE ACADÉMIQUE",
        "ministere": "Ministère de l'Emploi et de la Formation Professionnelle",
        "ministere_en": "Ministry of Employment and Vocational Training",
        "universite": "CFPMNP / ISN",
        "filiere": "GÉNIE INFORMATIQUE",
        "specialite": "DÉVELOPPEMENT D'APPLICATION",
        "theme": f"RAPPORT RÉEL : {src_path.stem.upper()}",
        "sous_titre": "Stage académique effectué en entreprise en vue de l'obtention du DQP",
        "etudiant": "ÉTUDIANT CANDIDAT",
        "matricule": "2026-CM-042",
        "encadreur_acad": "M. FOTSING Ariste (Enseignant au CFPMNP)",
        "encadreur_pro": "M. DONFACK Steve (Développeur full stack au RMS)",
        "entreprise": "RÉSEAU MULTISERVICE (RMS)",
        "annee": "2025-2026"
    }

    t0 = time.time()
    try:
        rap = formater(
            src=str(src_path),
            out=str(out_path),
            meta=meta,
            font="Times New Roman",
            size=12,
            langue="fr"
        )
        duration = time.time() - t0
        
        print(f"⏱️ Traitement réussi en {duration:.2f} secondes.")
        print(f"--- Rapport généré ---")
        print(f"Docling actif : {rap.get('docling_available')}")
        print(f"Titres détectés : H1={rap['titres'][0]}, H2={rap['titres'][1]}, H3={rap['titres'][2]}")
        print(f"Figures : {rap['fig']} (Images : {rap['images']})")
        print(f"Tableaux légendés : {rap['tab']} (Tableaux totaux : {rap['tableaux']})")
        if rap['alertes']:
            print(f"Alertes relevées ({len(rap['alertes'])}) :")
            for a in rap['alertes'][:5]:
                print(f"  • {a}")
            if len(rap['alertes']) > 5:
                print(f"  ... et {len(rap['alertes']) - 5} autre(s) alerte(s)")

        # Vérification intégrité docx
        doc_out = Document(str(out_path))
        print(f"Sections générées : {len(doc_out.sections)}")
        print(f"Paragraphes finaux : {len(doc_out.paragraphs)}")
        print(f"Tableaux finaux : {len(doc_out.tables)}")
        assert len(doc_out.sections) >= 3, "Échec : moins de 3 sections !"
        print("✅ Document Word intègre et prêt pour ouverture !")
        return True

    except Exception as e:
        print(f"❌ ERREUR LORS DU FORMATAGE : {e}")
        import traceback
        traceback.print_exc()
        return False

def main():
    OUTPUTS_DIR.mkdir(parents=True, exist_ok=True)
    success = 0
    total = 0
    
    for target in TARGETS:
        if target.exists():
            total += 1
            if test_file(target):
                success += 1
                
    print(f"\n=======================================================")
    print(f"🏁 BILAN DES TESTS RÉELS : {success}/{total} rapports traités avec succès.")
    print(f"Fichiers formatés disponibles dans : {OUTPUTS_DIR}")
    print(f"=======================================================")

if __name__ == "__main__":
    main()
