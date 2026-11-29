"""Générateur de manuscrit brut de test pour MemoFormat CM."""
from docx import Document
from docx.shared import Inches, Pt, RGBColor

def create_sample_docx(filename="tests/manuscrit_brut_test.docx"):
    doc = Document()
    
    # Dédicace (titre H1 préliminaire)
    p = doc.add_paragraph("DÉDICACE")
    p.runs[0].bold = True
    doc.add_paragraph("À ma famille pour son soutien inconditionnel tout au long de mon parcours académique.")
    
    # Remerciements (H1 préliminaire)
    p = doc.add_paragraph("REMERCIEMENTS")
    p.runs[0].bold = True
    doc.add_paragraph("Nous tenons à remercier notre encadreur académique ainsi que l'ensemble du corps professoral.")
    
    # Résumé (H1 préliminaire)
    p = doc.add_paragraph("RÉSUMÉ")
    p.runs[0].bold = True
    doc.add_paragraph("Ce travail porte sur la conception et le déploiement d'une architecture résiliente en milieu universitaire.")
    
    # Abstract
    p = doc.add_paragraph("ABSTRACT")
    p.runs[0].bold = True
    doc.add_paragraph("This work focuses on designing and deploying a resilient architecture in a university environment.")
    
    # Ancien sommaire à supprimer automatiquement
    p = doc.add_paragraph("SOMMAIRE")
    p.runs[0].bold = True
    doc.add_paragraph("Introduction générale ...................... 1\nChapitre 1 .............................. 3")
    
    # Introduction Générale (Point de bascule pour la pagination arabe)
    p = doc.add_paragraph("INTRODUCTION GÉNÉRALE")
    p.runs[0].bold = True
    doc.add_paragraph("Dans un contexte de transformation numérique croissante, la gestion documentaire demeure un enjeu stratégique majeur.")
    doc.add_paragraph("Cette étude vise à automatiser les tâches répétitives de mise en conformité des mémoires universitaires.")
    
    # Chapitre 1
    p = doc.add_paragraph("CHAPITRE 1 : FONDEMENTS THÉORIQUES ET CADRE DE L'ÉTUDE")
    p.runs[0].bold = True
    
    p = doc.add_paragraph("1.1 Contexte général")
    doc.add_paragraph("Le cadre institutionnel camerounais impose des exigences strictes en matière de présentation des mémoires académiques.")
    
    p = doc.add_paragraph("1.1.1 Normes typographiques")
    doc.add_paragraph("Les polices acceptées incluent Times New Roman, Arial et Calibri avec un interligne normalisé à 1,5.")
    
    # Légende de figure simulée
    doc.add_paragraph("Figure 1 : Schéma fonctionnel du flux documentaire")
    
    p = doc.add_paragraph("1.2 Problématique et hypothèses")
    doc.add_paragraph("Comment concilier conformité académique stricte et gain de temps pour les étudiants ?")
    
    # Chapitre 2
    p = doc.add_paragraph("CHAPITRE 2 : ANALYSE ET RÉSULTATS")
    p.runs[0].bold = True
    
    p = doc.add_paragraph("2.1 Collecte des données")
    doc.add_paragraph("Un échantillon de 100 mémoires a été analysé pour répertorier les erreurs de mise en forme les plus fréquentes.")
    
    # Tableau simulé
    table = doc.add_table(rows=3, cols=2)
    table.rows[0].cells[0].text = "Type d'erreur"
    table.rows[0].cells[1].text = "Fréquence (%)"
    table.rows[1].cells[0].text = "Pagination décalée"
    table.rows[1].cells[1].text = "78%"
    table.rows[2].cells[0].text = "Légendes non référencées"
    table.rows[2].cells[1].text = "64%"
    
    # Légende de tableau simulée
    doc.add_paragraph("Tableau 1 : Fréquence des anomalies de mise en page observées")
    
    p = doc.add_paragraph("2.2 Recommandations opérationnelles")
    doc.add_paragraph("L'automatisation via un pipeline hybride permet d'éliminer la quasi-totalité des anomalies identifiées.")
    
    # Conclusion Générale
    p = doc.add_paragraph("CONCLUSION GÉNÉRALE")
    p.runs[0].bold = True
    doc.add_paragraph("En conclusion, cette recherche démontre la viabilité technique et économique d'une solution d'assistance automatisée.")
    
    # Références
    p = doc.add_paragraph("RÉFÉRENCES BIBLIOGRAPHIQUES")
    p.runs[0].bold = True
    doc.add_paragraph("MINESUP (2023), Guide d'élaboration des mémoires et thèses au Cameroun.")
    doc.add_paragraph("UNESCO (2022), Normes internationales de documentation académique.")
    
    doc.save(filename)
    print(f"Manuscrit de test généré avec succès dans : {filename}")

if __name__ == "__main__":
    create_sample_docx()
