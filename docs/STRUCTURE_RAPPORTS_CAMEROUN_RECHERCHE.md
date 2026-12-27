# Recherche : structure des rapports de stage au Cameroun

Date de recherche : 23 décembre 2026

## Objectif et portée

Cette note sert de base à l’amélioration de MemoFormat CM. Elle distingue les rapports de stage académiques (notamment BTS et formations universitaires) des rapports de formation professionnelle DQP/CQP. Les documents déposés dans `C:\Users\rey\OneDrive\Desktop\RAPPORT` sont les rapports sources non mis en forme qui servent aux essais du moteur. Le fichier `RAPPORT DE STAGE DQP 1 .docx`, fourni séparément, est déjà mis en forme (avec des imperfections) et constitue une référence distincte, pas un rapport brut du corpus. Le contenu des documents est privé et n’est pas reproduit ici.

Les exemples ne constituent pas une norme nationale. Les consignes de l’établissement ou du centre de formation doivent rester prioritaires.

## Sources consultées

1. **MINESUP, Offre de formation BTS, volume 3** — le programme de méthodologie du rapport de stage cite la couverture, les remerciements, l’en-tête, le sommaire, les listes de figures et tableaux, le glossaire, le corps du rapport, la bibliographie, les annexes, le résumé et les mots-clés. Il cite aussi la pagination, les notes et les objets flottants parmi les sujets de mise en forme. [Document officiel MINESUP (PDF)](https://www.minesup.gov.cm/DAUQ/Offre%20de%20formation%20BTS-Vol%203.pdf#page=331)
2. **MINEFOP, référentiel de formation** — le critère d’évaluation de stage demande notamment de respecter le canevas de rédaction, la langue, la pertinence du contenu et une rédaction soignée et concise. Ce document traite de l’évaluation et des compétences, pas d’un plan unique imposé à tous les rapports. [Document officiel MINEFOP (PDF)](https://www.minefop.cm/images/phocadownload/REVA_OUVRIER%20DE%20VOIRIE%20ET%20RESEAUX%20DIVERS.pdf#page=37)
3. **Université de Dschang / IUT-FV, programme CDRI-L3** — présente le rapport comme une production académique évaluant la réflexion sur un thème en lien avec la spécialité et les acquis du stage. La ressource est ancienne (2014) et doit être considérée comme un exemple institutionnel, pas une règle actuelle universelle. [Programme de formation (PDF)](https://tmpsite.univ-dschang.org/wp-content/uploads/2016/10/UDS-IUTFV-IPES_CDRI-L3_oct2014_v14b.pdf#page=26)

Les guides diffusés sur Scribd ou des blogs peuvent illustrer des pratiques locales, mais n’ont pas été retenus comme normes officielles.

## Structure constatée dans le corpus local

L’inspection des rapports sources non mis en forme montre plusieurs familles de plans. Les titres et sommaires présents dans le texte source sont du contenu à analyser et à normaliser par le moteur. Le document DQP joint, déjà mis en forme, est examiné à part comme référence visuelle et structurelle.

### Rapports académiques et professionnels de stage

Un motif fréquent dans les rapports de licence et BTS est :

1. Pages liminaires (couverture, parfois dédicace, remerciements, résumé/abstract, listes et sommaire).
2. Introduction générale.
3. Première partie : présentation de la structure d’accueil et déroulement du stage.
4. Une ou plusieurs parties ou chapitres consacrés au thème, à son approche théorique et pratique, ou à l’activité réalisée.
5. Analyse critique, difficultés, remarques et suggestions (dans un chapitre dédié ou intégrées au développement).
6. Conclusion générale.
7. Références/bibliographie et annexes.

Les exemples LaBlanche, GMH, Makou, Yvana, Tcheuffa, Momo et d’autres confirment ce motif, mais présentent des variantes : certains emploient deux parties, d’autres trois ; le niveau des titres varie entre parties, chapitres, sections, chiffres romains, lettres et numéros décimaux. Les résumés, listes, références et annexes ne sont pas toujours présents ou dans le même ordre.

### Exemple fourni : rapport DQP

Le document DQP fourni suit notamment ce plan :

- introduction générale ;
- première partie : présentation de l’entreprise et déroulement du stage ;
- chapitres sur l’environnement interne, le macro-environnement, les activités, difficultés et suggestions ;
- deuxième partie : développement du thème ;
- chapitres dédiés au cahier des charges/planification puis à la conception/réalisation ;
- conclusion, références bibliographiques et table des matières.

Cela confirme qu’un profil DQP orienté projet informatique peut avoir un plan plus opérationnel, avec cahier des charges, acteurs, fonctionnalités, parcours, planification, architecture, modèle de données, réalisation, interfaces et sécurité. Le moteur doit reconnaître ces titres sans imposer le plan type des rapports de licence.

## Conséquences pour le moteur

1. **Séparer détection et conformité.** Détecter la hiérarchie réellement écrite (partie, chapitre, section, sous-section) sans réécrire le plan pour le rendre conforme à un canevas supposé.
2. **Ajouter des variantes de libellés.** Reconnaître les variantes de parties, chapitres, sections, introduction/conclusion, remarques/suggestions, références/bibliographie, annexes, table des matières/sommaire, ainsi que les erreurs typographiques fréquentes.
3. **Préserver une hiérarchie variable.** Une partie peut être H1 puis ses chapitres H2, ou le document peut commencer directement par des chapitres H1. Éviter de supposer un nombre fixe de parties ou de chapitres.
4. **Traiter les sommaires comme contenu à supprimer uniquement quand il s’agit d’un ancien sommaire statique.** La même expression peut apparaître comme titre du sommaire, comme entrée de sommaire ou comme titre de section réelle.
5. **Rester prudent sur les titres thématiques.** Des mots comme « présentation », « activités », « conception » ou « réalisation » ne suffisent pas à déterminer un niveau sans numérotation, style et contexte.
6. **Ajouter des essais DQP distincts.** Le rapport DQP fourni devrait rejoindre les essais de rapports réels, en vérifiant la détection de ses parties/chapitres/sections, la conservation du corps, le sommaire généré et la sortie Word.
7. **Ne pas considérer les fichiers de couverture isolés comme des rapports complets.** Les tests doivent cibler les manuscrits complets et réserver les couvertures autonomes à des tests spécifiques.

## Limites et prochaine étape

Cette recherche combine des sources institutionnelles et un échantillon local de rapports. Elle ne démontre pas l’existence d’un canevas unique valable dans toutes les universités, tous les centres et toutes les spécialités du Cameroun. Les règles de pagination, marges, longueur, ordre des pages liminaires et nombre de parties doivent être configurables selon le canevas fourni par l’établissement.

## Première baseline du moteur

La baseline a révélé deux écarts et entraîné des corrections. Premièrement, l’abréviation « M. » dans une ligne de remerciement DQP était classée comme un titre de niveau 3 ; le moteur l’exclut maintenant des titres alphabétiques. Deuxièmement, le moteur imposait 3 cm à gauche alors que 11 des 13 sources et le DQP de référence ont 2,5 cm sur les quatre côtés. Les marges sont maintenant réglées à 2,5 cm partout, et les tests vérifient ce choix. La classification supporte maintenant les niveaux H1 à H9 : `1.` donne H3, `1.1` ou `a.` donne H4, et `1.1.1` donne H5. Le DQP de référence génère 44 titres H3, 5 H4 et 0 H5 ; la ligne de remerciement précédemment prise pour un titre n’est plus comptée.

Le sommaire du début est maintenant limité aux niveaux Word 1 et 2. Une table détaillée est ajoutée après le contenu et les annexes avec les niveaux Word 1 à 9. Les tests contrôlent la portée des deux champs et la position de la table finale.

Les treize rapports sources non mis en forme (au moins 100 paragraphes non vides) ont été générés avec succès avant et après correction. Les sorties actualisées se trouvent dans `tests/outputs_corpus/` et la sortie de compatibilité DQP dans `tests/outputs_dqp/`.

Deux tests d’intégration sont ajoutés : `tests/test_report_corpus.py` traite les rapports sources complets présents dans le dossier et `tests/test_dqp_report.py` vérifie séparément des titres importants du rapport DQP déjà mis en forme. Les deux essais réussissent (13/13 dans le corpus et le DQP).

Le contrôle visuel PDF reste à faire : LibreOffice s’est arrêté avec un code de plantage pendant la conversion. Les contrôles réalisés jusque-là portent sur la structure interne des DOCX (sections, marges, titres, tableaux et objets graphiques). Le DQP joint reste un cas de référence déjà mis en forme et demeure séparé des essais sur les rapports bruts.
