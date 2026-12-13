# EasyVista pour l'Incident Manager — Leçons 07 A à 07 D

Cours Moodle : « EasyVista pour l'Incident Manager (préparation entretien) » (id 15), sections 8 à 11, juste après la Leçon 07.
Fil rouge : Valdor, Hélène (Incident Manager), le prestataire N1.

| Leçon | Paquet SCORM | Questions du test (XML Moodle) | Activités Moodle |
|---|---|---|---|
| 07 A – COPIL, COTECH et comité stratégique | L07A_comites.zip | L07A_comites_questions.xml | SCORM 710 · test 714 |
| 07 B – Le contrat et ses annexes | L07B_contrat_annexes.zip | L07B_contrat_annexes_questions.xml | SCORM 711 · test 715 |
| 07 C – Le PAQ, plan d'assurance qualité | L07C_PAQ.zip | L07C_PAQ_questions.xml | SCORM 712 · test 716 |
| 07 D – Le plan d'amélioration continue | L07D_plan_amelioration.zip | L07D_plan_amelioration_questions.xml | SCORM 713 · test 717 |

Chaque SCORM : diapos commentées (voix du navigateur + sous-titres), quiz intégré de 6 questions (seuil 75 %), bouton final vers le test de 12 questions.
Tests : feedback immédiat, 1 question par page, réponses mélangées, essais illimités.

Statut : **déjà publié sur le Moodle du VPS le 13/12/2026** (rien à réintégrer).

## Régénérer
`sources/` : `content.py` (textes, diapos, questions), `render.py` (diapos PNG + paquets SCORM, Playwright), `player.html` (lecteur repris de la Leçon 07), `quizxml.py` (XML Moodle).
`python3 render.py urls.json && python3 quizxml.py` (sorties dans `out/`).
