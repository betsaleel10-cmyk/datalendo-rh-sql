-- =====================================================================
-- Projet RH Analytics - DataLendo
-- 02_reponses_15_questions.sql
-- Réponses SQL aux 15 questions business du mail du manager.
-- Dialecte : SQLite. Date de référence ("aujourd'hui") fixée à
-- 2026-08-21 pour la reproductibilité des résultats - voir README.md
-- section "Hypothèses" pour la justification.
-- =====================================================================


-- ---------------------------------------------------------------------
-- Q1. Combien d'employés sont actuellement actifs ?
-- Actif = pas de date_depart renseignée.
-- ---------------------------------------------------------------------
SELECT COUNT(*) AS employes_actifs
FROM employes
WHERE date_depart IS NULL;


-- ---------------------------------------------------------------------
-- Q2. Combien de départs avons-nous eu sur les 12 derniers mois ?
-- Référence : date_depart entre (aujourd'hui - 12 mois) et aujourd'hui.
-- ---------------------------------------------------------------------
WITH params AS (SELECT DATE('2026-08-21') AS today)
SELECT COUNT(*) AS departs_12_derniers_mois
FROM employes, params
WHERE date_depart IS NOT NULL
  AND date_depart >= DATE(params.today, '-12 months')
  AND date_depart <= params.today;


-- ---------------------------------------------------------------------
-- Q3. Quels départements ont le turnover le plus élevé ?
-- Taux de turnover = nb employés partis / effectif total ayant appartenu
-- au département (actifs + partis).
-- ---------------------------------------------------------------------
SELECT
    d.nom_departement,
    COUNT(DISTINCT e.id_employe)                                            AS effectif_total,
    COUNT(DISTINCT CASE WHEN e.date_depart IS NOT NULL THEN e.id_employe END) AS nb_departs,
    ROUND(100.0 * COUNT(DISTINCT CASE WHEN e.date_depart IS NOT NULL THEN e.id_employe END)
          / COUNT(DISTINCT e.id_employe), 1)                                AS taux_turnover_pct
FROM employes e
JOIN departements d ON d.id_departement = e.departement_id
GROUP BY d.nom_departement
ORDER BY taux_turnover_pct DESC;


-- ---------------------------------------------------------------------
-- Q4. Quel est le salaire moyen par département ?
-- Calculé sur les employés actifs (salaires des employés partis exclus
-- pour refléter la masse salariale actuelle).
-- ---------------------------------------------------------------------
SELECT
    d.nom_departement,
    COUNT(*)                     AS effectif_actif,
    ROUND(AVG(e.salaire), 0)     AS salaire_moyen,
    MIN(e.salaire)                AS salaire_min,
    MAX(e.salaire)                AS salaire_max
FROM employes e
JOIN departements d ON d.id_departement = e.departement_id
WHERE e.date_depart IS NULL
GROUP BY d.nom_departement
ORDER BY salaire_moyen DESC;


-- ---------------------------------------------------------------------
-- Q5. Quels employés ont plus de 5 ans d'ancienneté ?
-- Ancienneté = date_depart (ou aujourd'hui si actif) - date_embauche.
-- ---------------------------------------------------------------------
WITH params AS (SELECT DATE('2026-08-21') AS today)
SELECT
    e.id_employe,
    e.nom,
    e.prenom,
    d.nom_departement,
    e.date_embauche,
    ROUND((JULIANDAY(COALESCE(e.date_depart, params.today)) - JULIANDAY(e.date_embauche)) / 365.25, 1) AS anciennete_annees
FROM employes e
JOIN departements d ON d.id_departement = e.departement_id, params
WHERE (JULIANDAY(COALESCE(e.date_depart, params.today)) - JULIANDAY(e.date_embauche)) / 365.25 > 5
ORDER BY anciennete_annees DESC;


-- ---------------------------------------------------------------------
-- Q6. Classez les départements par performance moyenne trimestrielle.
-- Moyenne de tous les scores trimestriels (2022-01 à 2024-10) par dépt.
-- ---------------------------------------------------------------------
SELECT
    d.nom_departement,
    COUNT(*)                    AS nb_evaluations,
    ROUND(AVG(p.score), 1)      AS score_moyen_trimestriel
FROM performances p
JOIN employes e ON e.id_employe = p.id_employe
JOIN departements d ON d.id_departement = e.departement_id
GROUP BY d.nom_departement
ORDER BY score_moyen_trimestriel DESC;


-- ---------------------------------------------------------------------
-- Q7. Identifier les 10 meilleurs employés sur les 3 derniers trimestres.
-- Les 3 derniers trimestres disponibles dans les données sont
-- 2024-04-01, 2024-07-01, 2024-10-01.
-- ---------------------------------------------------------------------
WITH derniers_trimestres AS (
    SELECT DISTINCT date_evaluation
    FROM performances
    ORDER BY date_evaluation DESC
    LIMIT 3
),
scores_recents AS (
    SELECT p.id_employe, AVG(p.score) AS score_moyen_3t, COUNT(*) AS nb_eval
    FROM performances p
    WHERE p.date_evaluation IN (SELECT date_evaluation FROM derniers_trimestres)
    GROUP BY p.id_employe
)
SELECT
    e.id_employe, e.nom, e.prenom, d.nom_departement,
    ROUND(s.score_moyen_3t, 1) AS score_moyen_3_derniers_trimestres
FROM scores_recents s
JOIN employes e ON e.id_employe = s.id_employe
JOIN departements d ON d.id_departement = e.departement_id
WHERE s.nb_eval = 3   -- exclut les employés sans historique complet sur la période
ORDER BY s.score_moyen_3t DESC
LIMIT 10;


-- ---------------------------------------------------------------------
-- Q8. Identifier les employés les moins performants et leur département.
-- Basé sur la moyenne de score sur tout l'historique disponible (2022-2024)
-- afin de repérer une sous-performance chronique, et non un trimestre isolé.
-- ---------------------------------------------------------------------
SELECT
    e.id_employe, e.nom, e.prenom, d.nom_departement,
    ROUND(AVG(p.score), 1) AS score_moyen_global,
    COUNT(*)               AS nb_evaluations
FROM performances p
JOIN employes e ON e.id_employe = p.id_employe
JOIN departements d ON d.id_departement = e.departement_id
GROUP BY e.id_employe
ORDER BY score_moyen_global ASC
LIMIT 10;


-- ---------------------------------------------------------------------
-- Q9. Calculer la rétention moyenne par cohorte d'embauche.
-- Cohorte = année d'embauche. Rétention = % de la cohorte encore actif.
-- ---------------------------------------------------------------------
SELECT
    STRFTIME('%Y', e.date_embauche)                                      AS cohorte_embauche,
    COUNT(*)                                                             AS effectif_cohorte,
    SUM(CASE WHEN e.date_depart IS NULL THEN 1 ELSE 0 END)               AS toujours_actifs,
    ROUND(100.0 * SUM(CASE WHEN e.date_depart IS NULL THEN 1 ELSE 0 END) / COUNT(*), 1) AS taux_retention_pct
FROM employes e
GROUP BY cohorte_embauche
ORDER BY cohorte_embauche;


-- ---------------------------------------------------------------------
-- Q10. Quels départements recrutent le plus souvent ?
-- Nombre total d'embauches (actifs + partis) et moyenne annuelle,
-- sur la période d'embauche observée (2019-2023, soit 5 années).
-- ---------------------------------------------------------------------
SELECT
    d.nom_departement,
    COUNT(*)                         AS nb_recrutements_total,
    ROUND(COUNT(*) / 5.0, 1)         AS recrutements_moyens_par_an
FROM employes e
JOIN departements d ON d.id_departement = e.departement_id
GROUP BY d.nom_departement
ORDER BY nb_recrutements_total DESC;


-- ---------------------------------------------------------------------
-- Q11. Quelle proportion des départs est volontaire vs involontaire ?
-- ---------------------------------------------------------------------
SELECT
    type_depart,
    COUNT(*)                                                     AS nb_departs,
    ROUND(100.0 * COUNT(*) / (SELECT COUNT(*) FROM turnover), 1) AS pct_departs
FROM turnover
GROUP BY type_depart
ORDER BY nb_departs DESC;


-- ---------------------------------------------------------------------
-- Q12. Quelle est la distribution des postes par ancienneté ?
-- Ancienneté moyenne par poste + répartition en tranches.
-- ---------------------------------------------------------------------
WITH params AS (SELECT DATE('2026-08-21') AS today),
anc AS (
    SELECT
        e.poste,
        (JULIANDAY(COALESCE(e.date_depart, params.today)) - JULIANDAY(e.date_embauche)) / 365.25 AS anciennete_annees
    FROM employes e, params
)
SELECT
    poste,
    COUNT(*)                                                            AS effectif,
    ROUND(AVG(anciennete_annees), 1)                                    AS anciennete_moyenne,
    SUM(CASE WHEN anciennete_annees < 1 THEN 1 ELSE 0 END)              AS moins_1an,
    SUM(CASE WHEN anciennete_annees >= 1 AND anciennete_annees < 3 THEN 1 ELSE 0 END) AS de_1_a_3ans,
    SUM(CASE WHEN anciennete_annees >= 3 AND anciennete_annees < 5 THEN 1 ELSE 0 END) AS de_3_a_5ans,
    SUM(CASE WHEN anciennete_annees >= 5 THEN 1 ELSE 0 END)             AS plus_5ans
FROM anc
GROUP BY poste
ORDER BY anciennete_moyenne DESC;


-- ---------------------------------------------------------------------
-- Q13. Quels employés n'ont pas encore reçu de feedback cette année ?
-- "Cette année" = dernière année disponible dans les évaluations (2024),
-- les données de performance s'arrêtant à 2024-10-01 - voir README.
-- Périmètre : employés actifs uniquement.
-- ---------------------------------------------------------------------
WITH ref AS (SELECT STRFTIME('%Y', MAX(date_evaluation)) AS annee_reference FROM performances)
SELECT
    e.id_employe, e.nom, e.prenom, d.nom_departement
FROM employes e
JOIN departements d ON d.id_departement = e.departement_id, ref
WHERE e.date_depart IS NULL
  AND NOT EXISTS (
        SELECT 1 FROM performances p
        WHERE p.id_employe = e.id_employe
          AND STRFTIME('%Y', p.date_evaluation) = ref.annee_reference
  );


-- ---------------------------------------------------------------------
-- Q14. Segmentez les employés par niveau de performance : faible / moyen / élevé.
-- Segmentation en tertiles (NTILE) sur le score moyen global de chaque
-- employé : approche data-driven, sans seuil arbitraire codé en dur.
-- ---------------------------------------------------------------------
WITH scores_employes AS (
    SELECT id_employe, AVG(score) AS score_moyen
    FROM performances
    GROUP BY id_employe
),
segments AS (
    SELECT id_employe, score_moyen,
           NTILE(3) OVER (ORDER BY score_moyen) AS tertile
    FROM scores_employes
)
SELECT
    e.id_employe, e.nom, e.prenom, d.nom_departement,
    ROUND(s.score_moyen, 1) AS score_moyen,
    CASE s.tertile WHEN 1 THEN 'Faible' WHEN 2 THEN 'Moyen' WHEN 3 THEN 'Élevé' END AS niveau_performance
FROM segments s
JOIN employes e ON e.id_employe = s.id_employe
JOIN departements d ON d.id_departement = e.departement_id
ORDER BY s.score_moyen DESC;

-- Résumé des effectifs par niveau (complément à la requête ci-dessus)
WITH scores_employes AS (
    SELECT id_employe, AVG(score) AS score_moyen
    FROM performances
    GROUP BY id_employe
),
segments AS (
    SELECT id_employe, score_moyen,
           NTILE(3) OVER (ORDER BY score_moyen) AS tertile
    FROM scores_employes
)
SELECT
    CASE tertile WHEN 1 THEN 'Faible' WHEN 2 THEN 'Moyen' WHEN 3 THEN 'Élevé' END AS niveau_performance,
    COUNT(*)                     AS effectif,
    ROUND(MIN(score_moyen), 1)   AS score_min,
    ROUND(MAX(score_moyen), 1)   AS score_max
FROM segments
GROUP BY tertile
ORDER BY tertile;


-- ---------------------------------------------------------------------
-- Q15. Générer un tableau résumé avec KPIs par département et par cohorte.
-- ---------------------------------------------------------------------
WITH params AS (SELECT DATE('2026-08-21') AS today),
emp_enrichi AS (
    SELECT
        e.*,
        STRFTIME('%Y', e.date_embauche) AS cohorte_embauche,
        (JULIANDAY(COALESCE(e.date_depart, params.today)) - JULIANDAY(e.date_embauche)) / 365.25 AS anciennete_annees
    FROM employes e, params
),
scores AS (
    SELECT id_employe, AVG(score) AS score_moyen
    FROM performances
    GROUP BY id_employe
)
SELECT
    d.nom_departement,
    ee.cohorte_embauche,
    COUNT(*)                                                               AS effectif,
    SUM(CASE WHEN ee.date_depart IS NULL THEN 1 ELSE 0 END)                AS actifs,
    ROUND(100.0 * SUM(CASE WHEN ee.date_depart IS NULL THEN 1 ELSE 0 END) / COUNT(*), 1) AS taux_retention_pct,
    ROUND(AVG(ee.salaire), 0)                                              AS salaire_moyen,
    ROUND(AVG(ee.anciennete_annees), 1)                                    AS anciennete_moyenne,
    ROUND(AVG(sc.score_moyen), 1)                                          AS score_performance_moyen
FROM emp_enrichi ee
JOIN departements d ON d.id_departement = ee.departement_id
LEFT JOIN scores sc ON sc.id_employe = ee.id_employe
GROUP BY d.nom_departement, ee.cohorte_embauche
ORDER BY d.nom_departement, ee.cohorte_embauche;
