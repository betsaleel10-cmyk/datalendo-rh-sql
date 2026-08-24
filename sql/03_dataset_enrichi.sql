-- =====================================================================
-- Projet RH Analytics - DataLendo
-- 03_dataset_enrichi.sql
-- Construit le dataset employés enrichi avec les colonnes dérivées
-- demandées : ancienneté, score moyen, catégorie de performance,
-- cohorte d'embauche. Exporté en CSV sous data/employes_enrichi.csv.
-- =====================================================================

DROP VIEW IF EXISTS v_employes_enrichi;

CREATE VIEW v_employes_enrichi AS
WITH params AS (
    SELECT DATE('2026-08-21') AS today
),
scores AS (
    SELECT id_employe, AVG(score) AS score_moyen, COUNT(*) AS nb_evaluations
    FROM performances
    GROUP BY id_employe
),
segments AS (
    SELECT id_employe, score_moyen,
           NTILE(3) OVER (ORDER BY score_moyen) AS tertile
    FROM scores
)
SELECT
    e.id_employe,
    e.nom,
    e.prenom,
    e.poste,
    d.nom_departement,
    e.date_embauche,
    e.date_depart,
    CASE WHEN e.date_depart IS NULL THEN 'Actif' ELSE 'Parti' END          AS statut,
    e.salaire,
    STRFTIME('%Y', e.date_embauche)                                       AS cohorte_embauche,
    ROUND((JULIANDAY(COALESCE(e.date_depart, params.today))
           - JULIANDAY(e.date_embauche)) / 365.25, 1)                     AS anciennete_annees,
    ROUND(sc.score_moyen, 1)                                               AS score_performance_moyen,
    sc.nb_evaluations,
    CASE seg.tertile
        WHEN 1 THEN 'Faible'
        WHEN 2 THEN 'Moyen'
        WHEN 3 THEN 'Élevé'
        ELSE NULL
    END                                                                    AS categorie_performance
FROM employes e
JOIN departements d ON d.id_departement = e.departement_id
CROSS JOIN params
LEFT JOIN scores   sc  ON sc.id_employe = e.id_employe
LEFT JOIN segments seg ON seg.id_employe = e.id_employe;

SELECT * FROM v_employes_enrichi ORDER BY id_employe;
