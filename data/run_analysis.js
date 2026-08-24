const { DatabaseSync } = require('node:sqlite');
const fs = require('fs');
const path = require('path');

const DIR = __dirname;
const db = new DatabaseSync(path.join(DIR, 'rh_datalendo.sqlite'));

function run(label, sql) {
  console.log('\n===== ' + label + ' =====');
  const rows = db.prepare(sql).all();
  console.log(JSON.stringify(rows, null, 0));
  return rows;
}

const results = {};

results.q1 = run('Q1 Employes actifs', `SELECT COUNT(*) AS employes_actifs FROM employes WHERE date_depart IS NULL`);

results.q2 = run('Q2 Departs 12 derniers mois', `
WITH params AS (SELECT DATE('2026-08-21') AS today)
SELECT COUNT(*) AS departs_12_derniers_mois
FROM employes, params
WHERE date_depart IS NOT NULL
  AND date_depart >= DATE(params.today, '-12 months')
  AND date_depart <= params.today`);

results.q3 = run('Q3 Turnover par departement', `
SELECT
    d.nom_departement,
    COUNT(DISTINCT e.id_employe) AS effectif_total,
    COUNT(DISTINCT CASE WHEN e.date_depart IS NOT NULL THEN e.id_employe END) AS nb_departs,
    ROUND(100.0 * COUNT(DISTINCT CASE WHEN e.date_depart IS NOT NULL THEN e.id_employe END)
          / COUNT(DISTINCT e.id_employe), 1) AS taux_turnover_pct
FROM employes e
JOIN departements d ON d.id_departement = e.departement_id
GROUP BY d.nom_departement
ORDER BY taux_turnover_pct DESC`);

results.q4 = run('Q4 Salaire moyen par departement (actifs)', `
SELECT
    d.nom_departement,
    COUNT(*) AS effectif_actif,
    ROUND(AVG(e.salaire), 0) AS salaire_moyen,
    MIN(e.salaire) AS salaire_min,
    MAX(e.salaire) AS salaire_max
FROM employes e
JOIN departements d ON d.id_departement = e.departement_id
WHERE e.date_depart IS NULL
GROUP BY d.nom_departement
ORDER BY salaire_moyen DESC`);

results.q5_count = run('Q5 Nb employes >5 ans anciennete', `
WITH params AS (SELECT DATE('2026-08-21') AS today)
SELECT COUNT(*) AS nb_employes_plus_5ans
FROM employes e, params
WHERE (JULIANDAY(COALESCE(e.date_depart, params.today)) - JULIANDAY(e.date_embauche)) / 365.25 > 5`);

results.q6 = run('Q6 Performance moyenne par departement', `
SELECT
    d.nom_departement,
    COUNT(*) AS nb_evaluations,
    ROUND(AVG(p.score), 1) AS score_moyen_trimestriel
FROM performances p
JOIN employes e ON e.id_employe = p.id_employe
JOIN departements d ON d.id_departement = e.departement_id
GROUP BY d.nom_departement
ORDER BY score_moyen_trimestriel DESC`);

results.q7 = run('Q7 Top 10 employes 3 derniers trimestres', `
WITH derniers_trimestres AS (
    SELECT DISTINCT date_evaluation FROM performances ORDER BY date_evaluation DESC LIMIT 3
),
scores_recents AS (
    SELECT p.id_employe, AVG(p.score) AS score_moyen_3t, COUNT(*) AS nb_eval
    FROM performances p
    WHERE p.date_evaluation IN (SELECT date_evaluation FROM derniers_trimestres)
    GROUP BY p.id_employe
)
SELECT e.id_employe, e.nom, e.prenom, d.nom_departement,
    ROUND(s.score_moyen_3t, 1) AS score_moyen_3_derniers_trimestres
FROM scores_recents s
JOIN employes e ON e.id_employe = s.id_employe
JOIN departements d ON d.id_departement = e.departement_id
WHERE s.nb_eval = 3
ORDER BY s.score_moyen_3t DESC
LIMIT 10`);

results.q8 = run('Q8 10 moins performants', `
SELECT e.id_employe, e.nom, e.prenom, d.nom_departement,
    ROUND(AVG(p.score), 1) AS score_moyen_global,
    COUNT(*) AS nb_evaluations
FROM performances p
JOIN employes e ON e.id_employe = p.id_employe
JOIN departements d ON d.id_departement = e.departement_id
GROUP BY e.id_employe
ORDER BY score_moyen_global ASC
LIMIT 10`);

results.q9 = run('Q9 Retention par cohorte', `
SELECT
    STRFTIME('%Y', e.date_embauche) AS cohorte_embauche,
    COUNT(*) AS effectif_cohorte,
    SUM(CASE WHEN e.date_depart IS NULL THEN 1 ELSE 0 END) AS toujours_actifs,
    ROUND(100.0 * SUM(CASE WHEN e.date_depart IS NULL THEN 1 ELSE 0 END) / COUNT(*), 1) AS taux_retention_pct
FROM employes e
GROUP BY cohorte_embauche
ORDER BY cohorte_embauche`);

results.q10 = run('Q10 Recrutements par departement', `
SELECT
    d.nom_departement,
    COUNT(*) AS nb_recrutements_total,
    ROUND(COUNT(*) / 5.0, 1) AS recrutements_moyens_par_an
FROM employes e
JOIN departements d ON d.id_departement = e.departement_id
GROUP BY d.nom_departement
ORDER BY nb_recrutements_total DESC`);

results.q11 = run('Q11 Volontaire vs involontaire', `
SELECT
    type_depart,
    COUNT(*) AS nb_departs,
    ROUND(100.0 * COUNT(*) / (SELECT COUNT(*) FROM turnover), 1) AS pct_departs
FROM turnover
GROUP BY type_depart
ORDER BY nb_departs DESC`);

results.q12 = run('Q12 Distribution postes par anciennete', `
WITH params AS (SELECT DATE('2026-08-21') AS today),
anc AS (
    SELECT e.poste,
        (JULIANDAY(COALESCE(e.date_depart, params.today)) - JULIANDAY(e.date_embauche)) / 365.25 AS anciennete_annees
    FROM employes e, params
)
SELECT
    poste,
    COUNT(*) AS effectif,
    ROUND(AVG(anciennete_annees), 1) AS anciennete_moyenne,
    SUM(CASE WHEN anciennete_annees < 1 THEN 1 ELSE 0 END) AS moins_1an,
    SUM(CASE WHEN anciennete_annees >= 1 AND anciennete_annees < 3 THEN 1 ELSE 0 END) AS de_1_a_3ans,
    SUM(CASE WHEN anciennete_annees >= 3 AND anciennete_annees < 5 THEN 1 ELSE 0 END) AS de_3_a_5ans,
    SUM(CASE WHEN anciennete_annees >= 5 THEN 1 ELSE 0 END) AS plus_5ans
FROM anc
GROUP BY poste
ORDER BY anciennete_moyenne DESC`);

results.q13 = run('Q13 Employes sans feedback annee de reference', `
WITH ref AS (SELECT STRFTIME('%Y', MAX(date_evaluation)) AS annee_reference FROM performances)
SELECT COUNT(*) AS nb_employes_sans_feedback, (SELECT annee_reference FROM ref) AS annee_reference
FROM employes e, ref
WHERE e.date_depart IS NULL
  AND NOT EXISTS (
        SELECT 1 FROM performances p
        WHERE p.id_employe = e.id_employe AND STRFTIME('%Y', p.date_evaluation) = ref.annee_reference
  )`);

results.q14_summary = run('Q14 Segmentation performance (resume)', `
WITH scores_employes AS (
    SELECT id_employe, AVG(score) AS score_moyen FROM performances GROUP BY id_employe
),
segments AS (
    SELECT id_employe, score_moyen, NTILE(3) OVER (ORDER BY score_moyen) AS tertile FROM scores_employes
)
SELECT
    CASE tertile WHEN 1 THEN 'Faible' WHEN 2 THEN 'Moyen' WHEN 3 THEN 'Élevé' END AS niveau_performance,
    COUNT(*) AS effectif,
    ROUND(MIN(score_moyen), 1) AS score_min,
    ROUND(MAX(score_moyen), 1) AS score_max
FROM segments
GROUP BY tertile
ORDER BY tertile`);

results.q15 = run('Q15 KPIs par departement et cohorte', `
WITH params AS (SELECT DATE('2026-08-21') AS today),
emp_enrichi AS (
    SELECT e.*, STRFTIME('%Y', e.date_embauche) AS cohorte_embauche,
        (JULIANDAY(COALESCE(e.date_depart, params.today)) - JULIANDAY(e.date_embauche)) / 365.25 AS anciennete_annees
    FROM employes e, params
),
scores AS (
    SELECT id_employe, AVG(score) AS score_moyen FROM performances GROUP BY id_employe
)
SELECT
    d.nom_departement,
    ee.cohorte_embauche,
    COUNT(*) AS effectif,
    SUM(CASE WHEN ee.date_depart IS NULL THEN 1 ELSE 0 END) AS actifs,
    ROUND(100.0 * SUM(CASE WHEN ee.date_depart IS NULL THEN 1 ELSE 0 END) / COUNT(*), 1) AS taux_retention_pct,
    ROUND(AVG(ee.salaire), 0) AS salaire_moyen,
    ROUND(AVG(ee.anciennete_annees), 1) AS anciennete_moyenne,
    ROUND(AVG(sc.score_moyen), 1) AS score_performance_moyen
FROM emp_enrichi ee
JOIN departements d ON d.id_departement = ee.departement_id
LEFT JOIN scores sc ON sc.id_employe = ee.id_employe
GROUP BY d.nom_departement, ee.cohorte_embauche
ORDER BY d.nom_departement, ee.cohorte_embauche`);

// extra context numbers for the insights doc
results.extra_budget = run('Extra: budget vs masse salariale par departement', `
SELECT d.nom_departement, d.budget,
  ROUND(SUM(CASE WHEN e.date_depart IS NULL THEN e.salaire ELSE 0 END),0) AS masse_salariale_actifs
FROM departements d
LEFT JOIN employes e ON e.departement_id = d.id_departement
GROUP BY d.nom_departement, d.budget
ORDER BY d.nom_departement`);

results.extra_poste_score = run('Extra: score moyen par poste', `
SELECT e.poste, ROUND(AVG(p.score),1) AS score_moyen, COUNT(DISTINCT e.id_employe) AS effectif
FROM performances p JOIN employes e ON e.id_employe = p.id_employe
GROUP BY e.poste ORDER BY score_moyen DESC`);

fs.writeFileSync(path.join(DIR, 'results.json'), JSON.stringify(results, null, 2));
console.log('\n\nSaved results.json');

db.close();
