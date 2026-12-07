# Projet RH Analytics — DataLendo

> 🤖 **Réalisé avec l'IA.** Je ne suis pas développeur : les requêtes SQL de ce projet ont été écrites avec un assistant IA (Claude), sous ma direction. Les questions métier, les choix d'analyse, la vérification des résultats et les recommandations sont les miens.

Analyse SQL des effectifs, de la performance et du turnover pour le service RH de DataLendo. Ce dépôt répond aux 15 questions business posées par le manager RH et fournit un dataset enrichi ainsi qu'une synthèse d'insights.

## Structure du dépôt

```
├── data/
│   ├── employes.csv              # source brute
│   ├── departements.csv          # source brute
│   ├── performances.csv          # source brute
│   ├── turnover.csv              # source brute
│   ├── employes_enrichi.csv      # dataset livrable, avec colonnes dérivées
│   └── rh_datalendo.sqlite       # base SQLite utilisée pour l'analyse
├── sql/
│   ├── 01_creation_schema.sql        # DDL des 4 tables + index
│   ├── 02_reponses_15_questions.sql  # les 15 requêtes SQL demandées
│   └── 03_dataset_enrichi.sql        # vue SQL du dataset enrichi
├── INSIGHTS.md                   # synthèse des résultats et recommandations RH
└── README.md
```

## Tables sources

| Table | Grain | Colonnes clés |
|---|---|---|
| `employes` | 1 ligne / employé | `id_employe`, `poste`, `departement_id`, `date_embauche`, `date_depart` (NULL si actif), `salaire` |
| `departements` | 1 ligne / département | `id_departement`, `nom_departement`, `manager`, `budget` |
| `performances` | 1 ligne / évaluation trimestrielle / employé | `id_employe`, `date_evaluation`, `score` (0-100), `objectifs_atteints` |
| `turnover` | 1 ligne / départ | `id_employe`, `date_depart`, `type_depart` (volontaire/involontaire), `anciennete` |

**Volumétrie** : 1 500 employés, 10 départements, 18 000 évaluations (1 500 employés × 12 trimestres, de 2022-01-01 à 2024-10-01), 200 départs.

## Transformations et colonnes dérivées

Le dataset enrichi (`data/employes_enrichi.csv`, voir `sql/03_dataset_enrichi.sql`) ajoute à `employes` :

- **`statut`** : `Actif` si `date_depart IS NULL`, sinon `Parti`.
- **`cohorte_embauche`** : année d'embauche (`STRFTIME('%Y', date_embauche)`).
- **`anciennete_annees`** : `(date_depart ou date de référence − date_embauche) / 365.25`, arrondi à 1 décimale.
- **`score_performance_moyen`** et **`nb_evaluations`** : moyenne et nombre des scores de `performances` pour l'employé.
- **`categorie_performance`** : segmentation en tertiles (`Faible` / `Moyen` / `Élevé`) calculée par `NTILE(3)` sur le score moyen de chaque employé — approche data-driven plutôt qu'un seuil arbitraire codé en dur.

## Hypothèses méthodologiques

1. **Date de référence ("aujourd'hui")** : fixée à **2026-08-21** dans toutes les requêtes (`DATE('2026-08-21')`), pour la reproductibilité des résultats. Les dates de départ du jeu de données s'étendent jusqu'en 2029, ce qui confirme qu'il s'agit de données synthétiques générées sans contrainte de cohérence avec une date réelle — la date de référence est donc un choix méthodologique documenté plutôt qu'une valeur déduite des données.
2. **"12 derniers mois" (Q2)** : calculé par rapport à la date de référence ci-dessus.
3. **"3 derniers trimestres" (Q7)** : les données de performance s'arrêtant au 2024-10-01, les "3 derniers trimestres" désignent les 3 dates d'évaluation les plus récentes *disponibles dans les données* (2024-04-01, 2024-07-01, 2024-10-01), et non les 3 derniers trimestres calendaires réels.
4. **"Cette année" pour le feedback manquant (Q13)** : par le même raisonnement, "cette année" désigne l'année de la dernière évaluation disponible (2024), et non l'année calendaire réelle — sans quoi la question serait triviale (aucune évaluation n'existe après 2024-10-01).
5. **Salaire moyen par département (Q4)** : calculé uniquement sur les employés **actifs**, pour refléter la masse salariale actuelle plutôt qu'un historique mêlant des salaires d'employés partis.
6. **Taux de turnover (Q3)** : `nb départs / effectif total ayant appartenu au département (actifs + partis)`, exprimé en %.
7. **Taux de rétention (Q9, Q15)** : `% de la cohorte encore actif à la date de référence`.
8. **Employés les moins performants (Q8)** : basé sur la **moyenne de score sur tout l'historique disponible** (2022-2024) plutôt qu'un trimestre isolé, afin d'identifier une sous-performance chronique et non un accident ponctuel — à la différence de Q7 (top 10) qui se concentre volontairement sur les 3 derniers trimestres pour capter la dynamique récente.
9. **Segmentation de performance (Q14)** : tertiles calculés par `NTILE(3)` sur le score moyen global de chaque employé, sans seuil métier prédéfini (aucun seuil "objectif" n'étant fourni dans le brief).

## Exécution

Les scripts SQL sont écrits en **dialecte SQLite** (`JULIANDAY`, `STRFTIME`, `DATE(..., '-12 months')`, `NTILE`). Pour les porter vers PostgreSQL :
- `JULIANDAY(x) - JULIANDAY(y)` → `(x::date - y::date)`
- `STRFTIME('%Y', d)` → `EXTRACT(YEAR FROM d)`
- `DATE(d, '-12 months')` → `d - INTERVAL '12 months'`
- Les fenêtres `NTILE(3) OVER (...)` sont supportées telles quelles (SQL standard).

Pour rejouer l'analyse localement (Node.js ≥ 22, module `node:sqlite`) :

```bash
cd data
node build_db.js        # crée rh_datalendo.sqlite et charge les 4 CSV
node run_analysis.js    # exécute les 15 requêtes et écrit results.json
```

## Livrables

- ✅ **Scripts SQL complets** — [`sql/01_creation_schema.sql`](sql/01_creation_schema.sql), [`sql/02_reponses_15_questions.sql`](sql/02_reponses_15_questions.sql), [`sql/03_dataset_enrichi.sql`](sql/03_dataset_enrichi.sql)
- ✅ **Dataset enrichi** — [`data/employes_enrichi.csv`](data/employes_enrichi.csv) (1 500 lignes, colonnes dérivées : ancienneté, score moyen, catégorie de performance, cohorte d'embauche)
- ✅ **Document Insights** — [`INSIGHTS.md`](INSIGHTS.md) (synthèse des résultats et recommandations RH)
- ✅ **README** — ce document
