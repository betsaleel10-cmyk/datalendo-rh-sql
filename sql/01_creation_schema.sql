-- =====================================================================
-- Projet RH Analytics - DataLendo
-- 01_creation_schema.sql
-- Création du schéma relationnel et chargement des 4 tables sources.
-- Dialecte : SQLite (portable vers PostgreSQL/MySQL avec adaptations
-- mineures sur les types et les fonctions de date - voir README.md).
-- =====================================================================

CREATE TABLE departements (
    id_departement  INTEGER PRIMARY KEY,
    nom_departement TEXT NOT NULL,
    manager         TEXT,
    budget          INTEGER
);

CREATE TABLE employes (
    id_employe      INTEGER PRIMARY KEY,
    nom             TEXT,
    prenom          TEXT,
    poste           TEXT,                 -- Analyste, Developpeur, Finance, Manager, RH
    departement_id  INTEGER REFERENCES departements(id_departement),
    date_embauche   TEXT NOT NULL,        -- ISO 8601 (YYYY-MM-DD)
    date_depart     TEXT,                 -- NULL = employé actif
    salaire         INTEGER
);

CREATE TABLE performances (
    id_performance      INTEGER PRIMARY KEY,
    id_employe          INTEGER REFERENCES employes(id_employe),
    date_evaluation      TEXT NOT NULL,   -- évaluation trimestrielle
    score                INTEGER,          -- 0-100
    objectifs_atteints   INTEGER           -- 1 = vrai, 0 = faux
);

CREATE TABLE turnover (
    id_depart       INTEGER PRIMARY KEY,
    id_employe      INTEGER REFERENCES employes(id_employe),
    date_depart     TEXT,
    type_depart     TEXT,                 -- 'volontaire' | 'involontaire'
    anciennete      INTEGER                -- années d'ancienneté au moment du départ
);

-- Index utiles pour les jointures et agrégations répétées
CREATE INDEX idx_employes_departement ON employes(departement_id);
CREATE INDEX idx_performances_employe ON performances(id_employe);
CREATE INDEX idx_performances_date    ON performances(date_evaluation);
CREATE INDEX idx_turnover_employe     ON turnover(id_employe);

-- Chargement : voir data/employes.csv, departements.csv, performances.csv,
-- turnover.csv (import via .import en SQLite CLI ou tout ETL équivalent).
