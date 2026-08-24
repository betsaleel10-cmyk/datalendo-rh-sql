const { DatabaseSync } = require('node:sqlite');
const fs = require('fs');
const path = require('path');

const DIR = __dirname;
const dbPath = path.join(DIR, 'rh_datalendo.sqlite');
if (fs.existsSync(dbPath)) fs.unlinkSync(dbPath);
const db = new DatabaseSync(dbPath);

function parseCSV(file) {
  const raw = fs.readFileSync(path.join(DIR, file), 'utf8').trim();
  const lines = raw.split(/\r?\n/);
  const headers = lines[0].split(',');
  return lines.slice(1).map(line => {
    const cols = line.split(',');
    const obj = {};
    headers.forEach((h, i) => obj[h] = cols[i] === '' ? null : cols[i]);
    return obj;
  });
}

const departements = parseCSV('departements.csv');
const employes = parseCSV('employes.csv');
const performances = parseCSV('performances.csv');
const turnover = parseCSV('turnover.csv');

db.exec(`
CREATE TABLE departements (
  id_departement INTEGER PRIMARY KEY,
  nom_departement TEXT NOT NULL,
  manager TEXT,
  budget INTEGER
);

CREATE TABLE employes (
  id_employe INTEGER PRIMARY KEY,
  nom TEXT,
  prenom TEXT,
  poste TEXT,
  departement_id INTEGER REFERENCES departements(id_departement),
  date_embauche TEXT NOT NULL,
  date_depart TEXT,
  salaire INTEGER
);

CREATE TABLE performances (
  id_performance INTEGER PRIMARY KEY,
  id_employe INTEGER REFERENCES employes(id_employe),
  date_evaluation TEXT NOT NULL,
  score INTEGER,
  objectifs_atteints INTEGER
);

CREATE TABLE turnover (
  id_depart INTEGER PRIMARY KEY,
  id_employe INTEGER REFERENCES employes(id_employe),
  date_depart TEXT,
  type_depart TEXT,
  anciennete INTEGER
);
`);

const insD = db.prepare(`INSERT INTO departements VALUES (?,?,?,?)`);
for (const r of departements) insD.run(+r.id_departement, r.nom_departement, r.manager, +r.budget);

const insE = db.prepare(`INSERT INTO employes VALUES (?,?,?,?,?,?,?,?)`);
for (const r of employes) insE.run(+r.id_employe, r.nom, r.prenom, r.poste, +r.departement_id, r.date_embauche, r.date_depart, +r.salaire);

const insP = db.prepare(`INSERT INTO performances VALUES (?,?,?,?,?)`);
for (const r of performances) insP.run(+r.id_performance, +r.id_employe, r.date_evaluation, +r.score, r.objectifs_atteints === 'True' ? 1 : 0);

const insT = db.prepare(`INSERT INTO turnover VALUES (?,?,?,?,?)`);
for (const r of turnover) insT.run(+r.id_depart, +r.id_employe, r.date_depart, r.type_depart, +r.anciennete);

console.log('Loaded:', departements.length, 'departements /', employes.length, 'employes /', performances.length, 'performances /', turnover.length, 'turnover');

module.exports = { db };

// keep db open for the requiring script; if run directly, just report counts
if (require.main === module) {
  const c1 = db.prepare('SELECT COUNT(*) n FROM employes').get();
  console.log('employes count check:', c1.n);
  db.close();
}
