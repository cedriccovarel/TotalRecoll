// Contrôle des chiffres — données fictives uniquement.
import assert from 'node:assert/strict';
import { rowsFromAoa, buildOperations, parsePerimeter, resolvePanel, fingerprint, controlPresentation, numbersIn } from './controle/controle-core.js';

const H = ['Numéro du contrat', 'Opération: Code interne', "Nom de l'opération", 'Statut', 'Référentiel', 'Nom de la société: Nom de la société', "Date de création de l'affaire", 'Date de création', 'Total logements', 'Opération: Mentions', 'Mention Label BBCA'];
const rows = [
  ['00000001', 'OPE-000001', 'Fictif A', 'En cours', 'BEE Logement Neuf', 'MOA UN', '2024-03-01', '2024-03-01', 40, 'BEE+<br>Qualité de l’air', ''],
  ['00000002', 'OPE-000002', 'Fictif B', 'Soldé', 'BEE Logement Neuf', 'MOA UN', '2024-05-01', '2024-05-01', 20, 'BEE+', 'Oui'],
  ['00000003', 'OPE-000003', 'Fictif C', 'Annulé', 'BEE Logement Neuf', 'MOA DEUX', '2024-06-01', '2024-06-01', 10, 'Sans mention', ''],
  ['00000004', '', 'Fictif D', 'En cours', 'BEE Logement Rénovation', 'MOA DEUX', '2023-02-01', '2023-02-01', 30, 'BEE+', ''],
  ['00000005', 'OPE-000001', 'Fictif A', 'En cours', 'BEE Logement Neuf', 'MOA UN', '2024-03-01', '2023-01-01', 40, '', ''],   // 2e contrat de la même opération
  ['Total', '', '', '', '', '', '', '', '', '', '']
];
const ops = buildOperations(rowsFromAoa([H, ...rows]));
assert.equal(ops.length, 4, 'opérations : code interne, sinon n° de contrat ; pied « Total » ignoré');
assert.equal(ops.find(o => o.code === 'OPE-000001').contracts, 2);
assert.ok(ops.find(o => o.name === 'Fictif B').mentions.includes('Label BBCA'), 'colonne « Mention … » à Oui comptée');
assert.equal(ops.find(o => o.name === 'Fictif C').state, 'cancel');
assert.deepEqual(numbersIn('1 024 opérations, soit 16,3 %').map(n => [n.value, n.unit]), [[1024, 'ops'], [16.3, 'pct']]);

// Ligne de périmètre Obslide → panel identique (empreinte)
const P = ops.filter(o => o.state !== 'cancel' && o.referential === 'BEE Logement Neuf' && o.year === 2024);
const fp = fingerprint(P.map(o => o.key).sort());
const line = `Périmètre · Source : Observatoire · données du 02/12/2026 · dernière date observée 30/11/2026 · Année (création) : 2024 · Référentiel : BEE Logement Neuf · ${P.length} opérations · panel ${fp}`;
const per = parsePerimeter(line);
assert.deepEqual(per.years, ['2024']); assert.equal(per.n, 2); assert.equal(per.fp, fp);
assert.equal(resolvePanel(ops, per).state, 'identique');

// Slide fictive : deux chiffres justes, un faux, une liste alignée
const el = (x, y, text, w = 60) => ({ kind: 'text', x, y, w, h: 10, text });
const slide = { index: 1, elements: [
  el(40, 20, 'MENTIONS LES PLUS OBSERVÉES', 300),
  el(40, 60, 'Label BBCA', 120), el(300, 60, '1'),
  el(40, 80, 'BEE+', 120), el(300, 80, '2'),
  el(40, 100, 'Qualité de l’air', 120), el(300, 100, '7'),
  el(40, 400, line, 600)
] };
const R = controlPresentation({ slides: [slide] }, ops).slides[0];
assert.equal(R.panel.state, 'identique');
const v = Object.fromEntries(R.checks.map(c => [c.contexte, c.verdict]));
assert.equal(v['Label BBCA'], 'vrai'); assert.equal(v['BEE+'], 'vrai'); assert.equal(v['Qualité de l’air'], 'faux');
assert.equal(R.checks.find(c => c.contexte === 'Qualité de l’air').recalcule, '1');

// Dossier sorti du panel depuis l'export → à confirmer, jamais faux
const R2 = controlPresentation({ slides: [slide] }, ops.filter(o => o.name !== 'Fictif B')).slides[0];
assert.ok(R2.panel.drift); assert.ok(R2.checks.every(c => c.verdict !== 'faux'));
console.log('Contrôle des chiffres OK');
