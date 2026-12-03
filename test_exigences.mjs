// Export des exigences (données fictives) : en-têtes après des lignes de titre, totaux et bas de page écartés.
import assert from 'node:assert/strict';
import { exigTable, detectHeader } from './exigences.js';
const aoa = [['Exigences Profil Fictif'], ['Filtré par : Profil = Fictif'], [],
  ['Code interne', 'Évaluation: Code interne', 'Évaluation: Opération: Code interne', 'Exigence associée: Nom', '', 'Validée'],
  ['REX-1', 'EVA-1', 'OPE-1', '4.11 - Sensibilisation', '', 'Oui'], ['REX-2', 'EVA-1', 'OPE-1', '2.1 - Charte', '', 'Non'], ['REX-3', 'EVA-2', 'OPE-2', '4.11 - Sensibilisation', '', 'Oui'],
  ['Total', '3'], ['Confidentiel - Ne pas diffuser']];
assert.equal(detectHeader(aoa), 3);
const t = exigTable(aoa);
assert.equal(t.headerRow, 4); assert.deepEqual(t.header, ['Code interne', 'Évaluation: Code interne', 'Évaluation: Opération: Code interne', 'Exigence associée: Nom', 'Validée']);
assert.equal(t.rows.length, 3); assert.equal(t.operations, 2); assert.equal(t.evaluations, 2); assert.deepEqual(t.warnings, []);
assert.ok(exigTable([['a', 'b', 'c'], [1, 2, 3]]).error);
console.log('test_exigences : OK');
