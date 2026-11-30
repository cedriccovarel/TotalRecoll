// Test de l'envoi par paquets (sendChunks) avec un faux script Apps Script : retards, paquets écrits malgré le délai,
// reprise. Données fictives (numéros de ligne).
import assert from 'node:assert/strict';
import { sendChunks } from './recoll.js';

const rows = Array.from({ length: 6130 }, (_, i) => [i]);
function fakeScript({ slowAt = [], failTwiceAt = [], deadAt = null, authAt = null } = {}) {
  const s = { received: 0, written: [], calls: 0, fails: new Map() };
  s.request = async (offset, part) => {
    s.calls++;
    if (authAt != null && offset >= authAt) { const e = new Error('Cle invalide'); e.authError = true; throw e; }
    if (offset !== s.received) throw new Error('Bloc hors sequence (attendu a partir de la ligne ' + s.received + ').');
    if (deadAt != null && offset >= deadAt) throw new Error('Délai dépassé côté Apps Script (publishchunk).');
    // paquet lent : le script l'écrit, mais la réponse arrive trop tard (délai dépassé côté navigateur)
    if (slowAt.includes(offset) && !s.fails.get(offset)) { s.fails.set(offset, 1); s.written.push(...part); s.received += part.length; throw new Error('Délai dépassé côté Apps Script (publishchunk).'); }
    // paquet qui échoue deux fois sans rien écrire, puis passe (plus petit)
    if (failTwiceAt.includes(offset) && (s.fails.get(offset) || 0) < 2) { s.fails.set(offset, (s.fails.get(offset) || 0) + 1); throw new Error('Délai dépassé côté Apps Script (publishchunk).'); }
    s.written.push(...part); s.received += part.length; return { ok: true };
  };
  return s;
}
const check = (s, label) => { assert.equal(s.written.length, rows.length, label + ' : nombre de lignes'); s.written.forEach((r, i) => assert.equal(r[0], i, label + ' : ordre / doublon à la ligne ' + i)); };

// 1. paquet 4 201-4 500 écrit malgré le délai dépassé → resynchronisation, ni doublon ni trou
{ const s = fakeScript({ slowAt: [4200] }); const end = await sendChunks({ rows, request: s.request }); assert.equal(end, 6130); check(s, 'lent'); }
// 2. paquet qui échoue deux fois → paquets plus petits puis succès
{ const s = fakeScript({ failTwiceAt: [4200] }); const sizes = []; await sendChunks({ rows, request: (o, p) => { sizes.push(p.length); return s.request(o, p); } }); check(s, 'deux échecs'); assert.ok(sizes.includes(75), 'paquets réduits à 75'); }
// 3. échec définitif → erreur avec la ligne de reprise ; reprise depuis cette ligne
{ const s = fakeScript({ deadAt: 4200 }); let err; try { await sendChunks({ rows, request: s.request }); } catch (e) { err = e; }
  assert.ok(err && /Délai dépassé/.test(err.message), 'erreur remontée'); assert.equal(err.offset, 4200, 'ligne de reprise');
  const s2 = { ...s, request: async (o, p) => { assert.ok(o >= 4200); s.written.push(...p); s.received += p.length; } };
  await sendChunks({ rows, start: err.offset, request: s2.request }); check(s, 'reprise'); }
// 4. erreur d'accès : remontée immédiatement, sans nouvel essai
{ const s = fakeScript({ authAt: 300 }); let err; try { await sendChunks({ rows, request: s.request }); } catch (e) { err = e; } assert.ok(err?.authError); assert.equal(s.calls, 2); }
console.log('test_publish : 4 scénarios OK');
