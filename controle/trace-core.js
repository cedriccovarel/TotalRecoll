// TotalRecoll — « D'où vient ce chiffre ? » : cascade de traçabilité, de la source brute au chiffre présenté.
// Chaque marche applique un filtre (Observatoire, slide, statut du contrat, date) et garde la liste des dossiers retirés.
// Mêmes règles que le recalcul du panel (controle-core.js) ; l'empreinte finale prouve qu'il s'agit du même panel qu'Obslide.
// Module pur (aucun accès au DOM) : testé par test_controle.mjs avec des données fictives.
import { norm, fingerprint, dayText, obsMatch, avancementOf } from './controle-core.js?v=1.2.0';

const inList = (list, v) => list.some(x => norm(x) === norm(v));
const nf = n => Number(n).toLocaleString('fr-FR');
const contractsOf = S => S.reduce((a, o) => a + (o.contracts || 1), 0);
const dwellingsOf = S => S.reduce((a, o) => a + (o.dwellings || 0), 0);

// Date de l'export lue dans le nom du fichier Salesforce (« …-2026-12-02-09-12-03.xls »).
export function sourceDate(name) {
  const m = /(\d{4})-(\d{2})-(\d{2})[-_ T](\d{2})[-_:h](\d{2})/.exec(String(name || ''));
  if (m) return `${m[3]}/${m[2]}/${m[1]} à ${m[4]}:${m[5]}`;
  const d = /(\d{4})-(\d{2})-(\d{2})/.exec(String(name || '')); return d ? `${d[3]}/${d[2]}/${d[1]}` : '';
}

// Libellé lisible d'un dossier (liste des retirés).
export function opLine(o) {
  return { code: o.code || '', contrats: (o.contractNumbers || []).join(', '), nom: o.name || '', statutContrat: o.contractStatus || '', avancement: avancementOf(o),
    region: o.region || '', referentiel: o.referential || '', annee: o.year || '', sansCode: !o.code };
}

/* Cascade : spec = { obs: [{k,label,values}], slide: { years, referentials, moas, statuses, mentions }, scope, lastDay, nature }.
 * scope : 'observatoire' (hors annulés / abandonnés), 'observatoire-actives' (hors préliminaires aussi), 'tous'. */
export function cascade(ops, spec) {
  const steps = []; let cur = ops;
  const step = (label, keep, detail = '') => {
    const kept = [], removed = [];
    for (const o of cur) (keep(o) ? kept : removed).push(o);
    steps.push({ label, detail, n: kept.length, contracts: contractsOf(kept), dwellings: dwellingsOf(kept), removed, removedN: removed.length, ops: kept });
    cur = kept;
  };
  steps.push({ label: 'Source', detail: 'toutes les opérations du fichier', n: ops.length, contracts: contractsOf(ops), dwellings: dwellingsOf(ops), removed: [], removedN: 0, ops, source: true });
  for (const f of spec.obs || []) {
    if (!f.k) { steps.push({ label: `${f.label} : ${f.values.join(', ')}`, detail: 'filtre Observatoire non rejouable ici', n: cur.length, contracts: contractsOf(cur), dwellings: dwellingsOf(cur), removed: [], removedN: 0, ops: cur, skipped: true }); continue; }
    if (f.partial) { steps.push({ label: `${f.label} : ${f.values.join(', ')}…`, detail: 'résumé tronqué sur la slide : non rejoué', n: cur.length, contracts: contractsOf(cur), dwellings: dwellingsOf(cur), removed: [], removedN: 0, ops: cur, skipped: true }); continue; }
    step(`${f.label} = ${f.values.join(', ')}`, o => obsMatch(o, f), 'filtre Observatoire');
  }
  const S = spec.slide || {};
  if (Array.isArray(S.referentials)) step(`Référentiel = ${S.referentials.join(', ') || 'aucun'}`, o => inList(S.referentials, o.referential), 'filtre de la slide');
  if (spec.nature) step(`Nature = ${spec.nature}`, o => o.nature === spec.nature, 'déduit des textes de la slide');
  if (Array.isArray(S.years)) step(`Année (création) = ${S.years.length > 4 ? `${S.years[0]} à ${S.years[S.years.length - 1]}` : S.years.join(', ') || 'aucune'}`, o => inList(S.years, String(o.year || '')), 'filtre de la slide');
  if (Array.isArray(S.moas)) step(`Maître d’ouvrage = ${S.moas.join(', ') || 'aucun'}`, o => inList(S.moas, o.moa), 'filtre de la slide');
  if (Array.isArray(S.statuses)) step(`Statut d’évaluation = ${S.statuses.join(', ') || 'aucun'}`, o => inList(S.statuses, o.status), 'filtre de la slide');
  if (Array.isArray(S.mentions)) step(`Mention = ${S.mentions.join(', ') || 'aucune'}`, o => o.mentions.some(m => inList(S.mentions, m)), 'filtre de la slide');
  // Statut du contrat : une marche par statut écarté (« −10 Annulé », « −1 Abandonné »), comme on le raconte.
  if (spec.scope === 'observatoire' || spec.scope === 'observatoire-actives') {
    const drop = o => o.state === 'cancel' || (spec.scope === 'observatoire-actives' && o.state === 'prelim');
    const cnt = new Map(); cur.filter(drop).forEach(o => { const l = o.contractStatus || 'statut vide'; cnt.set(l, (cnt.get(l) || 0) + 1); });
    const labels = [...cnt.keys()].sort((a, b) => cnt.get(b) - cnt.get(a) || a.localeCompare(b, 'fr'));
    for (const l of labels) step(`Hors contrats « ${l} »`, o => !(drop(o) && (o.contractStatus || 'statut vide') === l), 'règle de l’Observatoire : statut du contrat le plus récent');
    if (!labels.length) steps.push({ label: 'Hors contrats annulés / abandonnés', detail: 'aucun dans ce périmètre', n: cur.length, contracts: contractsOf(cur), dwellings: dwellingsOf(cur), removed: [], removedN: 0, ops: cur });
  }
  if (spec.lastDay) step(`Créées jusqu’au ${dayText(spec.lastDay)}`, o => !o.createdDay || o.createdDay <= spec.lastDay, 'dernière date observée par Obslide (dossiers créés depuis l’export écartés)');
  const last = steps[steps.length - 1];
  const withCode = cur.filter(o => o.code).length;
  return { steps, result: { n: cur.length, contracts: contractsOf(cur), dwellings: dwellingsOf(cur), withCode, withoutCode: cur.length - withCode, fp: fingerprint(cur.map(o => o.key).sort()), ops: cur }, last };
}

// Spécification de cascade à partir du périmètre imprimé et du panel retenu (portée et gel de date).
export function specFromPerimeter(p, panel) {
  return { obs: p?.obs?.filters || [], slide: { years: p?.years, referentials: p?.referentials, moas: p?.moas, statuses: p?.statuses, mentions: p?.mentions },
    nature: p?.nature, scope: panel?.scope || 'observatoire', lastDay: panel?.cutoff ? p?.lastDay : 0 };
}

// Où retrouve-t-on ce chiffre dans la cascade ? (opérations, contrats ou logements d'une marche)
export function locate(value, steps) {
  const hits = [];
  let prev = null;
  steps.forEach((s, i) => {
    if (s.skipped) return;
    // Une marche qui ne change pas le compte ne « produit » pas le chiffre : seule la première marche qui l'atteint est citée.
    const p0 = prev; prev = s;
    if (s.n === value && !(p0 && p0.n === s.n)) hits.push({ i, what: 'opérations', text: `${s.label} : ${nf(s.n)} opérations` });
    if (s.contracts === value && s.contracts !== s.n && !(p0 && p0.contracts === s.contracts)) hits.push({ i, what: 'contrats', text: `${s.label} : ${nf(s.contracts)} contrats` });
    if (s.dwellings === value && !(p0 && p0.dwellings === s.dwellings)) hits.push({ i, what: 'logements', text: `${s.label} : ${nf(s.dwellings)} logements` });
  });
  return hits;
}

// Question rapide : à quelle marche (ou définition voisine) correspond le chiffre annoncé ?
// Les marches avant l'exclusion des statuts sont communes à toutes les règles : citées une seule fois, « avant l'exclusion ».
export function explainNumber(value, ops, spec) {
  const out = [], seen = new Set(), push = h => { const k = h.text + '|' + h.scopeLabel; if (!seen.has(k)) { seen.add(k); out.push(h); } };
  const c = cascade(ops, { ...spec, scope: 'observatoire' });
  const firstStatus = c.steps.findIndex(s => /^Hors contrats/.test(s.label));
  for (const h of locate(value, c.steps)) push({ ...h, scope: 'observatoire', scopeLabel: firstStatus >= 0 && h.i < firstStatus ? 'avant l’exclusion des contrats annulés / abandonnés (export brut)' : 'règle de l’Observatoire (hors contrats annulés / abandonnés)' });
  if (c.result.withCode === value) push({ scope: 'observatoire', i: c.steps.length - 1, what: 'opérations avec code interne', text: `${nf(c.result.withCode)} opérations avec code interne (sans les ${nf(c.result.withoutCode)} comptées par n° de contrat)`, scopeLabel: 'règle de l’Observatoire' });
  for (const [scope, label] of [['tous', 'tous statuts de contrat confondus'], ['observatoire-actives', 'hors annulés, abandonnés et préliminaires']]) {
    if (scope === 'tous' && out.some(h => /avant l’exclusion/.test(h.scopeLabel))) continue;   // déjà dit : « avant l'exclusion »
    const r = cascade(ops, { ...spec, scope }).result;
    if (r.n === value) push({ scope, i: -1, what: 'opérations', text: `${nf(r.n)} opérations`, scopeLabel: label });
    else if (r.contracts === value) push({ scope, i: -1, what: 'contrats', text: `${nf(r.contracts)} contrats`, scopeLabel: label });
    if (r.withCode === value) push({ scope, i: -1, what: 'opérations avec code interne', text: `${nf(r.withCode)} opérations avec code interne`, scopeLabel: label });
  }
  return out;
}

// Phrase de synthèse, prête à être dite : « 87 = 98 − 10 Annulé − 1 Abandonné ».
export function narrative(c, srcLabel) {
  const s = c.steps, parts = [];
  for (let i = 1; i < s.length; i++) {
    const x = s[i]; if (x.skipped || !x.removedN) continue;
    parts.push(/^Hors contrats/.test(x.label) ? `− ${nf(x.removedN)} ${x.label.replace(/^Hors contrats /, '')}` : /^Créées/.test(x.label) ? `− ${nf(x.removedN)} créées après la dernière date observée` : `${x.label} : ${nf(x.n)}`);
  }
  return `${srcLabel ? srcLabel + ' : ' : ''}${nf(s[0].n)} opérations${parts.length ? ' → ' + parts.join(' → ') : ''} = ${nf(c.result.n)} opérations (${nf(c.result.withCode)} avec code interne + ${nf(c.result.withoutCode)} sans code, comptées par n° de contrat).`;
}
