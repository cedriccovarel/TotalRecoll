// TotalRecoll — Contrôle des chiffres d'une présentation (export Obslide repris dans Google Slides).
// Calcul indépendant d'Obslide : les opérations sont reconstruites depuis « Tous contrats » avec les mêmes règles
// d'identité (code interne, sinon n° de contrat, sinon nom), puis chaque chiffre de la slide est recalculé
// d'après son contexte (périmètre imprimé, libellés voisins, titre, unité).
// Module pur (aucun accès au DOM) : testé par test_controle.mjs avec des données fictives.

export const norm = v => String(v ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[’']/g, "'").replace(/\s+/g, ' ').trim();

// Empreinte du panel, identique à Obslide (dataFingerprint) : liste triée des clés d'opérations.
export function fingerprint(keys) {
  let h = 0x811c9dc5;
  for (const c of keys) { for (let i = 0; i < c.length; i++) { h ^= c.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; } h ^= 0x7c; h = Math.imul(h, 0x01000193) >>> 0; }
  return (h >>> 0).toString(36).toUpperCase().padStart(6, '0').slice(-6);
}

/* ---------------- Lecture de « Tous contrats » ---------------- */
// Lignes (tableau de tableaux) → objets, en-tête = 1re ligne qui contient « Numéro du contrat » ou « Code interne ».
export function rowsFromAoa(aoa) {
  const hi = aoa.findIndex(r => r.some(c => /^(numero du contrat|operation: code interne|code interne)$/.test(norm(c))));
  if (hi < 0) throw new Error('Colonne « Numéro du contrat » ou « Code interne » introuvable.');
  const head = aoa[hi].map(c => String(c ?? '').trim());
  const footer = /^(total|sous-total|somme|nombre|informations confidentielles|copyright|confidential)/i;
  const all = aoa.slice(hi + 1).map(r => Object.fromEntries(head.map((h, i) => [h, r[i] ?? ''])));
  // Pied de rapport Salesforce (« Total », nombre de lignes, « Copyright… ») : jugé sans les colonnes ajoutées par TotalRecoll
  // (« Recollement », ANRU), sinon la ligne de décompte passerait pour une opération dans le tableau compilé.
  const out = all.filter(o => { const v = Object.entries(o).filter(([h]) => !/^(recollement|anru|quartier anru)$/i.test(h)).map(([, x]) => String(x ?? '').trim()).filter(Boolean); return v.length > 1 && !footer.test(v[0]); });
  out.footerRows = all.length - out.length;   // 1.2.0 : affiché dans la fiche de traçabilité
  return out;
}

export function parseDay(v) {
  if (v instanceof Date) return isNaN(v) ? 0 : Date.UTC(v.getFullYear(), v.getMonth(), v.getDate());
  const t = String(v ?? '').trim(); let m;
  if ((m = /^(\d{1,2})\/(\d{1,2})\/(\d{4})/.exec(t))) return Date.UTC(+m[3], m[2] - 1, +m[1]);
  if ((m = /^(\d{4})-(\d{2})-(\d{2})/.exec(t))) return Date.UTC(+m[1], m[2] - 1, +m[3]);
  if (/^\d{5}(?:[.,]\d+)?$/.test(t)) return Math.round(Number(t.replace(',', '.')) - 25569) * 864e5;
  return 0;
}
export const dayText = t => { const d = new Date(t); return `${String(d.getUTCDate()).padStart(2, '0')}/${String(d.getUTCMonth() + 1).padStart(2, '0')}/${d.getUTCFullYear()}`; };
const yearOf = v => { const t = parseDay(v); return t ? new Date(t).getUTCFullYear() : 0; };
export function num(v) {
  if (typeof v === 'number') return Number.isFinite(v) ? v : null;
  const t = String(v ?? '').replace(/[\s  ]/g, '').replace(',', '.').replace(/[^\d.+-]/g, '');
  if (!t || !/\d/.test(t)) return null; const n = Number(t); return Number.isFinite(n) ? n : null;
}
const split = v => [...new Set(String(v ?? '').split(/\s*(?:\n+|;|\||<br\s*\/?>)\s*/i).map(x => x.replace(/^[-–—•]+\s*/, '').trim()).filter(Boolean))];

// Colonnes lues (en-têtes exacts de « Tous contrats », sinon variantes connues).
const COLS = {
  code: ['Opération: Code interne', 'Code interne'], contract: ['Numéro du contrat', 'Contrat: Numéro du contrat'], name: ["Nom de l'opération", 'Opération: Nom'],
  contractStatus: ['Statut', 'Contrat: Statut', 'Statut du contrat'], status: ['Opération: Évaluation: Statut', "Statut de l'évaluation", 'Évaluation: Statut'],
  referential: ['Référentiel', 'Référentiel: Nom du référentiel'], region: ["Région de l'opération"], department: ["Département de l'opération"],
  moa: ['Nom de la société: Nom de la société'], moaType: ["Nom de la société: Secteur d'activité"], group: ['Nom de la société: Groupe principal Nom'],
  mentions: ['Opération: Mentions'], performances: ['Opération: Performance'], city: ['Ville'],
  dwellings: ['Total logements'], buildings: ['Total bâtiments'], surface: ['Total surface'], amount: ['Opportunité: Montant HT'],
  year: ['Année'], created: ["Date de création de l'affaire", 'Date de création'], contractCreated: ['Date de création'],
  certCd: ['Certification: Date de décision CD'], certOld: ['Date de décision de certification'],
  heating: ['Mode de chauffage après travaux'], heatingVector: ['Vecteur chauffage après travaux'], ecs: ['ECS après travaux'], ventilation: ['Ventilation après travaux'], structure: ['Mode constructif']
};
export const TECH = { 'Bbio': ['Bbio projet'], 'Bbio max': ['Bbio max'], 'Cep': ['Cep projet'], 'Cep max': ['Cep max'], 'Cep,nr': ['Cep,nr projet'], 'DH': ['DH projet'],
  'Ic construction': ['IC construction'], 'Ic énergie': ['IC énergie bâtiment'], 'Stock C': ['Stock C/m²'], 'Tic': ['TIC projet'], 'Gain Cep': ['Gain CEP'] };

// Règles du modèle de données (Observatoire / Obslide) : une mention ou performance comptée une fois par opération ;
// mentions = « Opération: Mentions » + colonnes « Mention … » à Oui + « Sans mention » à Oui ;
// performances = « Opération: Performance » (sauf « Voir mentions ») + colonnes « Niveau … » + « Performance environnementale / renforcée » à Oui.
const boolish = v => /^(1|oui|yes|true|x|vrai)$/.test(norm(v));
const perfName = n => /^niveau\s+(?=[^\d\s])/i.test(n) ? n.replace(/^niveau\s+/i, '') : n;
const levelLabel = (h, v) => { const sub = String(h).replace(/^Niveau\s+/i, '').trim(), sv = String(v ?? '').trim(); if (boolish(v)) return sub; const val = perfName(sv); return norm(val).startsWith(norm(sub)) ? val : `${sub} ${sv}`; };
export function tagsOf(rows, cell, kind) {
  const seen = new Map(), key = n => kind === 'performance' ? norm(perfName(n)).replace(/\s*-\s*/g, '-') : norm(n);
  const add = n => { n = String(n || '').trim(); if (!n || (kind === 'performance' && /^voir (les )?mentions?$/.test(norm(n)))) return; if (kind === 'performance') n = perfName(n); const k = key(n); if (!seen.has(k)) seen.set(k, n); };
  split(cell).forEach(add);
  for (const r of rows) for (const [h, v] of Object.entries(r || {})) {
    const hn = norm(h), sv = String(v ?? '').trim();
    if (kind === 'mention' && hn.startsWith('mention ') && boolish(v)) add(h.replace(/^Mention\s+/i, ''));
    if (kind === 'mention' && hn === 'sans mention' && boolish(v)) add('Sans mention');
    if (kind === 'performance' && hn.startsWith('niveau ') && sv && !/^(0|non|false)$/i.test(sv)) add(levelLabel(h, v));
    if (kind === 'performance' && /performance (environnementale|renforcee)/.test(hn) && sv && boolish(v)) add(h);
  }
  return [...seen.values()];
}

export function buildOperations(rows) {
  if (!rows.length) return [];
  const heads = Object.keys(rows[0]), nh = new Map(heads.map(h => [norm(h), h]));
  const col = names => { for (const n of names) { const h = nh.get(norm(n)); if (h) return h; } return null; };
  const C = Object.fromEntries(Object.entries(COLS).map(([k, a]) => [k, col(a)]));
  const T = Object.fromEntries(Object.entries(TECH).map(([k, a]) => [k, col(a)]));
  const g = (r, k) => (C[k] ? String(r[C[k]] ?? '').trim() : '');
  const groups = new Map();
  rows.forEach((r, i) => {
    const code = g(r, 'code'), no = g(r, 'contract'), name = g(r, 'name');
    if (!code && !no && !name) return;
    const key = code ? norm(code) : no ? 'contrat:' + norm(no) : 'nom:' + norm(name);
    const e = groups.get(key) || { key, rows: [] }; e.rows.push({ r, i, no, t: parseDay(C.contractCreated ? r[C.contractCreated] : '') }); groups.set(key, e);
  });
  const ops = [];
  for (const { key, rows: rs } of groups.values()) {
    // Comme Obslide : contrat le plus récent d'abord (date de création, puis numéro), valeurs = 1re valeur non vide.
    rs.sort((a, b) => (b.t - a.t) || (b.no > a.no ? 1 : b.no < a.no ? -1 : 0) || (a.i - b.i));
    const first = k => { for (const x of rs) { const v = g(x.r, k); if (v) return v; } return ''; };
    const contracts = new Set(rs.map(x => x.no).filter(Boolean));
    const st = g(rs[0].r, 'contractStatus');
    const o = {
      key, code: first('code'), name: first('name'), contracts: contracts.size || 1, contractNumbers: [...contracts],
      contractStatus: st, state: /pr[ée]liminaire/i.test(st) ? 'prelim' : /annul|abandon|perdu/i.test(st) ? 'cancel' : 'active',
      status: first('status'), referential: first('referential'), region: first('region'), department: first('department'), moa: first('moa'), moaType: first('moaType'), group: first('group'),
      city: first('city'), heating: first('heating'), heatingVector: first('heatingVector'), ecs: first('ecs'), ventilation: first('ventilation'), structure: first('structure'),
      mentions: tagsOf(rs.map(x => x.r), first('mentions'), 'mention'), performances: tagsOf(rs.map(x => x.r), first('performances'), 'performance'),
      dwellings: num(first('dwellings')) || 0, buildings: num(first('buildings')) || 0, surface: num(first('surface')) || 0, amount: num(first('amount')),
      year: num(first('year')) || yearOf(first('created')), createdDay: parseDay(first('created')),
      certYear: yearOf(first('certCd')) || yearOf(first('certOld')), tech: {}
    };
    o.nature = /renov/.test(norm(o.referential)) ? 'Rénovation' : /neuf/.test(norm(o.referential)) ? 'Neuf' : '';
    for (const [k, h] of Object.entries(T)) if (h) { const vs = rs.map(x => num(x.r[h])).filter(v => v !== null && v > 0); if (vs.length) o.tech[k] = vs[0]; }
    ops.push(o);
  }
  return ops;
}

/* ---------------- Périmètre imprimé par Obslide ---------------- */
const listOf = (s, allWords) => { const t = String(s || '').trim(); if (!t || allWords.test(norm(t))) return null; if (/^aucun/.test(norm(t))) return [];
  let m; if ((m = /^(\d{4})\s*(?:à|-|–)\s*(\d{4})$/.exec(t))) { const out = []; for (let y = +m[1]; y <= +m[2]; y++) out.push(String(y)); return out; }
  if (/^\d+ valeurs$/.test(t) || /…$/.test(t)) return { partial: t }; return t.split(/\s*,\s*/).filter(Boolean); };

export function parsePerimeter(text) {
  const t = String(text || '').replace(/\s+/g, ' ');
  const i = t.indexOf('Périmètre ·');
  if (i >= 0) {
    const parts = t.slice(i + 11).split(' · ').map(s => s.trim()), p = { kind: 'ligne', raw: t.slice(i) };
    for (let k = 0; k < parts.length; k++) {
      const s = parts[k]; let m;
      // 1.2.0 : le résumé des filtres Observatoire contient lui-même des « · » : on le reprend jusqu'à l'effectif.
      if ((m = /^Filtres Observatoire : (.+)$/.exec(s))) { const seg = [m[1]]; while (k + 1 < parts.length && !/^[\d\s\u00a0\u202f]+ opérations?$|^panel /.test(parts[k + 1])) seg.push(parts[++k]); p.observatoireFilters = seg.join(' · '); p.obs = parseObservatoireFilters(p.observatoireFilters); continue; }
      if ((m = /^Source : (.+)$/.exec(s))) { p.source = m[1]; p.observatoire = /observatoire/i.test(m[1]) && !/tous les contrats/i.test(m[1]); }
      else if ((m = /^données du (\d{2}\/\d{2}\/\d{4})/.exec(s))) p.dataDay = parseDay(m[1]);
      else if ((m = /^dernière date observée (\d{2}\/\d{2}\/\d{4})/.exec(s))) p.lastDay = parseDay(m[1]);
      else if ((m = /^Année \(création\) : (.+)$/.exec(s))) p.years = listOf(m[1], /^toutes$/);
      else if ((m = /^Référentiel : (.+)$/.exec(s))) p.referentials = listOf(m[1], /^tous$/);
      else if ((m = /^Mentions : (.+)$/.exec(s))) p.mentions = listOf(m[1], /^toutes$/);
      else if ((m = /^Maître d.ouvrage : (.+)$/.exec(s))) p.moas = listOf(m[1], /^tous$/);
      else if ((m = /^Statut : (.+)$/.exec(s))) p.statuses = listOf(m[1], /^tous$/);
      else if ((m = /^([\d\s  ]+) opérations?$/.exec(s))) p.n = num(m[1]);
      else if ((m = /^panel (\S+)$/.exec(s))) p.fp = m[1] === 'anonymisé' ? '' : m[1];
    }
    return p;
  }
  // Pied de page des slides « mentions » (market-trends) : lu au mieux.
  const j = t.indexOf('Source : Observatoire Prestaterre');
  if (j >= 0) {
    const s = t.slice(j), p = { kind: 'pied mentions', raw: s.slice(0, 400), observatoire: !/annulées et abandonnées incluses/.test(s) };
    let m; if ((m = /dernière date observée : (\d{2}\/\d{2}\/\d{4})/.exec(s))) p.lastDay = parseDay(m[1]);
    if ((m = /période (\d{4})–(\d{4})/.exec(s))) p.years = listOf(`${m[1]} à ${m[2]}`, /^$/);
    p.axis = /axe : année de certification/.test(s) ? 'certification' : 'création';
    if ((m = /Effectif : ([\d\s  ]+) opérations/.exec(s))) p.nAll = num(m[1]);
    return p;
  }
  return null;
}

// Déduction quand la slide n'a pas de ligne de périmètre : années et référentiels cités dans les textes.
export function deducePerimeter(texts, ops) {
  const all = norm(texts.join(' ')), p = { kind: 'déduit', notes: [] };
  const refs = [...new Set(ops.map(o => o.referential).filter(Boolean))].filter(r => all.includes(norm(r)));
  if (refs.length) { p.referentials = refs; p.notes.push('référentiel cité : ' + refs.join(', ')); }
  else { const nat = /\brenovation\b/.test(all) && !/\bneuf\b/.test(all) ? 'Rénovation' : /\bneuf\b/.test(all) && !/\brenovation\b/.test(all) ? 'Neuf' : ''; if (nat) { p.nature = nat; p.notes.push('nature citée : ' + nat); } }
  const m = /\b(?:en|annee|depuis)\s+(20[12]\d)\b/.exec(all); if (m) { p.yearHint = m[1]; p.notes.push('année citée : ' + m[1] + ' (non appliquée au panel, utilisée comme contexte)'); }
  if (/annul/.test(all) && /inclu/.test(all)) p.observatoire = false;
  return p;
}

const inList = (list, v) => list.some(x => norm(x) === norm(v));

/* ---------------- Filtres de l'Observatoire (résumé transmis à Obslide) ---------------- */
// Libellés de l'Observatoire (newosb.js activeFilterScopeText) → champ de l'opération ; null = filtre non rejouable ici.
export const OBS_FILTERS = { 'annee certification': ['certYear', 'Année de certification'], 'annee de creation': ['year', 'Année de création'], 'referentiel': ['referential', 'Référentiel'],
  'groupe moa': ['group', 'Groupe MOA'], 'avancement': ['status', 'Avancement'], "maitre d'ouvrage": ['moa', 'Maître d’ouvrage'], 'region': ['region', 'Région'],
  'departement': ['department', 'Département'], 'profil': [null, 'Profil'], 'zonage': [null, 'Zonage'] };
// Avancement de l'Observatoire (STATUS_LABELS) depuis le statut d'évaluation Salesforce.
export function avancementOf(o) {
  const s = norm(o.status);
  if (o.state === 'cancel' || /annul|abandon/.test(s)) return 'Annulée / abandonnée';
  if (/conforme/.test(s)) return 'Évaluation conforme'; if (/visite/.test(s)) return 'Visite réalisée'; if (/analyse.*realis/.test(s)) return 'Analyse réalisée';
  if (/planifi/.test(s)) return 'Analyse planifiée'; if (/incomplet/.test(s)) return 'Dossier incomplet'; if (/complet/.test(s)) return 'Dossier complet';
  if (/non demarr/.test(s)) return 'Non démarrée'; if (/proposition/.test(s)) return 'Proposition commerciale en cours'; return 'Non renseigné';
}
export function parseObservatoireFilters(text) {
  const t = String(text || '').trim(), out = { filters: [], other: [], truncated: /…$/.test(t) };
  for (const block of t.replace(/…$/, '').split(' | ')) {
    const b = block.trim();
    if (/^Filtres : /.test(b)) {
      for (const part of b.slice(10).split(' · ')) {
        const m = /^([^:]+?) : (.*)$/.exec(part.trim()); if (!m) { out.other.push(part.trim()); continue; }
        const def = OBS_FILTERS[norm(m[1])]; const values = m[2].split(/\s*,\s*/).map(v => v.trim()).filter(Boolean);
        if (def) out.filters.push({ k: def[0], label: def[1], values }); else out.other.push(part.trim());
      }
    } else if (b && !/^Périmètre : ensemble/.test(b)) out.other.push(b);
  }
  if (out.truncated && out.filters.length) out.filters[out.filters.length - 1].partial = true;
  return out;
}
const deptCode = v => { const m = /^\s*(2A|2B|97\d|\d{2})\b/i.exec(String(v || '')); return m ? m[1].toUpperCase() : ''; };
export function obsMatch(o, f) {
  if (f.k === 'department') return f.values.some(v => { const c = deptCode(v), oc = deptCode(o.department); return c && oc ? c === oc : norm(v).includes(norm(o.department)) && !!norm(o.department); });
  if (f.k === 'status') return inList(f.values, avancementOf(o));
  if (f.k === 'year' || f.k === 'certYear') return inList(f.values, String(o[f.k] || ''));
  return inList(f.values, o[f.k]);
}
export function applyPerimeter(ops, p, { scope, cutoff = true } = {}) {
  let out = ops;
  if (scope === 'observatoire') out = out.filter(o => o.state !== 'cancel');
  else if (scope === 'observatoire-actives') out = out.filter(o => o.state === 'active');
  for (const f of p.obs?.filters || []) if (f.k && !f.partial) out = out.filter(o => obsMatch(o, f));
  if (cutoff && p.lastDay) out = out.filter(o => !o.createdDay || o.createdDay <= p.lastDay);
  if (Array.isArray(p.years)) out = out.filter(o => inList(p.years, String(o.year || '')));
  if (Array.isArray(p.referentials)) out = out.filter(o => inList(p.referentials, o.referential));
  if (Array.isArray(p.moas)) out = out.filter(o => inList(p.moas, o.moa));
  if (Array.isArray(p.statuses)) out = out.filter(o => inList(p.statuses, o.status));
  if (Array.isArray(p.mentions)) out = out.filter(o => o.mentions.some(m => inList(p.mentions, m)));
  if (p.nature) out = out.filter(o => o.nature === p.nature);
  return out;
}

// Choisit le périmètre recalculé : variantes (hors annulées / hors annulées et préliminaires / tous les contrats),
// avec ou sans gel à la dernière date observée ; la variante dont l'effectif (puis l'empreinte) égale la slide l'emporte.
export function resolvePanel(ops, p) {
  const scopes = p.observatoire === false ? ['tous'] : p.observatoire ? ['observatoire', 'observatoire-actives', 'tous'] : ['observatoire', 'tous', 'observatoire-actives'];
  const variants = [];
  for (const scope of scopes) for (const cutoff of [true, false]) {
    if (!cutoff && !p.lastDay) continue;
    const list = applyPerimeter(ops, p, { scope, cutoff });
    variants.push({ scope, cutoff, ops: list, n: list.length, fp: fingerprint(list.map(o => o.key).sort()) });
  }
  const partial = ['years', 'referentials', 'moas', 'statuses', 'mentions'].filter(k => p[k] && !Array.isArray(p[k]));
  const best = variants.find(v => p.fp && v.fp === p.fp) || variants.find(v => p.n != null && v.n === p.n) || variants[0];
  const identical = !!(p.fp && best.fp === p.fp), sameN = p.n != null && best.n === p.n;
  const SCOPE = { observatoire: 'hors contrats annulés / abandonnés', 'observatoire-actives': 'hors annulés, abandonnés et versions préliminaires', tous: 'tous les contrats' };
  const label = `${SCOPE[best.scope]}${best.cutoff && p.lastDay ? `, opérations créées jusqu'au ${dayText(p.lastDay)}` : ''}`;
  let state = 'inconnu', text;
  if (identical) { state = 'identique'; text = `Panel identique à la slide (${best.n} opérations, empreinte ${best.fp}).`; }
  else if (sameN) { state = p.fp ? 'meme-effectif' : 'identique-effectif'; text = p.fp ? `Même effectif (${best.n}) mais empreinte différente (${best.fp} au lieu de ${p.fp}) : des opérations ont changé de périmètre depuis l'export.` : `Même effectif que la slide (${best.n}).`; }
  else if (p.n != null) { state = 'different'; text = `Panel recalculé : ${best.n} opérations, la slide en annonce ${p.n} (écart ${best.n - p.n > 0 ? '+' : ''}${best.n - p.n}) : dossiers modifiés depuis l'export ou filtre non relu.`; }
  else text = `Panel recalculé : ${best.n} opérations (effectif non imprimé sur la slide).`;
  if (partial.length) text += ` Filtre incomplet sur la slide (${partial.map(k => p[k].partial).join(', ')}) : à confirmer.`;
  if (p.obs?.filters.some(f => f.partial)) text += ' Résumé des filtres Observatoire tronqué sur la slide : dernier filtre non rejoué.';
  if (p.obs?.other.length) text += ` Filtre Observatoire non rejouable ici : ${p.obs.other.join(' ; ')}.`;
  return { ops: best.ops, n: best.n, fp: best.fp, scope: best.scope, cutoff: best.cutoff, label, state, text, partial: partial.length > 0, drift: !(identical || (sameN && !p.fp)) };
}

/* ---------------- Chiffres d'une slide ---------------- */
const NUM_RE = /(^|[^\w.,  ])([+−-]?\d{1,3}(?:[   ]\d{3})+|[+−-]?\d+)(?:,(\d+))?(\s*(?:%|pts?\b|points?\b))?/g;
const UNIT_WORDS = /\b(operations?|contrats?|logements?|batiments?|projets?|clients?|m2|m²|pts?|points?|soit|dont|sur|total|en|et|de|du|des|kg\w*|eur|€|k€|k)\b/g;
const isLabel = t => norm(t).replace(NUM_RE, ' ').replace(UNIT_WORDS, ' ').replace(/[^a-z]/g, '').length >= 2;
const isYear = t => /^(19[89]\d|20[0-4]\d)$/.test(String(t).trim());

export function numbersIn(text) {
  const out = []; let m; const s = String(text || '');
  NUM_RE.lastIndex = 0;
  while ((m = NUM_RE.exec(s))) {
    const raw = (m[2] + (m[3] ? ',' + m[3] : '') + (m[4] || '')).trim();
    const value = Number(m[2].replace(/[   ]/g, '').replace('−', '-') + (m[3] ? '.' + m[3] : ''));
    const after = s.slice(m.index + m[0].length, m.index + m[0].length + 14);
    out.push({ raw, value, decimals: m[3] ? m[3].length : 0, pct: /%/.test(m[4] || ''), pts: /pt|point/.test(m[4] || ''), unit: unitOf(after, m[4]), at: m.index + m[1].length, signed: /^[+−-]/.test(m[2]) });
  }
  return out;
}
function unitOf(after, suffix) {
  if (/%/.test(suffix || '')) return 'pct';
  const a = norm(after);
  if (/^\s*logements?/.test(a)) return 'dwellings'; if (/^\s*batiments?/.test(a)) return 'buildings'; if (/^\s*contrats?/.test(a)) return 'contracts';
  if (/^\s*(operations?|projets?)/.test(a)) return 'ops'; if (/^\s*clients?/.test(a)) return 'clients'; if (/^\s*m(2|²)/.test(a)) return 'surface'; return '';
}

// Éléments → chiffres à contrôler avec leur contexte (libellé voisin, en-têtes de tableau, titre).
export function slideItems(slide) {
  const els = [], items = [];
  for (const e of slide.elements || []) {
    if (e.kind === 'table') {
      const rows = e.rows || [];
      rows.forEach((row, r) => row.forEach((cell, c) => { if (r === 0 || c === 0) return; for (const n of numbersIn(cell)) if (!isLabel(cell) || n.unit) items.push({ ...n, text: cell, labels: [rows[r][0], rows[0][c]].filter(x => x && isLabel(x) || isYear(x)), where: `tableau, ligne « ${rows[r][0]} »` }); }));
      continue;
    }
    for (const line of String(e.text || '').split('\n')) if (line.trim()) els.push({ ...e, text: line.trim() });
  }
  const perimeterEl = els.find(e => /^Périmètre ·|^Source : Observatoire Prestaterre/.test(e.text));
  const labels = els.filter(e => e !== perimeterEl && (isLabel(e.text) || isYear(e.text)));
  const tops = labels.filter(e => isLabel(e.text) && e.text.length > 8).sort((a, b) => a.y - b.y);
  const title = tops[0]?.text || '';
  const cy = e => e.y + e.h / 2, cx = e => e.x + e.w / 2;
  const ranks = new Set(), ints = els.filter(e => /^\d{1,2}$/.test(e.text));
  for (const e of ints) { const col = ints.filter(f => Math.abs(f.x - e.x) < 4).sort((a, b) => a.y - b.y), v = col.map(f => +f.text);
    if (col.length >= 3 && v.every((n, i) => !i || n === v[i - 1] + 1)) col.forEach(f => ranks.add(f)); }
  for (const e of els) {
    if (e === perimeterEl || ranks.has(e) || /^(Filtres|Effectif|⚠)/.test(e.text)) continue;
    const label = isLabel(e.text);
    for (const n of numbersIn(e.text)) {
      if (!label && isYear(n.raw) && !n.pct) continue;            // axe des années
      if (label && (!n.unit || n.unit === 'pct')) continue;          // chiffre inclus dans un libellé (« Cep RE 2020 - 10 % »)
      if (label && n.unit) { items.push({ ...n, text: e.text, labels: [e.text], where: 'phrase', title, el: e }); continue; }
      // libellé voisin : même ligne à gauche, sinon même colonne au-dessus, sinon année sous la valeur
      // libellé de la ligne : celui qui commence le plus près à gauche (une étiquette large peut déborder sous la valeur)
      const row = labels.filter(l => Math.abs(cy(l) - cy(e)) <= Math.max(e.h, l.h) * 0.6 && l.x < e.x - 2 && !(l.x <= e.x && l.x + l.w >= e.x + e.w && l.h > e.h * 2)).sort((a, b) => (Math.abs(b.x - a.x) > 4 ? b.x - a.x : 0) || Math.abs(cy(a) - cy(e)) - Math.abs(cy(b) - cy(e)))[0];
      const colAbove = labels.filter(l => l.y + l.h <= e.y + 2 && Math.abs(cx(l) - cx(e)) <= Math.max(e.w, l.w) * 0.6).sort((a, b) => b.y - a.y)[0];
      const yearBelow = labels.filter(l => isYear(l.text) && l.y >= e.y && Math.abs(cx(l) - cx(e)) <= Math.max(e.w, l.w)).sort((a, b) => a.y - b.y)[0];
      // sous-ligne d'une rangée (« 0 / 36 » sous « 2014 … 0,0 % ») : libellé à gauche le plus proche en hauteur
      const rowNear = row || labels.filter(l => l.x + l.w <= e.x + 2 && Math.abs(cy(l) - cy(e)) <= Math.max(e.h, l.h) * 1.6).sort((a, b) => Math.abs(cy(a) - cy(e)) - Math.abs(cy(b) - cy(e)))[0];
      const ls = rowNear ? [rowNear.text] : [yearBelow?.text, colAbove?.text].filter(Boolean);
      items.push({ ...n, text: e.text, labels: ls, where: row ? 'valeur à droite d’un libellé' : rowNear ? 'valeur sous la ligne d’un libellé' : yearBelow ? 'valeur au-dessus d’une année' : colAbove ? 'valeur sous un libellé' : 'valeur isolée', title, el: e });
    }
  }
  return { items, title, perimeterText: perimeterEl?.text || '', texts: els.map(e => e.text) };
}

/* ---------------- Recalcul ---------------- */
const DIMS = [['referential', 'référentiel'], ['region', 'région'], ['department', 'département'], ['moaType', 'famille de MOA'], ['moa', 'maître d’ouvrage'], ['group', 'groupe'],
  ['mentions', 'mention'], ['performances', 'performance'], ['status', 'statut d’évaluation'], ['contractStatus', 'statut du contrat'], ['city', 'commune'],
  ['heating', 'chauffage'], ['heatingVector', 'vecteur de chauffage'], ['ecs', 'ECS'], ['ventilation', 'ventilation'], ['structure', 'mode constructif'], ['nature', 'nature']];
const vals = (o, k) => Array.isArray(o[k]) ? o[k] : [o[k]];
// Index des valeurs distinctes par champ, calculé une fois par panel.
const DIM_INDEX = new WeakMap();
function dimIndex(ops) {
  let ix = DIM_INDEX.get(ops); if (ix) return ix;
  ix = DIMS.map(([k, name]) => { const m = new Map(); for (const o of ops) for (const v of vals(o, k)) { const n = norm(v); if (n && !m.has(n)) m.set(n, v); } return { k, name, m }; });
  ix.memo = new Map(); DIM_INDEX.set(ops, ix); return ix;
}
function matchDims(label, ops) {
  const ix = dimIndex(ops); if (ix.memo.has(label)) return ix.memo.get(label);
  const r = matchDimsRaw(label, ix); ix.memo.set(label, r); return r;
}
function matchDimsRaw(label, ix) {
  const L0 = norm(label), L = L0.replace(/\s*\([^)]*\)\s*$/, '');
  if (!L || L.length < 2) return [];
  if (/\(\d+ (categories|valeurs|autres|familles|clients)\)/.test(L0)) return [];   // regroupement fait sur la slide (« Autres (5 catégories) »)
  const out = [];
  for (const { k, name, m } of ix) {
    const exact = new Set(), part = new Set(), near = new Set();
    for (const [n, v] of m) { if (n === L0) exact.add(v); else if (n === L) near.add(v); else if (L.length >= 4 && n.length >= 4 && (n.includes(L) || L.includes(n))) part.add(v); }
    if (exact.size) out.push({ k, name, values: [...exact], exact: true });
    else if (near.size) out.push({ k, name, values: [...near], exact: true });
    else if (part.size && part.size <= 6) out.push({ k, name, values: [...part], exact: false });
  }
  return out.sort((a, b) => b.exact - a.exact);
}
const has = (o, d) => { d._n ||= new Set(d.values.map(norm)); return vals(o, d.k).some(v => d._n.has(norm(v))); };
const sum = (S, f) => S.reduce((a, o) => a + (f(o) || 0), 0);
const median = a => { const s = [...a].sort((x, y) => x - y), n = s.length; return n ? (n % 2 ? s[(n - 1) / 2] : (s[n / 2 - 1] + s[n / 2]) / 2) : null; };

function candidates(item, P, ctx) {
  const C = [], add = (value, unit, text, primary = false) => { if (value != null && Number.isFinite(value)) C.push({ value, unit, text, primary }); };
  const measures = (S, what) => {
    add(S.length, 'ops', `${what} : opérations`, true); add(sum(S, o => o.dwellings), 'dwellings', `${what} : logements`); add(sum(S, o => o.buildings), 'buildings', `${what} : bâtiments`);
    add(sum(S, o => o.contracts), 'contracts', `${what} : contrats`); add(sum(S, o => o.surface), 'surface', `${what} : surface (m²)`);
    add(new Set(S.map(o => norm(o.moa)).filter(Boolean)).size, 'clients', `${what} : clients (maîtres d’ouvrage distincts)`, item.unit === 'clients');
  };
  const abandon = /abandon|annul/.test(ctx.labelText);
  const rate = (S, what) => { if (!abandon || !S.length) return; const c = S.filter(o => o.state === 'cancel').length;
    add(c / S.length * 100, 'pct', `${what} : taux d’annulation / abandon (statut du contrat)`, true); add(c, 'ops', `${what} : opérations annulées ou abandonnées (statut du contrat)`); };
  const shares = (S, base, what, den) => { rate(S, what); if (base.length) { add(S.length / base.length * 100, 'pct', `${what} : part des opérations (${den})`, true); const d = sum(base, o => o.dwellings); if (d) add(sum(S, o => o.dwellings) / d * 100, 'pct', `${what} : part des logements (${den})`); } };
  const years = item.labels.filter(isYear).map(Number);
  const named = item.labels.filter(l => !isYear(l) && !GENERIC.test(norm(l)) && norm(l) !== norm(item.title));
  const dimSets = named.map(l => matchDims(l, P)).filter(d => d.length);
  const tech = Object.keys(TECH).filter(k => ctx.labelText.includes(norm(k)));
  C.meta = { named: named.length, matched: dimSets.length > 0, exact: !!dimSets[0]?.[0]?.exact };
  // libellé de catégorie non reconnu : pas d'interprétation au niveau du panel (elle serait fausse)
  if (named.length && !dimSets.length && !tech.length) return C;
  const yearFilters = years.length ? [[o => o.year === years[0], `création ${years[0]}`], [o => o.certYear === years[0], `certification ${years[0]}`]] : [[() => true, '']];
  for (const [yf, yl] of yearFilters) {
    const Y = P.filter(yf), ywhat = yl ? ` (${yl})` : '';
    if (!dimSets.length) {
      if (!named.length) measures(Y, 'panel' + ywhat);
      if (yl) shares(Y, P, 'panel' + ywhat, 'sur tout le panel');
      add(P.length ? sum(P, o => o.dwellings) / P.length : null, 'ops', 'moyenne de logements par opération');
      add(median(P.map(o => o.dwellings).filter(v => v > 0)), 'ops', 'médiane de logements par opération');
      for (const k of tech) { const name = k; const v = P.map(o => o.tech[k]).filter(x => x != null); if (v.length) { add(v.reduce((a, b) => a + b, 0) / v.length, '', `${name} moyen (${v.length} opérations)`); add(median(v), '', `${name} médian (${v.length} opérations)`); } }
      continue;
    }
    for (const d of dimSets[0]) {
      const S = Y.filter(o => has(o, d)), what = `${d.name} « ${d.values.slice(0, 2).join(' / ')}${d.values.length > 2 ? '…' : ''} »${ywhat}`;
      measures(S, what);
      shares(S, Y, what, yl ? `sur le panel ${yl}` : 'sur tout le panel');
      const filled = Y.filter(o => vals(o, d.k).some(v => String(v || '').trim())); if (filled.length !== Y.length) shares(S, filled, what, `sur les opérations où le champ ${d.name} est renseigné`);
      if (Array.isArray(Y[0]?.[d.k])) { const occ = sum(Y, o => o[d.k].length); if (occ) add(S.length / occ * 100, 'pct', `${what} : part des occurrences de ${d.name} (${occ} au total)`); }
      for (const d2 of (dimSets[1] || [])) { const S2 = S.filter(o => has(o, d2)); measures(S2, `${what} et ${d2.name} « ${d2.values[0]} »`); }
    }
  }
  return C;
}

const GENERIC = /^(par |sur l.ensemble|au total|total|total periode|ensemble|panel|perimetre|operations?|nombre d.operations|projets?|contrats?|logements?|batiments?)\b/;
// Définition sans les valeurs (« … ») ni les années : sert à l'étalonnage par slide.
export const signature = t => String(t).replace(/« [^»]* »/g, '«»').replace(/\b(19|20)\d{2}\b/g, 'A').replace(/\(\d+ au total\)/, '').replace(/\(\d+ opérations\)/, '');
const close = (c, item) => { const f = 10 ** item.decimals; return Math.abs(Math.round(c * f) / f - Math.abs(item.value)) < 1e-9 || Math.abs(c - Math.abs(item.value)) <= 0.5 / f + 1e-9; };
const fmt = (v, d = 0) => v == null ? '—' : v.toLocaleString('fr-FR', { minimumFractionDigits: d, maximumFractionDigits: d });

export function checkItem(item, panel, sigs = null) {
  const all = candidates(item, panel.ops, { labelText: norm(item.labels.join(' ') + ' ' + (item.title || '') + ' ' + (item.subtitle || '')) });
  const pool = item.pct ? all.filter(c => c.unit === 'pct') : item.unit ? all.filter(c => c.unit === item.unit) : all.filter(c => c.unit !== 'pct');
  // Un zéro est retrouvé par beaucoup de définitions vides (surface, logements…) : seule une définition principale le valide.
  const hit = item.value ? pool.find(c => close(c.value, item)) : pool.find(c => c.primary && close(c.value, item));
  if (!item.value && !hit) return { valeur: item.raw, num: null, contexte: item.labels.join(' · ') || '—', ou: item.where, interpretation: '', recalcule: '', ecart: '', verdict: 'non-deduit', note: 'Zéro non vérifiable sans définition principale.' };
  if (hit) hit.sig = signature(hit.text);
  const ctxText = item.labels.join(' · ') || '—';
  const base = { valeur: item.raw, num: item.pct || item.signed || item.pts ? null : Math.abs(item.value), contexte: ctxText, ou: item.where, interpretation: '', recalcule: '', ecart: '', verdict: '', note: '' };
  if (item.signed || item.pts) return { ...base, verdict: 'non-deduit', note: 'Évolution ou écart (signe, points) : calcul non relu automatiquement.' };
  if (hit) return { ...base, sig: item.value ? hit.sig : '' /* un zéro correspond à trop de définitions pour étalonner */, x: item.el ? Math.round(item.el.x + item.el.w) : null, verdict: panel.drift ? 'vrai-confirmer' : 'vrai', interpretation: hit.text, recalcule: fmt(hit.value, item.decimals) + (item.pct ? ' %' : ''), ecart: '0', note: panel.drift ? 'Chiffre retrouvé, mais le panel a changé depuis l’export : à confirmer.' : '' };
  if (!pool.length) return { ...base, verdict: 'non-deduit', note: 'Aucun libellé reconnu (référentiel, région, MOA, mention, année…) autour du chiffre.' };
  // Aucune définition ne retrouve le chiffre. Étalonnage : si d'autres chiffres de la slide sont retrouvés avec une même
  // définition (ex. « maître d’ouvrage : opérations »), c'est la définition de la slide → verdict Faux avec la bonne valeur.
  const near = c => Math.abs(c.value - Math.abs(item.value));
  const ex = item.el ? item.el.x + item.el.w : null, inColumn = sg => !sg || ex == null || sg.xs.some(x => x == null || Math.abs(x - ex) <= 12);
  const cnt = c => { const sg = sigs?.get(signature(c.text)); return sg && inColumn(sg) ? sg.n : 0; };
  const calibrated = sigs ? pool.filter(c => cnt(c) >= 2).sort((a, b) => (cnt(b) - cnt(a)) || near(a) - near(b)) : [];
  const best = calibrated[0] || pool.slice().sort((a, b) => near(a) - near(b))[0];
  const sure = !!(calibrated.length && all.meta?.matched && all.meta.exact && item.where !== 'valeur sous un libellé');
  if (!sure && !panel.drift && near(best) > Math.max(1, Math.abs(item.value)) * 0.25)
    return { ...base, verdict: 'non-deduit', note: `Aucune définition reconnue à moins de 25 % (la plus proche : ${best.text} = ${fmt(best.value, item.decimals)}).` };
  const diff = best.value - Math.abs(item.value);
  return { ...base, verdict: panel.drift ? 'confirmer' : sure ? 'faux' : 'confirmer', interpretation: best.text, recalcule: fmt(best.value, item.decimals) + (item.pct ? ' %' : ''),
    ecart: (diff > 0 ? '+' : '') + fmt(diff, item.decimals), note: panel.drift ? 'Panel modifié depuis l’export : l’écart peut venir de dossiers mis à jour.' : sure ? `Les autres chiffres de la slide suivent cette définition (${cnt(best)} retrouvés dans la même colonne).` : 'Définition de la slide non reconnue : valeur la plus proche, à confirmer.' };
}

export const VERDICTS = { vrai: '✅ Vrai', 'vrai-confirmer': '✅ Vrai (panel à confirmer)', faux: '❌ Faux', confirmer: '⚠ À confirmer', 'non-deduit': '? Non déduit' };

export function controlPresentation(pres, ops) {
  const slides = (pres.slides || []).map(s => {
    const { items, title, perimeterText, texts } = slideItems(s);
    const allText = texts.join('\n') + '\n' + (s.notes || '');
    let per = parsePerimeter(perimeterText || allText);
    if (!per) per = deducePerimeter(texts, ops);
    const panel = resolvePanel(ops, per);
    // 1er passage : définitions retrouvées ; 2e passage : étalonnage des chiffres non retrouvés.
    const first = items.map(it => checkItem(it, panel)), sigs = new Map();
    first.forEach(c => { if (!c.sig) return; const g = sigs.get(c.sig) || { n: 0, xs: [] }; g.n++; g.xs.push(c.x); sigs.set(c.sig, g); });
    const checks = items.map((it, i) => ({ ...(first[i].sig ? first[i] : checkItem(it, panel, sigs)), title }));
    const count = k => checks.filter(c => c.verdict === k).length;
    return { index: s.index, title, perimeter: per, panel, checks, summary: { total: checks.length, vrai: count('vrai') + count('vrai-confirmer'), faux: count('faux'), confirmer: count('confirmer'), nd: count('non-deduit') } };
  });
  const tot = k => slides.reduce((a, s) => a + s.summary[k], 0);
  return { title: pres.title || '', slides, summary: { slides: slides.length, total: tot('total'), vrai: tot('vrai'), faux: tot('faux'), confirmer: tot('confirmer'), nd: tot('nd') } };
}
