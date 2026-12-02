// TotalRecoll — page « Contrôle des chiffres » : Tous contrats (local) + présentation lue par le pont Google Slides.
import { rowsFromAoa, buildOperations, controlPresentation, VERDICTS, dayText, parseDay } from './controle-core.js?v=1.2.0';
import { cascade, specFromPerimeter, locate, explainNumber, narrative, sourceDate, opLine } from './trace-core.js?v=1.2.0';

const $ = id => document.getElementById(id);
const esc = v => String(v ?? '').replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const nf = n => Number(n).toLocaleString('fr-FR');
const state = { ops: null, sfName: '', report: null, show: 'all', src: null, quick: null };
const bridge = window.NEWOSB_BRIDGE.create('slides');
const URL_KEY = 'totalrecoll.controle.bridgeUrl';
try { $('bridgeUrl').value = localStorage.getItem(URL_KEY) || ''; } catch {}

/* ---------- Tous contrats ---------- */
const cellValue = c => !c ? null : c.t === 'n' && c.z && XLSX.SSF.is_date(c.z) ? XLSX.SSF.format('yyyy-mm-dd', c.v) : c.t === 'e' ? null : c.v;
function sheetAoa(ws) {
  if (!ws?.['!ref']) return [];
  const r = XLSX.utils.decode_range(ws['!ref']), out = [];
  for (let i = r.s.r; i <= r.e.r; i++) { const row = []; for (let j = r.s.c; j <= r.e.c; j++) row.push(cellValue(ws[XLSX.utils.encode_cell({ r: i, c: j })])); if (row.some(v => v != null && v !== '')) out.push(row); }
  return out;
}
async function loadSf(file) {
  $('sfStatus').textContent = 'Lecture de « ' + file.name + ' »…';
  try {
    const buf = await file.arrayBuffer();
    // Export Salesforce « .xls » = tableau HTML en ISO-8859-1 : décodé avant lecture pour garder les accents.
    const head = new TextDecoder('latin1').decode(buf.slice(0, 400));
    if (/\.(tsv|csv)$/i.test(file.name) && !/<(html|table)/i.test(head)) {
      let text = new TextDecoder('utf-8').decode(buf); if (text.includes('�')) text = new TextDecoder('windows-1252').decode(buf);
      const first = text.slice(0, text.indexOf('\n'));
      const aoa = first.includes('\t') ? text.replace(/\r/g, '').split('\n').filter(l => l.trim()).map(l => l.split('\t'))
        : sheetAoa(XLSX.read(text, { type: 'string', FS: first.split(';').length > first.split(',').length ? ';' : ',' }).Sheets.Sheet1);
      return finishSf(file, rowsFromAoa(aoa));
    }
    const book = /<(html|head|table)/i.test(head) ? XLSX.read(new TextDecoder(/charset=utf-8/i.test(head) ? 'utf-8' : 'latin1').decode(buf), { type: 'string', cellNF: true })
      : XLSX.read(buf, { type: 'array', cellNF: true });
    const name = book.SheetNames.find(n => /operations|tous contrats/i.test(n)) || book.SheetNames[0];
    finishSf(file, rowsFromAoa(sheetAoa(book.Sheets[name])));
  } catch (e) { state.ops = null; $('sfStatus').textContent = 'Fichier non lu : ' + (e.message || e); $('stepData').classList.remove('done'); ready(); }
}
// Tableau compilé envoyé par TotalRecoll (Tous contrats + ExtracTerre, mêmes valeurs que la publication dans l'Observatoire).
const channel = ('BroadcastChannel' in window) ? new BroadcastChannel('totalrecoll-controle') : null;
// Deux moyens acceptés : canal entre onglets (TotalRecoll ≥ 7789142) et message de la fenêtre qui a ouvert la page (version précédente).
channel?.addEventListener('message', e => receiveTable(e.data));
window.addEventListener('message', e => { if (e.origin === location.origin && e.source === window.opener) receiveTable(e.data); });
let tableReceived = false;
function receiveTable(d) {
  if (d?.type !== 'TR_CONTROLE_DATA') return;
  tableReceived = true;
  try {
    finishSf({ name: d.label || 'TotalRecoll' }, rowsFromAoa([d.header, ...d.rows]));
    if (state.ops) { state.sfName = 'Tableau compilé TotalRecoll (' + (d.label || '') + ')';
      const dt = sourceDate(d.label); state.src = { ...state.src, label: `tableau compilé TotalRecoll (${d.label || 'sans nom'})`, date: dt ? `export Salesforce du ${dt}` : `reçu le ${new Date(d.sentAt).toLocaleString('fr-FR')}` };
      $('sfLabel').textContent = 'Tableau compilé reçu de TotalRecoll';
      $('sfStatus').innerHTML += `<br>Source : ${esc(d.label || '')}${d.sessions ? ` · ${d.sessions} session${d.sessions > 1 ? 's' : ''} ExtracTerre` : ''}${d.level ? ` · valeurs ExtracTerre ${esc(d.level)}` : ''} · reçu à ${new Date(d.sentAt).toLocaleTimeString('fr-FR')}`;
      // Nouveau tableau reçu après un contrôle : la même présentation est recontrôlée aussitôt.
      if (state.lastPres) { rerun(); } }
  } catch (err) { $('sfStatus').textContent = 'Tableau TotalRecoll illisible : ' + (err.message || err); }
}
// Demande le tableau à un onglet TotalRecoll ouvert (il répond s'il a un tableau compilé), par les deux moyens.
function askTotalRecoll() {
  try { channel?.postMessage({ type: 'TR_CONTROLE_READY' }); } catch {}
  try { window.opener?.postMessage({ type: 'TR_CONTROLE_READY' }, location.origin); } catch {}
}
const fromTR = new URLSearchParams(location.search).get('depuis') === 'totalrecoll';
if (fromTR) $('sfLabel').textContent = 'En attente du tableau compilé de TotalRecoll…';
askTotalRecoll();
// Sans réponse : explication et bouton pour redemander (quelle que soit la façon dont la page a été ouverte).
setTimeout(() => { if (tableReceived || state.ops) return;
  $('sfLabel').textContent = 'Déposer le fichier ou cliquer pour le choisir';
  $('sfStatus').innerHTML = 'Aucun tableau reçu de TotalRecoll. Dans l’onglet TotalRecoll (rechargé avec ⌘⇧R), faire le recollement, puis cliquer sur « Contrôler une présentation ». <button type="button" class="link" id="askAgain">Redemander le tableau</button>';
  $('askAgain')?.addEventListener('click', () => { $('sfStatus').textContent = 'Demande envoyée à TotalRecoll…'; askTotalRecoll();
    setTimeout(() => { if (!tableReceived && !state.ops) $('sfStatus').textContent = 'Toujours rien : aucun onglet TotalRecoll ouvert avec un recollement fait (même navigateur, même site).'; }, 3000); });
}, 4000);
function finishSf(file, rows) {
  try {
    const ops = buildOperations(rows);
    if (!ops.length) throw new Error('aucune opération reconnue');
    state.ops = ops; state.sfName = file.name;
    const dt = sourceDate(file.name) || (file.lastModified ? `fichier du ${new Date(file.lastModified).toLocaleString('fr-FR')}` : '');
    state.src = { label: `export « ${file.name} »`, date: dt && /^\d/.test(dt) ? `du ${dt}` : dt, lines: rows.length, footer: rows.footerRows || 0 };
    fillLists(ops);
    const contracts = ops.reduce((a, o) => a + o.contracts, 0), last = Math.max(...ops.map(o => o.createdDay || 0));
    $('sfLabel').textContent = file.name;
    $('sfStatus').innerHTML = `<b>${nf(ops.length)}</b> opérations · ${nf(contracts)} contrats · ${nf(rows.length)} lignes${last ? ` · dernière création ${dayText(last)}` : ''}`;
    $('stepData').classList.add('done');
  } catch (e) { state.ops = null; $('sfStatus').textContent = 'Fichier non lu : ' + (e.message || e); $('stepData').classList.remove('done'); }
  ready();
}
const drop = $('dropSf');
drop.addEventListener('keydown', e => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); $('fileSf').click(); } });
$('fileSf').addEventListener('change', e => { const f = e.target.files[0]; if (f) loadSf(f); e.target.value = ''; });
['dragenter', 'dragover'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.add('over'); }));
['dragleave', 'drop'].forEach(t => drop.addEventListener(t, e => { e.preventDefault(); drop.classList.remove('over'); }));
drop.addEventListener('drop', e => { const f = e.dataTransfer.files[0]; if (f) loadSf(f); });

/* ---------- Onglets ---------- */
// « Retour à TotalRecoll » revient à l'onglet TotalRecoll ouvert (sans le recharger : un rechargement vide le recollement).
if (!window.name) window.name = 'totalrecoll_controle';
$('backTR').addEventListener('click', e => {
  e.preventDefault();
  const w = window.open('', 'totalrecoll_main'); if (!w) { location.href = '../'; return; }
  try { if (w.location.href === 'about:blank') w.location.replace(new URL('../', location.href).href); } catch { w.location.replace(new URL('../', location.href).href); }
  try { w.focus(); } catch {}
  // Chrome peut refuser de changer d'onglet depuis une page : on indique alors où est TotalRecoll (non rechargé).
  setTimeout(() => { if (document.hasFocus()) { const t = $('tabHint'); t.hidden = false; clearTimeout(t._h); t._h = setTimeout(() => { t.hidden = true; }, 6000); } }, 400);
});

/* ---------- Pont et lancement ---------- */
// Ce qui manque encore pour lancer le contrôle (le bouton reste cliquable et l'explique).
function missing() {
  const m = [];
  if (!state.ops) m.push('les données de référence (étape 1 : ouvrir cette page avec le bouton « Contrôler une présentation » de TotalRecoll, ou déposer le fichier Tous contrats)');
  if (!/^https:\/\/script\.google\.com\/(?:a\/macros\/[^/]+|macros)\/s\/[^/]+\/exec/.test($('bridgeUrl').value.trim())) m.push('l’adresse du pont (elle commence par https://script.google.com/ et finit par /exec)');
  if (!$('bridgeKey').value.trim()) m.push('la clé d’accès du pont');
  if (!/\/presentation\/d\/[\w-]{20,}|^[\w-]{20,}$/.test($('presUrl').value.trim())) m.push('l’adresse de la présentation (https://docs.google.com/presentation/d/…)');
  return m;
}
function ready() {
  const m = missing();
  $('run').classList.toggle('pending', m.length > 0);
  $('stepData').classList.toggle('done', !!state.ops);
  $('stepBridge').classList.toggle('done', !m.some(x => /pont/.test(x)));
  $('stepPres').classList.toggle('done', !m.some(x => /présentation \(/.test(x)));
}
// « input » et « change » : les valeurs remplies automatiquement par le navigateur ne déclenchent pas toujours « input ».
['bridgeUrl', 'bridgeKey', 'presUrl'].forEach(id => ['input', 'change', 'blur'].forEach(t => $(id).addEventListener(t, ready)));
setTimeout(ready, 800);
$('bridgeUrl').addEventListener('change', () => { try { localStorage.setItem(URL_KEY, window.NEWOSB_BRIDGE.splitUrl($('bridgeUrl').value).url); } catch {} });

$('run').addEventListener('click', async () => {
  const url = $('bridgeUrl').value.trim(), status = $('runStatus');
  const m = missing(); ready();
  if (m.length) { status.textContent = 'Il manque ' + m.join(' ; ') + '.'; status.classList.add('warn'); return; }
  status.classList.remove('warn');
  bridge.setKey($('bridgeKey').value);
  // Fenêtre du pont ouverte dans le clic (sinon bloquée par le navigateur) ; Google peut y demander une autorisation.
  const popup = bridge.preparePopup(url);
  if (!popup && bridge.popupBlocked) { status.textContent = 'Fenêtre du pont bloquée : autorise les fenêtres surgissantes pour ce site, puis relance.'; return; }
  $('run').disabled = true; status.textContent = 'Connexion au pont Google Slides…';
  try {
    const pres = await bridge.request(url, { mode: 'slides', presentation: $('presUrl').value.trim() }, 180000);
    bridge.closePopupSoon();
    status.textContent = `Présentation lue (${pres.slides.length} slides). Contrôle des chiffres…`;
    await new Promise(r => setTimeout(r, 30));
    state.lastPres = pres; rerun();
    status.textContent = '';
  } catch (e) {
    status.textContent = (e.authError ? 'Accès refusé : ' : 'Échec : ') + (e.message || e);
  } finally { $('run').disabled = false; ready(); }
});

function rerun() {
  const pres = state.lastPres, t0 = performance.now();
  state.report = controlPresentation(pres, state.ops);
  // Fiche de traçabilité par slide : cascade du même périmètre que le panel retenu, chiffres rattachés à leur marche.
  for (const sl of state.report.slides) {
    if (!sl.checks.length) continue;
    sl.trace = cascade(state.ops, specFromPerimeter(sl.perimeter, sl.panel));
    for (const c of sl.checks) c.found = c.num != null && c.num > 0 ? locate(c.num, sl.trace.steps) : [];
  }
  state.report.meta = { url: pres.url, readAt: pres.readAt, sf: state.sfName, ms: Math.round(performance.now() - t0) };
  render();
}

/* ---------- Procédure ---------- */
const dlg = $('procDlg');
$('openProc').addEventListener('click', async () => {
  dlg.showModal();
  for (const [id, file] of [['gsCode', 'Code_Controle_Slides.gs'], ['manifest', 'appsscript.json']]) {
    if ($(id).dataset.loaded) continue;
    try { $(id).textContent = await (await fetch(file + '?v=1.0.0')).text(); $(id).dataset.loaded = '1'; } catch { $(id).textContent = 'Fichier ' + file + ' introuvable à côté de cette page.'; }
  }
});
$('closeProc').addEventListener('click', () => dlg.close());
dlg.addEventListener('click', async e => {
  const id = e.target.dataset?.copy; if (!id) return;
  try { await navigator.clipboard.writeText($(id).textContent); e.target.textContent = 'Copié'; setTimeout(() => { e.target.textContent = id === 'gsCode' ? 'Copier le code' : 'Copier le manifeste'; }, 1600); } catch { e.target.textContent = 'Copie impossible : sélectionner le texte'; }
});

/* ---------- Fiche de traçabilité ---------- */
const srcText = () => { const S = state.src || {}; return `${S.label || state.sfName}${S.date ? ' ' + S.date : ''}${S.lines ? ` · ${nf(S.lines)} lignes lues${S.footer ? ` (${nf(S.footer)} ligne${S.footer > 1 ? 's' : ''} de pied de rapport ignorée${S.footer > 1 ? 's' : ''})` : ''}` : ''}`; };
function removedTable(list) {
  const L = list.slice(0, 200).map(opLine);
  return `<div class="scroll"><table class="removed"><thead><tr><th>Code interne</th><th>Contrat(s)</th><th>Opération</th><th>Statut du contrat</th><th>Avancement</th><th>Région</th></tr></thead><tbody>${L.map(o => `<tr><td>${esc(o.code || '— sans code')}</td><td>${esc(o.contrats)}</td><td>${esc(o.nom)}</td><td>${esc(o.statutContrat)}</td><td>${esc(o.avancement)}</td><td>${esc(o.region)}</td></tr>`).join('')}</tbody></table>${list.length > 200 ? `<p class="muted">… ${nf(list.length - 200)} autres (liste complète dans l’export .xlsx).</p>` : ''}</div>`;
}
function traceHtml(t, per, id, value) {
  const fpSlide = per?.fp, r = t.result;
  const fpTxt = fpSlide ? (fpSlide === r.fp ? `empreinte ${r.fp} = slide ✓ (même liste de dossiers qu’à l’export)` : `empreinte ${r.fp}, slide ${fpSlide} : liste de dossiers différente de l’export`) : `empreinte ${r.fp}`;
  const nTxt = per?.n != null ? (per.n === r.n ? ` · la slide annonce ${nf(per.n)} ✓` : ` · la slide annonce ${nf(per.n)} (écart ${r.n - per.n > 0 ? '+' : ''}${nf(r.n - per.n)})`) : '';
  return `<section class="trace" aria-label="Cascade de traçabilité">
    <p class="trace-src"><b>Source</b> : ${esc(srcText())}</p>
    <ol class="cascade">${t.steps.map((s, i) => `<li class="${s.source ? 'src' : ''}${s.skipped ? ' skip' : ''}">
      <span class="c-label">${esc(s.label)}<small>${esc(s.detail)}</small></span>
      <span class="c-delta">${s.removedN ? `−${nf(s.removedN)}` : ''}</span>
      <span class="c-n"><b>${nf(s.n)}</b> opérations<small>${nf(s.contracts)} contrats</small></span>
      ${s.removedN ? `<details class="c-list"><summary>${s.removedN > 1 ? `Voir les ${nf(s.removedN)} dossiers écartés` : 'Voir le dossier écarté'}</summary>${removedTable(s.removed)}</details>` : ''}
    </li>`).join('')}
      <li class="res"><span class="c-label">Résultat<small>${nf(r.withCode)} avec code interne + ${nf(r.withoutCode)} sans code (comptées par n° de contrat) · ${esc(fpTxt)}${esc(nTxt)}</small></span><span class="c-delta"></span><span class="c-n"><b>${nf(r.n)}</b> opérations<small>${nf(r.contracts)} contrats · ${nf(r.dwellings)} logements</small></span></li>
    </ol>
    <p class="narr">${esc(narrative(t, ''))}</p>
  </section>`;
}

/* ---------- Question rapide ---------- */
const LISTS = { dlRegion: 'region', dlDepartment: 'department', dlReferential: 'referential', dlMoa: 'moa', dlGroup: 'group' };
function fillLists(ops) {
  for (const [id, k] of Object.entries(LISTS)) { const v = [...new Set(ops.map(o => o[k]).filter(Boolean))].sort((a, b) => a.localeCompare(b, 'fr')); $(id).innerHTML = v.slice(0, 800).map(x => `<option value="${esc(x)}">`).join(''); }
}
const listVal = id => $(id).value.split(',').map(x => x.trim()).filter(Boolean);
function quickRun() {
  const st = $('qStatus');
  if (!state.ops) { st.textContent = 'Charger d’abord les données de référence (étape 1).'; st.classList.add('warn'); return; }
  st.classList.remove('warn');
  const obs = [['qRegion', 'region', 'Région'], ['qDepartment', 'department', 'Département'], ['qReferential', 'referential', 'Référentiel'], ['qYear', 'year', 'Année de création'], ['qMoa', 'moa', 'Maître d’ouvrage'], ['qGroup', 'group', 'Groupe MOA']]
    .map(([id, k, label]) => ({ k, label, values: listVal(id) })).filter(f => f.values.length);
  const lastDay = $('qLastDay').value ? parseDay($('qLastDay').value) : 0;
  const spec = { obs, slide: {}, scope: 'observatoire', lastDay };
  const t = cascade(state.ops, spec);
  const v = Number(String($('qValue').value).replace(/[\s\u00a0\u202f]/g, '').replace(',', '.'));
  const hits = Number.isFinite(v) && v > 0 ? explainNumber(v, state.ops, spec) : null;
  state.quick = { spec, t, value: Number.isFinite(v) && v > 0 ? v : null, hits, at: new Date() };
  const crit = obs.map(f => `${f.label} = ${f.values.join(', ')}`).concat(lastDay ? [`créées jusqu’au ${dayText(lastDay)}`] : []).join(' · ') || 'aucun filtre (toute la source)';
  $('empty').hidden = true; $('quickResult').hidden = false;
  $('quickResult').innerHTML = `<article class="slide-card quick-card"><header><span class="num">?</span><h3>Question rapide · ${esc(crit)}</h3><button type="button" class="btn ghost small" id="qExport">Exporter la fiche (.xlsx)</button><button type="button" class="btn ghost small" id="qClose">Fermer</button></header>
    ${hits ? `<div class="explain ${hits.length ? 'ok' : 'bad'}"><b>${nf(v)}</b> ${hits.length ? 'correspond à :' : 'ne correspond à aucune marche de la cascade, ni en comptant tous les statuts de contrat, ni en contrats, ni en logements.'}
      ${hits.length ? `<ul>${hits.map(h => `<li>${esc(h.text)} <span class="muted">— ${esc(h.scopeLabel)}</span></li>`).join('')}</ul>` : ''}</div>` : ''}
    ${traceHtml(t, null, 'q')}
  </article>`;
  $('qExport').onclick = exportQuick;
  $('qClose').onclick = () => { $('quickResult').hidden = true; state.quick = null; if (!state.report) $('empty').hidden = false; };
  st.textContent = `Retracé : ${nf(t.result.n)} opérations.`;
}
$('qRun').addEventListener('click', quickRun);
$('quick').addEventListener('keydown', e => { if (e.key === 'Enter' && e.target.tagName === 'INPUT') { e.preventDefault(); quickRun(); } });

/* ---------- Rapport ---------- */
const CLS = { vrai: 'ok', 'vrai-confirmer': 'ok', faux: 'bad', confirmer: 'warn', 'non-deduit': 'nd' };
const PANEL = { identique: ['ok', 'Panel identique'], 'identique-effectif': ['ok', 'Même effectif'], 'meme-effectif': ['warn', 'Panel modifié'], different: ['warn', 'Panel modifié'], inconnu: ['nd', 'Périmètre non imprimé'] };
function render() {
  const R = state.report; if (!R) return;
  $('empty').hidden = true; $('result').hidden = false;
  $('presTitle').textContent = R.title || 'Présentation';
  $('presMeta').textContent = `Lue le ${new Date(R.meta.readAt).toLocaleString('fr-FR')} · référence : ${R.meta.sf} (${nf(state.ops.length)} opérations) · contrôle en ${nf(R.meta.ms)} ms`;
  const S = R.summary;
  $('tally').innerHTML = [['Slides', S.slides, ''], ['Chiffres lus', S.total, ''], ['Vrais', S.vrai, 'ok'], ['Faux', S.faux, 'bad'], ['À confirmer', S.confirmer, 'warn'], ['Non déduits', S.nd, 'nd']]
    .map(([l, v, c]) => `<div class="tile ${c}"><b>${nf(v)}</b><span>${l}</span></div>`).join('');
  const problems = state.show === 'problems';
  $('slides').innerHTML = R.slides.map(s => {
    const rows = s.checks.filter(c => !problems || c.verdict === 'faux' || c.verdict === 'confirmer');
    const [pc, pl] = PANEL[s.panel.state] || PANEL.inconnu;
    const per = s.perimeter;
    const perText = per?.kind === 'ligne' ? per.raw.replace(/^Périmètre · /, '') : per?.kind === 'pied mentions' ? 'Pied de page « mentions » : ' + per.raw : 'Déduit des textes de la slide' + (per?.notes?.length ? ' : ' + per.notes.join(' ; ') : ' (aucun indice : tout le fichier)');
    const sm = s.summary;
    return `<article class="slide-card${sm.faux ? ' has-bad' : ''}">
      <header><span class="num">${s.index}</span><h3>${esc(s.title || 'Slide sans titre')}</h3>
        <span class="counts">${sm.total ? `<i class="ok">${sm.vrai} vrais</i><i class="bad">${sm.faux} faux</i><i class="warn">${sm.confirmer} à confirmer</i><i class="nd">${sm.nd} non déduits</i>` : '<i class="nd">aucun chiffre</i>'}</span></header>
      ${!sm.total ? '' : `<p class="perim"><span class="badge ${pc}">${pl}</span> ${esc(s.panel.text)}<br><span class="muted">Périmètre imprimé : ${esc(perText)} · recalculé ${esc(s.panel.label)}</span></p>`}
      ${s.trace ? traceHtml(s.trace, s.perimeter, `s${s.index}`) : ''}
      ${rows.length ? `<div class="scroll"><table><thead><tr><th>Chiffre</th><th>Contexte sur la slide</th><th>Retrouvé dans la cascade</th><th>Verdict</th><th>Interprétation recalculée</th><th class="r">Valeur recalculée</th><th class="r">Écart</th><th>Remarque</th></tr></thead><tbody>
        ${rows.map(c => `<tr><td class="r strong">${esc(c.valeur)}</td><td>${esc(c.contexte)}<br><span class="muted">${esc(c.ou)}</span></td><td>${c.found?.length ? c.found.map(h => `<span class="found">✓ ${esc(h.text)}</span>`).join('<br>') : '<span class="muted">—</span>'}</td><td><span class="badge ${CLS[c.verdict]}">${esc(VERDICTS[c.verdict])}</span></td><td>${esc(c.interpretation || '—')}</td><td class="r">${esc(c.recalcule || '—')}</td><td class="r">${esc(c.ecart || '')}</td><td>${esc(c.note)}</td></tr>`).join('')}
      </tbody></table></div>` : `<p class="muted none">${problems && sm.total ? 'Aucun chiffre faux ou à confirmer.' : ''}</p>`}
    </article>`;
  }).join('');
}
document.querySelector('.filters').addEventListener('click', e => {
  const b = e.target.closest('[data-show]'); if (!b) return;
  state.show = b.dataset.show; document.querySelectorAll('[data-show]').forEach(x => x.setAttribute('aria-pressed', String(x === b))); render();
});

function appendTraceSheets(wb, traces) {
  const steps = [], removed = [];
  for (const [who, t] of traces) {
    t.steps.forEach((s, i) => steps.push({ Fiche: who, Marche: i, Filtre: s.label, Nature: s.detail, 'Écartés': s.removedN || '', Opérations: s.n, Contrats: s.contracts, Logements: s.dwellings }));
    steps.push({ Fiche: who, Marche: 'résultat', Filtre: narrative(t, ''), Nature: `empreinte ${t.result.fp}`, Opérations: t.result.n, Contrats: t.result.contracts, Logements: t.result.dwellings });
    t.steps.forEach(s => s.removed.forEach(o => { const l = opLine(o); removed.push({ Fiche: who, 'Écarté à la marche': s.label, 'Code interne': l.code, 'Contrat(s)': l.contrats, Opération: l.nom, 'Statut du contrat': l.statutContrat, Avancement: l.avancement, Région: l.region, Référentiel: l.referentiel, Année: l.annee }); }));
  }
  const src = [{ Source: srcText(), 'Fiche générée le': new Date().toLocaleString('fr-FR') }];
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(src), 'Source');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(steps), 'Cascades');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(removed.length ? removed : [{ Info: 'Aucun dossier écarté' }]), 'Dossiers écartés');
}
function exportQuick() {
  const Q = state.quick; if (!Q) return false;
  const wb = XLSX.utils.book_new();
  if (Q.hits) XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(Q.hits.length ? Q.hits.map(h => ({ 'Chiffre': Q.value, 'Correspond à': h.text, 'Règle de statut': h.scopeLabel })) : [{ Chiffre: Q.value, 'Correspond à': 'aucune marche' }]), 'Chiffre expliqué');
  appendTraceSheets(wb, [['Question rapide', Q.t]]);
  XLSX.writeFile(wb, `Tracabilite_question_${new Date().toISOString().slice(0, 10)}.xlsx`); return true;
}
$('exportXlsx').addEventListener('click', () => {
  const R = state.report; if (!R) return;
  const wb = XLSX.utils.book_new();
  const synth = R.slides.map(s => ({ Slide: s.index, Titre: s.title, Panel: s.panel.text, 'Périmètre lu': s.perimeter?.raw || 'déduit', 'Chiffres lus': s.summary.total, Vrais: s.summary.vrai, Faux: s.summary.faux, 'À confirmer': s.summary.confirmer, 'Non déduits': s.summary.nd }));
  const detail = R.slides.flatMap(s => s.checks.map(c => ({ Slide: s.index, Titre: s.title, Chiffre: c.valeur, Contexte: c.contexte, Position: c.ou, 'Retrouvé dans la cascade': (c.found || []).map(h => h.text).join(' ; '), Verdict: VERDICTS[c.verdict], Interprétation: c.interpretation, 'Valeur recalculée': c.recalcule, Écart: c.ecart, Remarque: c.note })));
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(synth), 'Synthèse');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.json_to_sheet(detail), 'Chiffres');
  appendTraceSheets(wb, R.slides.filter(s => s.trace).map(s => [`Slide ${s.index}`, s.trace]));
  const day = new Date().toISOString().slice(0, 10);
  XLSX.writeFile(wb, `Controle_chiffres_${(R.title || 'presentation').replace(/[^\w-]+/g, '_').slice(0, 40)}_${day}.xlsx`);
});

ready();
// Banc de test local uniquement : injecter une présentation sans passer par Google.
if (/^(127\.0\.0\.1|localhost)$/.test(location.hostname)) window.__controleQA = { state, run: pres => { state.lastPres = { readAt: new Date().toISOString(), ...pres }; rerun(); } };
