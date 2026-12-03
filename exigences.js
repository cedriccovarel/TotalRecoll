// TotalRecoll — export Salesforce des exigences → onglet RAPPORT du Google Sheet « Exigences » de l'Observatoire.
// Lecture du tableau (ligne d'en-têtes trouvée automatiquement : les exports Salesforce ont des lignes de titre),
// colonnes reconnues avec les mêmes intitulés que le script Exigences (Code_Exigences.gs).
export const norm = v => String(v ?? '').normalize('NFD').replace(/[̀-ͯ]/g, '').toLowerCase().replace(/[’'`´]/g, '').replace(/[^a-z0-9]+/g, ' ').trim();
export const REQ_COLS = {
  exigence: ['Exigence associée: Nom', 'Exigence associée: Exigence de référence: Intitulé', 'Intitulé', 'Nom', 'Description', 'Exigence de référence', "Code d'exigence", "Numéro d'exigence"],
  operation: ['Évaluation: Opération: Code interne'],
  evaluation: ['Évaluation: Code interne', 'Code EVA interne', 'Rubrique: Évaluation: Code interne'],
};
const find = (headers, aliases) => { const keys = headers.map(norm); for (const a of aliases) { const i = keys.indexOf(norm(a)); if (i >= 0) return i; } return -1; };
// Ligne d'en-têtes : la première (40 premières lignes) qui contient une colonne d'exigence reconnue et au moins 3 cellules.
export function detectHeader(aoa) {
  for (let i = 0; i < Math.min(40, aoa.length); i++) {
    const row = (aoa[i] || []).map(v => String(v ?? '').trim());
    if (row.filter(Boolean).length >= 3 && find(row, REQ_COLS.exigence) >= 0) return i;
  }
  return -1;
}
// Tableau à publier : colonnes à en-tête non vide ; lignes qui portent une exigence (écarte totaux et bas de page).
export function exigTable(aoa) {
  const h = detectHeader(aoa); if (h < 0) return { error: 'Aucune ligne d’en-têtes avec une colonne d’exigence reconnue (Exigence associée: Nom, Intitulé, Code d’exigence…).' };
  const raw = aoa[h].map(v => String(v ?? '').trim()), keep = raw.map((x, i) => x ? i : -1).filter(i => i >= 0);
  const header = keep.map(i => raw[i]);
  const cols = Object.fromEntries(Object.entries(REQ_COLS).map(([k, a]) => [k, find(header, a)]));
  // Une vraie ligne porte une exigence : les totaux et mentions de bas de page n'en ont pas.
  const rows = aoa.slice(h + 1).map(r => keep.map(i => r?.[i] ?? '')).filter(r => String(r[cols.exigence] ?? '').trim() !== '' && r.filter(v => String(v ?? '').trim() !== '').length >= 2);
  const count = i => i < 0 ? 0 : new Set(rows.map(r => String(r[i] ?? '').trim()).filter(Boolean)).size;
  return { headerRow: h + 1, header, rows, cols, operations: count(cols.operation), evaluations: count(cols.evaluation),
    warnings: [cols.operation < 0 ? 'Colonne « Évaluation: Opération: Code interne » absente : l’Observatoire ne pourra pas rattacher les exigences aux opérations.' : '',
      cols.evaluation < 0 ? 'Colonne « Évaluation: Code interne » absente : l’Observatoire comptera les dossiers par code d’opération.' : ''].filter(Boolean) };
}
