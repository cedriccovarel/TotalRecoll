/**
 * TotalRecoll — Contrôle des chiffres — pont Google Slides (version 1.0.0)
 *
 * Lit une présentation Google Slides (textes, tableaux, positions, notes) et la transmet
 * à la page « Contrôle des chiffres » de TotalRecoll. Le script ne lit QUE la présentation
 * demandée, en lecture seule ; il n'écrit rien et ne garde rien.
 *
 * Sécurité (même principe que le pont de l'Observatoire) :
 * - clé d'accès gardée dans les propriétés du script (TR_SLIDES_KEY), vérifiée côté serveur à chaque lecture ;
 * - le pont ne répond qu'aux sites déclarés dans TR_ALLOWED_ORIGINS (origine seule, sans chemin) ;
 * - aucune lecture directe par URL : tout passe par la fenêtre du pont et le jeton de communication.
 *
 * Installation : voir la procédure affichée dans TotalRecoll (Contrôle des chiffres → Pont Google Slides).
 */
var TR_SLIDES_CONFIG = {
  VERSION: '1.0.0',
  KEY_PROPERTY: 'TR_SLIDES_KEY',
  ORIGINS_PROPERTY: 'TR_ALLOWED_ORIGINS',
  DEFAULT_ORIGIN: 'https://cedriccovarel.github.io'
};

/** À lancer une fois depuis l'éditeur (bouton Exécuter) : crée la clé et l'origine autorisée, puis affiche la clé dans le journal. */
function configurer() {
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty(TR_SLIDES_CONFIG.KEY_PROPERTY);
  if (!key) { key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8); props.setProperty(TR_SLIDES_CONFIG.KEY_PROPERTY, key); }
  if (!props.getProperty(TR_SLIDES_CONFIG.ORIGINS_PROPERTY)) props.setProperty(TR_SLIDES_CONFIG.ORIGINS_PROPERTY, TR_SLIDES_CONFIG.DEFAULT_ORIGIN);
  Logger.log('Clé d\'accès à coller dans TotalRecoll : ' + key);
  Logger.log('Sites autorisés : ' + props.getProperty(TR_SLIDES_CONFIG.ORIGINS_PROPERTY));
}

function doGet(e) {
  var params = (e && e.parameter) || {};
  if (String(params.bridge || '') === '1') return trBridgeHtml_(params);
  return ContentService.createTextOutput(JSON.stringify({ ok: true, service: 'TOTALRECOLL SLIDES', version: TR_SLIDES_CONFIG.VERSION, protected: true }))
    .setMimeType(ContentService.MimeType.JSON);
}

function trAllowedOrigins_() {
  var raw = String(PropertiesService.getScriptProperties().getProperty(TR_SLIDES_CONFIG.ORIGINS_PROPERTY) || '');
  return raw.split(/[\s,;]+/).map(function (s) { return s.trim().replace(/\/+$/, ''); }).filter(function (s) { return /^https:\/\/[^\/]+$/.test(s); });
}

/** Appelée par google.script.run depuis la fenêtre du pont. */
function trBridgeRequest(params) {
  try {
    var input = params || {};
    var expected = String(PropertiesService.getScriptProperties().getProperty(TR_SLIDES_CONFIG.KEY_PROPERTY) || '');
    if (!expected) return { ok: false, authError: true, error: 'Clé non configurée : lance la fonction « configurer » dans l\'éditeur Apps Script.' };
    if (String(input.key || '') !== expected) return { ok: false, authError: true, error: 'Clé d\'accès refusée par le script.' };
    var mode = String(input.mode || '');
    if (mode === 'ping') return { ok: true, service: 'TOTALRECOLL SLIDES', version: TR_SLIDES_CONFIG.VERSION };
    if (mode === 'slides') return trReadPresentation_(String(input.presentation || ''));
    return { ok: false, error: 'Demande inconnue : ' + mode };
  } catch (err) {
    return { ok: false, error: String(err && err.message ? err.message : err) };
  }
}

function trPresentationId_(raw) {
  var m = String(raw || '').match(/\/presentation\/d\/([A-Za-z0-9_-]{20,})/);
  if (m) return m[1];
  if (/^[A-Za-z0-9_-]{20,}$/.test(String(raw || '').trim())) return String(raw).trim();
  throw new Error('Adresse de présentation Google Slides non reconnue.');
}

function trReadPresentation_(raw) {
  var started = Date.now();
  var pres = SlidesApp.openById(trPresentationId_(raw));
  var slides = pres.getSlides().map(function (slide, i) {
    var elements = [];
    slide.getPageElements().forEach(function (el) { trCollect_(el, elements, 0); });
    var notes = '';
    try { notes = slide.getNotesPage().getSpeakerNotesShape().getText().asString(); } catch (e) {}
    return { index: i + 1, id: slide.getObjectId(), skipped: slide.isSkipped ? slide.isSkipped() : false, elements: elements, notes: notes };
  });
  return {
    ok: true, service: 'TOTALRECOLL SLIDES', version: TR_SLIDES_CONFIG.VERSION,
    id: pres.getId(), title: pres.getName(), url: pres.getUrl(),
    pageWidth: pres.getPageWidth(), pageHeight: pres.getPageHeight(),
    slides: slides, readAt: new Date().toISOString(), durationMs: Date.now() - started
  };
}

// Textes et tableaux de chaque élément (groupes parcourus) ; positions en points, pour relier un chiffre à son libellé.
function trCollect_(el, out, depth) {
  var type = el.getPageElementType();
  var box = { x: trNum_(el.getLeft()), y: trNum_(el.getTop()), w: trNum_(el.getWidth()), h: trNum_(el.getHeight()) };
  if (type === SlidesApp.PageElementType.GROUP && depth < 8) {
    el.asGroup().getChildren().forEach(function (c) { trCollect_(c, out, depth + 1); });
    return;
  }
  if (type === SlidesApp.PageElementType.SHAPE) {
    var t = '';
    try { t = el.asShape().getText().asString(); } catch (e) {}
    t = t.replace(/\n$/, '');
    if (t.trim()) out.push({ kind: 'text', id: el.getObjectId(), name: trTitle_(el), x: box.x, y: box.y, w: box.w, h: box.h, text: t });
    return;
  }
  if (type === SlidesApp.PageElementType.TABLE) {
    var tb = el.asTable(), rows = [];
    for (var r = 0; r < tb.getNumRows(); r++) {
      var row = [];
      for (var c = 0; c < tb.getNumColumns(); c++) {
        var v = '';
        try { v = tb.getCell(r, c).getText().asString().replace(/\n$/, ''); } catch (e) {}
        row.push(v);
      }
      rows.push(row);
    }
    out.push({ kind: 'table', id: el.getObjectId(), name: trTitle_(el), x: box.x, y: box.y, w: box.w, h: box.h, rows: rows });
  }
}
function trTitle_(el) { try { return String(el.getTitle() || el.getDescription() || ''); } catch (e) { return ''; } }
function trNum_(v) { return Math.round(Number(v || 0) * 10) / 10; }

function trBridgeHtml_(params) {
  var interactive = String(params.interactive || '') === '1';
  var token = String(params.bridgeToken || '').replace(/[^A-Za-z0-9_-]/g, '').slice(0, 120);
  var allowed = JSON.stringify(trAllowedOrigins_()).replace(/</g, '\\u003c');
  var html = '<!doctype html><html><head><meta charset="utf-8"><meta name="robots" content="noindex,nofollow">'
    + '<style>body{margin:0;font-family:Arial,Helvetica,sans-serif;background:#f3f7f5;color:#173b3f}.c{display:' + (interactive ? 'block' : 'none') + ';max-width:460px;margin:60px auto;background:#fff;border:1px solid #d6e2dd;border-radius:14px;padding:24px}.t{font-weight:800;font-size:19px;margin-bottom:8px}.s{font-size:14px;color:#52666b}</style></head>'
    + '<body><div class="c"><div class="t">TotalRecoll · pont Google Slides</div><div class="s" id="s">Connexion…</div></div><script>(function(){'
    + 'var TOKEN=' + JSON.stringify(token) + ',ALLOWED=' + allowed + ',V=' + JSON.stringify(TR_SLIDES_CONFIG.VERSION) + ',PEER=null,PO="";'
    + 'function st(t){var e=document.getElementById("s");if(e)e.textContent=t;}'
    + 'function send(w,p,o){try{if(w&&w!==window&&o)w.postMessage(p,o);}catch(e){}}'
    + 'function ready(w){for(var i=0;i<ALLOWED.length;i++)send(w,{type:"NEWOSB_BRIDGE_READY",version:V,token:TOKEN},ALLOWED[i]);}'
    + 'function hello(){if(PEER)return;try{ready(window.opener);}catch(e){}try{ready(window.top&&window.top.opener);}catch(e){}try{if(window.top!==window)ready(window.top);}catch(e){}}'
    + 'window.addEventListener("message",function(ev){var m=ev.data||{};if(!TOKEN||m.token!==TOKEN)return;'
    + 'if(ALLOWED.indexOf(ev.origin)<0){var r=ALLOWED.length?"Site non autorisé par le script : "+ev.origin+". Ajoute-le dans la propriété TR_ALLOWED_ORIGINS.":"Propriété TR_ALLOWED_ORIGINS non configurée : lance « configurer ».";st(r);'
    + 'if(m.type==="NEWOSB_BRIDGE_REQUEST"&&m.id)send(ev.source,{type:"NEWOSB_BRIDGE_RESPONSE",id:m.id,error:r,token:TOKEN},ev.origin);else if(m.type==="NEWOSB_BRIDGE_HELLO")send(ev.source,{type:"NEWOSB_BRIDGE_READY",version:V,token:TOKEN,refused:true,error:r},ev.origin);return;}'
    + 'if(!PEER){PEER=ev.source;PO=ev.origin;}if(ev.source!==PEER||ev.origin!==PO)return;'
    + 'if(m.type==="NEWOSB_BRIDGE_HELLO"){send(PEER,{type:"NEWOSB_BRIDGE_READY",version:V,token:TOKEN},PO);return;}'
    + 'if(m.type==="NEWOSB_BRIDGE_CLOSE"){try{window.close();}catch(e){}return;}'
    + 'if(m.type!=="NEWOSB_BRIDGE_REQUEST"||!m.id)return;st("Lecture de la présentation…");'
    + 'google.script.run.withSuccessHandler(function(p){st(p&&p.ok?"Présentation transmise à TotalRecoll.":"Refus : "+(p&&p.error||""));send(PEER,{type:"NEWOSB_BRIDGE_RESPONSE",id:m.id,payload:p,token:TOKEN},PO);})'
    + '.withFailureHandler(function(e){var t=String(e&&e.message?e.message:e);st("Erreur : "+t);send(PEER,{type:"NEWOSB_BRIDGE_RESPONSE",id:m.id,error:t,token:TOKEN},PO);})'
    + '.trBridgeRequest(m.params||{});});'
    + 'hello();setInterval(hello,700);'
    + '})();</script></body></html>';
  return HtmlService.createHtmlOutput(html).setTitle('TotalRecoll · pont Google Slides').setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}
