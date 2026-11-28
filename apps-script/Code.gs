/**
 * DS-160 forms, kept in this Google Sheet.
 *
 * - Menu DS-160 > Start a new form: type the names, get a link to share.
 * - The Forms tab is the dashboard: one row per form, with its link and progress.
 * - The Answers tab has each person's answers as plain text, updated as they type.
 *
 * Deploy > Manage deployments > Web app, Execute as: Me, Who has access: Anyone.
 * Someone with a form's link can open and change only that form. Without a link, nothing can be read or written.
 */
const FORM_URL = 'https://mformanas.github.io/ds160-form/';
const FORMS = 'Forms';
const ANSWERS = 'Answers';
const FH = ['Form #', 'Created', 'People', 'Language', 'Link to share', 'Last saved', 'Progress', 'Pages to fill later', 'Key', 'Data', 'Data 2', 'Data 3', 'Data 4', 'Data 5'];
const AH = ['Form #', 'Person', 'Name', 'Role', 'Last saved', 'Progress', 'Pages to fill later', 'Answers'];
const KEY_COL = 9, DATA_COL = 10, NCHUNK = 5, CHUNK = 45000;
const ROLES = ['Mother', 'Father', 'Self', 'Husband or wife', 'Other'];
const LANGS = { '': 'English only', hi: 'Hindi', pa: 'Punjabi', bn: 'Bengali', mr: 'Marathi', gu: 'Gujarati', ta: 'Tamil', te: 'Telugu', kn: 'Kannada', ml: 'Malayalam' };

/* ------------------------------------------------------------ menu and dashboard */
function onOpen() {
  SpreadsheetApp.getUi().createMenu('DS-160')
    .addItem('Start a new form', 'showNewForm')
    .addItem('Open the dashboard', 'openDashboard')
    .addToUi();
}
function setup() { formsSheet(); answersSheet(); openDashboard(); }
function openDashboard() { SpreadsheetApp.getActiveSpreadsheet().setActiveSheet(formsSheet()); }
function showNewForm() {
  const html = HtmlService.createHtmlOutput(DIALOG).setWidth(480).setHeight(600);
  SpreadsheetApp.getUi().showModalDialog(html, 'Start a new DS-160 form');
}
function formsSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(FORMS);
  if (!sh) {
    sh = ss.insertSheet(FORMS, 0);
    sh.getRange(1, 1, 1, FH.length).setValues([FH]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(3, 220); sh.setColumnWidth(5, 380); sh.setColumnWidth(7, 220); sh.setColumnWidth(8, 300);
    sh.getRange('B:B').setNumberFormat('d mmm yyyy, h:mm am/pm');
    sh.getRange('F:F').setNumberFormat('d mmm yyyy, h:mm am/pm');
    sh.getRange('C:H').setWrap(true).setVerticalAlignment('top');
    sh.hideColumns(KEY_COL, 1 + NCHUNK);
  }
  return sh;
}
function answersSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ANSWERS);
  if (!sh) {
    sh = ss.insertSheet(ANSWERS, 1);
    sh.getRange(1, 1, 1, AH.length).setValues([AH]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.setColumnWidth(7, 260); sh.setColumnWidth(8, 600);
    sh.getRange('E:E').setNumberFormat('d mmm yyyy, h:mm am/pm');
    sh.getRange('A:H').setVerticalAlignment('top');
  }
  return sh;
}

/* Called by the dialog. Makes the row and returns the link. */
function createForm(input) {
  input = input || {};
  const people = (Array.isArray(input.people) ? input.people : []).slice(0, 3)
    .map(function (p) { return { name: clip(p && p.name, 60).trim(), role: ROLES.indexOf(p && p.role) >= 0 ? p.role : 'Other' }; })
    .filter(function (p) { return p.name; });
  if (people.length < 1) throw new Error('Type at least one name.');
  const lang = Object.prototype.hasOwnProperty.call(LANGS, input.lang) ? input.lang : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = formsSheet();
    const last = sh.getLastRow();
    let n = 1;
    if (last > 1) sh.getRange(2, 1, last - 1, 1).getValues().forEach(function (r) { if (Number(r[0]) >= n) n = Number(r[0]) + 1; });
    const key = newKey();
    const link = FORM_URL + '#t=' + key;
    const data = { v: 1, people: people, lang: lang, answers: people.map(function () { return {}; }), later: people.map(function () { return {}; }) };
    const row = [n, new Date(), safe(people.map(function (p) { return p.name + ' (' + p.role + ')'; }).join('\n'), 500), LANGS[lang], link, '',
      people.map(function (p) { return p.name + ': not started'; }).join('\n'), '', key].concat(chunks(data));
    sh.appendRow(row);
    return { n: n, link: link };
  } finally {
    lock.releaseLock();
  }
}
function newKey() { return (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').slice(0, 40); }

/* ------------------------------------------------------------ web app for the form */
function doPost(e) {
  let body;
  try { body = JSON.parse(e && e.postData ? e.postData.contents : '{}'); } catch (x) { return reply({ ok: false }); }
  if (!body || typeof body.token !== 'string' || !/^[A-Za-z0-9]{24,64}$/.test(body.token)) return reply({ ok: false, error: 'token' });
  const lock = LockService.getScriptLock();
  lock.waitLock(25000);
  try {
    const sh = formsSheet();
    const row = findRow(sh, body.token);
    if (!row) return reply({ ok: false, error: 'token' });
    const data = readData(sh, row);
    if (body.action === 'load') {
      return reply({ ok: true, form: { people: data.people, lang: data.lang, answers: data.answers, later: data.later } });
    }
    if (body.action !== 'save') return reply({ ok: false });
    (Array.isArray(body.patches) ? body.patches : []).slice(0, 3).forEach(function (p) {
      const i = Number(p && p.app);
      if (!(i >= 0 && i < data.people.length)) return;
      const set = p.set && typeof p.set === 'object' ? p.set : {};
      Object.keys(set).slice(0, 400).forEach(function (k) {
        if (!/^[A-Za-z0-9]{1,40}$/.test(k)) return;
        const v = cleanValue(set[k]);
        if (v !== undefined) data.answers[i][k] = v;
      });
      const later = p.later && typeof p.later === 'object' ? p.later : {};
      Object.keys(later).slice(0, 100).forEach(function (k) {
        if (!/^[A-Za-z0-9]{1,40}$/.test(k)) return;
        if (later[k] === true) data.later[i][k] = true; else delete data.later[i][k];
      });
    });
    if (JSON.stringify(data).length > CHUNK * NCHUNK - 100) return reply({ ok: false, error: 'size' });
    sh.getRange(row, DATA_COL, 1, NCHUNK).setValues([chunks(data)]);

    // Dashboard and readable answers, from the form's own summary.
    const sum = Array.isArray(body.summary) ? body.summary : [];
    const now = new Date();
    const prog = data.people.map(function (p, i) { return p.name + ': ' + pages(sum[i]); }).join('\n');
    const lat = data.people.map(function (p, i) { const l = laterOf(sum[i]); return l ? p.name + ': ' + l : ''; }).filter(String).join('\n');
    sh.getRange(row, 6, 1, 3).setValues([[now, safe(prog, 2000), safe(lat, 5000)]]);
    const n = sh.getRange(row, 1).getValue();
    const ash = answersSheet();
    const ids = ash.getLastRow() > 1 ? ash.getRange(2, 1, ash.getLastRow() - 1, 2).getValues() : [];
    data.people.forEach(function (p, i) {
      const s = sum[i];
      if (!s || typeof s !== 'object') return;
      const r = [n, i + 1, safe(p.name, 200), safe(p.role, 50), now, pages(s), safe((Array.isArray(s.later) ? s.later.slice(0, 60).map(function (x) { return clip(x, 100); }) : []).join('\n'), 5000), safe(s.text, 45000)];
      const at = ids.findIndex(function (x) { return String(x[0]) === String(n) && Number(x[1]) === i + 1; });
      if (at >= 0) ash.getRange(at + 2, 1, 1, r.length).setValues([r]);
      else ash.appendRow(r);
    });
    return reply({ ok: true });
  } catch (err) {
    return reply({ ok: false });
  } finally {
    lock.releaseLock();
  }
}

// Opening the address in a browser shows nothing from the Sheet.
function doGet() { return reply({ ok: true }); }

/* ------------------------------------------------------------ helpers */
function findRow(sh, key) {
  const last = sh.getLastRow();
  if (last < 2) return 0;
  const keys = sh.getRange(2, KEY_COL, last - 1, 1).getValues();
  for (let i = 0; i < keys.length; i++) if (keys[i][0] === key) return i + 2;
  return 0;
}
// Data is split over a few cells. Each piece starts with "D:" so the Sheet never reads it as a number or formula.
function chunks(data) {
  const s = JSON.stringify(data), out = [];
  for (let i = 0; i < NCHUNK; i++) { const part = s.slice(i * CHUNK, (i + 1) * CHUNK); out.push(part ? 'D:' + part : ''); }
  return out;
}
function readData(sh, row) {
  const s = sh.getRange(row, DATA_COL, 1, NCHUNK).getValues()[0].map(function (v) { v = String(v || ''); return v.indexOf('D:') === 0 ? v.slice(2) : ''; }).join('');
  const d = JSON.parse(s);
  d.people = Array.isArray(d.people) ? d.people : [];
  d.answers = d.people.map(function (_, i) { return d.answers && d.answers[i] && typeof d.answers[i] === 'object' ? d.answers[i] : {}; });
  d.later = d.people.map(function (_, i) { return d.later && d.later[i] && typeof d.later[i] === 'object' ? d.later[i] : {}; });
  return d;
}
// Answers are short text, or a list of small text records.
function cleanValue(v) {
  if (v == null) return '';
  if (typeof v === 'string') return clip(v, 3000);
  if (Array.isArray(v)) {
    return v.slice(0, 10).map(function (it) {
      const o = {};
      if (it && typeof it === 'object' && !Array.isArray(it)) Object.keys(it).slice(0, 30).forEach(function (k) {
        if (/^[A-Za-z0-9]{1,40}$/.test(k) && typeof it[k] === 'string') o[k] = clip(it[k], 3000);
      });
      return o;
    });
  }
  return undefined;
}
function pages(s) {
  if (!s || typeof s !== 'object') return '';
  const d = Math.max(0, Math.floor(Number(s.done) || 0)), t = Math.max(0, Math.floor(Number(s.total) || 0));
  return d + ' of ' + t + ' pages done';
}
function laterOf(s) {
  if (!s || !Array.isArray(s.later)) return '';
  return s.later.slice(0, 60).map(function (x) { return clip(x, 100); }).join(', ');
}
function clip(v, max) { const s = v == null ? '' : String(v); return s.length > max ? s.slice(0, max) : s; }
// Plain text only: anything that starts like a formula is stored as text.
function safe(v, max) { const s = clip(v, max); return /^[=+\-@]/.test(s) ? "'" + s : s; }
function reply(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

/* ------------------------------------------------------------ the "Start a new form" dialog */
const DIALOG = '<!doctype html><html><head><base target="_top"><meta charset="utf-8"><style>' +
  'body{font:15px Arial,sans-serif;color:#14213D;margin:0;padding:4px 2px}' +
  'h3{margin:14px 0 6px;font-size:15px}.row{display:flex;gap:8px;margin-bottom:8px}' +
  'input,select{font:inherit;padding:8px;border:1px solid #CDD4E2;border-radius:6px;box-sizing:border-box}' +
  '.row input{flex:1.4;min-width:0}.row select{flex:1}button{font:inherit;font-weight:bold;padding:10px 16px;border-radius:6px;border:1px solid #1D3A6E;background:#1D3A6E;color:#fff;cursor:pointer}' +
  'button.ghost{background:#fff;color:#1D3A6E}p{margin:6px 0;color:#55607A}#err{color:#b3261e}#out{display:none}#link{width:100%;margin:8px 0}' +
  '.acts{display:flex;gap:8px;margin-top:6px}</style></head><body>' +
  '<div id="make"><p>Type the name of each person applying. They will see their own name at the top of the form.</p>' +
  '<h3>People</h3>' +
  [0, 1, 2].map(function (i) {
    return '<div class="row"><input id="n' + i + '" maxlength="60" placeholder="' + (i === 0 ? 'Name' : 'Name (leave empty if none)') + '">' +
      '<select id="r' + i + '">' + ROLES.map(function (r, j) { return '<option' + ((i === 0 && j === 0) || (i === 1 && j === 1) || (i === 2 && j === 4) ? ' selected' : '') + '>' + r + '</option>'; }).join('') + '</select></div>';
  }).join('') +
  '<h3>Language shown under the English</h3><select id="lang" style="width:100%">' +
  Object.keys(LANGS).map(function (k) { return '<option value="' + k + '"' + (k === 'hi' ? ' selected' : '') + '>' + LANGS[k] + '</option>'; }).join('') +
  '</select><p>Each phone can change the language later.</p><p id="err"></p><div class="acts"><button id="go">Create form</button><button class="ghost" onclick="google.script.host.close()">Cancel</button></div></div>' +
  '<div id="out"><h3 id="title">Form created</h3><p>Send this link to your parents. Anyone with the link can open and change this form, so share it only with them.</p>' +
  '<input id="link" readonly onclick="this.select()"><div class="acts"><button id="copy">Copy link</button><a id="open" target="_blank" rel="noopener"><button class="ghost" type="button">Open the form</button></a></div>' +
  '<p id="cst"></p><p>The link is also in the Forms tab, with each form\'s progress.</p><div class="acts"><button class="ghost" onclick="google.script.host.close()">Close</button></div></div>' +
  '<script>' +
  'var $=function(i){return document.getElementById(i)};' +
  '$("go").onclick=function(){var p=[];for(var i=0;i<3;i++){var n=$("n"+i).value.trim();if(n)p.push({name:n,role:$("r"+i).value});}' +
  'if(!p.length){$("err").textContent="Type at least one name.";return;}$("go").disabled=true;$("err").textContent="Creating...";' +
  'google.script.run.withSuccessHandler(function(r){$("make").style.display="none";$("out").style.display="block";$("title").textContent="Form "+r.n+" created";$("link").value=r.link;$("open").href=r.link;$("link").select();})' +
  '.withFailureHandler(function(e){$("go").disabled=false;$("err").textContent=(e&&e.message)||"Something went wrong. Try again.";}).createForm({people:p,lang:$("lang").value});};' +
  '$("copy").onclick=function(){var l=$("link");l.select();var ok=false;try{ok=document.execCommand("copy");}catch(e){}' +
  'if(navigator.clipboard){navigator.clipboard.writeText(l.value).then(function(){$("cst").textContent="Copied.";},function(){$("cst").textContent=ok?"Copied.":"Press Ctrl+C (or Cmd+C) to copy.";});}else{$("cst").textContent=ok?"Copied.":"Press Ctrl+C (or Cmd+C) to copy.";}};' +
  '</scr' + 'ipt></body></html>';
