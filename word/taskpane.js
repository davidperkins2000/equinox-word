/*
 * Eureka IP – Equinox for Word: the task pane (feature 8.4.7)
 *
 * Talks to the Equinox Apps Script web app (Word.gs, features 8.4.1–8.4.6) with POST text/plain JSON
 * { token, action, … }. The contract is in project doc claude/equinox-word-api.md.
 *
 * The web app address and token are typed into Settings once and kept in this Mac's Word storage
 * (localStorage for this add-in). Nothing secret is in this file, so it can be hosted publicly.
 *
 * Documents are edited in the matters' Google Drive folders (Google Drive for desktop), so the document's
 * path tells the web app which matter it is. Nothing is deleted or overwritten in Equinox or Drive.
 */
'use strict';
const PANE_VERSION = 'w0.13.4';
// File to Equinox's "Also file to" list (family / linked IP, 3.10): kept, but not shown for now (as in Studio's
// export window). Set to true to bring it back.
const SHOW_ALSO_FILE_TO = false;

const KEY = { url: 'eqxw.url', token: 'eqxw.token', img: 'eqxw.img', auto: 'eqxw.auto', pending: 'eqxw.pending', drive: 'eqxw.drive' };
const store = {
  get: function (k) { try { return localStorage.getItem(k) || ''; } catch (e) { return ''; } },
  set: function (k, v) { try { localStorage.setItem(k, v); } catch (e) { /* storage blocked: kept for this session only */ } mem[k] = v; }
};
const mem = {};
const val = function (k) { return store.get(k) || mem[k] || ''; };

const $ = function (id) { return document.getElementById(id); };
const esc = function (t) { return String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;'); };
const state = { doc: { name: '', path: '' }, codes: [], matters: [], code: '', matter: null, docs: null,
                letter: null, templates: null, recipient: '', intent: '' };

// ---------- the web app ----------
async function call(action, data) {
  const url = val(KEY.url).trim(), token = val(KEY.token).trim();
  if (!url || !token) { openSettings('Type the web app address and token first.'); throw new Error('Settings needed'); }
  let res;
  try {
    res = await fetch(url, { method: 'POST', redirect: 'follow',
      headers: { 'Content-Type': 'text/plain;charset=utf-8' },   // a JSON type would trigger a pre-flight Apps Script can't answer
      body: JSON.stringify(Object.assign({ token: token, action: action }, data || {})) });
  } catch (e) {
    throw new Error('Could not reach the Equinox web app. Check the address in Settings and the internet connection.');
  }
  const text = await res.text();
  let out;
  try { out = JSON.parse(text); } catch (e) {
    throw new Error(res.ok
      ? 'The address answered, but not as Equinox. Check it ends in /exec and the deployment\'s access is "Anyone".'
      : 'The web app answered ' + res.status + '.');
  }
  if (out.version) $('ver').textContent = PANE_VERSION + ' · script ' + out.version;
  if (!out.ok) {
    if (out.error === 'not authorised') openSettings('The token was refused. Copy it again from step24_wordSetup\'s log.');
    throw new Error(out.error || 'failed');
  }
  return out;
}

// ---------- small helpers ----------
function say(el, text, kind) { el.className = (el.className.replace(/\b(bad|good)\b/g, '').trim() + ' ' + (kind || '')).trim(); el.textContent = text || ''; }
async function busy(btn, fn) {
  btn.disabled = true; btn.classList.add('busy');
  try { return await fn(); } finally { btn.disabled = false; btn.classList.remove('busy'); }
}
function openLink(url) {
  if (!url) return;
  try { if (Office.context.ui && Office.context.ui.openBrowserWindow) { Office.context.ui.openBrowserWindow(url); return; } } catch (e) { /* fall through */ }
  window.open(url, '_blank');
}
function linkHtml(n) { return !n ? '' : n.url ? '<a data-href="' + esc(n.url) + '">' + esc(n.text) + '</a>' : esc(n.text); }
function size(b) { return !b ? '' : b < 1024 ? b + ' B' : b < 1048576 ? Math.round(b / 1024) + ' KB' : (b / 1048576).toFixed(1) + ' MB'; }

// The open document's name and path. On the Mac this is a file path (Google Drive for desktop puts the
// matters' folders under ~/Library/CloudStorage/GoogleDrive-…); a document not yet saved has none.
function docInfo() {
  let u = '';
  try { u = (Office.context.document && Office.context.document.url) || ''; } catch (e) { u = ''; }
  try { if (/^file:/i.test(u)) u = decodeURIComponent(u.replace(/^file:\/\/(localhost)?/i, '')); else if (/%[0-9a-f]{2}/i.test(u)) u = decodeURIComponent(u); } catch (e) { /* keep as is */ }
  const name = u.split(/[\\/]/).filter(Boolean).pop() || '';
  return { name: name, path: u };
}

// ---------- settings ----------
function openSettings(why) {
  $('setUrl').value = val(KEY.url); $('setToken').value = val(KEY.token); $('setImg').checked = val(KEY.img) === '1'; $('setAuto').checked = autoOn();
  say($('settingsMsg'), why || '', why ? 'bad' : '');
  $('settings').hidden = false; $('main').hidden = true;
}
function closeSettings() { $('settings').hidden = true; $('main').hidden = false; }
async function saveSettings() {
  const url = $('setUrl').value.trim(), token = $('setToken').value.trim();
  if (!/^https:\/\/script\.google\.com\/.+\/exec\/?$/.test(url)) { say($('settingsMsg'), 'The address should start https://script.google.com/ and end in /exec.', 'bad'); return; }
  if (token.length < 32) { say($('settingsMsg'), 'That token looks too short. Copy the whole line from the log.', 'bad'); return; }
  store.set(KEY.url, url); store.set(KEY.token, token); store.set(KEY.img, $('setImg').checked ? '1' : ''); store.set(KEY.auto, $('setAuto').checked ? '1' : '0');
  say($('settingsMsg'), 'Testing…');
  try {
    const out = await call('ping');
    say($('settingsMsg'), 'Connected to Equinox ' + (out.version || '') + '.', 'good');
    setTimeout(function () { closeSettings(); start(); }, 700);
  } catch (e) { say($('settingsMsg'), e.message, 'bad'); }
}

// ---------- finding the matter ----------
async function start() {
  state.doc = docInfo();
  learnDriveRoot(state.doc.path);
  $('docLine').textContent = state.doc.name ? state.doc.name : 'This document isn\'t saved yet. Save it in the matter\'s Drive folder, or type a matter below.';
  if (!val(KEY.url) || !val(KEY.token)) { openSettings('Welcome. Type the web app address and token to connect.'); return; }
  if (!state.doc.name) {
    // a letter just opened from a template (New letter), or an unsaved document already given a matter
    const p = pendingLetter(), marked = docMatter();
    const code = (p && p.code) || marked;
    if (code) {
      if (p) { state.recipient = p.recipient || ''; state.recipientChosen = !!p.recipient; state.emailTpl = p.email || ''; if (p.subject) setDocSubject(p.subject); if (!state.intent) state.intent = p.html ? 'build' : 'fill'; }
      $('docLine').textContent = p ? 'New letter for ' + code + '. Save it in the matter\'s Drive folder when you\'re ready.' : 'Unsaved document for ' + code + '.';
      if (p && p.fileName) setDocFileName(p.fileName);
      if (p && p.tpl) setDocSetting('Equinox.template', p.tpl);
      if (p && p.taboff && !p.tab) setDocSetting('Equinox.taboff', p.taboff);
      showFileName(docFileName());
      showMatches({ codes: [code], matters: [{ code: code, title: '' }], how: 'typed' });
    } else showRecent();
    return;
  }
  say($('msg'), 'Finding the matter…');
  try {
    const out = await call('lookup', { name: state.doc.name, path: state.doc.path });
    const marked = docMatter();   // a letter saved outside the matter's folder still knows its matter
    if (!(out.codes || []).length && marked) showMatches({ codes: [marked], matters: [{ code: marked, title: '' }], how: 'typed' });
    else showMatches(out);
    if (!state.code) showRecent();
  } catch (e) { say($('msg'), e.message, 'bad'); showRecent(); }
}

// Recent matters (3.11): the last matters worked on anywhere in Equinox Studio, newest first, under the Find box while
// no matter is open
async function showRecent() {
  const box = $('recent');
  try {
    const out = await call('recent', {});
    const list = out.matters || [];
    if (state.code || !list.length) { box.hidden = true; return; }
    box.innerHTML = '<div class="recent-hd">Recent matters</div>' + list.map(function (m) {
      return '<a class="recent-item" data-recent="' + esc(m.code) + '" title="Open ' + esc(m.code) + '"><b>' + esc(m.code) + '</b>' +
        (m.title ? '<span>' + esc(m.title) + '</span>' : '') + '</a>';
    }).join('');
    box.hidden = false;
  } catch (e) { box.hidden = true; }   // a script before v0.0.253, or offline: no list
}
function pickRecent(e) {
  const a = e.target.closest('[data-recent]'); if (!a) return;
  const code = a.getAttribute('data-recent');
  $('codeBox').value = code;
  showMatches({ codes: [code], matters: [{ code: code, title: (a.querySelector('span') || {}).textContent || '' }], how: 'typed' });
}

async function typed(ev) {
  ev.preventDefault();
  const text = $('codeBox').value.trim();
  if (!text) return;
  say($('msg'), 'Looking up…');
  try { showMatches(await call('lookup', { text: text })); } catch (e) { say($('msg'), e.message, 'bad'); }
}

function showMatches(out) {
  state.codes = out.codes || []; state.matters = out.matters || [];
  const how = out.how && out.how !== 'typed' && out.how !== 'nothing found' ? 'Matched by ' + out.how + '.' : '';
  if (!state.codes.length) {
    say($('msg'), out.how === 'typed' ? 'No matter found for that.' : 'No matter found for this document. Type its code, a reference or an official number.');
    $('matches').innerHTML = ''; return;
  }
  say($('msg'), how);
  if (out.how !== 'typed' && autoOn()) markAutoOpen();
  $('matches').innerHTML = state.matters.map(function (m) {
    return '<button class="pill" data-code="' + esc(m.code) + '" title="' + esc(m.title) + '">' + esc(m.code) + '</button>';
  }).join('');
  select(state.codes[0]);
}

async function select(code) {
  state.code = code; state.matter = null; state.docs = null;
  $('recent').hidden = true;
  Array.prototype.forEach.call(document.querySelectorAll('.pill'), function (b) { b.classList.toggle('on', b.getAttribute('data-code') === code); });
  ['fileOut', 'sumOut', 'coOut'].forEach(function (id) { $(id).innerHTML = ''; });
  $('docs').hidden = true;
  const others = state.codes.filter(function (c) { return c !== code; });
  if (SHOW_ALSO_FILE_TO) loadFileTo(code, others).catch(function () { $('fileTo').hidden = true; });
  else $('fileTo').hidden = true;
  $('matter').hidden = false; $('matter').innerHTML = '<span class="muted">Loading ' + esc(code) + '…</span>';
  try {
    const out = await call('matter', { code: code, image: val(KEY.img) === '1' });
    if (state.code !== code) return;     // another matter was chosen meanwhile
    state.matter = out; renderMatter(out); $('actions').hidden = false;
    loadLetter(code).catch(function () {});
    runIntent();
  } catch (e) { $('matter').innerHTML = '<span class="bad">' + esc(e.message) + '</span>'; }
}

function renderMatter(out) {
  // the matter panel as the Gmail and Drive sidebars show it (the script's matterPanel_): the code, its lines, the
  // picture centred below; links open in the browser
  if (out.panel && out.panel.lines) {
    const pic = out.image && /^data:image\//.test(out.image) ? '<div class="picbox"><img class="pic" alt="" src="' + esc(out.image) + '"></div>' : '';
    $('matter').innerHTML = '<div class="code">' + esc(out.panel.code || out.code) + '</div>' +
      out.panel.lines.map(function (l) { return '<div>' + String(l).replace(/<a href=/g, '<a data-href=') + '</div>'; }).join('') + pic;
    return;
  }
  const f = out.facts || {}, l = out.links || {};
  const h = [];
  h.push('<div class="code">' + esc(out.code) + '</div>');
  if (f.title) h.push('<div class="title">' + esc(f.title) + '</div>');
  if ((f.applicants || []).length) h.push('<div>' + esc(f.applicants.join('; ')) + '</div>');
  if ((f.inventors || []).length) h.push('<div class="muted">' + esc(f.inventorLabel || 'Inventor') + (f.inventors.length > 1 ? 's' : '') + ': ' + esc(f.inventors.join('; ')) + '</div>');
  if (f.status) h.push('<div>Status: ' + esc(f.status) + '</div>');
  if (f.fatal) h.push('<div class="fatal"><b>' + esc(f.fatal.date) + '</b> : ' + esc(f.fatal.text) + '</div>');
  if (f.priority) h.push('<div>Priority ' + [linkHtml(f.priority.num), esc(f.priority.date)].filter(Boolean).join(' · ') + '</div>');
  if (f.filing) h.push('<div>' + [linkHtml(f.filing.num), esc(f.filing.date), f.filing.granted ? 'granted ' + esc(f.filing.granted) : ''].filter(Boolean).join(' · ') + '</div>');
  else if (f.country) h.push('<div>' + esc(f.country) + '</div>');
  if (f.grant) h.push('<div>' + [linkHtml(f.grant.num), 'granted ' + esc(f.grant.date)].filter(Boolean).join(' · ') + '</div>');
  if ((f.firms || []).length) h.push('<div>' + f.firms.map(function (x) { return x.url ? '<a data-href="' + esc(x.url) + '">' + esc(x.name) + '</a>' : esc(x.name); }).join(', ') +
    (f.assocRef ? ' · ref ' + esc(f.assocRef) : '') + '</div>');
  else if (f.assocRef) h.push('<div>Associate ref ' + esc(f.assocRef) + '</div>');
  const links = [['details', 'Equinox'], ['documents', 'Documents'], ['family', 'Family'], ['contacts', 'Contacts'], ['folder', 'Drive folder']]
    .filter(function (x) { return l[x[0]]; }).map(function (x) { return '<a data-href="' + esc(l[x[0]]) + '">' + x[1] + '</a>'; });
  if (links.length) h.push('<div class="links">' + links.join('') + '</div>');
  if (out.image && /^data:image\//.test(out.image)) h.push('<div class="picbox"><img alt="" src="' + esc(out.image) + '"></div>');
  $('matter').innerHTML = h.join('');
}

// ---------- opening with the document ----------
// Word for Mac can't load an add-in for every document, but a document carrying this mark opens with the pane
// showing (the manifest's TaskpaneId is Office.AutoShowTaskpaneWithDocument). The mark is saved with the
// document the next time it is saved; documents not in a matter are never marked.
function autoOn() { return val(KEY.auto) !== '0'; }
function markAutoOpen() {
  try {
    const st = Office.context.document.settings;
    if (st.get('Office.AutoShowTaskpaneWithDocument') === true) return;
    st.set('Office.AutoShowTaskpaneWithDocument', true);
    st.saveAsync(function () {});
  } catch (e) { /* not supported here: the pane just doesn't open by itself */ }
}

// ---------- 8.4.5 File to Equinox ----------
// The document exactly as Word has it now (including changes not yet saved), in slices joined into base64
function documentBase64() {
  return new Promise(function (resolve, reject) {
    Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4194304 }, function (r) {
      if (r.status !== Office.AsyncResultStatus.Succeeded) { reject(new Error(r.error && r.error.message || 'Word could not read the document')); return; }
      const file = r.value, n = file.sliceCount, parts = [];
      const next = function (i) {
        file.getSliceAsync(i, function (s) {
          if (s.status !== Office.AsyncResultStatus.Succeeded) { file.closeAsync(); reject(new Error(s.error && s.error.message || 'Word could not read the document')); return; }
          parts[i] = s.value.data;
          if (i + 1 < n) next(i + 1); else { file.closeAsync(); resolve(toBase64(parts)); }
        });
      };
      next(0);
    });
  });
}
function toBase64(parts) {
  let bin = '';
  parts.forEach(function (p) {
    const a = p instanceof Uint8Array ? p : Uint8Array.from(p);
    for (let i = 0; i < a.length; i += 0x8000) bin += String.fromCharCode.apply(null, a.subarray(i, i + 0x8000));
  });
  return btoa(bin);
}

// The related matters to also file to (the script's one list, 3.10): only this matter ticked to start with;
// Whole family ticks every open family member. found: other codes in the document, listed last.
async function loadFileTo(code, found) {
  const box = $('fileTo');
  box.hidden = true; box.innerHTML = '';
  const r = await call('related', { code: code, found: found });
  if (state.code !== code) return;
  const rows = [];
  r.groups.forEach(function (g) {
    const items = g.items.filter(function (it) { return !it.own; });
    if (!items.length) return;
    rows.push('<div class="grp">' + esc(g.kind === 'Found' ? 'In this document' : g.kind + (g.type ? ' — ' + g.type : '')) + '</div>');
    items.forEach(function (it) {
      rows.push('<label class="check"><input type="checkbox" data-code="' + esc(it.code) + '"> ' + esc(it.code) +
        ' <span class="muted">' + esc([it.title, it.status].filter(Boolean).join(' · ')) + '</span></label>');
    });
  });
  if (!rows.length) return;
  const fam = r.family.filter(function (c) { return c !== code; });
  box.innerHTML = '<div class="muted">Also file to:' + (fam.length ? ' <button id="wholeFam" class="small">Whole family (' + (fam.length + 1) + ')</button>' : '') + '</div>' + rows.join('');
  box.hidden = false;
  if (fam.length) $('wholeFam').onclick = function () {
    const all = fam.every(function (c) { const x = box.querySelector('input[data-code="' + c + '"]'); return x && x.checked; });
    fam.forEach(function (c) { const x = box.querySelector('input[data-code="' + c + '"]'); if (x) x.checked = !all; });
  };
}

async function fileToEquinox() {
  const out = $('fileOut');
  state.doc = docInfo();
  if (!state.doc.name) { out.innerHTML = '<div class="bad">Save the document in the matter\'s Drive folder first, so it has a name.</div>'; return; }
  const ticked = Array.prototype.map.call(document.querySelectorAll('#fileTo input[data-code]:checked'), function (x) { return x.getAttribute('data-code'); });
  const codes = [state.code].concat(ticked.filter(function (c) { return c !== state.code; }));
  out.innerHTML = '<div class="muted">Reading the document…</div>';
  await busy($('fileBtn'), async function () {
    try {
      const b64 = await documentBase64();
      out.innerHTML = '<div class="muted">Filing ' + esc(state.doc.name) + ' (' + size(Math.floor(b64.length * 3 / 4)) + ')…</div>';
      const r = await call('file', { codes: codes, name: state.doc.name, path: state.doc.path, base64: b64 });
      out.innerHTML = (r.results || []).map(function (x) {
        const good = x.outcome === 'filed';
        return '<div class="' + (good ? 'good' : '') + '">' + esc(x.code) + ': ' + esc(x.outcome) + (x.docId ? ' (Equinox document ' + esc(x.docId) + ')' : '') + '</div>';
      }).join('') + (r.copies ? '<div class="muted">Each copy\'s notes: ' + esc(r.copies) + '</div>' : '') +
        (r.inDrive ? '' : '<div class="muted">Not matched to a Drive file, so it was filed by name and contents.</div>');
    } catch (e) { out.innerHTML = '<div class="bad">' + esc(e.message) + '</div>'; }
  });
}

// ---------- 8.4.6 Insert summary ----------
async function insertSummary() {
  const out = $('sumOut');
  await busy($('sumBtn'), async function () {
    try {
      const wantImg = $('sumImage').checked;
      const r = await call('summary', { code: state.code, deadline: $('sumDeadline').checked, image: false });
      let img = '';
      if (wantImg) {
        const m = state.matter && state.matter.image ? state.matter : await call('matter', { code: state.code, image: true });
        img = String(m.image || '').replace(/^data:image\/[a-z+]+;base64,/i, '');
      }
      await Word.run(async function (ctx) {
        const range = ctx.document.getSelection().insertHtml(r.html, 'Replace');
        if (img) range.insertParagraph('', 'After').insertInlinePictureFromBase64(img, 'Start');
        await ctx.sync();
      });
      out.innerHTML = '<div class="good">Summary inserted' + (wantImg && !img ? ' (this matter has no picture)' : '') + '.</div>';
    } catch (e) { out.innerHTML = '<div class="bad">' + esc(e.message) + '</div>'; }
  });
}

// ---------- 8.4.4 Open from Equinox ----------
async function showDocs() {
  const box = $('docs');
  if (!box.hidden) { box.hidden = true; return; }
  box.hidden = false;
  if (state.docs && state.docs.code === state.code) { renderDocs(); return; }
  $('docList').innerHTML = '<li class="muted">Loading documents…</li>';
  try { const r = await call('docs', { code: state.code }); state.docs = { code: state.code, list: r.docs || [] }; renderDocs(); }
  catch (e) { $('docList').innerHTML = '<li class="bad">' + esc(e.message) + '</li>'; }
}
// Only documents Word can edit are offered for check-out; PDFs, images, emails and the rest stay in Equinox
const EDITABLE = /\.(docx|docm|doc|dotx|dotm|rtf|odt)$/i;
function editable(d) { return EDITABLE.test(d.filename || '') || (!d.filename && EDITABLE.test(d.title || '')); }
function renderDocs() {
  const q = $('docFilter').value.trim().toLowerCase();
  const all = state.docs.list, words = all.filter(editable);
  const list = words.filter(function (d) { return !q || (d.filename + ' ' + d.title).toLowerCase().indexOf(q) >= 0; });
  const note = '<li class="muted meta">' + words.length + ' Word document' + (words.length === 1 ? '' : 's') +
    (all.length > words.length ? ' (' + (all.length - words.length) + ' other file' + (all.length - words.length === 1 ? '' : 's') + ', such as PDFs, not shown)' : '') + '</li>';
  $('docList').innerHTML = note + (list.length ? list.map(function (d) {
    return '<li data-id="' + esc(d.id) + '"><div class="fn">' + esc(d.filename || d.title) + '</div><div class="meta">' +
      [esc(d.date), size(d.size)].filter(Boolean).join(' · ') + '</div></li>';
  }).join('') : '<li class="muted">No Word documents' + (q ? ' match' : '') + '.</li>');
}

async function checkout(id) {
  const d = (state.docs.list || []).filter(function (x) { return String(x.id) === String(id); })[0];
  if (!d || !editable(d)) return;
  const out = $('coOut');
  $('docs').hidden = true;
  out.innerHTML = '<div class="muted">Saving ' + esc(d.filename || d.title) + ' to the matter\'s Drive folder…</div>';
  try {
    const r = await call('checkout', { code: state.code, docId: d.id });
    const local = localPath(r);
    const h = r.exists ? ['<div class="bad">Not saved to Drive: a different file named <b>' + esc(r.name) + '</b> is already in the matter folder.</div>']
      : ['<div class="good">' + (r.saved ? 'Saved to the Drive folder as ' : 'Already in the Drive folder: ') + '<b>' + esc(r.name) + '</b></div>'];
    if (!r.exists) h.push('<div>Open it from Finder' + (local ? ':<br><code>' + esc(local) + '</code>' : ' in the matter\'s folder') +
      ' (Google Drive may take a minute to sync), so your edits stay in the Drive folder. <a data-href="' + esc(r.url) + '">View in Drive</a></div>');
    if (r.base64 && canCreate()) { h.push('<button id="openCopy" class="small">Open a copy now</button> <span class="muted">(unsaved, for reading)</span>'); state.copy = r.base64; }
    else if (r.note && !r.exists) h.push('<div class="muted">' + esc(r.note) + '</div>');
    out.innerHTML = h.join('');
  } catch (e) { out.innerHTML = '<div class="bad">' + esc(e.message) + '</div>'; }
}
// Where the checked-out file will be on this Mac, worked out from this document's own path when it sits in
// the same Google Drive (e.g. …/Shared drives/EUREKA/<matter folder path>/<name>)
function localPath(r) {
  const p = state.doc.path, fp = String(r.folderPath || '').split('/').map(function (x) { return x.trim(); }).filter(Boolean).join('/');
  if (!p || !fp || !/^\//.test(p)) return '';
  const i = p.toLowerCase().indexOf('/' + fp.toLowerCase().replace(/^\/+/, ''));
  if (i >= 0) return p.slice(0, i + 1 + fp.replace(/^\/+/, '').length) + '/' + r.name;
  const top = fp.replace(/^\/+/, '').split('/')[0];   // the folder path's first folder, found higher up this path
  const j = top ? p.indexOf('/' + top + '/') : -1;
  return j >= 0 ? p.slice(0, j + 1) + fp.replace(/^\/+/, '') + '/' + r.name : '';
}
function canCreate() { try { return Office.context.requirements.isSetSupported('WordApi', '1.3'); } catch (e) { return false; } }
async function openCopy() {
  try { await Word.run(async function (ctx) { ctx.application.createDocument(state.copy).open(); await ctx.sync(); }); }
  catch (e) { $('coOut').insertAdjacentHTML('beforeend', '<div class="bad">' + esc(e.message) + '</div>'); }
}

// ---------- 7.1 Letters ----------
// Templates are Word files in the "Equinox letter templates" Drive folder. New letter opens one as a new
// document and leaves a note (this add-in's storage, shared by its panes) so the pane in that new window knows
// the matter and recipient and fills the fields straight away. Fill fields works on any open document.
const CODE_RE = /#[A-Z][A-Z0-9_?+\-]*(?:\|[^#\n<>]{0,60})?#/g;
function pendingLetter() {
  try { const p = JSON.parse(store.get(KEY.pending) || 'null'); return p && Date.now() - p.at < 15 * 60000 ? p : null; } catch (e) { return null; }
}
function docMatter() { try { return Office.context.document.settings.get('Equinox.matter') || ''; } catch (e) { return ''; } }
// the email subject kept with the document: the letter template's (from New letter) or your own
function docSubject() { try { return Office.context.document.settings.get('Equinox.subject') || ''; } catch (e) { return ''; } }
function setDocSubject(s) {
  try { const st = Office.context.document.settings; if ((st.get('Equinox.subject') || '') === s) return; if (s) st.set('Equinox.subject', s); else st.remove('Equinox.subject'); st.saveAsync(function () {}); } catch (e) { /* not kept */ }
}
// the file name Studio would give the letter (letterBuild's fileName: the template's File names part filled for the
// matter), kept with the document until it's saved, and offered as the name when it is
function docFileName() { try { return Office.context.document.settings.get('Equinox.fileName') || ''; } catch (e) { return ''; } }
function setDocFileName(s) {
  try { const st = Office.context.document.settings; if ((st.get('Equinox.fileName') || '') === s) return; st.set('Equinox.fileName', s); st.saveAsync(function () {}); } catch (e) { /* not kept */ }
}
function showFileName(name) {
  const old = $('fileNameLine'); if (old) old.remove();
  if (!name) return;
  const saved = docSaved();
  $('docLine').insertAdjacentHTML('afterend', '<div id="fileNameLine" class="doc"><div class="muted">File name</div><b id="fileNameNow">' + esc(saved.name || name + '.docx') + '</b>' +
    '<div class="row wrap"><button id="saveDocBtn" class="primary">Save</button><button id="openDocBtn"' + (saved.id ? '' : ' disabled') + '>Open</button>' +
    '<button id="exportBtn2">Export…</button><button id="copyNameBtn" class="small">Copy name</button></div><div id="fileNameMsg" class="msg"></div></div>');
  $('saveDocBtn').onclick = function () { saveToMatter(name); };
  $('openDocBtn').onclick = openSaved;
  $('exportBtn2').onclick = openExport;
  $('copyNameBtn').onclick = function () { copyText(name, $('fileNameMsg')); };
}
// Save: the document as Word has it now, saved by the script in the matter's Drive folder under the letter's file
// name; saving again replaces that same file (its ID is kept with the document)
function docSaved() { try { return JSON.parse(Office.context.document.settings.get('Equinox.saved') || '{}') || {}; } catch (e) { return {}; } }
function setDocSaved(o) { try { const st = Office.context.document.settings; st.set('Equinox.saved', JSON.stringify(o)); st.saveAsync(function () {}); } catch (e) { /* not kept */ } }
async function saveToMatter(name) {
  const msg = $('fileNameMsg');
  await busy($('saveDocBtn'), async function () {
    try {
      if (!state.code) throw new Error('Choose the matter first.');
      say(msg, 'Saving to the matter\'s Drive folder…');
      const b64 = await documentBase64(), was = docSaved();
      const r = await call('saveDoc', { code: state.code, name: name, base64: b64, fileId: was.id || '' });
      setDocSaved({ id: r.fileId, name: r.name, url: r.url, folderUrl: r.folderUrl, drivePath: r.drivePath, mine: !!r.mine });
      markDocMatter(state.code);
      $('fileNameNow').textContent = r.name; $('openDocBtn').disabled = false;
      say(msg, (r.saved === 'updated' ? 'Saved again: ' : r.saved === 'same' ? 'Already in the matter\'s Drive folder: ' : 'Saved in the matter\'s Drive folder as ') + r.name + '. To keep working in the saved file, choose Open, then close this window without saving.', 'good');
    } catch (e) { say(msg, e.message, 'bad'); }
  });
}
// Open: the saved file from the Google Drive folder on this Mac (it opens in Word); else the matter's folder in Drive
function openSaved() {
  const msg = $('fileNameMsg'), d = docSaved();
  if (!d.id) { say(msg, 'Save it first.', 'bad'); return; }
  const root = val(KEY.drive), local = root && d.drivePath ? root + (d.mine ? 'My Drive/' : 'Shared drives/') + d.drivePath : '';
  if (local) {
    openLink('file://' + local.split('/').map(encodeURIComponent).join('/'));
    say(msg, 'Opening ' + d.name + ' from the Drive folder (Google Drive may take a minute to sync). Then close this window without saving. If it doesn\'t open, find it at ' + local, 'good');
  } else {
    openLink(d.folderUrl || d.url);
    say(msg, 'Opened the matter\'s folder in Drive. Open the pane once from any document in Google Drive and Open will go straight to the file on this Mac.', 'good');
  }
}
// The Google Drive folder on this Mac (…/CloudStorage/GoogleDrive-name@example.com/), from the path of any
// document opened from it
function learnDriveRoot(path) {
  const m = /^(\/.*?\/CloudStorage\/GoogleDrive-[^\/]+\/)/.exec(String(path || ''));
  if (m && val(KEY.drive) !== m[1]) store.set(KEY.drive, m[1]);
}
function copyText(text, msg, note) {
  const done = function () { say(msg, note || 'Copied. Paste it into Save As.', 'good'); };
  try {
    if (navigator.clipboard && navigator.clipboard.writeText) { navigator.clipboard.writeText(text).then(done, function () { legacyCopy(text); done(); }); return; }
  } catch (e) { /* fall through */ }
  legacyCopy(text); done();
}
function legacyCopy(text) {
  const t = document.createElement('textarea'); t.value = text; document.body.appendChild(t); t.select();
  try { document.execCommand('copy'); } catch (e) { /* nothing more to try */ }
  t.remove();
}
function markDocMatter(code) {
  try { const st = Office.context.document.settings; if (st.get('Equinox.matter') === code) return; st.set('Equinox.matter', code); st.saveAsync(function () {}); } catch (e) { /* not kept */ }
}

async function loadLetter(code) {
  // the templates, those that apply to this matter (category, subcategory, country: 7.6) first, the rest under
  // "Other templates"; read again for each matter
  if (!state.templates || state.templatesFor !== code) {
    const was = $('tplSel').value;
    try { state.templates = (await call('templates', { code: code })).templates || []; } catch (e) { state.templates = []; }
    state.templatesFor = code;
    const opt = function (t) { return '<option value="' + esc(t.id) + '"' + (t.id === was ? ' selected' : '') + '>' + esc(t.name) + '</option>'; };
    const fit = state.templates.filter(function (t) { return t.fits !== false; }), other = state.templates.filter(function (t) { return t.fits === false; });
    $('tplSel').innerHTML = !state.templates.length ? '<option value="">No templates yet</option>' :
      fit.map(opt).join('') + (other.length ? '<optgroup label="Other templates (not for ' + esc(code) + ')">' + other.map(opt).join('') + '</optgroup>' : '');
  }
  const tpl = (state.templates || []).filter(function (t) { return t.id === $('tplSel').value; })[0] || {};
  const r = await call('letterFields', { code: code, recipient: state.recipientChosen ? state.recipient : '', to: tpl.to || 'client', codes: ['DATE'] });
  if (state.code !== code) return;
  state.letter = r; state.recipient = r.recipient || '';
  $('recipSel').innerHTML = (r.recipients || []).map(function (x) {
    return '<option value="' + esc(x.key) + '"' + (x.key === r.recipient ? ' selected' : '') + '>' + esc(x.label) + (x.email ? ' — ' + esc(x.email) : '') + '</option>';
  }).join('') || '<option value="">No contacts found in Equinox</option>';
  // the email's addresses start as remembered for this matter or its associate or client (set in Studio, 7.5),
  // else the recipient's email (To) and their cc in Equinox (Cc)
  const me = (r.recipients || []).filter(function (x) { return x.key === r.recipient; })[0] || {};
  state.mail = me.mail ? { to: me.mail.to.slice(), cc: me.mail.cc.slice(), bcc: me.mail.bcc.slice() } : { to: me.email ? [me.email] : [], cc: me.cc ? [me.cc] : [], bcc: [] };
  renderMail();
  state.stdSubject = r.subject || '';
  $('subjIn').value = docSubject() || state.stdSubject;
  showWarnings(r.warnings);
  readTab().catch(function () {});
  return r;
}
// To / Cc / Bcc for the export window's Gmail draft: what is chosen, as chips, and a dropdown of every contact on the matter with an email
function renderMail() {
  const box = $('mailTo'); if (!box) return;   // in the export window, under Gmail draft
  const M = state.mail || { to: [], cc: [], bcc: [] };
  const people = [];
  ((state.letter && state.letter.recipients) || []).forEach(function (x) {
    if (x.email) people.push({ a: x.email, l: x.label + ' — ' + x.email });
    if (x.cc && x.cc !== x.email) people.push({ a: x.cc, l: x.label + ' (their cc) — ' + x.cc });
  });
  box.innerHTML = [['to', 'To'], ['cc', 'Cc'], ['bcc', 'Bcc']].map(function (f) {
    const k = f[0], used = M.to.concat(M.cc, M.bcc);
    return '<b>' + f[1] + '</b><div class="chips">' + M[k].map(function (a, i) {
      return '<span class="chip">' + esc(a) + '<button data-k="' + k + '" data-i="' + i + '" title="Remove">×</button></span>'; }).join('') +
      '<select data-k="' + k + '"><option value="">+ add…</option>' + people.filter(function (p) { return used.indexOf(p.a) < 0; })
        .map(function (p) { return '<option value="' + esc(p.a) + '">' + esc(p.l) + '</option>'; }).join('') + '</select></div>';
  }).join('');
}
function showWarnings(w) {
  const box = $('letterWarn');
  if (box) box.innerHTML = (w || []).map(function (x) { return '<div class="codes">' + esc(x) + '</div>'; }).join('');
}
async function lettersReady() {
  if (!state.code) throw new Error('Choose the matter first.');
  if (!state.letter || state.letter.code !== state.code || (state.letter.recipient || '') !== (state.recipient || '')) await loadLetter(state.code);
  return state.letter;
}

async function newLetter() {
  const out = $('letterOut');
  await busy($('letterBtn'), async function () {
    try {
      if (!canCreate()) throw new Error('This version of Word can\'t open a new document from the add-in.');
      const id = $('tplSel').value;
      if (!id) { out.innerHTML = '<div class="bad">No templates in the "Equinox letter templates" Drive folder yet.</div>'; return; }
      const t = (state.templates || []).filter(function (x) { return x.id === id; })[0] || {};
      out.innerHTML = '<div class="muted">Putting together ' + esc(t.name || 'the letter') + '…</div>';
      let base64, fileName = '';
      if (t.kind === 'parts') {   // master + header + content + sign-off, filled by the script
        const r = await call('letterBuild', { code: state.code, recipient: state.recipientChosen ? state.recipient : '', id: id });
        // the finished document, made by the script as Studio's Open in Word makes it (pictures placed, tables, page
        // breaks), so the new window only fills any codes left in the letterhead; else (an older script) the master,
        // and the pane there writes the letter in
        store.set(KEY.pending, JSON.stringify({ code: state.code, recipient: r.recipient, tpl: id, name: r.name, fileName: r.fileName || '', tab: r.tab || '', taboff: r.taboff || '', email: r.email || '', subject: r.subject || '', html: r.docx ? '' : r.html,
          images: r.docx ? {} : r.images || {}, warnings: r.warnings || [], at: Date.now() }));
        base64 = r.docx || r.master; fileName = r.fileName || '';
        showWarnings(r.warnings);   // including a Word document the script couldn't make
        if ((r.missing || []).length) out.insertAdjacentHTML('beforeend', '<div class="bad">Not found or not known: ' + esc(r.missing.join(', ')) + '</div>');
      } else {                    // a whole-document template: opened, then its codes filled
        const r = await call('template', { id: id });
        store.set(KEY.pending, JSON.stringify({ code: state.code, recipient: state.recipient, tpl: id, email: t.email || '', at: Date.now() }));
        base64 = r.base64;
      }
      await Word.run(async function (ctx) { ctx.application.createDocument(base64).open(); await ctx.sync(); });
      out.innerHTML = '<div class="good">Opened in a new window.</div>' + (fileName ? '<div class="muted">File name: <b>' + esc(fileName) + '.docx</b> (Save in that window saves it in the matter\'s Drive folder)</div>' : '') + '<div class="muted">The Equinox pane there writes the letter. If it doesn\'t open by itself, choose Equinox → Fill fields in that window.</div>';
    } catch (e) { out.innerHTML = '<div class="bad">' + esc(e.message) + '</div>'; }
  });
}

// The letter's HTML (header, content, sign-off from letterBuild) written into this document where the master says
// #EQX_LETTER# (else at the end), one Word paragraph per HTML paragraph or line. A paragraph's class names its Word
// style (letter-subject → "Letter Subject"); h1–h3, list items and blockquotes use Word's built-in styles. A list
// item is in List Bullet or List Number, a level further in (List Bullet 2, 3) for each list it sits inside, unless
// its class names the style. A table becomes a Word table in its class's table style (default Eureka Table), the
// text only, first row as a header row when it is <th> cells.
const BUILT_IN = { h1: 'Heading1', h2: 'Heading2', h3: 'Heading3', ul: 'ListBullet', ol: 'ListNumber', blockquote: 'Quote' };
function styleName(cls) {
  const first = String(cls || '').trim().split(/\s+/)[0];
  return first ? first.split('-').map(function (w) { return w.charAt(0).toUpperCase() + w.slice(1); }).join(' ') : '';
}
function letterBlocks(html) {
  const root = new DOMParser().parseFromString('<div>' + html + '</div>', 'text/html').body.firstChild;
  const blocks = [];
  const runsOf = function (node, fmt, lines) {
    node.childNodes.forEach(function (n) {
      if (n.nodeType === 3) { const t = n.nodeValue.replace(/\s+/g, ' '); if (t) lines[lines.length - 1].push(Object.assign({ text: t }, fmt)); return; }
      if (n.nodeType !== 1) return;
      const tag = n.tagName.toLowerCase();
      if (tag === 'br') { lines.push([]); return; }
      if (tag === 'ul' || tag === 'ol') return;
      if ((tag === 'p' || tag === 'div') && lines[lines.length - 1].length) lines.push([]);
      if (tag === 'img') { if (n.getAttribute('data-eqx')) lines[lines.length - 1].push({ img: n.getAttribute('data-eqx'), text: '' }); return; }
      const f = Object.assign({}, fmt);
      if (tag === 'strong' || tag === 'b') f.b = true;
      if (tag === 'em' || tag === 'i') f.i = true;
      if (tag === 'u') f.u = true;
      if (tag === 'a' && n.getAttribute('href')) f.href = n.getAttribute('href');
      if (tag === 'span' && n.className) f.cs = styleName(n.className);   // a Word character style (eureka-mark → "Eureka Mark")
      runsOf(n, f, lines);
    });
  };
  const add = function (node, style, builtIn) {
    const lines = [[]];
    runsOf(node, {}, lines);
    lines.forEach(function (runs) {
      if (runs.length) { runs[0].text = runs[0].text.replace(/^\s+/, ''); runs[runs.length - 1].text = runs[runs.length - 1].text.replace(/\s+$/, ''); }
      if (runs.length && !runs[0].img) runs[0].text = runs[0].text.replace(/^\s+/, '');
      blocks.push({ style: style, builtIn: builtIn, runs: runs.filter(function (r) { return r.text || r.img; }) });
    });
  };
  const list = function (el, depth) {
    const t = el.tagName.toLowerCase();
    Array.prototype.forEach.call(el.children, function (li) {
      if (li.tagName.toLowerCase() !== 'li') return;
      add(li, li.className ? styleName(li.className) : (t === 'ol' ? 'List Number' : 'List Bullet') + (depth > 1 ? ' ' + Math.min(3, depth) : ''), BUILT_IN[t]);
      Array.prototype.forEach.call(li.children, function (c) { if (/^(ul|ol)$/i.test(c.tagName)) list(c, depth + 1); });
    });
  };
  const cellText = function (c) {
    const lines = [[]];
    runsOf(c, {}, lines);
    return lines.map(function (runs) { return runs.map(function (r) { return r.text || ''; }).join('').trim(); }).filter(Boolean).join('\n');
  };
  const walk = function (parent) {
    parent.childNodes.forEach(function (n) {
      if (n.nodeType === 3) { if (n.nodeValue.trim()) blocks.push({ style: '', runs: [{ text: n.nodeValue.trim() }] }); return; }
      if (n.nodeType !== 1) return;
      const tag = n.tagName.toLowerCase();
      if (tag === 'ul' || tag === 'ol') { list(n, 1); return; }
      if (tag === 'table') {
        const trs = Array.prototype.slice.call(n.querySelectorAll('tr'));
        const rows = trs.map(function (tr) { return Array.prototype.map.call(tr.children, cellText); });
        const cols = Math.max.apply(null, [1].concat(rows.map(function (r) { return r.length; })));
        rows.forEach(function (r) { while (r.length < cols) r.push(''); });
        if (rows.length) blocks.push({ table: true, style: n.className ? styleName(n.className) : 'Eureka Table', rows: rows,
          head: !!(trs[0] && trs[0].children[0] && trs[0].children[0].tagName.toLowerCase() === 'th') });
        return;
      }
      if (tag === 'div' || tag === 'section') { walk(n); return; }
      // <hr class="page-break"> (or <p class="page-break"></p>): what follows starts a new page
      if (/\bpage-break\b/.test(n.className || '') && (tag === 'hr' || !n.textContent.trim())) { blocks.push({ brk: true }); return; }
      add(n, styleName(n.className), n.className ? '' : (BUILT_IN[tag] || ''));
    });
  };
  walk(root);
  return blocks;
}
async function buildLetter() {
  const out = $('letterOut');
  const p = pendingLetter();
  if (!p || !p.html) { out.innerHTML = '<div class="bad">Nothing waiting to be written: use New letter.</div>'; return; }
  store.set(KEY.pending, JSON.stringify(Object.assign({}, p, { html: '' })));   // write it once only
  state.emailTpl = p.email || state.emailTpl;
  out.innerHTML = '<div class="muted">Writing the letter…</div>';
  try {
    const blocks = letterBlocks(p.html);
    const unknown = await Word.run(async function (ctx) {
      const body = ctx.document.body;
      const hit = body.search('#EQX_LETTER#', { matchCase: true }); hit.load('items');
      let styles = null;
      try { if (Office.context.requirements.isSetSupported('WordApi', '1.5')) { styles = ctx.document.getStyles(); styles.load('items/nameLocal'); } } catch (e) { styles = null; }
      await ctx.sync();
      const have = {};
      if (styles) styles.items.forEach(function (s) { have[s.nameLocal] = true; });
      const known = function (n) { return !n || !styles || have[n] || /^(Letter |Eureka )/.test(n) && !/^Eureka Table$/.test(n); };
      const missing = [];
      let anchor = hit.items.length ? hit.items[0].paragraphs.getFirst() : body.paragraphs.getLast();
      const marker = hit.items.length ? anchor : null;
      let after = null;   // the empty paragraph Word keeps after a table: the next paragraph's text goes in it
      let brk = false;    // a page break waiting: the next paragraph or table starts a new page
      blocks.forEach(function (b) {
        if (b.brk) { brk = true; return; }
        if (b.table && brk) { (after || anchor).insertBreak(Word.BreakType.page, 'After'); brk = false; }
        if (b.table) {
          const tbl = (after || anchor).insertTable(b.rows.length, b.rows[0].length, 'After', b.rows);
          if (styles && have[b.style]) tbl.style = b.style;
          else { tbl.styleBuiltIn = 'TableGrid'; if (missing.indexOf(b.style) < 0) missing.push(b.style); }
          if (b.head) tbl.headerRowCount = 1;
          after = tbl.insertParagraph('', 'After'); anchor = after;
          return;
        }
        const para = after || anchor.insertParagraph('', 'After');
        after = null;
        if (brk) { para.insertBreak(Word.BreakType.page, 'Before'); brk = false; }
        if (b.style && known(b.style)) para.style = b.style;
        else if (b.builtIn) para.styleBuiltIn = b.builtIn;
        else { para.styleBuiltIn = 'Normal'; if (b.style && missing.indexOf(b.style) < 0) missing.push(b.style); }
        b.runs.forEach(function (r) {
          if (r.img) {
            const im = (p.images || {})[r.img];
            if (im && im.base64) { const pic = para.insertInlinePictureFromBase64(im.base64, 'End'); pic.lockAspectRatio = true; if (im.width) pic.width = im.width; }
            return;
          }
          const range = para.insertText(r.text, 'End');
          if (r.b) range.font.bold = true;
          if (r.i) range.font.italic = true;
          if (r.u) range.font.underline = 'Single';
          if (r.href) range.hyperlink = r.href;
          if (r.cs && known(r.cs)) range.style = r.cs; else if (r.cs && missing.indexOf(r.cs) < 0) missing.push(r.cs);
        });
        anchor = para;
      });
      if (marker) marker.delete();
      await ctx.sync();
      return missing;
    });
    markDocMatter(state.code);
    showWarnings(p.warnings);
    out.innerHTML = '<div class="good">' + esc(p.name || 'Letter') + ' written for ' + esc(state.code) + '.</div>' +
      (unknown.length ? '<div class="codes bad">No such Word style in the master, so Normal was used: ' + esc(unknown.join(', ')) + '</div>' : '') +
      '<div class="muted">Save it in the matter\'s Drive folder, then Save PDF or Email PDF.</div>';
    // codes in the master itself (letterhead, footer) and any the parts left
    await fillFields(true);
  } catch (e) { out.innerHTML = '<div class="bad">' + esc(e.message) + '</div>'; }
}

// Every #CODE# in the document (body, headers and footers) replaced by its value. A code with no value
// removes its line when the line holds nothing else but a short label (e.g. "By email: #EMAIL#").
async function fillFields(after) {
  const out = $('letterOut');
  after = after === true;
  await busy($('fillBtn'), async function () {
    try {
      if (!state.code) throw new Error('Choose the matter first.');
      const parts = async function (ctx) {
        const list = [ctx.document.body];
        const secs = ctx.document.sections; secs.load('items'); await ctx.sync();
        secs.items.forEach(function (s) { ['Primary', 'FirstPage'].forEach(function (t) { list.push(s.getHeader(t)); list.push(s.getFooter(t)); }); });
        return list;
      };
      // 1. the codes in the document (body, headers, footers)
      const codes = await Word.run(async function (ctx) {
        const list = await parts(ctx);
        list.forEach(function (x) { x.load('text'); }); await ctx.sync();
        const found = {};
        list.forEach(function (x) { (String(x.text || '').match(CODE_RE) || []).forEach(function (k) { found[k] = true; }); });
        return Object.keys(found);
      });
      if (!codes.length) { if (!after) out.innerHTML = '<div class="muted">No #CODES# in this document.</div>'; return; }
      // 2. their values from Equinox, for the chosen recipient
      const L = await call('letterFields', { code: state.code, recipient: state.recipient, codes: codes.map(function (k) { return k.slice(1, -1); }) });
      const F = L.fields || {}, I = L.images || {};
      // 3. replace them
      const res = await Word.run(async function (ctx) {
        const list = await parts(ctx);
        const unknown = [], blank = [], hits = [];
        codes.forEach(function (k) {
          const key = k.slice(1, -1);
          if (!Object.prototype.hasOwnProperty.call(F, key) && !I[key]) { unknown.push(k); return; }
          list.forEach(function (x) { const r = x.search(k, { matchCase: true }); r.load('items'); hits.push({ k: k, v: String(F[key] || ''), img: I[key], r: r }); });
        });
        await ctx.sync();
        let filled = 0;
        const empties = [];
        hits.forEach(function (h) {
          h.r.items.forEach(function (range) {
            if (h.img) { const pic = range.insertInlinePictureFromBase64(h.img.base64, 'Replace'); pic.lockAspectRatio = true; if (h.img.width) pic.width = h.img.width; filled++; }
            else if (h.v) { range.insertText(h.v, 'Replace'); filled++; }
            else { empties.push(range.paragraphs.getFirst()); range.insertText('', 'Replace'); }
          });
          if (!h.v && !h.img && h.r.items.length && blank.indexOf(h.k) < 0) blank.push(h.k);
        });
        await ctx.sync();
        // lines left holding only a short label (or nothing) go; each such line once
        empties.forEach(function (para) { para.load('text'); });
        await ctx.sync();
        const gone = {};
        empties.forEach(function (para) {
          const rest = String(para.text || '').replace(CODE_RE, '').trim();
          if ((/^[A-Za-z][A-Za-z .]{0,20}:$/.test(rest) || !rest || /^(in the name of|by email|by fax)$/i.test(rest)) && !gone[rest]) { gone[rest] = true; para.delete(); }
        });
        await ctx.sync();
        return { filled: filled, unknown: unknown, blank: blank, total: codes.length };
      });
      markDocMatter(state.code);
      const p = pendingLetter(); if (p && p.code === state.code) { state.emailTpl = p.email || state.emailTpl; store.set(KEY.pending, ''); }
      if (after) {
        if (res.unknown.length) out.insertAdjacentHTML('beforeend', '<div class="codes bad">Not known, left in the text: ' + esc(res.unknown.join(' ')) + '</div>');
        return;
      }
      showWarnings(L.warnings);
      const h = ['<div class="good">Filled ' + res.filled + ' field' + (res.filled === 1 ? '' : 's') + ' for ' + esc(state.code) + '.</div>'];
      if (res.blank.length) h.push('<div class="codes">Nothing in Equinox for ' + esc(res.blank.join(' ')) + ' (left out)</div>');
      if (res.unknown.length) h.push('<div class="codes bad">Not known, left in the text: ' + esc(res.unknown.join(' ')) + '</div>');
      if (!L.live) h.push('<div class="muted">Equinox couldn\'t be reached, so details came from the index only.</div>');
      out.innerHTML = h.join('');
    } catch (e) { if (after) out.insertAdjacentHTML('beforeend', '<div class="bad">' + esc(e.message) + '</div>'); else out.innerHTML = '<div class="bad">' + esc(e.message) + '</div>'; }
  });
}

// ---------- the letter tab (as Studio's) ----------
// The gold tab above Dear …: found by its content control (tag eqx-letter-tab, title its words), or in a letter made
// before w0.9.7 by its shape's name "Letter tab". Turning it off removes it (its words are kept for turning it on
// again); changing the words redraws it to fit (letterTab makes it as letterDocx_ does). For a new letter not yet
// saved, the file name and the email subject follow the tab.
function docSetting(k) { try { return Office.context.document.settings.get(k) || ''; } catch (e) { return ''; } }
function setDocSetting(k, v) {
  try { const st = Office.context.document.settings; if ((st.get(k) || '') === v) return; if (v) st.set(k, v); else st.remove(k); st.saveAsync(function () {}); } catch (e) { /* not kept */ }
}
const TAB_TAG = 'eqx-letter-tab';
// where the tab is: { cc } (content control) or { para } (an older letter's paragraph), with its words
async function findTab(ctx) {
  const ccs = ctx.document.contentControls.getByTag(TAB_TAG); ccs.load('items/title');
  await ctx.sync();
  if (ccs.items.length) return { cc: ccs.items[0], words: ccs.items[0].title || '' };
  const paras = ctx.document.body.paragraphs; paras.load('items/text,items/style');
  await ctx.sync();
  const looks = [];
  for (let i = 0; i < paras.items.length && i < 80; i++) {
    const p = paras.items[i];
    if (/^Dear\b/.test(p.text.trim()) || p.style === 'Letter Salutation') break;
    if (p.text.trim().length <= 60) looks.push({ para: p, ox: p.getOoxml() });   // the tab's own words may count as its text
  }
  if (!looks.length) return null;
  await ctx.sync();
  for (const l of looks) {
    const x = l.ox.value || '';
    if (/name="Letter tab"/.test(x)) {
      const m = /<w:txbxContent>[\s\S]*?<w:t[^>]*>([^<]*)<\/w:t>/.exec(x);
      return { para: l.para, words: m ? m[1].replace(/&amp;/g, '&').replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"') : '' };
    }
  }
  return null;
}
async function readTab() {
  if (!canCreate()) { $('tabOn').disabled = $('tabIn').disabled = true; return; }
  const t = await Word.run(async function (ctx) { const f = await findTab(ctx); return f ? { on: true, words: f.words } : null; });
  state.tab = t || { on: false, words: docSetting('Equinox.taboff') };
  $('tabOn').checked = state.tab.on; $('tabIn').value = state.tab.words || '';
  say($('tabMsg'), '');
}
async function applyTab() {
  const msg = $('tabMsg'), words = $('tabIn').value.replace(/\s+/g, ' ').trim();
  let on = $('tabOn').checked;
  if (on && !words) { say(msg, 'Type the tab\'s words first.', 'bad'); $('tabOn').checked = false; on = false; }
  const was = state.tab || { on: false, words: '' };
  if (on === was.on && (!on || words === was.words)) { if (!on) setDocSetting('Equinox.taboff', words); return; }
  say(msg, on ? 'Putting in the tab…' : 'Taking out the tab…');
  try {
    const r = await call('letterTab', { words: on ? words : '', code: state.code, id: docSetting('Equinox.template'), recipient: state.recipient });
    const done = await Word.run(async function (ctx) {
      const f = await findTab(ctx);
      let anchor = null;
      if (f) {
        const range = f.cc ? f.cc.getRange('Whole') : f.para.getRange('Whole');
        anchor = range.paragraphs.getLast().getNextOrNullObject();
      } else {
        const paras = ctx.document.body.paragraphs; paras.load('items/text,items/style');
        await ctx.sync();
        anchor = paras.items.filter(function (p) { return p.style === 'Letter Salutation' || /^Dear\b/.test(p.text.trim()); })[0] || null;
        if (!anchor && on) return 'There\'s no "Dear …" line to put the tab above.';
      }
      if (anchor) anchor.load('isNullObject');
      await ctx.sync();
      if (f) { if (f.cc) f.cc.delete(false); else f.para.delete(); }
      if (on && anchor && !anchor.isNullObject) {
        const np = anchor.insertParagraph('', 'Before');
        np.insertOoxml(r.ooxml, 'Replace');
        await ctx.sync();
        // insertOoxml can leave an empty line after the tab
        const prev = anchor.getPreviousOrNullObject(); prev.load('isNullObject,text');
        const inTab = prev.parentContentControlOrNullObject; inTab.load('isNullObject');
        await ctx.sync();
        if (!prev.isNullObject && !prev.text.trim() && inTab.isNullObject) {
          const ox = prev.getOoxml(); await ctx.sync();
          if (!/Letter tab/.test(ox.value || '')) prev.delete();
        }
      }
      await ctx.sync();
      return '';
    });
    if (done) { say(msg, done, 'bad'); return; }
    state.tab = { on: on, words: words };
    setDocSetting('Equinox.taboff', on ? '' : words);
    // a new letter not yet saved: its file name and subject follow the tab
    if (!state.doc.name && !docSaved().id && r.fileName) { setDocFileName(r.fileName); showFileName(r.fileName); }
    if (r.subject !== undefined && (!docSubject() || docSubject() === state.stdSubject)) {
      state.stdSubject = r.subject; setDocSubject(r.subject); $('subjIn').value = r.subject;
    }
    say(msg, on ? 'Tab: ' + words : 'Tab off.', 'good');
  } catch (e) { say(msg, e.message, 'bad'); }
}

// ---------- 7.2 PDF to Drive and Gmail ----------
function documentPdfBase64() {
  return new Promise(function (resolve, reject) {
    Office.context.document.getFileAsync(Office.FileType.Pdf, { sliceSize: 4194304 }, function (r) {
      if (r.status !== Office.AsyncResultStatus.Succeeded) { reject(new Error(r.error && r.error.message || 'Word could not make the PDF')); return; }
      const file = r.value, n = file.sliceCount, parts = [];
      const next = function (i) {
        file.getSliceAsync(i, function (s) {
          if (s.status !== Office.AsyncResultStatus.Succeeded) { file.closeAsync(); reject(new Error(s.error && s.error.message || 'Word could not make the PDF')); return; }
          parts[i] = s.value.data;
          if (i + 1 < n) next(i + 1); else { file.closeAsync(); resolve(toBase64(parts)); }
        });
      };
      next(0);
    });
  });
}
// ---------- 7.3 Export: the one export window, as in Studio ----------
// File name and subject (the letter's own), then where each file goes: Drive, Equinox, attached to the Gmail
// draft. Nothing ticked to start. The document as Word has it and Word's own PDF go up; the script's one sending
// step does the rest (Drive through the one saver, Equinox through the filer, one watched draft).
const X = { picked: {}, tab: '', body: 'cover' };
function recipientLabel() {
  const r = ((state.letter && state.letter.recipients) || []).filter(function (x) { return x.key === state.recipient; })[0];
  return r ? r.label : 'the client';
}
function exportName() {
  const saved = (docSaved().name || '').replace(/\.docx$/i, '');
  return saved || docFileName() || String(state.doc.name || '').replace(/\.(docx?|pdf)$/i, '');
}
async function openExport() {
  try {
    if (!state.code) { say($('msg'), 'Choose the matter first.', 'bad'); return; }
    await lettersReady();
  } catch (e) { say($('msg'), e.message, 'bad'); return; }
  state.doc = docInfo();
  $('xFor').textContent = 'Filled for ' + recipientLabel() + ' · ' + state.code;
  $('xName').value = exportName();
  $('xSubject').value = $('subjIn').value;
  document.querySelectorAll('#xwin input[type=checkbox]').forEach(function (x) { x.checked = false; });
  X.picked = {}; X.tab = ''; $('xPicked').textContent = ''; $('xPicker').hidden = true; $('xAttach').value = 'none'; setBody('cover');
  document.querySelectorAll('#xMore button[data-pt]').forEach(function (b) { b.classList.remove('on'); });
  $('xMsg').textContent = ''; $('xOut').innerHTML = ''; $('xGo').disabled = false; $('xClose').textContent = 'Cancel';
  renderMail();
  showDraftParts();
  $('main').hidden = true; $('settings').hidden = true; $('xwin').hidden = false;
  window.scrollTo(0, 0);
}
function closeExport() {
  $('xwin').hidden = true; $('main').hidden = false;
}
function showDraftParts() { $('xMore').hidden = !$('xDraft').checked; }
// the message: a cover email with the letter attached, or the letter itself as the email
function setBody(v) {
  X.body = v;
  document.querySelectorAll('#xMore button[data-body]').forEach(function (b) { b.classList.toggle('on', b.getAttribute('data-body') === v); });
  // the letter as the email is made in Studio, which has its own layout, addresses and attachments
  $('xCoverParts').hidden = v === 'letter'; $('xLetterNote').hidden = v !== 'letter';
  $('xGo').textContent = v === 'letter' && $('xDraft').checked ? 'Export and open in Studio' : 'Export';
}
// Add from Drive… / Add from Equinox…: each opens its own list; pressing it again closes it
function togglePicker(tab) {
  const open = X.tab === tab && !$('xPicker').hidden;
  document.querySelectorAll('#xMore button[data-pt]').forEach(function (b) { b.classList.toggle('on', !open && b.getAttribute('data-pt') === tab); });
  if (open) { $('xPicker').hidden = true; X.tab = ''; return; }
  $('xPicker').hidden = false; pickerTab(tab);
}
// Letter as email: the letter as it is now in Word, as Studio's letter HTML (equinox-studio-html-word.md, read the
// other way): each paragraph's Word style becomes its class (Letter Subject → letter-subject; Normal → none;
// Heading 1-3, Quote and the List styles their tags), with its bold, italic, underline, links and pictures, tables
// as tables and the letter tab as <p class="letter-tab">. Formatting set straight on text beyond those is left out:
// Master.docx's styles decide the look, as in Studio.
const BUILTIN_TAG = { Heading1: 'h1', Heading2: 'h2', Heading3: 'h3', Quote: 'blockquote' };
function styleClass(name) { return String(name || '').trim().toLowerCase().replace(/\s+/g, '-'); }
function picMime(b) { return /^iVBOR/.test(b) ? 'image/png' : /^R0lG/.test(b) ? 'image/gif' : /^PHN2|^PD94/.test(b) ? 'image/svg+xml' : 'image/jpeg'; }
// one paragraph's words, from Word's HTML of it: text, b / i / u, links, character styles, pictures (in order)
function inlineHtml(html, pics) {
  const d = new DOMParser().parseFromString(html, 'text/html');
  let n = 0;
  const walk = function (node) {
    if (node.nodeType === 3) return esc(node.nodeValue.replace(/[\r\n]+/g, ' ').replace(/[ \t]+/g, ' '));
    if (node.nodeType !== 1) return '';
    const tag = node.tagName.toLowerCase();
    if (/^(style|script|head|title|meta|o:p)$/.test(tag)) return '';
    if (tag === 'img' || tag === 'v:imagedata' || tag === 'v:shape') {
      if (tag === 'v:shape' && node.querySelector('img')) return walk(node.querySelector('img'));
      const p = pics[n++]; if (!p || !p.b) return '';
      return '<img src="data:' + picMime(p.b) + ';base64,' + p.b + '"' + (p.w ? ' style="width:' + Math.round(p.w * 96 / 72) + 'px"' : '') + '>';
    }
    if (tag === 'br') return '<br>';
    const st = (node.getAttribute('style') || '').toLowerCase();
    let inner = Array.prototype.map.call(node.childNodes, walk).join('');
    if (!inner) return '';
    const cls = node.getAttribute('class') || '';
    if (tag === 'span' && cls && !/^mso/i.test(cls)) inner = '<span class="' + esc(cls.replace(/([a-z0-9])([A-Z])/g, '$1-$2').toLowerCase()) + '">' + inner + '</span>';
    if (tag === 'u' || /text-decoration:[^;]*underline/.test(st)) inner = '<u>' + inner + '</u>';
    if (tag === 'i' || tag === 'em' || /font-style:\s*italic/.test(st)) inner = '<em>' + inner + '</em>';
    if (tag === 'b' || tag === 'strong' || /font-weight:\s*(bold|[6-9]00)/.test(st)) inner = '<strong>' + inner + '</strong>';
    if (tag === 'a' && node.getAttribute('href') && !/^#/.test(node.getAttribute('href'))) inner = '<a href="' + esc(node.getAttribute('href')) + '">' + inner + '</a>';
    return inner;
  };
  const root = d.body.querySelector('p, h1, h2, h3, h4, h5, h6, li, div') || d.body;
  return walk(root).replace(/^\s+|\s+$/g, '');
}
function documentStudioHtml() {
  return Word.run(async function (ctx) {
    const ps = ctx.document.body.paragraphs;
    ps.load('items/style,items/styleBuiltIn,items/alignment,items/tableNestingLevel,items/text');
    await ctx.sync();
    const items = ps.items.map(function (p) {
      const it = { p: p, html: p.getHtml(), cc: p.contentControls, pcc: p.parentContentControlOrNullObject, pics: p.inlinePictures,
        cell: p.tableNestingLevel > 0 ? p.parentTableCellOrNullObject : null };
      it.cc.load('items/tag,items/title'); it.pcc.load('tag,title,isNullObject'); it.pics.load('items/width');
      if (it.cell) it.cell.load('rowIndex,cellIndex,isNullObject');
      return it;
    });
    await ctx.sync();
    items.forEach(function (it) { it.b64 = it.pics.items.map(function (x) { return { w: x.width, r: x.getBase64ImageSrc() }; }); });
    await ctx.sync();
    const out = [], lists = [];
    let table = null, tabDone = false;
    const closeLists = function (to) { while (lists.length > to) out.push('</li></' + lists.pop() + '>'); };
    const closeTable = function () {
      if (!table) return;
      out.push('<table>' + table.map(function (row) { return '<tr>' + (row || []).map(function (c) { return '<td' + (c.align ? ' align="' + c.align + '"' : '') + '>' + c.parts.filter(Boolean).join('<br>') + '</td>'; }).join('') + '</tr>'; }).join('') + '</table>');
      table = null;
    };
    items.forEach(function (it) {
      const p = it.p, pics = it.b64.map(function (x) { return { w: x.w, b: x.r.value }; });
      const tabCc = [it.pcc].concat(it.cc.items).filter(function (c) { return c && !c.isNullObject && c.tag === 'eqx-letter-tab'; })[0];
      const align = { Centered: 'center', Right: 'right', Justified: 'justify' }[p.alignment] || '';
      if (tabCc) {
        closeLists(0); closeTable();
        if (!tabDone) out.push('<p class="letter-tab">' + esc(tabCc.title || p.text.trim()) + '</p>');
        tabDone = true; return;
      }
      const words = inlineHtml(it.html.value, pics);
      if (it.cell && !it.cell.isNullObject) {
        closeLists(0);
        const r = it.cell.rowIndex, c = it.cell.cellIndex;
        table = table || [];
        table[r] = table[r] || []; table[r][c] = table[r][c] || { parts: [], align: align };
        table[r][c].parts.push(words);
        return;
      }
      closeTable();
      const bi = String(p.styleBuiltIn || ''), lm = /^List(Bullet|Number)(\d?)$/.exec(bi);
      if (lm) {
        const kind = lm[1] === 'Number' ? 'ol' : 'ul', lvl = Number(lm[2] || 1);
        if (lists.length < lvl) { while (lists.length < lvl) { lists.push(kind); out.push('<' + kind + '><li>'); } }
        else {
          closeLists(lvl);   // out of any deeper list
          if (lists[lvl - 1] === kind) out.push('</li><li>');
          else { closeLists(lvl - 1); lists.push(kind); out.push('<' + kind + '><li>'); }
        }
        out.push(words);
        return;
      }
      closeLists(0);
      const tag = BUILTIN_TAG[bi] || 'p';
      const cls = tag === 'p' && bi !== 'Normal' ? styleClass(p.style) : '';
      out.push('<' + tag + (cls ? ' class="' + esc(cls) + '"' : '') + (align ? ' align="' + align + '"' : '') + '>' + (words || '&nbsp;') + '</' + tag + '>');
    });
    closeLists(0); closeTable();
    return out.join('\n');
  });
}
function pickedCount() { const n = Object.keys(X.picked).length; return n ? n + ' other file' + (n === 1 ? '' : 's') : ''; }
async function pickerTab(tab) {
  X.tab = tab;
  $('xPickHd').textContent = tab === 'eqx' ? 'The matter\'s Equinox documents' : 'The matter\'s Drive folder';
  const box = $('xPickList'); box.innerHTML = '<div class="grp">Loading…</div>';
  try {
    const R = await call('picker', { code: state.code, tab: tab });
    if (X.tab !== tab) return;
    const s = tab === 'eqx' ? 'q' : 'd';
    const rows = [];
    (R.groups || []).forEach(function (g) {
      if (g.title) rows.push('<div class="grp">' + esc(g.title) + '</div>');
      g.items.forEach(function (it) {
        const k = s + '|' + it.value;
        rows.push('<label><input type="checkbox" data-pk="' + esc(k) + '"' + (X.picked[k] ? ' checked' : '') + '><span>' + esc(it.name) + '<br><span class="meta">' + esc(it.info || '') + '</span></span></label>');
      });
    });
    box.innerHTML = rows.join('') || '<div class="grp">' + esc(R.error || R.empty || 'Nothing here.') + '</div>';
  } catch (e) { box.innerHTML = '<div class="grp bad">' + esc(e.message) + '</div>'; }
}
async function doExport() {
  const opt = { word: {}, pdf: {}, email: {} }, start = {};
  document.querySelectorAll('#xwin input[data-f]').forEach(function (x) { opt[x.getAttribute('data-f')][x.getAttribute('data-k')] = x.checked; });
  document.querySelectorAll('#xwin input[data-s]').forEach(function (x) { start[x.getAttribute('data-s')] = opt.email.draft && x.checked; });
  const any = function (o) { return !!(o.drive || o.equinox); };
  if (!any(opt.word) && !any(opt.pdf) && !opt.email.draft) { say($('xMsg'), 'Tick at least one.', 'bad'); return; }
  // Letter as email is made in Studio, from the letter as it is now (toStudio); a cover email is made here
  const asLetter = opt.email.draft && X.body === 'letter', draft = opt.email.draft && !asLetter;
  const attach = draft ? $('xAttach').value : 'none';
  const needWord = any(opt.word) || attach === 'word' || attach === 'both', needPdf = any(opt.pdf) || attach === 'pdf' || attach === 'both';
  const doFiles = any(opt.word) || any(opt.pdf) || draft;
  const out = $('xOut');
  await busy($('xGo'), async function () {
    try {
      say($('xMsg'), '');
      const req = { code: state.code, recipient: state.recipient, name: $('xName').value.trim(), word: opt.word, pdf: opt.pdf, email: { draft: draft, attach: attach }, start: start,
        subject: $('xSubject').value.trim(), replaceId: docSaved().id || '' };
      if (draft) {
        const M = state.mail || { to: [], cc: [], bcc: [] };
        req.to = M.to; req.cc = M.cc; req.bcc = M.bcc;
        req.emailTemplateId = state.emailTpl || (((state.templates || []).filter(function (t) { return t.id === $('tplSel').value; })[0]) || {}).email || '';
        const p = { d: [], q: [] };
        Object.keys(X.picked).forEach(function (k) { p[k.slice(0, 1)].push(k.slice(2)); });
        req.picked = p;
      }
      if (needWord) { out.innerHTML = '<div class="muted">Reading the document…</div>'; req.docxBase64 = await documentBase64(); }
      if (needPdf) { out.innerHTML = '<div class="muted">Making the PDF…</div>'; req.pdfBase64 = await documentPdfBase64(); }
      if (doFiles) out.innerHTML = '<div class="muted">Exporting…</div>';
      const r = doFiles ? await call('exportLetter', req) : { done: [], warnings: [] };
      markDocMatter(state.code);
      // the subject as given here, kept with the document as the pane's own is
      const subj = $('xSubject').value.trim(); $('subjIn').value = subj || state.stdSubject || ''; setDocSubject(subj && subj !== state.stdSubject ? subj : '');
      if (r.fileId) {
        const was = docSaved();
        setDocSaved({ id: r.fileId, name: r.name, url: 'https://drive.google.com/file/d/' + r.fileId + '/view', folderUrl: r.folderUrl,
          drivePath: was.id === r.fileId ? was.drivePath : '', mine: was.id === r.fileId ? !!was.mine : false });
        if ($('fileNameNow')) $('fileNameNow').textContent = r.name;
        if ($('openDocBtn')) $('openDocBtn').disabled = false;
      }
      out.innerHTML = '<div class="good">Exported, to ' + esc(r.recipient || '') + ':</div>' + (r.done || []).map(function (d) {
        return '<div><b>' + esc(d.what) + '</b> → ' + esc(d.where) + ': ' + (d.url ? '<a data-href="' + esc(d.url) + '">' + esc(d.name) + '</a>' : esc(d.name)) + (d.outcome ? ' — ' + esc(d.outcome) : '') + '</div>';
      }).join('') + (r.warnings || []).map(function (w) { return '<div class="bad">' + esc(w) + '</div>'; }).join('') +
        (r.folderUrl ? '<div><a data-href="' + esc(r.folderUrl) + '">Open the Drive folder</a></div>' : '');
      $('xClose').textContent = 'Done';
      if (r.draftUrl) openLink(r.draftUrl);
      if (asLetter) {
        const head = doFiles ? out.innerHTML : '';
        out.innerHTML = head + '<div class="muted">Reading the letter for Studio…</div>';
        const t = ((state.templates || []).filter(function (x) { return x.id === $('tplSel').value; })[0]) || {};
        const h = await call('toStudio', { code: state.code, recipient: state.recipient, template: t.name || '', html: await documentStudioHtml(),
          name: $('xName').value.trim(), subject: $('xSubject').value.trim(), mail: state.mail || null });
        out.innerHTML = head + '<div class="good">Opened in Studio as Letter as email: choose the layout, addresses and attachments there, then Export.</div>' +
          '<div><a data-href="' + esc(h.url) + '">Open Studio again</a></div>';
        openLink(h.url);
      }
    } catch (e) { out.innerHTML = '<div class="bad">' + esc(e.message) + '</div>'; }
  });
}

// ---------- ribbon buttons ----------
// Each Equinox-tab button opens this pane with ?do=… ; the action runs once the matter is known.
function runIntent() {
  const what = state.intent; state.intent = '';
  if (!what || !state.code) return;
  const go = { letter: function () { $('letterAct').scrollIntoView(); $('tplSel').focus(); }, build: buildLetter, fill: function () { fillFields(); }, pdf: openExport, email: openExport, export: openExport, file: fileToEquinox }[what];
  if (go) setTimeout(go, 50);
}

// ---------- wiring ----------
function wire() {
  $('gear').onclick = function () { $('settings').hidden ? openSettings('') : closeSettings(); };
  $('saveSettings').onclick = saveSettings;
  $('closeSettings').onclick = closeSettings;
  $('showToken').onclick = function () { const t = $('setToken'); t.type = t.type === 'password' ? 'text' : 'password'; this.textContent = t.type === 'password' ? 'Show' : 'Hide'; };
  $('codeForm').onsubmit = typed;
  $('recent').onclick = pickRecent;
  $('matches').onclick = function (e) { const b = e.target.closest('.pill'); if (b) select(b.getAttribute('data-code')); };
  $('fileBtn').onclick = fileToEquinox;
  $('sumBtn').onclick = insertSummary;
  $('docsBtn').onclick = showDocs;
  $('docFilter').oninput = function () { if (state.docs) renderDocs(); };
  $('docList').onclick = function (e) { const li = e.target.closest('li[data-id]'); if (li) checkout(li.getAttribute('data-id')); };
  $('letterBtn').onclick = newLetter;
  $('fillBtn').onclick = function () { fillFields(); };
  $('exportBtn').onclick = openExport;
  $('xClose').onclick = closeExport;
  $('xGo').onclick = doExport;
  // the draft's own choices show only once it is ticked
  $('xDraft').onchange = function () { showDraftParts(); setBody(X.body); };
  document.querySelectorAll('#xMore button[data-body]').forEach(function (b) { b.onclick = function () { setBody(b.getAttribute('data-body')); }; });
  document.querySelectorAll('#xMore button[data-pt]').forEach(function (b) { b.onclick = function () { togglePicker(b.getAttribute('data-pt')); }; });
  $('xPickList').onchange = function (e) {
    const k = e.target.getAttribute('data-pk'); if (!k) return;
    if (e.target.checked) X.picked[k] = 1; else delete X.picked[k];
    $('xPicked').textContent = pickedCount();
  };
  $('tabOn').onchange = applyTab;
  $('tabIn').onchange = function () { if ($('tabOn').checked || !this.value.trim()) applyTab(); else setDocSetting('Equinox.taboff', this.value.trim()); };
  $('subjIn').oninput = function () { const v = this.value.trim(); setDocSubject(v && v !== state.stdSubject ? v : ''); };
  $('subjIn').onchange = function () { if (!this.value.trim()) this.value = state.stdSubject || ''; };
  $('mailTo').onchange = function (e) {
    const k = e.target.getAttribute('data-k'); if (!k || !e.target.value || !state.mail) return;
    state.mail[k].push(e.target.value); renderMail();
  };
  $('mailTo').onclick = function (e) {
    const b = e.target.closest('button[data-k]'); if (!b || !state.mail) return;
    state.mail[b.getAttribute('data-k')].splice(Number(b.getAttribute('data-i')), 1); renderMail();
  };
  $('recipSel').onchange = function () { state.recipient = this.value; state.recipientChosen = true; loadLetter(state.code).catch(function (e) { say($('msg'), e.message, 'bad'); }); };
  $('tplSel').onchange = function () { if (!state.recipientChosen && state.code) loadLetter(state.code).catch(function () {}); };
  document.body.addEventListener('click', function (e) {
    const a = e.target.closest('a[data-href]'); if (a) { e.preventDefault(); openLink(a.getAttribute('data-href')); }
    if (e.target.id === 'openCopy') openCopy();
  });
  $('ver').textContent = PANE_VERSION;
}

if (typeof Office !== 'undefined') {
  Office.onReady(function (info) {
    wire();
    try { state.intent = new URLSearchParams(location.search).get('do') || ''; } catch (e) { state.intent = ''; }
    if (info.host !== Office.HostType.Word) { $('docLine').textContent = 'Open this page from Word (Home → Equinox).'; return; }
    start();
  });
} else {
  document.addEventListener('DOMContentLoaded', function () { wire(); $('docLine').textContent = 'Open this page from Word (Home → Equinox).'; });
}
