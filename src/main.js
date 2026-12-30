import './style.css';
import logo from './logo.png';
import mammoth from 'mammoth/mammoth.browser.min.js';
import * as XLSX from 'xlsx';
import JSZip from 'jszip';
import * as pdfjsLib from 'pdfjs-dist/legacy/build/pdf.js';
import workerUrl from 'pdfjs-dist/legacy/build/pdf.worker.min.js?url';
import { Capacitor, registerPlugin } from '@capacitor/core';
import { App as CapApp } from '@capacitor/app';
import { StatusBar, Style } from '@capacitor/status-bar';

pdfjsLib.GlobalWorkerOptions.workerSrc = workerUrl;

/* ---------- Utilidades ---------- */
const $ = s => document.querySelector(s);
const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));
const fold = s => s.replace(/[\u00C0-\u024F]/g, c => c.normalize('NFD')[0]).toLowerCase();
const fsize = b => b < 1024 ? b + ' B' : b < 1048576 ? (b / 1024).toFixed(1) + ' KB' : (b / 1048576).toFixed(1) + ' MB';
const clamp = (v, a, b) => Math.min(b, Math.max(a, v));
const lsGet = (k, d) => { try { const v = localStorage.getItem(k); return v == null ? d : JSON.parse(v); } catch (e) { return d; } };
const lsSet = (k, v) => { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} };
const MAXHITS = 2000, MAX_ITEMS = 40, MAX_STORE = 30 * 1048576, REF = .35;
const KINDS = { docx: 'WORD', xlsx: 'EXCEL', xls: 'EXCEL', csv: 'EXCEL', pptx: 'POWERPOINT', pdf: 'PDF', txt: 'TXT' };
const ICON = { WORD: 'W', EXCEL: 'X', POWERPOINT: 'P', PDF: 'PDF', TXT: 'TXT' };
const TAG = 'All-in-One Document Reader';
document.querySelectorAll('.logoimg').forEach(i => { i.src = logo; });
$('#ab-ver').textContent = __APP_VERSION__;
$('#ab-build').textContent = __APP_BUILD__;

const app = $('#app'), views = $('#views');
const state = { kind: null, view: 'home', pdf: null, sheets: null, zoom: 1, id: null, chrome: true, pg: null };
const S = Object.assign({ rs: 1, tap: true, swipe: true }, lsGet('lector-set', {}));
const saveSet = () => lsSet('lector-set', S);
let query = '', hits = [], cur = -1, stoken = 0, ttimer, progN = 0;
const scrolls = {};
const prog = (ms = 700) => { progN++; setTimeout(() => { progN--; }, ms); };  // desplazamientos hechos por la app

function toast(msg) {
  const t = $('#toast'); t.textContent = msg; t.classList.add('show');
  clearTimeout(ttimer); ttimer = setTimeout(() => t.classList.remove('show'), 2800);
}

/* ---------- Tema ---------- */
const root = document.documentElement;
const THEMES = ['light', 'dark', 'black'];
const isDark = () => root.dataset.theme ? root.dataset.theme !== 'light' : matchMedia('(prefers-color-scheme: dark)').matches;
function paintTheme() {
  $('#theme').textContent = root.dataset.theme === 'black' ? '●' : isDark() ? '☾' : '☀';
  document.querySelectorAll('[data-th]').forEach(b => b.classList.toggle('on', (root.dataset.theme || 'auto') === b.dataset.th));
  if (Capacitor.isNativePlatform()) {
    StatusBar.setBackgroundColor({ color: root.dataset.theme === 'black' ? '#0a0a0c' : isDark() ? '#101c31' : '#ffffff' }).catch(() => {});
    StatusBar.setStyle({ style: isDark() ? Style.Dark : Style.Light }).catch(() => {});
  }
}
function setTheme(t) {
  if (t === 'auto') { delete root.dataset.theme; try { localStorage.removeItem('lector-tema'); } catch (e) {} }
  else { root.dataset.theme = t; try { localStorage.setItem('lector-tema', t); } catch (e) {} }
  paintTheme();
}
try { const s = localStorage.getItem('lector-tema'); if (s) root.dataset.theme = s; } catch (e) {}
paintTheme();
$('#theme').onclick = () => { const c = root.dataset.theme || (isDark() ? 'dark' : 'light'); setTheme(THEMES[(THEMES.indexOf(c) + 1) % THEMES.length]); };
document.querySelectorAll('[data-th]').forEach(b => { b.onclick = () => setTheme(b.dataset.th); });

/* ---------- Vistas y barras que se ocultan ---------- */
function setChrome(on) { state.chrome = on; app.classList.toggle('chrome', on); }
setChrome(true);
function showView(v) {
  scrolls[state.view] = views.scrollTop;                 // recordar dónde estaba cada pestaña
  state.view = v;
  ['home', 'doc', 'hist', 'about'].forEach(n => $('#v-' + n).classList.toggle('on', n === v));
  $('#n-read').classList.toggle('on', v === 'home' || v === 'doc');
  $('#n-hist').classList.toggle('on', v === 'hist');
  $('#n-about').classList.toggle('on', v === 'about');
  app.classList.toggle('reading', v === 'doc');
  if (v === 'hist') renderHist();
  if (v === 'home') renderRecent();
  prog(900); views.scrollTop = scrolls[v] || 0;         // y volver exactamente ahí
  if (v === 'doc') { setChrome(true); if (state.kind === 'PDF' && state.pdf) { computeTops(); refreshPdf(); } updatePageUI(); }
  else setChrome(true);
}
$('#n-read').onclick = () => showView(state.kind ? 'doc' : 'home');
$('#n-hist').onclick = () => showView('hist');
$('#n-about').onclick = () => showView('about');
$('#seeall').onclick = () => showView('hist');
$('#close').onclick = () => closeDoc();

function teardownDoc() {
  if (state.pdf && state.pdf.obs) state.pdf.obs.disconnect();
  state.pdf = null; state.sheets = null; hits = []; cur = -1;
  $('#out').innerHTML = ''; resetZoom();
}
function closeDoc() {
  savePos(); lsSet('lector-last', null);
  closeSearch(); closeSheet(); closeToc(); stoken++;
  teardownDoc(); state.kind = null; state.id = null; state.pg = null;
  $('#pill').hidden = true;
  showView('home');
}

/* ---------- Historial (datos en localStorage, copias de los archivos en IndexedDB) ---------- */
const loadH = () => lsGet('lector-hist', []);
const saveH = h => lsSet('lector-hist', h);
const makeId = f => f.name + '|' + f.size;
function idb() {
  return new Promise((res, rej) => {
    const r = indexedDB.open('lector-db', 1);
    r.onupgradeneeded = () => r.result.createObjectStore('blobs');
    r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
  });
}
async function blobOp(mode, fn) {
  const d = await idb();
  return new Promise((res, rej) => {
    const t = d.transaction('blobs', mode); const rq = fn(t.objectStore('blobs'));
    t.oncomplete = () => res(rq && rq.result); t.onerror = t.onabort = () => rej(t.error);
  });
}
async function addHistory(f, kind, id, haveCopy) {
  let h = loadH();
  const old = h.find(e => e.id === id) || h.find(e => e.name === f.name && e.size === f.size);
  const stale = h.filter(e => e.name === f.name && e.size === f.size && e.id !== id).map(e => e.id);
  h = h.filter(e => !(e.name === f.name && e.size === f.size));
  let saved = f.size > 0 && f.size <= MAX_STORE;
  if (saved && !(haveCopy && old && old.saved)) {
    try { await blobOp('readwrite', s => s.put(f, id)); } catch (e) { saved = false; }   // se guarda el archivo original, nunca un buffer ya consumido
  }
  h.unshift(Object.assign({}, old || {}, { id, name: f.name, kind, size: f.size, t: Date.now(), saved }));
  const drop = h.splice(MAX_ITEMS).map(e => e.id).concat(stale);
  saveH(h);
  for (const d of drop) { try { await blobOp('readwrite', s => s.delete(d)); } catch (x) {} }
}
function ago(t) {
  const m = Math.floor((Date.now() - t) / 60000);
  if (m < 1) return 'ahora'; if (m < 60) return 'hace ' + m + ' min';
  const h = Math.floor(m / 60); if (h < 24) return 'hace ' + h + ' h';
  const d = Math.floor(h / 24); if (d < 7) return 'hace ' + d + ' d';
  return new Date(t).toLocaleDateString('es');
}
function listHtml(items) {
  return items.map(e => `<div class="item" role="button" tabindex="0" data-id="${esc(e.id)}">
    <div class="ico k-${e.kind}">${ICON[e.kind]}</div>
    <div class="t"><b>${esc(e.name)}</b><small>${fsize(e.size)}${e.pt ? ', ' + esc(e.pt) : ''}, ${ago(e.t)}</small></div>
    <button class="del" data-del="${esc(e.id)}" aria-label="Quitar del historial">✕</button></div>`).join('');
}
function renderRecent() {
  const h = loadH().slice(0, 3);
  $('#recent-wrap').hidden = !h.length;
  $('#recent').innerHTML = listHtml(h);
}
function renderHist() {
  const q = fold($('#hq').value.trim());
  const all = loadH(), h = all.filter(e => !q || fold(e.name).includes(q));
  $('#clearh').hidden = !all.length;
  $('#hlist').innerHTML = h.length ? listHtml(h)
    : `<div class="empty">${all.length ? 'Ningún archivo coincide con tu búsqueda.' : 'Aún no has abierto archivos. Los que abras aparecerán aquí para volver a abrirlos.'}</div>`;
}
async function reopen(id, silent) {
  const e = loadH().find(x => x.id === id); if (!e) return false;
  let blob = null;
  try { blob = await blobOp('readonly', s => s.get(id)); } catch (x) {}
  if (!blob || !blob.size) {
    const h = loadH(), t = h.find(x => x.id === id); if (t) { t.saved = false; saveH(h); }
    if (!silent) toast('La copia guardada de este archivo no es válida. Ábrelo una vez desde «Elegir archivo» o desde tu gestor de archivos y quedará bien guardado.');
    return false;
  }
  await openFile(new File([blob], e.name, { type: blob.type || '' }), id);
  return true;
}
function histClick(ev) {
  const del = ev.target.closest('[data-del]');
  if (del) {
    ev.stopPropagation(); const id = del.dataset.del;
    saveH(loadH().filter(e => e.id !== id)); blobOp('readwrite', s => s.delete(id)).catch(() => {});
    if (lsGet('lector-last', null) === id) lsSet('lector-last', null);
    renderHist(); renderRecent(); return;
  }
  const it = ev.target.closest('.item'); if (it) reopen(it.dataset.id);
}
$('#hlist').onclick = histClick; $('#recent').onclick = histClick;
$('#hq').oninput = renderHist;
$('#clearh').onclick = () => {
  if (!confirm('¿Borrar todo el historial? También se eliminan las copias guardadas y la posición de lectura.')) return;
  saveH([]); lsSet('lector-last', null); blobOp('readwrite', s => s.clear()).catch(() => {}); renderHist();
};

/* ---------- Memoria de lectura: posición exacta de cada archivo ---------- */
function pageAtTop(tops, y) {
  let lo = 0, hi = tops.length - 1, r = 0;
  while (lo <= hi) { const m = (lo + hi) >> 1; if (tops[m] <= y) { r = m; lo = m + 1; } else hi = m - 1; }
  return r + 1;
}
const slideEls = () => [...document.querySelectorAll('#out .slide')];
function slideTops() { const vr = views.getBoundingClientRect().top; return slideEls().map(e => e.getBoundingClientRect().top - vr + views.scrollTop); }
function slideHs() { return slideEls().map(e => e.getBoundingClientRect().height || 1); }
function curPos() {
  const k = state.kind; if (!k) return null;
  const max = Math.max(1, views.scrollHeight - views.clientHeight);
  if (k === 'PDF' && state.pdf) {
    const P = state.pdf;
    if (P.mode === 'read') return { k, mode: 'read', p: P.rpage, f: clamp(views.scrollTop / max, 0, 1) };
    if (!P.tops.length) return { k, mode: 'orig', p: 1, f: 0, z: P.zoom };
    const ref = views.scrollTop + views.clientHeight * REF, p = pageAtTop(P.tops, ref);
    return { k, mode: 'orig', p, f: clamp((ref - P.tops[p - 1]) / P.hs[p - 1], 0, 1), z: P.zoom };
  }
  if (k === 'POWERPOINT') {
    const t = slideTops(), hs = slideHs(); if (!t.length) return { k, p: 1, f: 0, z: state.zoom };
    const ref = views.scrollTop + views.clientHeight * REF, p = pageAtTop(t, ref);
    return { k, p, f: clamp((ref - t[p - 1]) / hs[p - 1], 0, 1), z: state.zoom };
  }
  if (k === 'EXCEL' && state.sheets) {
    const sc = $('#out .sheet-x');
    return { k, sheet: state.sheets.current, st: sc ? sc.scrollTop : 0, sl: sc ? sc.scrollLeft : 0, z: state.zoom };
  }
  return { k, f: clamp(views.scrollTop / max, 0, 1) };
}
function savePos() {
  if (!state.kind || !state.id || state.view !== 'doc') return;
  const pos = curPos(); if (!pos) return;
  const h = loadH(), e = h.find(x => x.id === state.id); if (!e) return;
  e.pos = pos;
  const i = pageInfo();
  e.pt = i ? (state.kind === 'POWERPOINT' ? 'Diap. ' : 'Pág. ') + i.cur + '/' + i.total : (state.kind === 'EXCEL' ? pos.sheet : '');
  saveH(h); lsSet('lector-last', state.id);
}
function restoreFrac(pos) {
  if (!pos || !(pos.f > 0)) return;
  const go = () => { prog(900); views.scrollTop = pos.f * Math.max(0, views.scrollHeight - views.clientHeight); };
  go(); setTimeout(go, 250);
}

/* ---------- Página actual, barra de progreso y pasar páginas ---------- */
function pageInfo() {
  const k = state.kind; if (!k || k === 'EXCEL') return null;
  if (k === 'PDF' && state.pdf) {
    const P = state.pdf, n = P.doc.numPages;
    const c = P.mode === 'read' ? P.rpage : (P.tops.length ? pageAtTop(P.tops, views.scrollTop + views.clientHeight * REF) : 1);
    return { cur: c, total: n, label: 'Página ' + c + ' de ' + n };
  }
  if (k === 'POWERPOINT') {
    const t = slideTops(); if (!t.length) return null;
    const c = pageAtTop(t, views.scrollTop + views.clientHeight * REF);
    return { cur: c, total: t.length, label: 'Diapositiva ' + c + ' de ' + t.length };
  }
  const ch = views.clientHeight, step = ch * .9, max = Math.max(0, views.scrollHeight - ch);
  const total = Math.max(1, Math.ceil(max / step) + 1);
  const c = views.scrollTop >= max - 3 ? total : Math.min(total, Math.floor(views.scrollTop / step + 1e-4) + 1);
  return { cur: c, total, label: 'Página ' + c + ' de ' + total };
}
function updatePageUI() {
  const i = pageInfo(); state.pg = i;
  const pill = $('#pill'); if (!i) { pill.hidden = true; return; }
  pill.hidden = false; pill.textContent = i.cur + ' / ' + i.total;
  $('#plabel').textContent = i.label;
  const r = $('#prange'); r.max = i.total; r.value = i.cur; r.disabled = i.total < 2;
}
function gotoPage(n, smooth) {
  const i = state.pg; if (!i) return; n = clamp(Math.round(n), 1, i.total);
  const k = state.kind, beh = smooth ? 'smooth' : 'auto';
  prog(1000);
  if (k === 'PDF') {
    const P = state.pdf; if (P.mode === 'read') { renderReadPage(n, 'top'); return; }
    views.scrollTo({ top: P.tops[n - 1] - 6, behavior: beh }); return;
  }
  if (k === 'POWERPOINT') { views.scrollTo({ top: slideTops()[n - 1] - 6, behavior: beh }); return; }
  const ch = views.clientHeight, max = Math.max(0, views.scrollHeight - ch);
  views.scrollTo({ top: n >= i.total ? max : Math.min(max, (n - 1) * ch * .9), behavior: beh });
}
function turn(dir) {
  const i = state.pg, k = state.kind; if (!i || !k) return;
  const edge = dir > 0 ? 'Fin del documento' : 'Inicio del documento';
  if (k === 'PDF' && state.pdf.mode === 'read') {
    const atEnd = views.scrollTop + views.clientHeight >= views.scrollHeight - 24, atTop = views.scrollTop <= 4;
    if (dir > 0) { if (!atEnd) { prog(800); views.scrollBy({ top: views.clientHeight * .88, behavior: 'smooth' }); } else if (i.cur < i.total) renderReadPage(i.cur + 1, 'top', 0, 1); else toast(edge); }
    else { if (!atTop) { prog(800); views.scrollBy({ top: -views.clientHeight * .88, behavior: 'smooth' }); } else if (i.cur > 1) renderReadPage(i.cur - 1, 'end', 0, -1); else toast(edge); }
    return;
  }
  if (k === 'PDF' || k === 'POWERPOINT') {
    let n = i.cur + dir;
    if (dir < 0) {
      const tops = k === 'PDF' ? state.pdf.tops : slideTops();
      if (tops[i.cur - 1] != null && views.scrollTop > tops[i.cur - 1] + 40) n = i.cur;   // primero vuelve al inicio de la página actual
    }
    if (n < 1 || n > i.total) { toast(edge); return; }
    gotoPage(n, true); return;
  }
  const max = views.scrollHeight - views.clientHeight;
  if (dir > 0 && views.scrollTop >= max - 3) { toast(edge); return; }
  if (dir < 0 && views.scrollTop <= 3) { toast(edge); return; }
  prog(800); views.scrollBy({ top: dir * views.clientHeight * .9, behavior: 'smooth' });
}
$('#pprev').onclick = () => turn(-1);
$('#pnext').onclick = () => turn(1);
$('#prange').oninput = e => gotoPage(+e.target.value, false);
$('#plabel').onclick = () => {
  const i = state.pg; if (!i) return;
  const v = prompt('Ir a la página (1 a ' + i.total + '):', i.cur);
  if (v && !isNaN(+v)) gotoPage(+v, false);
};
$('#pill').onclick = () => setChrome(true);

let lastTop = 0, acc = 0, raf = 0, svt = 0;
views.addEventListener('scroll', () => {
  if (state.view !== 'doc' || !state.kind) return;
  const t = views.scrollTop, dy = t - lastTop; lastTop = t;
  if (!progN) {
    acc = Math.sign(dy) === Math.sign(acc) ? acc + dy : dy;
    if (acc > 40 && state.chrome && $('#sbar').hidden && $('#sheet').hidden && document.activeElement.tagName !== 'INPUT') setChrome(false);
    if (t < 8 && !state.chrome) setChrome(true);
  }
  if (!raf) raf = requestAnimationFrame(() => { raf = 0; updatePageUI(); });
  clearTimeout(svt); svt = setTimeout(savePos, 600);
}, { passive: true });

/* toque en el centro: mostrar u ocultar menús; en los bordes: pasar de página */
views.addEventListener('click', e => {
  if (state.view !== 'doc' || !state.kind) return;
  if (e.target.closest('button,input,a,.tabs')) return;
  if (String(getSelection()).length) return;
  const x = e.clientX / innerWidth;
  if (S.tap && state.kind !== 'EXCEL' && (x < .28 || x > .72)) { setChrome(false); turn(x < .28 ? -1 : 1); }
  else setChrome(!state.chrome);
});

/* ---------- Abrir archivos ---------- */
$('#file').onchange = e => { const f = e.target.files[0]; e.target.value = ''; if (f) openFile(f); };
const RENDER = {};
async function openFile(f, idOverride) {
  const ext = f.name.split('.').pop().toLowerCase(), kind = KINDS[ext];
  if (!kind) { toast('Formato no compatible. Usa .docx, .xlsx, .pptx, .pdf o .txt (los .doc y .ppt antiguos hay que guardarlos como .docx y .pptx).'); return; }
  if (state.kind) savePos();
  closeSearch(); closeSheet(); closeToc(); stoken++; teardownDoc();
  const id = idOverride || makeId(f);
  const h = loadH(), entry = h.find(e => e.id === id) || h.find(e => e.name === f.name && e.size === f.size);
  const pos = entry && entry.pos && entry.pos.k === kind ? entry.pos : null;
  state.kind = kind; state.id = id; state.pg = null; scrolls.doc = 0; lastTop = 0; acc = 0;
  $('#dtitle').textContent = f.name;
  app.classList.toggle('nopages', kind === 'EXCEL');
  $('#rbtn').hidden = kind !== 'PDF';
  $('#load').hidden = false; $('#loadtxt').textContent = 'Abriendo ' + f.name + '…';
  applyRs(); showView('doc');
  try {
    const buf = await f.arrayBuffer();
    if (!buf.byteLength) throw new Error('El archivo está vacío o no se pudo leer. Ábrelo de nuevo desde tu gestor de archivos.');
    await RENDER[kind](buf, pos);
    $('#load').hidden = true;
    await addHistory(f, kind, id, !!idOverride);
    updatePageUI(); savePos(); hint();
  } catch (e) {
    console.error(e); $('#load').hidden = true;
    $('#out').innerHTML = '<div class="err">No se pudo abrir el archivo: ' + esc(e.message || e) + '</div>';
    state.kind = null; state.id = null; state.pg = null; $('#pill').hidden = true;
  }
}
function hint() {
  if (lsGet('lector-hint', false)) return; lsSet('lector-hint', true);
  toast('Toca el centro para ver u ocultar los menús y los bordes para pasar de página.');
}

/* ---------- Word ---------- */
RENDER.WORD = async (buf, pos) => {
  const r = await mammoth.convertToHtml({ arrayBuffer: buf });
  $('#out').innerHTML = '<article class="doc">' + (r.value || '<p>El documento está vacío.</p>') + '</article>'
    + (r.messages.length ? '<p class="note">Algunos elementos de formato avanzado pueden no mostrarse.</p>' : '');
  restoreFrac(pos);
};

/* ---------- TXT ---------- */
RENDER.TXT = async (buf, pos) => {
  const text = new TextDecoder('utf-8').decode(buf);
  $('#out').innerHTML = '<article class="doc"><pre>' + esc(text || 'El archivo está vacío.') + '</pre></article>';
  restoreFrac(pos);
};

/* ---------- Excel ---------- */
const colName = n => { let s = ''; n++; while (n > 0) { s = String.fromCharCode(65 + (n - 1) % 26) + s; n = Math.floor((n - 1) / 26); } return s; };
RENDER.EXCEL = async (buf, pos) => {
  const wb = XLSX.read(buf, { type: 'array' });
  const rows = {}, MAX = 1000;
  wb.SheetNames.forEach(n => { rows[n] = XLSX.utils.sheet_to_json(wb.Sheets[n], { header: 1, defval: '', raw: false }); });
  const first = pos && wb.SheetNames.includes(pos.sheet) ? pos.sheet : wb.SheetNames[0];
  state.sheets = { rows, current: first, names: wb.SheetNames, MAX };
  $('#out').innerHTML = '<div class="tabs" id="tabs"></div><div id="grid"></div><p class="note" id="gnote"></p>';
  wb.SheetNames.forEach(n => {
    const b = document.createElement('button'); b.className = 'tab'; b.dataset.name = n; b.textContent = n;
    b.onclick = () => { drawSheet(n); savePos(); }; $('#tabs').appendChild(b);
  });
  if (pos && pos.z) { state.zoom = pos.z; $('#out').style.setProperty('--zx', pos.z); }
  drawSheet(first);
  if (pos) { const sc = $('#out .sheet-x'); if (sc) { sc.scrollTop = pos.st || 0; sc.scrollLeft = pos.sl || 0; } }
  const sc = $('#out .sheet-x'); if (sc) sc.addEventListener('scroll', () => { clearTimeout(svt); svt = setTimeout(savePos, 600); }, { passive: true });
};
function drawSheet(name) {
  const S2 = state.sheets; S2.current = name;
  const all = S2.rows[name], view = all.slice(0, S2.MAX), w = Math.max(1, ...view.map(r => r.length));
  let h = '<div class="sheet-x"><table><thead><tr><th></th>';
  for (let c = 0; c < w; c++) h += '<th>' + colName(c) + '</th>';
  h += '</tr></thead><tbody>';
  view.forEach((r, i) => { h += '<tr><th>' + (i + 1) + '</th>'; for (let c = 0; c < w; c++) h += '<td>' + esc(r[c] ?? '') + '</td>'; h += '</tr>'; });
  $('#grid').innerHTML = h + '</tbody></table></div>';
  $('#gnote').textContent = all.length > S2.MAX ? 'Se muestran las primeras ' + S2.MAX + ' filas de ' + all.length + '.' : all.length + ' filas.';
  document.querySelectorAll('#tabs .tab').forEach(b => b.classList.toggle('on', b.dataset.name === name));
  if (query) applyDom();
}
function sheetBadges() {
  const S2 = state.sheets, fq = fold(query), counts = {};
  S2.names.forEach(n => {
    let k = 0;
    if (fq) for (const r of S2.rows[n].slice(0, S2.MAX)) for (const v of r) if (v !== '' && fold(String(v)).includes(fq)) k++;
    counts[n] = k;
  });
  document.querySelectorAll('#tabs .tab').forEach(b => {
    const n = b.dataset.name; b.innerHTML = esc(n) + (counts[n] ? '<i>' + counts[n] + '</i>' : '');
  });
  if (fq && !counts[S2.current]) { const alt = S2.names.find(n => counts[n]); if (alt) drawSheet(alt); }
}

/* ---------- PowerPoint ---------- */
RENDER.POWERPOINT = async (buf, pos) => {
  const zip = await JSZip.loadAsync(buf);
  const names = Object.keys(zip.files).filter(n => /^ppt\/slides\/slide\d+\.xml$/.test(n))
    .sort((a, b) => parseInt(a.match(/(\d+)\.xml/)[1]) - parseInt(b.match(/(\d+)\.xml/)[1]));
  if (!names.length) throw new Error('No se encontraron diapositivas.');
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  let html = '';
  for (let i = 0; i < names.length; i++) {
    const xml = new DOMParser().parseFromString(await zip.file(names[i]).async('string'), 'application/xml');
    let title = '', body = [];
    xml.querySelectorAll('sp').forEach(sp => {
      const ph = sp.querySelector('ph'), type = ph ? ph.getAttribute('type') : '';
      const paras = [...sp.getElementsByTagNameNS(A, 'p')]
        .map(p => [...p.getElementsByTagNameNS(A, 't')].map(t => t.textContent).join('')).filter(t => t.trim());
      if (!paras.length) return;
      if ((type === 'title' || type === 'ctrTitle') && !title) title = paras.join(' ');
      else if (!['sldNum', 'ftr', 'dt'].includes(type)) body.push(...paras);
    });
    html += '<div class="slide">' + (title ? '<h2>' + esc(title) + '</h2>' : '') + '<div class="body">'
      + body.map(t => '<p>' + esc(t) + '</p>').join('') + '</div><span class="n">' + (i + 1) + ' / ' + names.length + '</span></div>';
  }
  $('#out').innerHTML = '<div class="slides">' + html + '</div><p class="note">Se muestra el texto de cada diapositiva; las imágenes y los diseños complejos no se reproducen.</p>';
  if (pos && pos.z && pos.z !== 1) setZoomGeneric(pos.z, 0, 0);
  if (pos && pos.p) {
    const t = slideTops(), hs = slideHs(), p = clamp(pos.p, 1, t.length);
    const go = () => { prog(900); views.scrollTop = Math.max(0, t[p - 1] + (pos.f || 0) * hs[p - 1] - views.clientHeight * REF); };
    go(); setTimeout(go, 250);
  }
};

/* ---------- PDF: vista original (páginas) ---------- */
RENDER.PDF = async (buf, pos) => {
  // pdf.js se queda con el buffer que recibe (lo "transfiere" y lo vacía): se le entrega una copia
  const doc = await pdfjsLib.getDocument({ data: new Uint8Array(buf.slice(0)) }).promise;
  const P = state.pdf = { doc, pages: [], vps: [], tc: {}, par: {}, zoom: (pos && pos.z) || 1, baseW: 300, obs: null,
    mode: (pos && pos.mode) || 'orig', rpage: 1, rtok: 0, tops: [], hs: [] };
  for (let n = 1; n <= doc.numPages; n++) {
    const pg = await doc.getPage(n); P.pages.push(pg); P.vps.push(pg.getViewport({ scale: 1 }));
    if (n % 25 === 0) $('#loadtxt').textContent = 'Preparando páginas… ' + n + '/' + doc.numPages;
  }
  syncModeUI();
  if (P.mode === 'read') await layoutRead(pos ? pos.p : 1, pos ? pos.f : 0); else layoutPdf(pos);
};
function layoutPdf(pos) {
  const P = state.pdf; if (!P) return;
  if (P.obs) P.obs.disconnect();
  $('#out').innerHTML = '<div class="pages" id="pages"></div>';
  const box = $('#pages'); P.baseW = Math.max(260, $('#out').clientWidth); const W = P.baseW * P.zoom;
  P.obs = new IntersectionObserver(es => es.forEach(e => {
    const n = +e.target.dataset.n;
    if (e.isIntersecting) drawPage(n);
    else { const c = e.target.querySelector('canvas'); if (c) { c.remove(); delete e.target.dataset.z; } }
  }), { root: views, rootMargin: '700px 0px' });
  P.vps.forEach((vp, i) => {
    const d = document.createElement('div'); d.className = 'pw'; d.dataset.n = i + 1;
    d.style.width = W + 'px'; d.style.aspectRatio = vp.width + ' / ' + vp.height;
    box.appendChild(d); P.obs.observe(d);
  });
  computeTops();
  if (pos && pos.p) {
    const p = clamp(pos.p, 1, P.tops.length);
    prog(1000); views.scrollTop = Math.max(0, P.tops[p - 1] + (pos.f || 0) * P.hs[p - 1] - views.clientHeight * REF);
  }
  if (query) pdfSearch();
}
function computeTops() {
  const P = state.pdf; if (!P) return;
  const L = [...document.querySelectorAll('#pages .pw')];
  P.tops = L.map(e => e.offsetTop); P.hs = L.map(e => e.offsetHeight || 1);
}
async function drawPage(n) {
  const P = state.pdf; if (!P) return;
  const d = document.querySelector('#pages .pw[data-n="' + n + '"]');
  if (!d || d.dataset.z === String(P.zoom) || d.dataset.busy) return;
  d.dataset.busy = 1;
  const zNow = P.zoom, vp = P.vps[n - 1], dpr = Math.min(devicePixelRatio || 1, 2);
  const sc = Math.min(d.clientWidth * dpr / vp.width, 4096 / vp.width);
  const v = P.pages[n - 1].getViewport({ scale: sc });
  const c = document.createElement('canvas'); c.width = v.width; c.height = v.height;
  try {
    await P.pages[n - 1].render({ canvasContext: c.getContext('2d'), viewport: v }).promise;
    if (d.isConnected) { const old = d.querySelector('canvas'); if (old) old.remove(); d.prepend(c); d.dataset.z = zNow; }
  } catch (e) {}
  delete d.dataset.busy;
  if (state.pdf === P && P.zoom !== zNow && d.isConnected) drawPage(n);
}
function refreshPdf() {
  const P = state.pdf; if (!P || P.mode !== 'orig') return;
  computeTops();
  document.querySelectorAll('#pages .pw').forEach(b => {
    delete b.dataset.z;
    const r = b.getBoundingClientRect();
    if (r.bottom > -800 && r.top < innerHeight + 800) drawPage(+b.dataset.n);
  });
}
async function getTC(n) { const P = state.pdf; if (!P.tc[n]) P.tc[n] = P.pages[n - 1].getTextContent(); return P.tc[n]; }
async function pageItems(n) {
  const tc = await getTC(n), vp = state.pdf.vps[n - 1];
  return tc.items.filter(i => i.str && i.str.trim()).map(i => {
    const t = i.transform, h = i.height || Math.hypot(t[2], t[3]);
    const r = vp.convertToViewportRectangle([t[4], t[5], t[4] + i.width, t[5] + h]);
    return { str: i.str, x: Math.min(r[0], r[2]), y: Math.min(r[1], r[3]), w: Math.abs(r[2] - r[0]), h: Math.abs(r[3] - r[1]) };
  });
}

/* ---------- PDF: modo lectura (el texto se reacomoda a la pantalla) ---------- */
function buildParagraphs(items) {
  const lines = []; let L = null, prevEnd = 0;
  for (const it of items) {
    if (typeof it.str !== 'string') continue;
    const t = it.transform, y = t[5], x = t[4], h = Math.abs(it.height) || Math.hypot(t[2], t[3]) || 10;
    if (!L || L.eol || Math.abs(y - L.y) > Math.max(2, L.h * .6)) { L = { y, h, size: h, x0: x, x1: x, text: '', eol: false }; lines.push(L); prevEnd = x; }
    if (it.str !== '') {
      if (L.text && !/\s$/.test(L.text) && !/^\s/.test(it.str) && x - prevEnd > h * .15) L.text += ' ';
      L.text += it.str; L.x1 = Math.max(L.x1, x + it.width); L.size = Math.max(L.size, h); prevEnd = x + it.width;
    }
    if (it.hasEOL) L.eol = true;
  }
  const ls = lines.map(l => Object.assign(l, { text: l.text.replace(/\s+/g, ' ').trim() })).filter(l => l.text);
  if (!ls.length) return [];
  const sizes = ls.map(l => l.size).sort((a, b) => a - b), med = sizes[sizes.length >> 1];
  const gaps = []; for (let i = 1; i < ls.length; i++) { const g = ls[i - 1].y - ls[i].y; if (g > 0 && g < med * 3) gaps.push(g); }
  gaps.sort((a, b) => a - b);
  const lead = gaps.length ? gaps[gaps.length >> 1] : med * 1.3;
  const minX = Math.min(...ls.map(l => l.x0)), maxX = Math.max(...ls.map(l => l.x1)), width = Math.max(1, maxX - minX);
  const out = []; let c = null;
  ls.forEach((l, i) => {
    const head = l.size > med * 1.22 && l.text.length < 140;
    if (c) {
      const a = ls[i - 1], gap = a.y - l.y;
      const shortPrev = (a.x1 - minX) < width * .72 && /[.!?:;»”")\]]$/.test(a.text);
      const bullet = /^([•·▪◦*]|[-–—]\s|\d{1,3}[.)]\s)/.test(l.text);
      const indent = (l.x0 - minX) > med * .8 && (a.x0 - minX) <= med * .4;
      if (!(head !== c.h || gap > lead * 1.55 || gap <= 0 || shortPrev || bullet || indent)) {
        c.text = /-$/.test(c.text) && /^[a-záéíóúñü]/.test(l.text) ? c.text.slice(0, -1) + l.text : c.text + ' ' + l.text;
        return;
      }
    }
    c = { text: l.text, h: head }; out.push(c);
  });
  return out;
}
async function pageParagraphs(n) {
  const P = state.pdf; if (!P.par[n]) P.par[n] = getTC(n).then(tc => buildParagraphs(tc.items));
  return P.par[n];
}
async function layoutRead(p, f) {
  const P = state.pdf; if (!P) return;
  if (P.obs) { P.obs.disconnect(); P.obs = null; }
  $('#out').innerHTML = '<div class="rd"><div id="rdpage"></div></div>';
  await renderReadPage(p || 1, 'top', f || 0);
}
async function renderReadPage(n, where, f, dir) {
  const P = state.pdf; if (!P) return;
  n = clamp(n, 1, P.doc.numPages); P.rpage = n; const tok = ++P.rtok;
  const paras = await pageParagraphs(n);
  if (state.pdf !== P || tok !== P.rtok) return;
  const box = $('#rdpage'); if (!box) return;
  box.innerHTML = paras.length ? paras.map(q => q.h ? '<h3>' + esc(q.text) + '</h3>' : '<p>' + esc(q.text) + '</p>').join('')
    : '<p class="rd-empty">Esta página no tiene texto seleccionable (puede ser una imagen escaneada). Cambia a la vista «Original».</p>';
  if (query) markText(box, fold(query));
  box.classList.remove('flip-n', 'flip-p');
  if (dir) { void box.offsetWidth; box.classList.add(dir > 0 ? 'flip-n' : 'flip-p'); }
  prog(900);
  views.scrollTop = where === 'end' ? views.scrollHeight : (f ? f * Math.max(0, views.scrollHeight - views.clientHeight) : 0);
  updatePageUI(); clearTimeout(svt); svt = setTimeout(savePos, 600);
  if (n < P.doc.numPages) pageParagraphs(n + 1).catch(() => {});
}
function syncModeUI() {
  const P = state.pdf; if (!P) return;
  $('#rbtn').textContent = P.mode === 'read' ? 'Original' : 'Lectura';
  $('#m-orig').classList.toggle('on', P.mode === 'orig'); $('#m-read').classList.toggle('on', P.mode === 'read');
}
async function setPdfMode(m) {
  const P = state.pdf; if (!P || P.mode === m) return;
  const pos = curPos(); P.mode = m; syncModeUI(); closeSheet();
  if (m === 'read') await layoutRead(pos.p, 0); else layoutPdf({ p: pos.p, f: 0 });
  if (query) runSearch(query);
  updatePageUI(); savePos();
  if (m === 'read') toast('Modo lectura: desliza a la izquierda para avanzar y a la derecha para volver.');
}
$('#rbtn').onclick = () => state.pdf && setPdfMode(state.pdf.mode === 'read' ? 'orig' : 'read');
$('#m-orig').onclick = () => setPdfMode('orig');
$('#m-read').onclick = () => setPdfMode('read');

/* ---------- Buscador de palabras ---------- */
function markText(rootEl, q) {
  const out = [], nodes = [];
  const w = document.createTreeWalker(rootEl, NodeFilter.SHOW_TEXT, {
    acceptNode: n => n.parentElement && !n.parentElement.closest('mark.hit,script,style') ? NodeFilter.FILTER_ACCEPT : NodeFilter.FILTER_REJECT
  });
  while (w.nextNode()) nodes.push(w.currentNode);
  for (const n of nodes) {
    const t = n.nodeValue, f = fold(t); let i = f.indexOf(q);
    if (i < 0) continue;
    const frag = document.createDocumentFragment(); let last = 0;
    while (i >= 0 && out.length < MAXHITS) {
      frag.append(t.slice(last, i));
      const m = document.createElement('mark'); m.className = 'hit'; m.textContent = t.slice(i, i + q.length);
      frag.append(m); out.push(m); last = i + q.length; i = f.indexOf(q, last);
    }
    frag.append(t.slice(last)); n.replaceWith(frag);
    if (out.length >= MAXHITS) break;
  }
  return out;
}
function clearMarks(rootEl) {
  rootEl.querySelectorAll('mark.hit').forEach(m => { const p = m.parentNode; m.replaceWith(document.createTextNode(m.textContent)); p.normalize(); });
}
const isRead = () => state.kind === 'PDF' && state.pdf && state.pdf.mode === 'read';
function applyDom() {
  const rootEl = $('#out'); clearMarks(rootEl); hits = []; cur = -1;
  if (query) { hits = markText(rootEl, fold(query)); if (hits.length) go(0); }
  updateCount();
}
function go(i) {
  if (!hits.length) return;
  cur = (i + hits.length) % hits.length;
  if (isRead()) return goRead();
  document.querySelectorAll('.hit.cur').forEach(e => e.classList.remove('cur'));
  const el = hits[cur]; el.classList.add('cur');
  prog(); el.scrollIntoView({ block: 'center', inline: 'center', behavior: 'smooth' });
  updateCount();
}
async function goRead() {
  const h = hits[cur], P = state.pdf;
  if (P.rpage !== h.page) await renderReadPage(h.page, 'top');
  const ms = [...document.querySelectorAll('#rdpage mark.hit')];
  document.querySelectorAll('.hit.cur').forEach(e => e.classList.remove('cur'));
  const el = ms[h.k]; if (el) { el.classList.add('cur'); prog(); el.scrollIntoView({ block: 'center' }); }
  updateCount();
}
function updateCount() {
  const c = $('#scount');
  c.textContent = hits.length ? (cur + 1) + '/' + hits.length + (hits.length >= MAXHITS ? '+' : '') : (query ? '0' : '');
  $('#sprev').disabled = $('#snext').disabled = hits.length < 2;
}
async function pdfSearch() {              // vista original: resalta sobre la página
  const P = state.pdf; if (!P) return;
  const my = ++stoken;
  document.querySelectorAll('#pages .hit').forEach(e => e.remove());
  hits = []; cur = -1; updateCount();
  if (!query) return;
  const fq = fold(query); $('#scount').textContent = '…';
  for (let n = 1; n <= P.doc.numPages && hits.length < MAXHITS; n++) {
    const items = await pageItems(n); if (my !== stoken || state.pdf !== P) return;
    const wrap = document.querySelector('#pages .pw[data-n="' + n + '"]'), vp = P.vps[n - 1];
    if (!wrap) return;
    for (const it of items) {
      const f = fold(it.str); let i = f.indexOf(fq);
      while (i >= 0 && hits.length < MAXHITS) {
        const d = document.createElement('div'); d.className = 'hit';
        const L = it.x + it.w * i / it.str.length, W = it.w * fq.length / it.str.length;
        d.style.cssText = 'left:' + (L / vp.width * 100) + '%;top:' + (it.y / vp.height * 100) + '%;width:' + (W / vp.width * 100) + '%;height:' + (it.h / vp.height * 100) + '%';
        wrap.appendChild(d); hits.push(d); i = f.indexOf(fq, i + fq.length);
      }
    }
    if (hits.length && cur < 0) go(0); else updateCount();
  }
  if (my === stoken) updateCount();
}
async function readSearch() {             // modo lectura: cuenta por página y salta a cada coincidencia
  const P = state.pdf; if (!P) return;
  const my = ++stoken;
  clearMarks($('#out')); hits = []; cur = -1; updateCount();
  if (!query) return;
  const fq = fold(query); $('#scount').textContent = '…';
  for (let n = 1; n <= P.doc.numPages && hits.length < MAXHITS; n++) {
    const paras = await pageParagraphs(n); if (my !== stoken || state.pdf !== P) return;
    let k = 0;
    for (const q of paras) {
      const f = fold(q.text); let i = f.indexOf(fq);
      while (i >= 0 && hits.length < MAXHITS) { hits.push({ page: n, k: k++ }); i = f.indexOf(fq, i + fq.length); }
    }
    if (hits.length && cur < 0) go(0); else updateCount();
  }
  if (my === stoken) updateCount();
}
function runSearch(q) {
  query = q.trim(); stoken++;
  if (state.kind === 'PDF' && state.pdf) { isRead() ? readSearch() : pdfSearch(); return; }
  if (state.kind === 'EXCEL' && state.sheets) sheetBadges();
  applyDom();
}
function closeSearch() {
  $('#sbar').hidden = true; query = ''; stoken++; hits = []; cur = -1; $('#sq').value = '';
  clearMarks($('#out')); document.querySelectorAll('#pages .hit').forEach(e => e.remove());
  if (state.kind === 'EXCEL' && state.sheets) sheetBadges();
  updateCount();
}
let stimer;
$('#sq').oninput = e => { clearTimeout(stimer); stimer = setTimeout(() => runSearch(e.target.value), 250); };
$('#sq').onkeydown = e => { if (e.key === 'Enter') { e.preventDefault(); if (hits.length) go(cur + 1); else runSearch($('#sq').value); } };
$('#snext').onclick = () => go(cur + 1);
$('#sprev').onclick = () => go(cur - 1);
$('#sclose').onclick = closeSearch;
$('#sbtn').onclick = () => {
  if ($('#sbar').hidden) { closeSheet(); $('#sbar').hidden = false; setChrome(true); $('#sq').focus(); } else closeSearch();
};

/* ---------- Tamaño del texto y zoom (pellizco, botones y ajustes) ---------- */
function applyRs() { $('#out').style.setProperty('--rs', S.rs); }
function resetZoom() {
  state.zoom = 1; const o = $('#out'); o.style.transform = ''; o.style.width = ''; o.style.removeProperty('--zx');
}
function getScale() {
  const k = state.kind;
  if (k === 'PDF' && state.pdf) return state.pdf.mode === 'read' ? S.rs : state.pdf.zoom;
  if (k === 'WORD' || k === 'TXT') return S.rs;
  return state.zoom;
}
function setRs(v) {
  v = clamp(v, .7, 2.6);
  const frac = views.scrollTop / Math.max(1, views.scrollHeight);
  S.rs = v; saveSet(); applyRs();
  prog(500); views.scrollTop = frac * views.scrollHeight;
  updatePageUI();
}
function setPdfZoom(z, fx, fy) {
  const P = state.pdf, pg = $('#pages'); if (!P || !pg) return;
  z = clamp(z, .5, 4);
  const ratio = z / P.zoom, r = pg.getBoundingClientRect();
  const cx = fx - r.left, cy = fy - r.top;
  pg.querySelectorAll('.pw').forEach(b => { b.style.width = (P.baseW * z) + 'px'; });
  P.zoom = z;
  prog(500); views.scrollTop += cy * (ratio - 1);
  pg.scrollLeft = (pg.scrollLeft + cx) * ratio - cx;
  computeTops();
}
function setZoomGeneric(z, fx, fy) {       // Excel (tamaño de letra) y PowerPoint (escala)
  z = clamp(z, .5, 4);
  const z0 = state.zoom, ratio = z / z0, o = $('#out'); state.zoom = z;
  if (state.kind === 'EXCEL') {
    const sc = $('#out .sheet-x'), r = sc && sc.getBoundingClientRect();
    o.style.setProperty('--zx', z);
    if (sc) { const px = fx - r.left, py = fy - r.top; sc.scrollLeft = (sc.scrollLeft + px) * ratio - px; sc.scrollTop = (sc.scrollTop + py) * ratio - py; }
    return;
  }
  const r = o.getBoundingClientRect(), cx = (fx - r.left) / z0, cy = (fy - r.top) / z0;
  o.style.transformOrigin = '0 0';
  o.style.transform = z === 1 ? '' : 'scale(' + z + ')';
  o.style.width = z === 1 ? '' : (100 / z) + '%';
  const r2 = o.getBoundingClientRect();
  prog(500); views.scrollTop += (r2.top + cy * z) - fy; views.scrollLeft += (r2.left + cx * z) - fx;
}
function setScaleAt(v, fx, fy) {
  const k = state.kind; if (!k) return;
  if (k === 'PDF') { if (isRead()) setRs(v); else setPdfZoom(v, fx, fy); return; }
  if (k === 'WORD' || k === 'TXT') { setRs(v); return; }
  setZoomGeneric(v, fx, fy);
}
let pin = null, praf = 0;
const tdist = t => Math.hypot(t[0].clientX - t[1].clientX, t[0].clientY - t[1].clientY);
function endPinch() { if (!pin) return; pin = null; refreshPdf(); updatePageUI(); savePos(); }
views.addEventListener('touchstart', e => {
  if (state.view === 'doc' && state.kind && e.touches.length === 2) pin = { d: tdist(e.touches), z: getScale(), zz: getScale(), fx: 0, fy: 0 };
  else if (pin && e.touches.length !== 2) endPinch();
}, { passive: true });
views.addEventListener('touchmove', e => {
  if (!pin || e.touches.length !== 2) return;
  if (e.cancelable) e.preventDefault();
  const t = e.touches;
  pin.fx = (t[0].clientX + t[1].clientX) / 2; pin.fy = (t[0].clientY + t[1].clientY) / 2;
  pin.zz = pin.z * tdist(t) / pin.d;
  if (!praf) praf = requestAnimationFrame(() => { praf = 0; if (pin) setScaleAt(pin.zz, pin.fx, pin.fy); });
}, { passive: false });
views.addEventListener('touchend', e => { if (pin && e.touches.length < 2) endPinch(); });
views.addEventListener('touchcancel', endPinch);

/* ---------- Deslizar para pasar de página ---------- */
let sw = null;
function swipePage(dir) {
  const i = state.pg, k = state.kind; if (!i) return;
  setChrome(false);
  const edge = dir > 0 ? 'Fin del documento' : 'Inicio del documento';
  if (k === 'PDF' && isRead()) {
    const n = i.cur + dir; if (n < 1 || n > i.total) { toast(edge); return; }
    renderReadPage(n, 'top', 0, dir); return;
  }
  if (k === 'PDF' || k === 'POWERPOINT') {
    const z = k === 'PDF' ? state.pdf.zoom : state.zoom; if (z > 1.05) return;     // con zoom, deslizar sirve para mover la página
    const n = i.cur + dir; if (n < 1 || n > i.total) { toast(edge); return; }
    gotoPage(n, true); return;
  }
  turn(dir);
}
views.addEventListener('touchstart', e => {
  const ok = e.touches.length === 1 && state.view === 'doc' && state.kind && state.kind !== 'EXCEL' && S.swipe
    && $('#sheet').hidden && $('#toc').hidden && !e.target.closest('input,.doc table,.tabs');
  sw = ok ? { x: e.touches[0].clientX, y: e.touches[0].clientY, t: Date.now() } : null;
}, { passive: true });
views.addEventListener('touchmove', e => { if (sw && e.touches.length > 1) sw = null; }, { passive: true });
views.addEventListener('touchend', e => {
  if (!sw || pin) { sw = null; return; }
  const t = e.changedTouches[0], dx = t.clientX - sw.x, dy = t.clientY - sw.y, dt = Date.now() - sw.t;
  sw = null;
  if (dt < 700 && Math.abs(dx) > 70 && Math.abs(dx) > 1.8 * Math.abs(dy)) swipePage(dx < 0 ? 1 : -1);
});

/* ---------- Índice (menú hamburguesa) ---------- */
let tocTab = 'idx', tocList = [], tocAuto = false;
function closeToc() { $('#toc').hidden = true; }
async function destPage(P, dest) {
  try {
    let d = dest; if (typeof d === 'string') d = await P.doc.getDestination(d);
    if (!d || !d.length) return null;
    const ref = d[0]; if (typeof ref === 'number') return ref + 1;
    return (await P.doc.getPageIndex(ref)) + 1;
  } catch (e) { return null; }
}
async function loadOutline(P) {
  const raw = await P.doc.getOutline().catch(() => null), out = [];
  const walk = (items, lv) => { for (const it of items || []) { if (out.length >= 2000) return; out.push({ title: (it.title || '').trim() || '(sin título)', level: lv, dest: it.dest, page: null }); walk(it.items, lv + 1); } };
  walk(raw || [], 0);
  for (let i = 0; i < out.length; i += 100) await Promise.all(out.slice(i, i + 100).map(async e => { e.page = e.dest ? await destPage(P, e.dest) : null; }));
  P.outline = out; return out;
}
async function tocEntries() {
  const k = state.kind;
  if (k === 'PDF') { const P = state.pdf; return P.outline || await loadOutline(P); }
  if (k === 'WORD') {
    const hs = [...document.querySelectorAll('#out .doc h1,#out .doc h2,#out .doc h3,#out .doc h4')]
      .map(h => ({ title: h.textContent.trim(), level: +h.tagName[1], el: h })).filter(e => e.title);
    const m = hs.length ? Math.min(...hs.map(e => e.level)) : 1; hs.forEach(e => { e.level -= m; }); return hs;
  }
  if (k === 'POWERPOINT') return slideEls().map((s, i) => { const h = s.querySelector('h2'); return { title: h ? h.textContent : 'Diapositiva ' + (i + 1), level: 0, page: i + 1 }; });
  if (k === 'EXCEL' && state.sheets) return state.sheets.names.map(n => ({ title: n, level: 0, sheet: n }));
  return [];
}
function curTocIndex() {
  const k = state.kind, c = state.pg ? state.pg.cur : 1;
  if (k === 'EXCEL') return tocList.findIndex(e => e.sheet === state.sheets.current);
  if (k === 'WORD') {
    const top = views.getBoundingClientRect().top + 90; let r = -1;
    tocList.forEach((e, i) => { if (e.el.getBoundingClientRect().top <= top) r = i; }); return r;
  }
  if (k === 'POWERPOINT') return c - 1;
  let r = -1; tocList.forEach((e, i) => { if (e.page != null && e.page <= c) r = i; }); return r;
}
async function renderToc() {
  const body = $('#tbody'), k = state.kind, total = state.pg ? state.pg.total : 0;
  $('#ttabs').hidden = k === 'EXCEL' || !total;
  $('#t-idx').classList.toggle('on', tocTab === 'idx'); $('#t-pg').classList.toggle('on', tocTab === 'pg');
  if (tocTab === 'pg' && total) {
    const c = state.pg.cur; let h = '<div class="pgrid">';
    for (let n = 1; n <= total; n++) h += '<button class="pgb' + (n === c ? ' cur' : '') + '" data-pg="' + n + '">' + n + '</button>';
    body.innerHTML = h + '</div>';
    const cb = body.querySelector('.pgb.cur'); if (cb) cb.scrollIntoView({ block: 'center' });
    return;
  }
  body.innerHTML = '<div class="empty">Cargando…</div>';
  tocList = await tocEntries();
  if ($('#toc').hidden || tocTab !== 'idx') return;
  if (!tocList.length) {
    if (total && !tocAuto) { tocAuto = true; tocTab = 'pg'; return renderToc(); }
    body.innerHTML = '<div class="empty">Este documento no tiene índice.</div>'; return;
  }
  const ci = curTocIndex();
  body.innerHTML = tocList.map((e, i) => '<button class="te' + (i === ci ? ' cur' : '') + '" data-i="' + i + '" style="--lv:' + e.level + '"><span>'
    + esc(e.title) + '</span>' + (e.page != null && state.kind !== 'EXCEL' ? '<span class="pn">' + e.page + '</span>' : '') + '</button>').join('');
  const cb = body.querySelector('.te.cur'); if (cb) cb.scrollIntoView({ block: 'center' });
}
async function openToc() {
  if (!state.kind) return;
  closeSearch(); closeSheet(); tocAuto = false; tocTab = 'idx';
  $('#toc').hidden = false; renderToc();
}
async function tocGo(e) {
  closeToc(); setChrome(false); prog(1500);
  const k = state.kind;
  if (k === 'EXCEL') { drawSheet(e.sheet); savePos(); return; }
  if (k === 'WORD') { views.scrollTo({ top: e.el.getBoundingClientRect().top - views.getBoundingClientRect().top + views.scrollTop - 60, behavior: 'auto' }); updatePageUI(); savePos(); return; }
  let p = e.page;
  if (k === 'PDF' && p == null && e.dest) p = await destPage(state.pdf, e.dest);
  if (p == null) { toast('No se pudo ir a esta sección.'); return; }
  gotoPage(p, false);
}
$('#tbtn').onclick = openToc;
$('#tclose').onclick = closeToc;
$('#tscrim').onclick = closeToc;
$('#t-idx').onclick = () => { tocTab = 'idx'; renderToc(); };
$('#t-pg').onclick = () => { tocTab = 'pg'; renderToc(); };
$('#tbody').onclick = e => {
  const b = e.target.closest('.te'), g = e.target.closest('.pgb');
  if (b) tocGo(tocList[+b.dataset.i]);
  else if (g) { closeToc(); setChrome(false); gotoPage(+g.dataset.pg, false); }
};

/* ---------- Ajustes de lectura ---------- */
function openSheet() {
  if (!state.kind) return;
  closeSearch();
  const pdfk = state.kind === 'PDF';
  $('#r-mode').hidden = !pdfk; $('#r-fit').hidden = !(pdfk && !isRead());
  $('#fsval').textContent = Math.round(getScale() * 100) + '%';
  $('#tapsw').setAttribute('aria-checked', String(S.tap)); $('#swsw').setAttribute('aria-checked', String(S.swipe));
  syncModeUI(); paintTheme();
  $('#sheet').hidden = false; setChrome(true);
}
function closeSheet() { $('#sheet').hidden = true; }
$('#abtn').onclick = openSheet;
$('#scrim').onclick = closeSheet;
function stepScale(f) {
  setScaleAt(getScale() * f, innerWidth / 2, innerHeight / 2); refreshPdf(); updatePageUI();
  $('#fsval').textContent = Math.round(getScale() * 100) + '%';
}
$('#fsm').onclick = () => stepScale(1 / 1.12);
$('#fsp').onclick = () => stepScale(1.12);
$('#fitw').onclick = () => { setPdfZoom(1, innerWidth / 2, innerHeight / 2); refreshPdf(); updatePageUI(); $('#fsval').textContent = '100%'; };
$('#swsw').onclick = () => { S.swipe = !S.swipe; saveSet(); $('#swsw').setAttribute('aria-checked', String(S.swipe)); };
$('#tapsw').onclick = () => { S.tap = !S.tap; saveSet(); $('#tapsw').setAttribute('aria-checked', String(S.tap)); };

/* ---------- Ciclo de vida: guardar siempre dónde vas ---------- */
document.addEventListener('visibilitychange', () => { if (document.hidden) savePos(); });
addEventListener('pagehide', savePos);
try { CapApp.addListener('appStateChange', s => { if (!s.isActive) savePos(); }); } catch (e) {}
try {
  CapApp.addListener('backButton', () => {
    if (!$('#toc').hidden) { closeToc(); return; }
    if (!$('#sheet').hidden) { closeSheet(); return; }
    if (!$('#sbar').hidden) { closeSearch(); return; }
    if (state.view === 'hist' || state.view === 'about') { showView(state.kind ? 'doc' : 'home'); return; }
    if (state.view === 'doc') { closeDoc(); return; }
    CapApp.exitApp();
  });
} catch (e) {}

/* ---------- Archivos recibidos desde "Abrir con" de otras apps ---------- */
const Incoming = registerPlugin('IncomingFile');
async function checkIncoming() {
  if (!Capacitor.isNativePlatform()) return false;
  try {
    const r = await Incoming.getPending();
    if (r.error) { toast('No se pudo abrir el archivo recibido.'); return true; }
    if (!r.path) return false;
    let blob;
    try {
      const res = await fetch(Capacitor.convertFileSrc(r.path));
      if (!res.ok) throw new Error('fetch');
      blob = await res.blob();
    } catch (e) {
      const b = await Incoming.readBase64({ path: r.path });
      const bin = atob(b.data), u = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) u[i] = bin.charCodeAt(i);
      blob = new Blob([u]);
    }
    await openFile(new File([blob], r.name, { lastModified: 0 }));
    return true;
  } catch (e) { console.error(e); toast('No se pudo abrir el archivo recibido.'); return true; }
}
try { Incoming.addListener('fileOpened', checkIncoming); } catch (e) {}

/* ---------- Inicio: abrir lo recibido o continuar donde te quedaste ---------- */
renderRecent();
(async () => {
  const handled = await checkIncoming();
  if (handled) return;
  const last = lsGet('lector-last', null);
  if (last) await reopen(last, true);
})();
