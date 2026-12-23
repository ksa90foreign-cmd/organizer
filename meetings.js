/* Органайзер — раздел «Перевод встреч»:
   1) запуск и живое управление настольным синхронным переводчиком (ProcessLoopback + субтитры поверх Teams/Телемоста);
   2) архив всех расшифровок встреч (синхронизируется через Google Диск на ПК и телефон), поиск, выжимка, RU+EN / только RU, отправка во «Входящие» и экспорт .md. */
(() => {
'use strict';

const LS_DATA = 'organizer.data.v2';
const LS_CFG = 'organizer.config.v1';
const LS_PANEL = 'organizer.meetings.panel.v1';
const LS_LANG_MODE = 'organizer.meetings.langmode.v1';
const BRIDGE_URL = 'http://127.0.0.1:18765';
const MONTHS_SHORT = ['янв','фев','мар','апр','мая','июн','июл','авг','сен','окт','ноя','дек'];
const IS_MOBILE = /iphone|ipad|ipod|android/i.test(navigator.userAgent || '');

const side = document.querySelector('.side') || document.querySelector('.layout');
if (!side || document.getElementById('meetings')) return;

const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const lsGet = k => { try { return localStorage.getItem(k); } catch (e) { return null; } };
const lsSet = (k, v) => { try { v == null ? localStorage.removeItem(k) : localStorage.setItem(k, v); } catch (e) {} };
const readJson = (k, def) => { try { return JSON.parse(lsGet(k)) || def; } catch (e) { return def; } };
const getCfg = () => { const c = readJson(LS_CFG, {}); return c && c.url && c.key ? c : null; };

function plural(n, f) {
  const a = Math.abs(n) % 100, b = a % 10;
  if (a > 10 && a < 20) return f[2];
  if (b > 1 && b < 5) return f[1];
  if (b === 1) return f[0];
  return f[2];
}

function fmtMeetingDate(m) {
  if (m.date && /^\d{4}-\d{2}-\d{2}$/.test(m.date)) {
    const p = m.date.split('-').map(Number);
    return p[2] + ' ' + MONTHS_SHORT[(p[1] || 1) - 1] + (m.startTime ? ', ' + m.startTime : '');
  }
  if (m.createdAt) {
    const d = new Date(m.createdAt);
    return d.getDate() + ' ' + MONTHS_SHORT[d.getMonth()] + ', ' + String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
  }
  return '';
}

function readMeetings() {
  const st = readJson(LS_DATA, { records: {} });
  const recs = st && st.records && typeof st.records === 'object' ? st.records : {};
  return Object.keys(recs)
    .map(id => recs[id])
    .filter(r => r && r.kind === 'meeting' && !r.del)
    .sort((a, b) => (Number(b.createdAt) || 0) - (Number(a.createdAt) || 0));
}

function toMarkdown(m) {
  const lines = [
    '# ' + (m.title || ('Расшифровка встречи ' + (m.date || ''))),
    '',
    '- **Дата:** ' + (m.date || '') + (m.startTime ? ' ' + m.startTime : '') + (m.endTime ? '–' + m.endTime : ''),
  ];
  if (m.project) lines.push('- **Проект:** ' + m.project);
  if (m.source) lines.push('- **Источник звука:** ' + m.source);
  if (m.summary) {
    lines.push('', '## Итоги и решения', '', m.summary, '');
  }
  lines.push('', '---', '');
  (m.turns || []).forEach(t => {
    lines.push('### [' + (t.t || '') + ']');
    if (t.en) lines.push('> **Оригинал:** ' + t.en, '');
    if (t.ru) lines.push('**Перевод:** ' + t.ru, '');
  });
  return lines.join('\n');
}

function utf8ToBase64(str) {
  const bytes = new TextEncoder().encode(str);
  let bin = '';
  for (let i = 0; i < bytes.length; i++) bin += String.fromCharCode(bytes[i]);
  return btoa(bin);
}

/* ---------- Стили ---------- */
const css = document.createElement('style');
css.textContent = `
.meetings.closed{padding-bottom:16px}
.meetings.closed .sec-h{margin-bottom:0}
.meetings.closed .sec-tools{display:none}
.meetings #meetingsH{cursor:pointer;user-select:none}
.mt-cnt{font-weight:500;opacity:.75}
.mt-ctrl{
  display:grid;gap:8px;padding:10px 12px;margin:2px 0 10px;
  border-radius:14px;background:var(--surface-2);border:1px solid var(--line);
}
.mt-ctrl-top{display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap}
.mt-st{display:flex;align-items:center;gap:7px;font-size:13px;min-width:0}
.mt-dot{width:8px;height:8px;border-radius:50%;background:var(--faint);flex:0 0 auto}
.mt-dot.live{background:var(--ink);animation:pulse 1.1s ease-in-out infinite}
.mt-dot.ready{background:var(--muted)}
.mt-sub-lbl{display:block;font-size:11.5px;color:var(--muted)}
.mt-btns{display:flex;align-items:center;gap:6px;flex-wrap:wrap}
.mt-live-box{
  padding:8px 10px;border-radius:11px;background:var(--surface-strong);border:1px solid var(--line);
  font-size:13px;line-height:1.4;display:grid;gap:3px;
}
.mt-live-box .en{font-size:12px;color:var(--muted);font-style:italic}
.mt-live-box .ru{font-weight:500;color:var(--ink)}
.mt-search{margin:4px 0 6px}
.mt-search input{width:100%;padding:7px 11px;font-size:13.5px;border-radius:11px}
.mt-list{list-style:none;margin:0;padding:0}
.mt-item{
  padding:10px 0;border-top:1px solid var(--line);cursor:pointer;
  transition:opacity .15s;
}
.mt-item:first-child{border-top:0}
.mt-item:hover .mt-t{text-decoration:underline;text-underline-offset:2px}
.mt-head-line{display:flex;align-items:baseline;justify-content:space-between;gap:8px;flex-wrap:wrap}
.mt-t{font-weight:600;font-size:14.5px;line-height:1.3;overflow-wrap:anywhere}
.mt-badge{
  display:inline-block;font-size:10.5px;font-weight:500;padding:1px 7px;border-radius:999px;
  border:1px solid var(--line);background:var(--surface-2);color:var(--ink);margin-left:6px;vertical-align:1px;white-space:nowrap;
}
.mt-sum{
  font-size:13px;color:var(--muted);margin-top:3px;line-height:1.38;
  display:-webkit-box;-webkit-box-orient:vertical;-webkit-line-clamp:2;overflow:hidden;overflow-wrap:anywhere;
}
.mt-meta{font-size:12px;color:var(--faint);margin-top:4px}
.mt-empty{font-size:13.5px;color:var(--muted);padding:6px 0 4px}

.mt-modal-wrap{
  position:fixed;inset:0;z-index:55;display:none;align-items:flex-end;justify-content:center;
  background:rgba(8,10,14,.42);backdrop-filter:blur(9px);-webkit-backdrop-filter:blur(9px);
}
.mt-modal-wrap.open{display:flex}
.mt-modal{
  width:100%;max-width:680px;max-height:90vh;display:flex;flex-direction:column;
  background:var(--surface-strong);backdrop-filter:blur(32px) saturate(145%);-webkit-backdrop-filter:blur(32px) saturate(145%);
  border:1px solid var(--glass-edge);border-radius:24px 24px 0 0;
  box-shadow:var(--glass-inset),var(--shadow-lg);
  padding:18px 18px calc(18px + env(safe-area-inset-bottom));
}
@media (min-width:700px){
  .mt-modal-wrap{align-items:center;padding:20px}
  .mt-modal{border-radius:24px;max-height:86vh;padding:22px 24px}
}
.mt-m-top{display:flex;align-items:flex-start;justify-content:space-between;gap:12px;margin-bottom:8px}
.mt-m-top h2{font-size:18px;font-weight:600;line-height:1.28;overflow-wrap:anywhere}
.mt-m-sub{font-size:12.5px;color:var(--muted);margin-top:3px}
.mt-m-bar{display:flex;align-items:center;justify-content:space-between;gap:8px;flex-wrap:wrap;padding:8px 0 10px;border-bottom:1px solid var(--line)}
.mt-m-acts{display:flex;align-items:center;gap:6px;flex-wrap:wrap}
.mt-m-body{overflow:auto;padding-top:10px;display:grid;gap:12px}
.mt-sum-card{
  padding:11px 14px;border-radius:14px;background:var(--surface-2);border:1px solid var(--line);
  font-size:13.5px;line-height:1.48;white-space:pre-line;overflow-wrap:anywhere;
}
.mt-sum-lbl{font-size:10.5px;font-weight:600;text-transform:uppercase;letter-spacing:.09em;color:var(--muted);margin-bottom:4px}
.mt-turn{padding-bottom:10px;border-bottom:1px solid var(--line)}
.mt-turn:last-child{border-bottom:0;padding-bottom:2px}
.mt-ts{font-family:var(--font-num);font-size:11.5px;color:var(--faint);margin-bottom:3px}
.mt-en{font-size:13px;color:var(--muted);line-height:1.42;margin-bottom:4px;padding-left:9px;border-left:2px solid var(--line);overflow-wrap:anywhere}
.mt-ru{font-size:14.5px;color:var(--ink);line-height:1.46;overflow-wrap:anywhere}
.mt-status-note{font-size:12.5px;color:var(--muted);margin-top:4px}
`;
document.head.appendChild(css);

/* ---------- Карточка в интерфейсе ---------- */
const root = document.createElement('section');
root.className = 'panel meetings';
root.id = 'meetings';
root.setAttribute('aria-labelledby', 'meetingsH');
root.innerHTML = `
  <div class="sec-h">
    <h2 id="meetingsH" class="sec-title-toggle" data-mt="panel">Перевод встреч<span class="mt-cnt num" id="mtCount"></span></h2>
    <div class="r">
      <span class="sec-tools">
        <button type="button" class="plus-btn" data-mt="import-md" aria-label="Загрузить файл расшифровки .md" title="Загрузить .md файл встречи">
          <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.9" stroke-linecap="round" stroke-linejoin="round"><path d="M12 3v12M7 10l5 5 5-5"/><path d="M5 19h14"/></svg>
        </button>
      </span>
      <button type="button" class="plus-btn panel-toggle" id="mtPanelBtn" data-mt="panel" aria-expanded="true" aria-controls="meetingsBody" aria-label="Свернуть перевод встреч" title="Свернуть">
        <svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m6 9 6 6 6-6"/></svg>
      </button>
      <input type="file" id="mtFileInp" accept=".md,text/markdown,text/plain" multiple hidden>
    </div>
  </div>
  <div id="meetingsBody">
    <div id="mtDesktopBox" ${IS_MOBILE ? 'hidden' : ''}></div>
    <div class="mt-search" id="mtSearchWrap" hidden>
      <input class="inp" id="mtSearchInp" type="search" placeholder="Поиск по встречам и репликам…" autocomplete="off">
    </div>
    <ul class="mt-list" id="mtList"></ul>
  </div>
`;
side.appendChild(root);

const modalWrap = document.createElement('div');
modalWrap.className = 'mt-modal-wrap';
modalWrap.id = 'mtModalWrap';
modalWrap.setAttribute('role', 'dialog');
modalWrap.setAttribute('aria-modal', 'true');
modalWrap.innerHTML = '<div class="mt-modal" id="mtModalBody"></div>';
document.body.appendChild(modalWrap);

/* ---------- Состояние ---------- */
let panelOpen = lsGet(LS_PANEL) !== '0';
let langMode = lsGet(LS_LANG_MODE) === 'ru' ? 'ru' : 'both';
let query = '';
let activeId = null;
let bridge = { connected: false, launching: false, note: '', data: null };
let pollTimer = null;

/* ---------- Связь с настольным переводчиком (только на ПК и без спама в консоль) ---------- */
async function probeBridge(timeoutMs = 550) {
  const ctrl = typeof AbortController === 'function' ? new AbortController() : null;
  const t = setTimeout(() => { if (ctrl) ctrl.abort(); }, timeoutMs);
  try {
    const res = await fetch(BRIDGE_URL + '/status', {
      method: 'GET',
      signal: ctrl ? ctrl.signal : undefined,
      cache: 'no-store'
    });
    if (!res.ok) throw new Error('status');
    const d = await res.json();
    if (d && d.ok) {
      bridge.connected = true;
      bridge.launching = false;
      bridge.note = '';
      bridge.data = d;
      try { sessionStorage.setItem('org.mt.connected', '1'); } catch (e) {}
      ensureBridgePolling();
      renderDesktopCtrl();
      return d;
    }
  } catch (e) {
    const wasRunning = bridge.connected && bridge.data && bridge.data.running;
    bridge.connected = false;
    bridge.data = null;
    try { sessionStorage.removeItem('org.mt.connected'); } catch (e2) {}
    stopBridgePolling();
    renderDesktopCtrl();
    if (wasRunning) setTimeout(pullMeetingsFromServer, 2500);
  } finally {
    clearTimeout(t);
  }
  return null;
}

function ensureBridgePolling() {
  if (pollTimer || IS_MOBILE) return;
  pollTimer = setInterval(() => {
    if (document.visibilityState === 'visible') probeBridge(600);
  }, 1400);
}

function stopBridgePolling() {
  if (pollTimer) { clearInterval(pollTimer); pollTimer = null; }
}

async function sendBridgeCmd(cmd) {
  try {
    const res = await fetch(BRIDGE_URL + '/control', {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ cmd })
    });
    const d = await res.json();
    if (d && d.ok) {
      if (cmd === 'stop') {
        bridge.note = 'Остановлено — сохраняю расшифровку в Органайзер…';
        renderDesktopCtrl();
        setTimeout(pullMeetingsFromServer, 3500);
        setTimeout(pullMeetingsFromServer, 8000);
      }
      setTimeout(() => probeBridge(600), 220);
      return true;
    }
  } catch (e) {}
  return false;
}

function triggerProtocolUrl(uri) {
  const a = document.createElement('a');
  a.href = uri;
  a.style.display = 'none';
  document.body.appendChild(a);
  a.click();
  setTimeout(() => a.remove(), 100);
}

async function launchOrStartDesktop(autostart) {
  const st = await probeBridge(500);
  if (st) {
    await sendBridgeCmd(autostart ? 'start' : 'focus');
    return;
  }
  bridge.launching = true;
  bridge.note = autostart
    ? 'Запускаю переводчик встреч (ProcessLoopback + субтитры)…'
    : 'Открываю окно переводчика встреч…';
  renderDesktopCtrl();
  triggerProtocolUrl(autostart ? 'organizer-translator://start' : 'organizer-translator://open');
  for (const delay of [1400, 2800, 4500, 6500]) {
    setTimeout(async () => {
      if (!bridge.connected) await probeBridge(650);
    }, delay);
  }
  setTimeout(() => {
    if (!bridge.connected && bridge.launching) {
      bridge.launching = false;
      bridge.note = 'Если окно не открылось, запустите «Запустить переводчик встреч.bat» в папке Органайзера.';
      renderDesktopCtrl();
    }
  }, 7200);
}

function renderDesktopCtrl() {
  if (IS_MOBILE) return;
  const box = document.getElementById('mtDesktopBox');
  if (!box) return;
  if (!bridge.connected || !bridge.data) {
    box.innerHTML =
      '<div class="mt-ctrl">' +
        '<div class="mt-ctrl-top">' +
          '<div class="mt-st"><i class="mt-dot"></i><div><strong>Teams · Телемост</strong><span class="mt-sub-lbl">Звук ПК без эха + субтитры поверх окон</span></div></div>' +
          '<div class="mt-btns">' +
            '<button type="button" class="btn sm" data-mt="open-app">Окно</button>' +
            '<button type="button" class="btn primary sm" data-mt="start-app">▶ Перевод</button>' +
          '</div>' +
        '</div>' +
        (bridge.note ? '<div class="mt-status-note">' + esc(bridge.note) + '</div>' : '') +
      '</div>';
    return;
  }
  const d = bridge.data;
  const running = !!d.running;
  const paused = !!d.paused;
  const liveOrig = String(d.live_orig || '').trim();
  const liveTrans = String(d.live_trans || '').trim();
  box.innerHTML =
    '<div class="mt-ctrl">' +
      '<div class="mt-ctrl-top">' +
        '<div class="mt-st">' +
          '<i class="mt-dot ' + (running && !paused ? 'live' : 'ready') + '"></i>' +
          '<div><strong>' + esc(running ? (paused ? 'На паузе' : 'Перевод идёт') : 'Переводчик открыт') + '</strong>' +
          '<span class="mt-sub-lbl">' + esc(d.status || '') + (running && d.turns_count ? ' · реплик: ' + d.turns_count : '') + '</span></div>' +
        '</div>' +
        '<div class="mt-btns">' +
          (running
            ? '<button type="button" class="btn sm" data-mt="cmd" data-cmd="pause">' + (paused ? '▶ Далее' : '⏸ Пауза') + '</button>' +
              '<button type="button" class="btn primary sm" data-mt="cmd" data-cmd="stop">■ Стоп</button>'
            : '<button type="button" class="btn primary sm" data-mt="cmd" data-cmd="start">▶ Старт</button>') +
          '<button type="button" class="btn sm" data-mt="cmd" data-cmd="toggle_overlay" title="Показать/скрыть субтитры поверх экрана">' + (d.show_overlay ? 'Субтитры: вкл' : 'Субтитры: выкл') + '</button>' +
          '<button type="button" class="btn sm" data-mt="cmd" data-cmd="toggle_voice" title="Озвучка перевода в наушники">' + (d.voice_enabled ? '🔊' : '🔇') + '</button>' +
          '<button type="button" class="btn sm" data-mt="cmd" data-cmd="focus" title="Показать окно переводчика">Окно</button>' +
        '</div>' +
      '</div>' +
      (running && (liveOrig || liveTrans)
        ? '<div class="mt-live-box">' +
            (liveOrig ? '<div class="en">' + esc(liveOrig) + '</div>' : '') +
            (liveTrans ? '<div class="ru">' + esc(liveTrans) + '</div>' : '') +
          '</div>'
        : '') +
      (bridge.note ? '<div class="mt-status-note">' + esc(bridge.note) + '</div>' : '') +
    '</div>';
}

/* ---------- Синхронизация записей meeting с сервером ---------- */
async function gasPost(payload) {
  const c = getCfg();
  if (!c) throw new Error('no_cfg');
  const res = await fetch(c.url, {
    method: 'POST',
    redirect: 'follow',
    headers: { 'Content-Type': 'text/plain;charset=utf-8' },
    body: JSON.stringify(Object.assign({ key: c.key }, payload))
  });
  const d = await res.json();
  if (!d || !d.ok) throw new Error((d && d.error) || 'sync_failed');
  return d;
}

function mergeRecordsIntoLocalState(records, newRev) {
  const st = readJson(LS_DATA, { records: {}, dirty: {}, rev: 0, lastSync: 0 });
  st.records = st.records || {};
  st.dirty = st.dirty || {};
  (records || []).forEach(r => {
    if (!r || typeof r.id !== 'string') return;
    st.records[r.id] = r;
    delete st.dirty[r.id];
  });
  if (newRev) st.rev = Math.max(Number(st.rev) || 0, Number(newRev) || 0);
  lsSet(LS_DATA, JSON.stringify(st));
  try { window.dispatchEvent(new StorageEvent('storage', { key: LS_DATA })); } catch (e) {}
}

async function pullMeetingsFromServer() {
  if (!getCfg() || navigator.onLine === false) return;
  try {
    const st = readJson(LS_DATA, { rev: 0 });
    const d = await gasPost({ action: 'sync', since: Number(st.rev) || 0, changes: [] });
    if (Array.isArray(d.records) && d.records.length) {
      mergeRecordsIntoLocalState(d.records, d.rev);
      renderList();
    }
  } catch (e) {}
}

async function saveOrDeleteMeeting(rec) {
  const st = readJson(LS_DATA, { records: {}, dirty: {}, rev: 0, lastSync: 0 });
  st.records = st.records || {};
  st.dirty = st.dirty || {};
  st.records[rec.id] = rec;
  st.dirty[rec.id] = rec.u;
  lsSet(LS_DATA, JSON.stringify(st));
  try { window.dispatchEvent(new StorageEvent('storage', { key: LS_DATA })); } catch (e) {}
  renderList();
  if (getCfg() && navigator.onLine !== false) {
    try {
      const d = await gasPost({ action: 'sync', since: Number(st.rev) || 0, changes: [rec] });
      mergeRecordsIntoLocalState(d.records || [rec], d.rev);
      renderList();
    } catch (e) {}
  }
}

/* ---------- Импорт .md файла вручную через браузер ---------- */
function parseMdFileClient(fileName, raw, lastModified) {
  const mName = String(fileName || '').match(/meeting_(\d{4}-\d{2}-\d{2})_(\d{2})-(\d{2})-(\d{2})/);
  let date = '', startTime = '', id = '';
  if (mName) {
    date = mName[1];
    startTime = mName[2] + ':' + mName[3];
    id = 'mt-' + date.replace(/-/g, '') + '-' + mName[2] + mName[3] + mName[4];
  } else {
    const d = new Date(lastModified || Date.now());
    date = d.getFullYear() + '-' + String(d.getMonth() + 1).padStart(2, '0') + '-' + String(d.getDate()).padStart(2, '0');
    startTime = String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
    id = 'mt-' + Date.now().toString(36);
  }
  const srcM = raw.match(/\*\*Источник звука:\*\*\s*(.+)/);
  const parts = raw.split(/^### \[(\d{2}:\d{2}:\d{2})\]\s*$/m);
  const turns = [];
  for (let i = 1; i < parts.length - 1; i += 2) {
    const ts = parts[i].trim();
    const body = parts[i + 1];
    const oM = body.match(/>\s*\*\*Оригинал:\*\*\s*([\s\S]+?)(?=\n\s*\n\*\*Перевод:\*\*|\n---\n|$)/);
    const tM = body.match(/\*\*Перевод:\*\*\s*([\s\S]+?)(?=\n---\n|$)/);
    const en = oM ? oM[1].replace(/\s+/g, ' ').trim() : '';
    const ru = tM ? tM[1].replace(/\s+/g, ' ').trim() : '';
    if (en || ru) turns.push({ t: ts, en, ru });
  }
  if (!turns.length) return null;
  const preview = turns.slice(0, 2).map(x => x.ru || x.en).filter(Boolean).join(' ').slice(0, 260);
  const createdAt = mName ? new Date(date + 'T' + startTime + ':00').getTime() : (lastModified || Date.now());
  return {
    id,
    kind: 'meeting',
    title: 'Встреча ' + date + ' ' + startTime,
    project: '',
    summary: preview,
    date,
    startTime,
    endTime: (turns[turns.length - 1].t || '').slice(0, 5),
    durationMin: Math.max(1, Math.round(turns.length * 0.6)),
    source: srcM ? srcM[1].trim() : '',
    lang: 'ru',
    fileName,
    turnsCount: turns.length,
    turns,
    createdAt: isFinite(createdAt) ? createdAt : Date.now(),
    u: Date.now()
  };
}

/* ---------- Рендер списка и модального окна чтения ---------- */
function matchesQuery(m, q) {
  if (!q) return { match: true, hit: '' };
  const hay = [m.title, m.project, m.summary, m.date].filter(Boolean).join(' ').toLowerCase();
  if (hay.indexOf(q) >= 0) return { match: true, hit: '' };
  const turns = m.turns || [];
  for (let i = 0; i < turns.length; i++) {
    const t = turns[i];
    const ru = String(t.ru || '');
    const en = String(t.en || '');
    if (ru.toLowerCase().indexOf(q) >= 0) return { match: true, hit: '[' + t.t + '] ' + ru };
    if (en.toLowerCase().indexOf(q) >= 0) return { match: true, hit: '[' + t.t + '] ' + en };
  }
  return { match: false, hit: '' };
}

function renderList() {
  root.classList.toggle('closed', !panelOpen);
  const body = document.getElementById('meetingsBody');
  const pBtn = document.getElementById('mtPanelBtn');
  if (body) body.hidden = !panelOpen;
  if (pBtn) {
    pBtn.setAttribute('aria-expanded', String(panelOpen));
    pBtn.setAttribute('aria-label', panelOpen ? 'Свернуть перевод встреч' : 'Развернуть перевод встреч');
    pBtn.title = panelOpen ? 'Свернуть' : 'Развернуть';
  }

  const all = readMeetings();
  const cntEl = document.getElementById('mtCount');
  if (cntEl) cntEl.textContent = all.length ? (' · ' + all.length) : '';

  const sw = document.getElementById('mtSearchWrap');
  if (sw) sw.hidden = all.length < 2;

  const listEl = document.getElementById('mtList');
  if (!listEl) return;

  if (!all.length) {
    listEl.innerHTML = '<li class="mt-empty">Сохранённых встреч пока нет. Запустите переводчик на созвоне в Teams или Телемосте — после остановки расшифровка и выжимка появятся здесь автоматически.</li>';
    return;
  }

  const q = query.trim().toLowerCase();
  const filtered = [];
  all.forEach(m => {
    const r = matchesQuery(m, q);
    if (r.match) filtered.push({ m, hit: r.hit });
  });

  if (!filtered.length) {
    listEl.innerHTML = '<li class="mt-empty">Ничего не найдено по запросу «' + esc(query) + '».</li>';
    return;
  }

  listEl.innerHTML = filtered.map(({ m, hit }) => {
    const turnsCnt = Number(m.turnsCount) || (m.turns ? m.turns.length : 0);
    const metaParts = [
      fmtMeetingDate(m),
      m.durationMin ? ('~' + m.durationMin + ' мин') : '',
      turnsCnt ? (turnsCnt + ' ' + plural(turnsCnt, ['реплика', 'реплики', 'реплик'])) : ''
    ].filter(Boolean).join(' · ');
    const sumLine = hit || String(m.summary || '').replace(/\s*\n\s*/g, ' ');
    return '<li class="mt-item" data-mt="open-meeting" data-id="' + esc(m.id) + '" role="button" tabindex="0">' +
      '<div class="mt-head-line"><div><span class="mt-t">' + esc(m.title || 'Встреча') + '</span>' +
        (m.project ? '<span class="mt-badge">' + esc(m.project) + '</span>' : '') +
      '</div></div>' +
      (sumLine ? '<div class="mt-sum">' + esc(sumLine) + '</div>' : '') +
      '<div class="mt-meta num">' + esc(metaParts) + '</div>' +
    '</li>';
  }).join('');
}

function openMeetingModal(id) {
  const m = readMeetings().find(x => x.id === id);
  if (!m) return;
  activeId = id;
  renderMeetingModal(m);
  modalWrap.classList.add('open');
}

function closeMeetingModal() {
  activeId = null;
  modalWrap.classList.remove('open');
}

function renderMeetingModal(m) {
  const turns = m.turns || [];
  const showEn = langMode === 'both';
  const metaParts = [
    fmtMeetingDate(m),
    m.endTime ? ('до ' + m.endTime) : '',
    m.durationMin ? ('~' + m.durationMin + ' мин') : '',
    turns.length ? (turns.length + ' ' + plural(turns.length, ['реплика', 'реплики', 'реплик'])) : '',
    m.source || ''
  ].filter(Boolean).join(' · ');

  const turnsHtml = turns.map(t =>
    '<div class="mt-turn">' +
      (t.t ? '<div class="mt-ts">[' + esc(t.t) + ']</div>' : '') +
      (showEn && t.en ? '<div class="mt-en">' + esc(t.en) + '</div>' : '') +
      (t.ru ? '<div class="mt-ru">' + esc(t.ru) + '</div>' : '') +
    '</div>'
  ).join('');

  document.getElementById('mtModalBody').innerHTML =
    '<div class="mt-m-top">' +
      '<div>' +
        '<h2>' + esc(m.title || 'Расшифровка встречи') + (m.project ? '<span class="mt-badge">' + esc(m.project) + '</span>' : '') + '</h2>' +
        '<div class="mt-m-sub">' + esc(metaParts) + '</div>' +
      '</div>' +
      '<button type="button" class="icon-btn" data-mt="close-modal" aria-label="Закрыть">×</button>' +
    '</div>' +
    '<div class="mt-m-bar">' +
      '<div class="seg" role="group" aria-label="Язык отображения">' +
        '<button type="button" class="' + (showEn ? 'on' : '') + '" data-mt="lang" data-mode="both">RU + EN</button>' +
        '<button type="button" class="' + (!showEn ? 'on' : '') + '" data-mt="lang" data-mode="ru">Только RU</button>' +
      '</div>' +
      '<div class="mt-m-acts">' +
        '<button type="button" class="btn sm" data-mt="to-inbox" data-id="' + esc(m.id) + '" title="Отправить выжимку и .md файл во Входящие на разбор">→ Во Входящие</button>' +
        '<button type="button" class="btn sm" data-mt="copy" data-id="' + esc(m.id) + '">Копировать</button>' +
        '<button type="button" class="btn sm" data-mt="download" data-id="' + esc(m.id) + '">.md</button>' +
        '<button type="button" class="btn sm danger" data-mt="delete" data-id="' + esc(m.id) + '">Удалить</button>' +
      '</div>' +
    '</div>' +
    '<div class="mt-m-body">' +
      (m.summary
        ? '<div class="mt-sum-card"><div class="mt-sum-lbl">Итоги и решения</div>' + esc(m.summary) + '</div>'
        : '') +
      '<div>' + (turnsHtml || '<div class="mt-empty">Нет сохранённых реплик.</div>') + '</div>' +
    '</div>';
}

/* ---------- Обработчики ---------- */
root.addEventListener('click', e => {
  const b = e.target.closest('[data-mt]');
  if (!b) return;
  const a = b.dataset.mt;
  if (a === 'panel') {
    panelOpen = !panelOpen;
    lsSet(LS_PANEL, panelOpen ? '1' : '0');
    renderList();
  } else if (a === 'start-app') {
    launchOrStartDesktop(true);
  } else if (a === 'open-app') {
    launchOrStartDesktop(false);
  } else if (a === 'cmd') {
    sendBridgeCmd(b.dataset.cmd || '');
  } else if (a === 'import-md') {
    const fi = document.getElementById('mtFileInp');
    if (fi) { fi.value = ''; fi.click(); }
  } else if (a === 'open-meeting') {
    openMeetingModal(b.dataset.id);
  }
});

root.addEventListener('keydown', e => {
  if (e.key === 'Enter' || e.key === ' ') {
    const it = e.target.closest('[data-mt="open-meeting"]');
    if (it) { e.preventDefault(); openMeetingModal(it.dataset.id); }
  }
});

document.getElementById('mtSearchInp').addEventListener('input', e => {
  query = e.target.value || '';
  renderList();
});

document.getElementById('mtFileInp').addEventListener('change', async e => {
  const fl = Array.from(e.target.files || []);
  for (const f of fl) {
    const raw = await f.text();
    const rec = parseMdFileClient(f.name, raw, f.lastModified);
    if (rec) await saveOrDeleteMeeting(rec);
  }
});

modalWrap.addEventListener('click', async e => {
  if (e.target === modalWrap) { closeMeetingModal(); return; }
  const b = e.target.closest('[data-mt]');
  if (!b) return;
  const a = b.dataset.mt;
  if (a === 'close-modal') {
    closeMeetingModal();
  } else if (a === 'lang') {
    langMode = b.dataset.mode === 'ru' ? 'ru' : 'both';
    lsSet(LS_LANG_MODE, langMode);
    const m = readMeetings().find(x => x.id === activeId);
    if (m) renderMeetingModal(m);
  } else if (a === 'copy') {
    const m = readMeetings().find(x => x.id === b.dataset.id);
    if (!m) return;
    try {
      await navigator.clipboard.writeText(toMarkdown(m));
      b.textContent = 'Скопировано';
      setTimeout(() => { b.textContent = 'Копировать'; }, 1600);
    } catch (err) {}
  } else if (a === 'download') {
    const m = readMeetings().find(x => x.id === b.dataset.id);
    if (!m) return;
    const blob = new Blob([toMarkdown(m)], { type: 'text/markdown;charset=utf-8' });
    const url = URL.createObjectURL(blob);
    const link = document.createElement('a');
    link.href = url;
    link.download = m.fileName || ('meeting_' + (m.date || 'log') + '.md');
    document.body.appendChild(link);
    link.click();
    setTimeout(() => { URL.revokeObjectURL(url); link.remove(); }, 200);
  } else if (a === 'to-inbox') {
    const m = readMeetings().find(x => x.id === b.dataset.id);
    if (!m || !getCfg()) return;
    b.disabled = true;
    const origLabel = b.textContent;
    b.textContent = 'Отправляю…';
    try {
      const cleanSuffix = String(m.id || Date.now()).replace(/[^a-z0-9]/gi, '').toLowerCase().slice(0, 42);
      const inId = 'in-' + (cleanSuffix.length >= 6 ? cleanSuffix : (cleanSuffix + '000000').slice(0, 8));
      const text = 'ВКС: ' + (m.title || '') + (m.project ? ' (' + m.project + ')' : '') +
        ' — ' + (m.date || '') + (m.startTime ? ' ' + m.startTime : '') +
        (m.summary ? '\n' + m.summary : '');
      const md = toMarkdown(m);
      await gasPost({
        action: 'inbox_add',
        id: inId,
        text,
        createdAt: Date.now(),
        files: [{
          name: m.fileName || ('meeting_' + (m.date || 'transcript') + '.md'),
          mime: 'text/markdown',
          data: utf8ToBase64(md)
        }]
      });
      b.textContent = '✓ Во Входящих';
      document.dispatchEvent(new Event('visibilitychange'));
    } catch (err) {
      b.textContent = 'Ошибка';
      b.disabled = false;
      setTimeout(() => { b.textContent = origLabel; }, 2000);
    }
  } else if (a === 'delete') {
    if (b.dataset.sure !== '1') {
      b.dataset.sure = '1';
      b.textContent = 'Удалить?';
      return;
    }
    const id = b.dataset.id;
    const ex = readMeetings().find(x => x.id === id);
    closeMeetingModal();
    if (ex) {
      await saveOrDeleteMeeting({ id: ex.id, kind: 'meeting', del: true, u: Math.max(Date.now(), (Number(ex.u) || 0) + 1) });
    }
  }
});

document.addEventListener('keydown', e => {
  if (e.key === 'Escape' && modalWrap.classList.contains('open')) closeMeetingModal();
});

window.addEventListener('org:data', renderList);
window.addEventListener('storage', e => { if (e.key === LS_DATA) renderList(); });

renderDesktopCtrl();
renderList();

try {
  if (!IS_MOBILE && sessionStorage.getItem('org.mt.connected') === '1') {
    probeBridge(500);
  }
} catch (e) {}
})();
