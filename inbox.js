/* Органайзер — окно «Входящие»: закинуть текст, фото или файл одним нажатием.
   Отдельный файл: с основной программой связан только адресом и ключом скрипта (localStorage).
   Без интернета всё ждёт в очереди на устройстве и уходит само. */
(() => {
'use strict';

const LS_CFG = 'organizer.config.v1';
const LS_LIST = 'organizer.inbox.list.v1';
const LS_DRAFT = 'organizer.inbox.draft.v1';
const LS_PANEL = 'organizer.inbox.panel.v1';
const DB_NAME = 'organizer.inbox.v1';
const MAX_BYTES = 25 * 1024 * 1024;

const layout = document.querySelector('.layout');
if (!layout || document.getElementById('inbox')) return;

const esc = s => String(s == null ? '' : s).replace(/[&<>"']/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
const lsGet = k => { try { return localStorage.getItem(k); } catch (e) { return null; } };
const lsSet = (k, v) => { try { v ? localStorage.setItem(k, v) : localStorage.removeItem(k); } catch (e) {} };
const readJson = (k, def) => { try { return JSON.parse(lsGet(k)) || def; } catch (e) { return def; } };
const cfg = () => { const c = readJson(LS_CFG, {}); return c.url && c.key ? c : null; };
const newId = () => 'in-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 8).padEnd(6, '0');
const fmtSize = n => n > 1048576 ? (n / 1048576).toFixed(1).replace('.', ',') + ' МБ' : Math.max(1, Math.round(n / 1024)) + ' КБ';
const fmtWhen = ms => {
  const d = new Date(ms), now = new Date();
  const t = String(d.getHours()).padStart(2, '0') + ':' + String(d.getMinutes()).padStart(2, '0');
  return d.toDateString() === now.toDateString() ? 'сегодня, ' + t : d.getDate() + '.' + String(d.getMonth() + 1).padStart(2, '0') + ', ' + t;
};

/* ---------- Разметка ---------- */
const css = document.createElement('style');
css.textContent = `
.inbox{margin-top:16px;padding-bottom:14px}
.inbox.closed{padding-bottom:16px}
.inbox.closed .sec-h{margin-bottom:0}
.inbox #inboxH{cursor:pointer;user-select:none}
.inbox-ptog svg{transition:transform .2s ease}
.inbox-ptog[aria-expanded="true"] svg{transform:rotate(180deg)}
.inbox.drop{outline:2px dashed var(--ink);outline-offset:-6px}
.inbox textarea{display:block;width:100%;min-height:52px;max-height:40vh;resize:none;overflow:auto}
.inbox-row{display:flex;align-items:center;justify-content:space-between;gap:10px;margin-top:10px}
.inbox-files{display:flex;flex-wrap:wrap;gap:6px;margin-top:8px}
.inbox-files:empty{display:none}
.inbox-chip{display:inline-flex;align-items:center;gap:6px;max-width:100%;padding:3px 4px 3px 10px;border-radius:999px;background:var(--surface-2);border:1px solid var(--line);font-size:12.5px}
.inbox-chip span{overflow:hidden;text-overflow:ellipsis;white-space:nowrap}
.inbox-chip button{border:0;background:none;color:var(--muted);cursor:pointer;width:26px;height:26px;font-size:16px;line-height:1;padding:0}
.inbox-attach{display:inline-flex;align-items:center;gap:7px;border:0;background:none;color:var(--muted);cursor:pointer;font-size:14px;padding:8px 6px 8px 0}
.inbox-attach:hover{color:var(--ink)}
.inbox-attach svg{width:18px;height:18px}
.inbox-msg{margin:8px 0 0;font-size:13px;color:var(--muted)}
.inbox-msg:empty{display:none}
.inbox-list{list-style:none;margin:8px 0 0;padding:0}
.inbox-list li{display:flex;gap:10px;align-items:flex-start;padding:9px 0;border-top:1px solid var(--line)}
.inbox-list .b{flex:1;min-width:0}
.inbox-list .tx{display:-webkit-box;-webkit-box-orient:vertical;-webkit-line-clamp:2;overflow:hidden;overflow-wrap:anywhere}
.inbox-list .mt{display:block;font-size:12.5px;color:var(--muted);margin-top:2px;overflow-wrap:anywhere}
.inbox-list .rs{display:block;font-size:13.5px;margin-top:3px;overflow-wrap:anywhere}
.in-drafts{display:grid;gap:6px;margin-top:8px;padding:9px 11px;border-radius:10px;background:var(--surface-2);border:1px solid var(--line)}
.in-drafts-h{display:flex;align-items:center;justify-content:space-between;gap:8px;font-size:11.5px;font-weight:600;text-transform:uppercase;letter-spacing:.07em;color:var(--muted)}
.in-draft{display:flex;align-items:flex-start;justify-content:space-between;gap:10px;padding:7px 9px;border-radius:8px;background:var(--surface);border:1px solid var(--line);font-size:13.5px;line-height:1.42}
.in-draft-txt{flex:1;min-width:0;overflow-wrap:anywhere}
.in-draft-acts{display:flex;align-items:center;gap:5px;flex:0 0 auto;flex-wrap:wrap}
@media (min-width:960px){.inbox{margin-top:20px}}
`;
document.head.appendChild(css);

const root = document.createElement('section');
root.className = 'panel inbox';
root.id = 'inbox';
root.setAttribute('aria-labelledby', 'inboxH');
root.innerHTML = `
  <div class="sec-h">
    <h2 id="inboxH" data-in="panel">Входящие</h2>
    <div class="r">
      <button type="button" class="link muted" data-in="toggle" aria-expanded="false" hidden style="margin-right:4px"></button>
      <button type="button" class="plus-btn inbox-ptog" data-in="panel" aria-expanded="true" aria-controls="inboxBody" aria-label="Свернуть входящие" title="Свернуть"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="2" stroke-linecap="round" stroke-linejoin="round"><path d="m6 9 6 6 6-6"/></svg></button>
    </div>
  </div>
  <div id="inboxBody">
    <label class="sr" for="inboxText">Что закинуть</label>
    <textarea class="inp" id="inboxText" rows="1" placeholder="Итоги ВКС, мысль, переписка, фото: всё сюда"></textarea>
    <div class="inbox-files"></div>
    <div class="inbox-row">
      <button type="button" class="inbox-attach" data-in="attach"><svg viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8" stroke-linecap="round" stroke-linejoin="round" aria-hidden="true"><path d="m20 11.5-8.2 8.2a5 5 0 0 1-7.1-7.1l8.5-8.5a3.3 3.3 0 0 1 4.7 4.7l-8.5 8.5a1.7 1.7 0 0 1-2.4-2.4l7.8-7.8"/></svg>Фото или файл</button>
      <button type="button" class="btn primary" data-in="send">Закинуть</button>
    </div>
    <input type="file" id="inboxFile" multiple hidden>
    <p class="inbox-msg" role="status"></p>
    <ul class="inbox-list" hidden></ul>
  </div>`;
layout.insertAdjacentElement('afterend', root);

const el = s => root.querySelector(s);
const bodyEl = el('#inboxBody'), pBtn = el('.inbox-ptog'), ta = el('textarea'), chips = el('.inbox-files'), msg = el('.inbox-msg'), listEl = el('.inbox-list'), toggle = el('[data-in="toggle"]'), sendBtn = el('[data-in="send"]');

/* ---------- Очередь на устройстве ---------- */
function db() {
  return new Promise((resolve, reject) => {
    const r = indexedDB.open(DB_NAME, 1);
    r.onupgradeneeded = () => r.result.createObjectStore('queue', { keyPath: 'id' });
    r.onsuccess = () => resolve(r.result);
    r.onerror = () => reject(r.error);
  });
}
async function store(mode, fn) {
  const d = await db();
  try {
    return await new Promise((resolve, reject) => {
      const tx = d.transaction('queue', mode);
      const r = fn(tx.objectStore('queue'));
      tx.oncomplete = () => resolve(r && r.result);
      tx.onerror = tx.onabort = () => reject(tx.error);
    });
  } finally { d.close(); }
}
const qPut = it => store('readwrite', s => s.put(it));
const qDel = id => store('readwrite', s => s.delete(id));
const qAll = async () => (await store('readonly', s => s.getAll())).sort((a, b) => a.createdAt - b.createdAt);

/* ---------- Состояние ---------- */
let files = [];
let queue = [];
let list = readJson(LS_LIST, []);
let panelOpen = lsGet(LS_PANEL) !== '0';
let open = false, sending = false, again = false, net = '';

function setMsg(t) { msg.textContent = t || ''; }
function grow() { ta.style.height = 'auto'; ta.style.height = (ta.scrollHeight + 2) + 'px'; }

function renderFiles() {
  chips.innerHTML = files.map((f, i) => '<span class="inbox-chip"><span>' + esc(f.name) + ' · ' + fmtSize(f.size) + '</span><button type="button" data-in="unfile" data-i="' + i + '" aria-label="Убрать ' + esc(f.name) + '">×</button></span>').join('');
}
function draftsHtml(r) {
  const d = r && r.drafts;
  if (!d || d.status !== 'pending' || !Array.isArray(d.variants) || !d.variants.length) return '';
  const canTg = !!d.canSendTelegram;
  return '<div class="in-drafts">' +
    '<div class="in-drafts-h"><span>Варианты ответа (Neon)</span>' +
      '<button type="button" class="link muted" data-in="reply-no" data-id="' + esc(r.id) + '" style="text-transform:none;letter-spacing:0;font-size:12.5px">Не отвечать</button>' +
    '</div>' +
    d.variants.map((v, idx) =>
      '<div class="in-draft">' +
        '<span class="in-draft-txt">' + (idx + 1) + ') ' + esc(v) + '</span>' +
        '<span class="in-draft-acts">' +
          '<button type="button" class="btn sm" data-in="copy-draft" data-text="' + esc(v) + '">Копировать</button>' +
          (canTg ? '<button type="button" class="btn primary sm" data-in="reply-send" data-id="' + esc(r.id) + '" data-idx="' + idx + '">Отправить</button>' : '') +
        '</span>' +
      '</div>'
    ).join('') +
  '</div>';
}
function dispatchHtml(r) {
  if (!r || r.status !== 'done') return '';
  const dp = r.dispatch;
  const proj = (dp && (dp.targetName || dp.project)) || (r.drafts && r.drafts.project) || '';
  if (dp && dp.status === 'sent') {
    return '<div style="margin-top:6px"><span class="mt">🚀 Передано в чат проекта' + (proj ? ' «' + esc(proj) + '»' : '') + '</span></div>';
  }
  if (dp && dp.status === 'pending') {
    return '<div style="margin-top:6px"><span class="mt">⏳ Передаётся в Antigravity' + (proj ? ' («' + esc(proj) + '»)' : '') + '…</span></div>';
  }
  const label = proj ? ('🚀 В проект: ' + proj) : '🚀 В чат проекта';
  return '<div style="margin-top:6px"><button type="button" class="btn sm" data-in="dispatch" data-id="' + esc(r.id) + '">' + esc(label) + '</button></div>';
}
function rowHtml(r, q) {
  const names = (r.files || []).map(f => f.name).join(', ');
  const hasDraft = !q && r.drafts && r.drafts.status === 'pending' && Array.isArray(r.drafts.variants) && r.drafts.variants.length;
  const status = q ? (r.error || (sending && !net ? 'отправляется' : net || 'в очереди')) : hasDraft ? 'ждёт вашего ответа' : r.status === 'done' ? 'разобрано' : 'ждёт разбора';
  return '<li><div class="b">' +
    (r.text ? '<span class="tx">' + esc(r.text) + '</span>' : '') +
    (names ? '<span class="' + (r.text ? 'mt' : 'tx') + '">' + esc(names) + '</span>' : '') +
    (r.result ? '<span class="rs">' + esc(r.result) + '</span>' : '') +
    draftsHtml(r) +
    (!q ? dispatchHtml(r) : '') +
    '<span class="mt">' + esc(fmtWhen(r.createdAt) + ' · ' + status) + '</span></div>' +
    '<button type="button" class="icon-btn" data-in="del" data-id="' + esc(r.id) + '" data-q="' + (q ? 1 : '') + '" aria-label="Удалить">×</button></li>';
}
function render() {
  root.classList.toggle('closed', !panelOpen);
  bodyEl.hidden = !panelOpen;
  pBtn.setAttribute('aria-expanded', String(panelOpen));
  pBtn.setAttribute('aria-label', panelOpen ? 'Свернуть входящие' : 'Развернуть входящие');
  pBtn.title = panelOpen ? 'Свернуть' : 'Развернуть';
  const sent = list.filter(r => !queue.some(q => q.id === r.id));
  const draftsWait = sent.filter(r => r.drafts && r.drafts.status === 'pending' && Array.isArray(r.drafts.variants) && r.drafts.variants.length).length;
  const wait = queue.length + sent.filter(r => r.status !== 'done').length;
  toggle.hidden = !(queue.length + sent.length);
  const label = draftsWait ? ('Варианты ответа · ' + draftsWait) : wait ? ('Ждут разбора · ' + wait) : 'Разобранное';
  toggle.textContent = (open && panelOpen ? 'Свернуть' : label);
  toggle.setAttribute('aria-expanded', String(open && panelOpen));
  listEl.hidden = !open || !panelOpen;
  listEl.innerHTML = open && panelOpen ? queue.slice().reverse().map(r => rowHtml(r, true)).join('') + sent.map(r => rowHtml(r, false)).join('') : '';
}

/* ---------- Связь со скриптом ---------- */
async function api(payload) {
  const c = cfg();
  if (!c) throw new Error('no_cfg');
  const res = await fetch(c.url, { method: 'POST', redirect: 'follow', headers: { 'Content-Type': 'text/plain;charset=utf-8' }, body: JSON.stringify(Object.assign({ key: c.key }, payload)) });
  if (!res.ok) throw new Error('http');
  let d;
  try { d = await res.json(); } catch (e) { throw new Error('http'); }
  if (!d.ok) throw new Error(d.error || 'server');
  return d;
}
const WHY = {
  no_cfg: 'ждёт подключения к Google Диску в настройках',
  auth: 'неверный ключ доступа в настройках',
  bad_action: 'обновите скрипт Google: в нём ещё нет «Входящих»',
  too_big: 'больше 25 МБ, пришлите меньший файл'
};
function toBase64(buf, mime) {
  return new Promise((resolve, reject) => {
    const r = new FileReader();
    r.onload = () => resolve(String(r.result).split(',')[1] || '');
    r.onerror = () => reject(r.error);
    r.readAsDataURL(new Blob([buf], { type: mime }));
  });
}

async function flush() {
  if (sending) { again = true; return; }
  sending = true;
  net = '';
  try {
    queue = await qAll();
    render();
    for (const it of queue.slice()) {
      try {
        const out = [];
        for (const f of it.files) out.push({ name: f.name, mime: f.mime, data: await toBase64(f.buf, f.mime) });
        const d = await api({ action: 'inbox_add', id: it.id, text: it.text, createdAt: it.createdAt, files: out });
        await qDel(it.id);
        queue = queue.filter(q => q.id !== it.id);
        if (!d.record.del) list = [d.record].concat(list.filter(r => r.id !== it.id));
        lsSet(LS_LIST, JSON.stringify(list));
        if (!queue.length) setMsg('Закинуто. Лежит во «Входящих» и ждёт разбора.');
        render();
      } catch (e) {
        const why = WHY[e.message];
        if (e.message === 'too_big') { it.error = why; continue; }
        net = why || (navigator.onLine === false ? 'ждёт интернета' : 'не отправилось, повторю сам');
        setMsg('Сохранено на устройстве: ' + net + '.');
        break;
      }
    }
  } catch (e) {
    setMsg('Очередь на этом устройстве недоступна.');
  } finally {
    sending = false;
    render();
    if (again) { again = false; flush(); }
  }
}
async function refresh() {
  if (!cfg() || navigator.onLine === false) return;
  try {
    const prevDrafts = list.some(r => r.drafts && r.drafts.status === 'pending' && r.drafts.variants && r.drafts.variants.length);
    list = (await api({ action: 'inbox_list' })).records || [];
    lsSet(LS_LIST, JSON.stringify(list));
    const hasDrafts = list.some(r => r.drafts && r.drafts.status === 'pending' && r.drafts.variants && r.drafts.variants.length);
    if (hasDrafts && !prevDrafts && panelOpen) open = true;
    render();
  } catch (e) {}
}

/* ---------- Действия ---------- */
function addFiles(fl) {
  const add = Array.from(fl || []);
  if (!add.length) return;
  const total = files.concat(add).reduce((s, f) => s + f.size, 0);
  if (total > MAX_BYTES) { setMsg('Вместе больше 25 МБ. Закиньте файлы по одному или пришлите меньший.'); return; }
  files = files.concat(add);
  setMsg('');
  renderFiles();
}
async function submit() {
  const text = ta.value.trim();
  if (!text && !files.length) { ta.focus(); return; }
  sendBtn.disabled = true;
  try {
    const it = { id: newId(), text, createdAt: Date.now(), files: [] };
    for (const f of files) it.files.push({ name: f.name || 'снимок.png', mime: f.type || 'application/octet-stream', size: f.size, buf: await f.arrayBuffer() });
    await qPut(it);
    ta.value = ''; files = []; lsSet(LS_DRAFT, '');
    grow(); renderFiles();
    setMsg('Отправляется…');
    flush();
  } catch (e) {
    setMsg('Не получилось сохранить. Текст остался в поле, попробуйте ещё раз.');
  } finally { sendBtn.disabled = false; }
}
async function remove(btn) {
  if (btn.dataset.sure !== '1') { btn.dataset.sure = '1'; btn.textContent = 'Удалить?'; btn.style.cssText = 'width:auto;padding:0 8px;font-size:13px'; return; }
  const id = btn.dataset.id;
  btn.disabled = true;
  try {
    if (btn.dataset.q) { await qDel(id); queue = queue.filter(q => q.id !== id); }
    else {
      await api({ action: 'inbox_delete', id });
      list = list.filter(r => r.id !== id);
      lsSet(LS_LIST, JSON.stringify(list));
    }
    render();
  } catch (e) { btn.disabled = false; setMsg('Не удалось удалить: нет связи со скриптом.'); }
}

async function handleReplyAction(btn, choice) {
  const id = btn.dataset.id;
  btn.disabled = true;
  const orig = btn.textContent;
  btn.textContent = choice === 'no' ? '…' : 'Отправляю…';
  try {
    const d = await api({ action: 'inbox_reply', id, choice });
    if (d.record) {
      list = list.map(r => r.id === id ? d.record : r);
      lsSet(LS_LIST, JSON.stringify(list));
    } else {
      await refresh();
    }
    setMsg(choice === 'no' ? 'Отмечено: без ответа.' : 'Ответ отправлен в Telegram.');
    render();
  } catch (e) {
    btn.disabled = false;
    btn.textContent = orig;
    setMsg('Не удалось отправить ответ: проверьте разрешение «Отвечать на сообщения» в Telegram (Чат-боты для бизнеса).');
  }
}

async function handleDispatchAction(btn) {
  const id = btn.dataset.id;
  btn.disabled = true;
  const orig = btn.textContent;
  btn.textContent = 'Передаю…';
  try {
    const d = await api({ action: 'inbox_dispatch', id });
    if (d.record) {
      list = list.map(r => r.id === id ? d.record : r);
      lsSet(LS_LIST, JSON.stringify(list));
    } else {
      await refresh();
    }
    setMsg('Задача поставлена в очередь — прилетит в рабочий чат Antigravity в течение минуты.');
    render();
  } catch (e) {
    btn.disabled = false;
    btn.textContent = orig;
    setMsg('Не удалось передать в проект: проверьте подключение.');
  }
}

root.addEventListener('click', async e => {
  const b = e.target.closest('[data-in]');
  if (!b) return;
  const a = b.dataset.in;
  if (a === 'send') submit();
  else if (a === 'panel') { panelOpen = !panelOpen; lsSet(LS_PANEL, panelOpen ? '1' : '0'); render(); if (panelOpen) grow(); }
  else if (a === 'attach') { const f = el('#inboxFile'); f.value = ''; f.click(); }
  else if (a === 'unfile') { files.splice(Number(b.dataset.i), 1); renderFiles(); }
  else if (a === 'toggle') { if (!panelOpen) { panelOpen = true; lsSet(LS_PANEL, '1'); open = true; } else { open = !open; } render(); if (open) refresh(); }
  else if (a === 'del') remove(b);
  else if (a === 'copy-draft') {
    try {
      await navigator.clipboard.writeText(b.dataset.text || '');
      b.textContent = 'Скопировано';
      setTimeout(() => { b.textContent = 'Копировать'; }, 1500);
    } catch (err) {}
  }
  else if (a === 'reply-send') handleReplyAction(b, String(b.dataset.idx || '0'));
  else if (a === 'reply-no') handleReplyAction(b, 'no');
  else if (a === 'dispatch') handleDispatchAction(b);
});
el('#inboxFile').addEventListener('change', e => addFiles(e.target.files));
ta.addEventListener('input', () => { grow(); lsSet(LS_DRAFT, ta.value); });
ta.addEventListener('keydown', e => { if (e.key === 'Enter' && (e.ctrlKey || e.metaKey)) { e.preventDefault(); submit(); } });
ta.addEventListener('paste', e => {
  const fl = e.clipboardData && e.clipboardData.files;
  if (fl && fl.length && !e.clipboardData.getData('text/plain')) { e.preventDefault(); addFiles(fl); }
});
['dragenter', 'dragover'].forEach(t => root.addEventListener(t, e => {
  if (e.dataTransfer && Array.from(e.dataTransfer.types).includes('Files')) { e.preventDefault(); root.classList.add('drop'); }
}));
root.addEventListener('dragleave', e => { if (!root.contains(e.relatedTarget)) root.classList.remove('drop'); });
root.addEventListener('drop', e => {
  root.classList.remove('drop');
  if (e.dataTransfer && e.dataTransfer.files.length) { e.preventDefault(); addFiles(e.dataTransfer.files); }
});

const wake = () => { if (document.visibilityState === 'visible') { flush().then(refresh); } };
window.addEventListener('online', wake);
document.addEventListener('visibilitychange', wake);
setInterval(() => { if (document.visibilityState === 'visible') { if (queue.length) flush(); refresh(); } }, 30000);

ta.value = lsGet(LS_DRAFT) || '';
grow();
render();
wake();
})();
