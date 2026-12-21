/**
 * Органайзер — сервер синхронизации на Google Apps Script.
 *
 * Данные хранятся в файле organizer-data.json в папке «Органайзер»
 * на вашем Google Диске. Скрипт принимает изменения с устройств,
 * сводит их (побеждает более позднее изменение каждой записи)
 * и возвращает устройству всё, чего у него ещё нет.
 *
 * «Входящие»: файлы organizer-inbox-*.json на вашем Диске (их может
 * создавать Claude по вашей просьбе) при следующей синхронизации
 * вносятся в данные и отправляются в корзину.
 *
 * Скриншоты: команда на iPhone распознаёт текст на последнем скриншоте
 * и присылает его сюда (action: "ocr"); скрипт находит на нём названия
 * ваших счетов и обновляет суммы.
 *
 * Таймшит: записи «Работа» из приложения переводятся на английский
 * (LanguageApp) и вписываются в таблицу недели в папке «Органайзер/Таймшиты»
 * по образцу таблицы Timesheet_template; рядом сохраняется .xlsx.
 *
 * Первый запуск: выберите функцию setup и нажмите «Выполнить».
 * В журнале появится ключ доступа — его нужно вставить в приложение.
 */

const FOLDER_NAME = 'Органайзер';
const FILE_NAME = 'organizer-data.json';
const INBOX_PREFIX = 'organizer-inbox';
const TOMBSTONE_TTL_DAYS = 180; // сколько дней помнить об удалённых записях
const KINDS = ['group', 'item', 'account', 'payout', 'expense', 'settings', 'task', 'goal', 'tx', 'log', 'project'];

// --- Таймшит ---
const TS_FOLDER = 'Таймшиты';               // папка внутри «Органайзер» для рабочих Google-таблиц
const TS_EXPORT_FOLDER = 'Отчеты для Эрика'; // сюда кладётся готовый .xlsx (папка синхронизируется с компьютером)
const TS_TEMPLATE = 'Timesheet_template';   // таблица-образец (Google Таблица)
const TS_USER = 'Sergey Korobkov';          // как в названии файла
const TS_SLOTS = { 1: '9:00-13:00', 2: '13:30-17:30' };
const TS_ROWS = { 1: 7, 2: 8 };             // строка 7 — первая половина дня, строка 8 — вторая половина дня
const TS_CLEAR_ROWS = 10;                   // лишние строки 9–18 очищаются, чтобы в дне всегда было ровно 2 слота
const DAYS_EN = ['Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday', 'Sunday'];
const MONTHS_EN = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const ID_RE = /^[A-Za-z0-9_\-.~:@+]{1,200}$/;

// --- ИИ-агент Gemini (ключ хранится только в ScriptProperties: GEMINI_API_KEY) ---
const GEMINI_MODEL = 'gemini-3.5-flash-lite';
const GEMINI_TTS_MODEL = 'gemini-3.8-flash-lite-tts';
const GEMINI_DEFAULT_VOICE = 'Aoede';

/** Однократная настройка: создаёт ключ доступа и файл данных. Повторный запуск ключ не меняет. */
function setup() {
  // Google может выдать разрешения не все (галочки на экране согласия) — если чего-то не хватает,
  // выполнение здесь остановится и Google покажет окно с недостающими разрешениями
  ScriptApp.requireAllScopes(ScriptApp.AuthMode.FULL);
  const props = PropertiesService.getScriptProperties();
  let key = props.getProperty('SECRET');
  if (!key) {
    key = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    props.setProperty('SECRET', key);
  }
  const file = getDataFile_();
  Logger.log('Файл данных: ' + file.getUrl());
  Logger.log('Владелец: ' + Session.getEffectiveUser().getEmail());
  Logger.log('КЛЮЧ ДОСТУПА (вставьте в приложение): ' + key);
  // проверка доступа к переводчику и внешним запросам (чтобы Google спросил разрешения сразу)
  Logger.log('Проверка перевода: ' + LanguageApp.translate('Проверка связи', 'ru', 'en'));
  try { UrlFetchApp.fetch('https://www.google.com', { muteHttpExceptions: true }); } catch (err) {}
  // проверка доступа к таблицам (без этого разрешения таймшит не собирается)
  const tpl = findSheet_(null, TS_TEMPLATE);
  if (!tpl) {
    Logger.log('Таблица-образец «' + TS_TEMPLATE + '» не найдена — таймшит собрать не получится');
  } else {
    try {
      SpreadsheetApp.openById(tpl.getId());
      Logger.log('Доступ к Google Таблицам: есть');
    } catch (err) {
      Logger.log('НЕТ ДОСТУПА К GOOGLE ТАБЛИЦАМ: ' + (err && err.message || err));
      Logger.log('Откройте myaccount.google.com/connections → этот проект → «Удалить все подключения», затем запустите setup ещё раз и отметьте ВСЕ галочки.');
      return;
    }
  }
  // пересобираем недели, которые раньше не получились (например, не хватало разрешений)
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) { Logger.log('Сейчас идёт синхронизация — таймшит пересоберётся при следующей'); return; }
  try {
    const db = readDb_(file);
    const failed = failedWeeks_(db, 0);
    if (!failed.length) { Logger.log('Таймшиты в порядке'); return; }
    failed.forEach(function (monday) {
      try {
        const info = rebuildWeek_(db, monday);
        Logger.log('Таймшит недели ' + monday + ': ' + (info.error ? 'ошибка — ' + info.error : info.name));
      } catch (err) {
        setTsRecord_(db, monday, { error: String(err && err.message || err) });
        Logger.log('Таймшит недели ' + monday + ': ошибка — ' + (err && err.message || err));
      }
    });
    writeDb_(file, db);
  } finally {
    lock.releaseLock();
  }
}

/** Недели, таймшит которых в прошлый раз не собрался или отложен в фон (старше minAgeMs). */
function failedWeeks_(db, minAgeMs) {
  const now = Date.now();
  return Object.keys(db.records).filter(function (id) {
    const r = db.records[id];
    return r && r.kind === 'tsfile' && (r.error || r.pending) && r.week && !r.del && now - (Number(r.u) || 0) >= minAgeMs;
  }).map(function (id) { return db.records[id].week; });
}

/** Пересобрать таймшит текущей недели вручную (из редактора скрипта). */
function rebuildCurrentWeek() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) { Logger.log('Занято, попробуйте ещё раз'); return; }
  try {
    const file = getDataFile_();
    const db = readDb_(file);
    const now = new Date();
    const ymd = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const info = rebuildWeek_(db, mondayYmd_(ymd));
    writeDb_(file, db);
    Logger.log(JSON.stringify(info));
  } finally {
    lock.releaseLock();
  }
}

/** Сменить ключ доступа (если ссылка с ключом попала к посторонним). */
function resetKey() {
  PropertiesService.getScriptProperties().deleteProperty('SECRET');
  setup();
}

/** Разобрать «входящие» вручную (из редактора скрипта), не дожидаясь синхронизации. */
function processInboxNow() {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) { Logger.log('Занято, попробуйте ещё раз'); return; }
  try {
    const file = getDataFile_();
    const db = readDb_(file);
    const n = applyInbox_(db);
    if (n) writeDb_(file, db);
    Logger.log('Внесено записей из входящих: ' + n);
  } finally {
    lock.releaseLock();
  }
}

/** Открытие адреса в браузере — простая проверка, что скрипт работает. */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.key) return json_({ ok: true, service: 'life-organizer', hint: 'Скрипт работает. Вставьте этот адрес в настройки приложения.' });
  return handle_({ action: 'ping', key: p.key });
}

function doPost(e) {
  let req;
  try {
    req = JSON.parse(e.postData.contents);
  } catch (err) {
    return json_({ ok: false, error: 'bad_request' });
  }
  return handle_(req);
}

function handle_(req) {
  const secret = PropertiesService.getScriptProperties().getProperty('SECRET');
  if (!secret) return json_({ ok: false, error: 'not_setup' });
  if (!req || req.key !== secret) return json_({ ok: false, error: 'auth' });
  if (req.action === 'ping') return json_({ ok: true, service: 'life-organizer', ai: !!PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') });
  if (req.action === 'ocr') return handleOcr_(req);
  if (req.action === 'ai') return handleAi_(req);
  if (req.action === 'tts') return handleTts_(req);
  if (req.action === 'rebuild_ts') return handleRebuildTs_(req);
  if (req.action === 'set_ai_key') return handleSetAiKey_(req);
  if (req.action !== 'sync') return json_({ ok: false, error: 'bad_action' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return json_({ ok: false, error: 'busy' });
  try {
    const file = getDataFile_();
    const db = readDb_(file);
    let changed = false;

    const weeks = {}; // недели таймшита, которые нужно пересобрать

    // 1. Входящие файлы
    try {
      if (applyInbox_(db, weeks) > 0) changed = true;
    } catch (err) {
      // входящие не должны ломать синхронизацию
    }

    // 2. Изменения с устройства
    const since = Number(req.since) || 0;
    const forced = {};
    const changes = Array.isArray(req.changes) ? req.changes : [];
    changes.forEach(function (r) {
      if (!r || typeof r.id !== 'string' || !r.id || r.id.length > 200) return;
      const ex = db.records[r.id];
      if (!ex || (Number(r.u) || 0) > (Number(ex.u) || 0)) {
        if (r.kind === 'log') prepareLog_(r, ex, weeks);
        db.rev += 1;
        r.rv = db.rev;
        db.records[r.id] = r;
        changed = true;
      } else {
        // На сервере версия новее: вернём её устройству
        forced[r.id] = true;
      }
    });

    // 3. Забываем давно удалённые записи
    const cutoff = Date.now() - TOMBSTONE_TTL_DAYS * 86400000;
    Object.keys(db.records).forEach(function (id) {
      const r = db.records[id];
      if (r && r.del && (Number(r.u) || 0) < cutoff) {
        delete db.records[id];
        changed = true;
      }
    });

    // 4. Таймшит: пересобираем затронутые недели и те, что раньше не получились (не чаще раза в минуту)
    failedWeeks_(db, 60000).forEach(function (monday) { weeks[monday] = true; });
    Object.keys(weeks).forEach(function (monday) {
      try { rebuildWeek_(db, monday); } catch (err) { setTsRecord_(db, monday, { error: String(err && err.message || err) }); }
      changed = true;
    });

    if (changed) writeDb_(file, db);

    const out = [];
    Object.keys(db.records).forEach(function (id) {
      const r = db.records[id];
      if ((Number(r.rv) || 0) > since || forced[id]) out.push(r);
    });
    return json_({ ok: true, rev: db.rev, records: out });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Вносит файлы organizer-inbox-*.json, принадлежащие владельцу скрипта.
 * Формат файла:
 *   {
 *     "records": [ { "id": "...", "kind": "item", ... } ],      // создать или заменить запись целиком
 *     "patches": [ { "id": "...", "set": { "amount": 700000 } } ], // поменять отдельные поля
 *     "deletes": [ "id1", "id2" ]                                  // удалить
 *   }
 * Возвращает число внесённых изменений.
 */
function applyInbox_(db, weeks) {
  weeks = weeks || {};
  const me = Session.getEffectiveUser().getEmail();
  const it = DriveApp.searchFiles("title contains '" + INBOX_PREFIX + "' and trashed = false");
  let applied = 0;
  const files = [];
  while (it.hasNext()) files.push(it.next());
  files.sort(function (a, b) { return a.getDateCreated().getTime() - b.getDateCreated().getTime(); });

  files.forEach(function (f) {
    if (f.getName().indexOf(INBOX_PREFIX) !== 0) return;
    let owner = '';
    try { owner = f.getOwner() ? f.getOwner().getEmail() : ''; } catch (err) { owner = ''; }
    if (!me || owner !== me) return; // чужие файлы не трогаем

    let box;
    try { box = JSON.parse(f.getBlob().getDataAsString('UTF-8')); } catch (err) { box = null; }
    if (box && typeof box === 'object') {
      const now = Date.now();
      const stamp = function (id) {
        const ex = db.records[id];
        return Math.max(now, ex ? (Number(ex.u) || 0) + 1 : 0);
      };
      (Array.isArray(box.records) ? box.records : []).forEach(function (r) {
        if (!r || typeof r.id !== 'string' || !ID_RE.test(r.id) || KINDS.indexOf(r.kind) < 0) return;
        const rec = JSON.parse(JSON.stringify(r));
        rec.u = stamp(rec.id);
        if (rec.kind === 'log') prepareLog_(rec, db.records[rec.id], weeks);
        db.rev += 1;
        rec.rv = db.rev;
        db.records[rec.id] = rec;
        applied++;
      });
      (Array.isArray(box.patches) ? box.patches : []).forEach(function (p) {
        if (!p || typeof p.id !== 'string' || !p.set || typeof p.set !== 'object') return;
        const ex = db.records[p.id];
        if (!ex || ex.del) return;
        const rec = JSON.parse(JSON.stringify(ex));
        Object.keys(p.set).forEach(function (k) {
          if (k === 'id' || k === 'u' || k === 'rv') return;
          rec[k] = p.set[k];
        });
        rec.u = stamp(rec.id);
        if (rec.kind === 'log') prepareLog_(rec, ex, weeks);
        db.rev += 1;
        rec.rv = db.rev;
        db.records[rec.id] = rec;
        applied++;
      });
      (Array.isArray(box.deletes) ? box.deletes : []).forEach(function (id) {
        const ex = db.records[id];
        if (!ex || ex.del) return;
        db.rev += 1;
        if (ex.kind === 'log' && ex.date) weeks[mondayYmd_(ex.date)] = true;
        db.records[id] = { id: id, kind: ex.kind, del: true, date: ex.date, u: stamp(id), rv: db.rev };
        applied++;
      });
    }
    f.setTrashed(true); // разобран (или повреждён) — убираем в корзину, восстановить можно оттуда
  });
  return applied;
}

/* ================= Суммы со скриншота ================= */

function handleOcr_(req) {
  const text = String(req.text || '');
  if (!text.trim()) return json_({ ok: false, error: 'empty', message: 'На скриншоте не найден текст' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return json_({ ok: false, error: 'busy', message: 'Сервер занят, попробуйте ещё раз' });
  try {
    const file = getDataFile_();
    const db = readDb_(file);
    const res = applyOcr_(db, text);
    if (res.changed.length) writeDb_(file, db);
    let message;
    if (!res.found.length) message = 'Счета на скриншоте не найдены. Названия счетов в органайзере должны совпадать с названиями на скриншоте.';
    else if (!res.changed.length) message = 'Суммы не изменились (' + res.found.length + ' ' + plural_(res.found.length, ['счёт', 'счёта', 'счетов']) + ')';
    else message = 'Обновлено: ' + res.changed.map(function (c) { return c.name + ' ' + fmt_(c.amount); }).join('; ');
    return json_({ ok: true, message: message, changed: res.changed, found: res.found.length });
  } finally {
    lock.releaseLock();
  }
}

function normText_(s) {
  return String(s || '').toLowerCase().replace(/ё/g, 'е').replace(/[^a-zа-я0-9%]/g, '');
}

/* «85 000,00 руб», «2 700,000 €», «-1 234,5», «1,234.56» → число */
function parseOcrAmount_(line) {
  const m = String(line).replace(/[−–]/g, '-').match(/^\s*(-?\s*\d[\d\s\u00a0\u202f.,']*)/);
  if (!m) return null;
  let s = m[1].replace(/[\s\u00a0\u202f']/g, '').replace(/[.,]+$/, '');
  const lastComma = s.lastIndexOf(','), lastDot = s.lastIndexOf('.');
  if (lastComma >= 0 && lastDot >= 0) {
    // оба разделителя: десятичный — последний
    if (lastComma > lastDot) s = s.replace(/\./g, '').replace(',', '.');
    else s = s.replace(/,/g, '');
  } else if (lastComma >= 0) {
    s = s.replace(/,(?=.*,)/g, '').replace(',', '.');
  } else if (lastDot >= 0 && (s.match(/\./g) || []).length > 1) {
    s = s.replace(/\./g, '');
  }
  const v = parseFloat(s);
  return isFinite(v) ? Math.round(v * 100) / 100 : null;
}

function applyOcr_(db, text) {
  const lines = String(text).split(/\r?\n/).map(function (l) { return l.trim(); }).filter(Boolean);
  const accs = Object.keys(db.records).map(function (id) { return db.records[id]; })
    .filter(function (r) { return r && r.kind === 'account' && !r.del && r.name; });
  const found = [], changed = [], seen = {};

  lines.forEach(function (line, i) {
    const nl = normText_(line.replace(/[.…]+\s*$/, ''));
    if (!nl) return;
    let best = null, bestScore = 0, bestLen = 0, rest = '';
    accs.forEach(function (a) {
      const na = normText_(a.name);
      if (!na) return;
      let score = 0;
      if (nl === na) score = 3;
      else if (nl.indexOf(na) === 0) score = 2;               // в строке после названия идёт сумма
      else if (nl.length >= 6 && na.indexOf(nl) === 0) score = 1; // название обрезано на скриншоте
      if (score > bestScore || (score === bestScore && score && na.length > bestLen)) { best = a; bestScore = score; bestLen = na.length; }
    });
    if (!best || seen[best.id]) return;

    // сумма: в той же строке после названия или в одной из двух следующих строк
    let amount = null;
    if (bestScore === 2) {
      const afterName = line.length > best.name.length ? line.slice(best.name.length) : '';
      amount = parseOcrAmount_(afterName.replace(/^[^0-9\-−]+/, ''));
    }
    for (let k = 1; amount === null && k <= 2 && i + k < lines.length; k++) {
      amount = parseOcrAmount_(lines[i + k]);
    }
    if (amount === null) return;
    seen[best.id] = true;
    found.push(best.id);
    if (Number(best.amount) !== amount) {
      const rec = JSON.parse(JSON.stringify(best));
      rec.amount = amount;
      rec.at = Date.now();
      rec.u = Math.max(Date.now(), (Number(best.u) || 0) + 1);
      db.rev += 1;
      rec.rv = db.rev;
      db.records[rec.id] = rec;
      changed.push({ name: rec.name, amount: amount, cur: rec.cur || 'RUB' });
    }
  });
  return { found: found, changed: changed };
}

function plural_(n, f) {
  const a = Math.abs(n) % 100, b = a % 10;
  if (a > 10 && a < 20) return f[2];
  if (b > 1 && b < 5) return f[1];
  if (b === 1) return f[0];
  return f[2];
}

function fmt_(n) {
  const s = (Math.round(n * 100) / 100).toString().split('.');
  return s[0].replace(/\B(?=(\d{3})+(?!\d))/g, ' ') + (s[1] ? ',' + s[1] : '');
}

/* ================= Таймшит ================= */

/** Перевод записи и отметка недели (старой и новой, если дату поменяли). */
function prepareLog_(r, ex, weeks) {
  if (ex && ex.kind === 'log' && ex.date) weeks[mondayYmd_(ex.date)] = true;
  if (r.del) { if (r.date) weeks[mondayYmd_(r.date)] = true; return; }
  if (!r.date) return;
  weeks[mondayYmd_(r.date)] = true;
  const text = String(r.text || '').trim();
  if (!text) { r.en = ''; r.enSrc = ''; return; }
  if (r.enSrc === text && r.en) return;               // уже переведено
  if (ex && ex.enSrc === text && ex.en) { r.en = ex.en; r.enSrc = text; return; }
  if (/[а-яё]/i.test(text)) {
    try { r.en = LanguageApp.translate(text, 'ru', 'en'); } catch (err) { r.en = ''; }
  } else {
    r.en = text;                                       // уже по-английски
  }
  r.enSrc = text;
}

function parseYmd_(ymd) {
  const p = String(ymd).split('-').map(Number);
  return new Date(Date.UTC(p[0], p[1] - 1, p[2]));
}
function ymdOf_(d) {
  return d.getUTCFullYear() + '-' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '-' + ('0' + d.getUTCDate()).slice(-2);
}
function mondayYmd_(ymd) {
  const d = parseYmd_(ymd);
  d.setUTCDate(d.getUTCDate() - ((d.getUTCDay() + 6) % 7));
  return ymdOf_(d);
}

function tsFolder_() {
  const base = getDataFile_().getParents();
  const parent = base.hasNext() ? base.next() : DriveApp.getRootFolder();
  const it = parent.getFoldersByName(TS_FOLDER);
  return it.hasNext() ? it.next() : parent.createFolder(TS_FOLDER);
}

/** Папка для .xlsx: «Отчеты для Эрика», если она есть на Диске, иначе — папка таймшитов. */
function exportFolder_() {
  const it = DriveApp.getFoldersByName(TS_EXPORT_FOLDER);
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed()) return f;
  }
  return tsFolder_();
}

function findSheet_(folder, name) {
  const it = folder ? folder.getFilesByName(name) : DriveApp.getFilesByName(name);
  while (it.hasNext()) {
    const f = it.next();
    if (!f.isTrashed() && f.getMimeType() === MimeType.GOOGLE_SHEETS) return f;
  }
  return null;
}

function setTsRecord_(db, monday, data) {
  const id = 'ts-' + monday;
  const ex = db.records[id] || {};
  const rec = Object.assign({}, ex, data, { id: id, kind: 'tsfile', week: monday, updated: new Date().toISOString() });
  if (!data.error) delete rec.error;
  if (!data.pending) delete rec.pending;
  rec.u = Math.max(Date.now(), (Number(ex.u) || 0) + 1);
  db.rev += 1;
  rec.rv = db.rev;
  db.records[id] = rec;
  return rec;
}

/** Фоновая пересборка таймшитов указанных недель (чтобы не задерживать голосовой ответ ИИ). */
function handleRebuildTs_(req) {
  const list = Array.isArray(req.weeks)
    ? req.weeks.filter(function (w) { return /^\d{4}-\d{2}-\d{2}$/.test(String(w || '')); })
    : [];
  if (!list.length) return json_({ ok: true, records: [] });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return json_({ ok: false, error: 'busy' });
  try {
    const file = getDataFile_();
    const db = readDb_(file);
    const out = [];
    list.slice(0, 6).forEach(function (monday) {
      try {
        rebuildWeek_(db, monday);
      } catch (err) {
        setTsRecord_(db, monday, { error: String(err && err.message || err) });
      }
      if (db.records['ts-' + monday]) out.push(db.records['ts-' + monday]);
    });
    writeDb_(file, db);
    return json_({ ok: true, rev: db.rev, records: out });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Пересобирает таблицу недели (понедельник monday) по всем записям «Работа»:
 * B2 — номер недели в месяце, B3 — дата.
 * В каждом дне ровно 2 строки: строка 7 (9:00-13:00) и строка 8 (13:30-17:30).
 * В столбцах A и B — уникальные коды и названия проектов за этот промежуток через запятую,
 * в столбце C — переведённые описания задач. Затем сохраняет копию в .xlsx рядом.
 */
function rebuildWeek_(db, monday) {
  const mon = parseYmd_(monday);
  const wk = Math.ceil(mon.getUTCDate() / 7);
  const name = 'Timesheet_wk' + wk + '_' + MONTHS_EN[mon.getUTCMonth()] + '_' + TS_USER;
  const folder = tsFolder_();

  let file = findSheet_(folder, name);
  let fresh = false;
  if (!file) {
    const tpl = findSheet_(folder, TS_TEMPLATE) || findSheet_(null, TS_TEMPLATE);
    if (!tpl) throw new Error('Не найдена таблица-образец «' + TS_TEMPLATE + '»');
    file = tpl.makeCopy(name, folder);
    fresh = true;
  }
  const ss = SpreadsheetApp.openById(file.getId());

  // Справочник актуальных проектов (подтягиваем обновлённый код/название, если в старом логе пусто)
  const projById = {}, projByName = {};
  Object.keys(db.records).forEach(function (id) {
    const p = db.records[id];
    if (p && p.kind === 'project' && !p.del) {
      projById[p.id] = p;
      if (p.name) projByName[String(p.name).trim().toLowerCase()] = p;
    }
  });

  const logs = Object.keys(db.records).map(function (id) { return db.records[id]; })
    .filter(function (r) { return r && r.kind === 'log' && !r.del && r.date; });

  ss.getSheets().forEach(function (sh) {
    const dayIdx = DAYS_EN.indexOf(sh.getName().trim());
    if (dayIdx < 0) return;
    const d = new Date(mon.getTime());
    d.setUTCDate(d.getUTCDate() + dayIdx);
    const ymd = ymdOf_(d);
    sh.getRange('B2').setValue(wk);
    sh.getRange('B3').setNumberFormat('@').setValue(('0' + d.getUTCDate()).slice(-2) + '.' + ('0' + (d.getUTCMonth() + 1)).slice(-2) + '.' + d.getUTCFullYear());
    const day = logs.filter(function (r) { return r.date === ymd; })
      .sort(function (a, b) { return (Number(a.createdAt) || 0) - (Number(b.createdAt) || 0); });

    // Строки 9–18 всегда очищаются (в дне ровно 2 временных слота: 7 и 8)
    sh.getRange(TS_ROWS[2] + 1, 1, TS_CLEAR_ROWS, 3).clearContent();

    [1, 2].forEach(function (slot) {
      const row = TS_ROWS[slot];
      const items = day.filter(function (r) { return Number(r.slot) === slot; });
      const codes = [], names = [], texts = [];
      const seenCodes = {}, seenNames = {};

      items.forEach(function (r) {
        const ref = (r.pid && projById[r.pid]) || (r.projectId && projById[r.projectId]) ||
          (r.pname && projByName[String(r.pname).trim().toLowerCase()]) || null;
        const code = String((ref && ref.code) || r.pcode || '').trim();
        const pname = String((ref && ref.name) || r.pname || '').trim();
        if (code && !seenCodes[code]) { seenCodes[code] = true; codes.push(code); }
        if (pname && !seenNames[pname]) { seenNames[pname] = true; names.push(pname); }
        const t = String(r.en || r.text || '').trim();
        if (t) texts.push(t);
      });

      sh.getRange(row, 1).setValue(codes.join(', ')).setWrap(true);
      sh.getRange(row, 2).setValue(names.join(', ')).setWrap(true);
      sh.getRange(row, 3).setValue(TS_SLOTS[slot] + (texts.length ? ' ' + texts.join('; ') : '')).setWrap(true);
    });
    if (fresh) sh.getRange(TS_ROWS[1], 4, 2, 7).clearContent(); // часы D:J утра и дня
  });
  SpreadsheetApp.flush();

  // копия в .xlsx (старую с тем же именем — в корзину)
  const blob = UrlFetchApp.fetch('https://docs.google.com/spreadsheets/d/' + file.getId() + '/export?format=xlsx', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
  }).getBlob().setName(name + '.xlsx');
  const out = exportFolder_();
  // файл с таким же названием: если неделю собираем впервые — это ваш исходный файл,
  // его не удаляем, а переименовываем; иначе это наша прошлая версия — в корзину
  const ours = !!(db.records['ts-' + monday] && db.records['ts-' + monday].xlsxUrl);
  const old = out.getFilesByName(name + '.xlsx');
  while (old.hasNext()) {
    const f = old.next();
    if (ours) f.setTrashed(true);
    else f.setName(name + ' (до органайзера).xlsx');
  }
  const xlsx = out.createFile(blob);

  return setTsRecord_(db, monday, { name: name, sheetUrl: ss.getUrl(), xlsxUrl: xlsx.getUrl(), folderUrl: out.getUrl() });
}

function readDb_(file) {
  let db;
  try {
    db = JSON.parse(file.getBlob().getDataAsString('UTF-8') || '{}');
  } catch (err) {
    db = {};
  }
  db.rev = Number(db.rev) || 0;
  db.records = db.records || {};
  return db;
}

function writeDb_(file, db) {
  db.updated = new Date().toISOString();
  file.setContent(JSON.stringify(db));
}

function getDataFile_() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('FILE_ID');
  if (id) {
    try {
      const f = DriveApp.getFileById(id);
      if (!f.isTrashed()) return f;
    } catch (err) {
      // файл удалён или недоступен — создадим заново
    }
  }
  const folders = DriveApp.getFoldersByName(FOLDER_NAME);
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder(FOLDER_NAME);
  const files = folder.getFilesByName(FILE_NAME);
  const file = files.hasNext()
    ? files.next()
    : folder.createFile(FILE_NAME, JSON.stringify({ rev: 0, records: {} }), 'application/json');
  props.setProperty('FILE_ID', file.getId());
  return file;
}

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

/* ================= ИИ-агент Gemini (голос, внесение данных, аналитика, TTS) ================= */

function handleSetAiKey_(req) {
  const k = String(req.apiKey || '').trim();
  if (!k) return json_({ ok: false, error: 'empty_key' });
  PropertiesService.getScriptProperties().setProperty('GEMINI_API_KEY', k);
  return json_({ ok: true, ai: true });
}

function getGeminiKey_() {
  return PropertiesService.getScriptProperties().getProperty('GEMINI_API_KEY') || '';
}

function geminiCall_(model, payload) {
  const apiKey = getGeminiKey_();
  if (!apiKey) throw new Error('no_ai_key');
  const url = 'https://generativelanguage.googleapis.com/v1beta/models/' + model + ':generateContent?key=' + encodeURIComponent(apiKey);
  const res = UrlFetchApp.fetch(url, {
    method: 'post',
    contentType: 'application/json',
    payload: JSON.stringify(payload),
    muteHttpExceptions: true
  });
  const code = res.getResponseCode();
  const txt = res.getContentText('UTF-8');
  if (code < 200 || code >= 300) {
    let msg = 'gemini_http_' + code;
    try {
      const e = JSON.parse(txt);
      if (e && e.error && e.error.message) msg = e.error.message;
    } catch (err) {}
    throw new Error(msg);
  }
  return JSON.parse(txt);
}

function aiNewId_(prefix) {
  return prefix + '-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 7);
}

function aiNorm_(s) {
  return String(s || '').toLowerCase().replace(/ё/g, 'е').replace(/[\s_:.,\-–—]+/g, '');
}

function buildAiContext_(db, todayYmd, nowTime, logDays) {
  const recs = Object.keys(db.records).map(function (id) { return db.records[id]; }).filter(function (r) { return r && !r.del; });
  const groups = recs.filter(function (r) { return r.kind === 'group'; })
    .sort(function (a, b) { return (a.order || 0) - (b.order || 0); })
    .map(function (g) { return { id: g.id, name: g.name }; });
  const items = recs.filter(function (r) { return r.kind === 'item' && !r.archived && !r.done; })
    .sort(function (a, b) { return (a.order || 0) - (b.order || 0); })
    .map(function (i) { return { id: i.id, group: i.group, title: i.title, details: i.details || '', focus: !!i.focus }; });
  const accounts = recs.filter(function (r) { return r.kind === 'account'; })
    .sort(function (a, b) { return (a.order || 0) - (b.order || 0); })
    .map(function (a) { return { id: a.id, name: a.name, amount: Number(a.amount) || 0, cur: a.cur || 'RUB', note: a.note || '' }; });
  const payouts = recs.filter(function (r) { return r.kind === 'payout'; })
    .sort(function (a, b) { return (a.order || 0) - (b.order || 0); })
    .map(function (p) { return { id: p.id, title: p.title || '', amount: Number(p.amount) || 0, cur: p.cur || 'RUB', confirmed: p.confirmed !== false, due: p.due || '', note: p.note || '' }; });
  const expenses = recs.filter(function (r) { return r.kind === 'expense'; })
    .sort(function (a, b) { return (a.order || 0) - (b.order || 0); })
    .map(function (e) { return { id: e.id, title: e.title || '', amount: Number(e.amount) || 0, cur: e.cur || 'RUB', day: e.day || null, note: e.note || '' }; });
  const projects = recs.filter(function (r) { return r.kind === 'project'; })
    .map(function (p) { return { id: p.id, code: p.code || '', name: p.name || '' }; });
  const daysBack = Number(logDays) > 0 ? Number(logDays) : 10;
  const cutoffDate = new Date(parseYmd_(todayYmd).getTime() - daysBack * 86400000);
  const cutoffYmd = ymdOf_(cutoffDate);
  const logs = recs.filter(function (r) { return r.kind === 'log' && r.date && r.date >= cutoffYmd; })
    .sort(function (a, b) { return a.date < b.date ? -1 : a.date > b.date ? 1 : (Number(a.slot) || 0) - (Number(b.slot) || 0); })
    .map(function (l) { return { id: l.id, date: l.date, slot: Number(l.slot) || 1, pcode: l.pcode || '', pname: l.pname || '', text: l.text || '' }; });
  const settings = db.records.settings && !db.records.settings.del ? db.records.settings : {};
  const d = parseYmd_(todayYmd);
  const wdRu = ['Воскресенье', 'Понедельник', 'Вторник', 'Среда', 'Четверг', 'Пятница', 'Суббота'][d.getUTCDay()];
  return {
    today: todayYmd,
    weekday: wdRu,
    time: nowTime || '',
    baseCurrency: settings.base || 'RUB',
    groups: groups,
    goals: items,
    accounts: accounts,
    payouts: payouts,
    monthlyExpenses: expenses,
    projects: projects,
    recentLogs: logs
  };
}

function applyAiOps_(db, ops, weeks, todayYmd) {
  const applied = [];
  const undoMap = {};
  const now = Date.now();
  let seq = 0;
  const stamp = function (id) {
    seq += 1;
    const ex = db.records[id];
    return Math.max(now + seq, ex ? (Number(ex.u) || 0) + 1 : 0);
  };
  const remember = function (id) {
    if (id in undoMap) return;
    const ex = db.records[id];
    undoMap[id] = ex && !ex.del ? JSON.parse(JSON.stringify(ex)) : null;
  };
  const saveRec = function (rec) {
    remember(rec.id);
    rec.u = stamp(rec.id);
    if (rec.kind === 'log') prepareLog_(rec, db.records[rec.id], weeks);
    db.rev += 1;
    rec.rv = db.rev;
    db.records[rec.id] = rec;
  };
  const liveOf = function (kind) {
    return Object.keys(db.records).map(function (id) { return db.records[id]; })
      .filter(function (r) { return r && r.kind === kind && !r.del; });
  };
  const nextOrd = function (kind) {
    return liveOf(kind).reduce(function (m, r) { return Math.max(m, Number(r.order) || 0); }, 0) + 10;
  };
  const findGroup = function (gid, gname) {
    if (gid && db.records[gid] && !db.records[gid].del && db.records[gid].kind === 'group') return db.records[gid];
    if (gname) {
      const n = aiNorm_(gname);
      const found = liveOf('group').filter(function (g) { return aiNorm_(g.name) === n || aiNorm_(g.name).indexOf(n) >= 0; })[0];
      if (found) return found;
    }
    return liveOf('group')[0] || null;
  };
  const findProject = function (pid, pcode, pname) {
    if (pid && db.records[pid] && !db.records[pid].del && db.records[pid].kind === 'project') return db.records[pid];
    const projs = liveOf('project');
    if (pcode) {
      const c = aiNorm_(pcode);
      const f1 = projs.filter(function (p) { return aiNorm_(p.code) === c; })[0];
      if (f1) return f1;
    }
    if (pname) {
      const n = aiNorm_(pname);
      const f2 = projs.filter(function (p) {
        const pn = aiNorm_(p.name);
        return pn === n || (n.length >= 3 && (pn.indexOf(n) >= 0 || n.indexOf(pn) >= 0));
      })[0];
      if (f2) return f2;
    }
    return null;
  };

  (Array.isArray(ops) ? ops : []).slice(0, 20).forEach(function (op) {
    if (!op || typeof op !== 'object') return;
    const type = String(op.op || '').trim();

    if (type === 'add_group') {
      const name = String(op.name || '').trim();
      if (!name) return;
      const rec = { id: aiNewId_('g'), kind: 'group', name: name, order: nextOrd('group'), createdAt: now + seq };
      saveRec(rec);
      applied.push('Группа «' + name + '»');
    } else if (type === 'add_item') {
      const title = String(op.title || '').trim();
      if (!title) return;
      let grp = findGroup(op.groupId, op.groupName);
      if (!grp) {
        const gname = String(op.groupName || 'Задачи').trim();
        grp = { id: aiNewId_('g'), kind: 'group', name: gname, order: nextOrd('group'), createdAt: now + seq };
        saveRec(grp);
      }
      const rec = {
        id: aiNewId_('i'),
        kind: 'item',
        group: grp.id,
        title: title,
        details: String(op.details || '').trim(),
        focus: !!op.focus,
        done: false,
        doneAt: null,
        createdAt: now + seq,
        order: nextOrd('item')
      };
      saveRec(rec);
      applied.push('Цель «' + title + '»' + (rec.focus ? ' (в работе)' : ''));
    } else if (type === 'update_item') {
      const ex = op.id && db.records[op.id];
      if (!ex || ex.del || ex.kind !== 'item') return;
      const rec = JSON.parse(JSON.stringify(ex));
      if (op.title != null && String(op.title).trim()) rec.title = String(op.title).trim();
      if (op.details != null) rec.details = String(op.details).trim();
      if (typeof op.focus === 'boolean') rec.focus = op.focus;
      if (op.groupId || op.groupName) {
        const g = findGroup(op.groupId, op.groupName);
        if (g) rec.group = g.id;
      }
      if (typeof op.archived === 'boolean') {
        rec.archived = op.archived;
        rec.archivedAt = op.archived ? now : null;
        if (op.archived) rec.focus = false;
      }
      saveRec(rec);
      applied.push('Обновлена цель «' + rec.title + '»');
    } else if (type === 'archive_item') {
      const ex = op.id && db.records[op.id];
      if (!ex || ex.del || ex.kind !== 'item') return;
      const rec = JSON.parse(JSON.stringify(ex));
      const g = db.records[rec.group];
      rec.archived = true;
      rec.archivedAt = now;
      rec.focus = false;
      rec.groupName = (g && g.name) || rec.groupName || '';
      saveRec(rec);
      applied.push('В архив: «' + rec.title + '»');
    } else if (type === 'add_log') {
      const text = String(op.text || '').trim();
      if (!text) return;
      const date = /^\d{4}-\d{2}-\d{2}$/.test(String(op.date || '')) ? String(op.date) : todayYmd;
      const slot = Number(op.slot) === 2 ? 2 : 1;
      const proj = findProject(op.projectId, op.pcode, op.pname);
      const rec = {
        id: aiNewId_('l'),
        kind: 'log',
        date: date,
        slot: slot,
        pid: proj ? proj.id : '',
        pcode: (proj && proj.code) || String(op.pcode || '').trim(),
        pname: (proj && proj.name) || String(op.pname || '').trim(),
        text: text,
        createdAt: now + seq
      };
      saveRec(rec);
      applied.push('Отчёт ' + date + ' (' + (slot === 1 ? 'утро' : 'день') + (rec.pname ? ', ' + rec.pname : '') + '): ' + text);
    } else if (type === 'update_log') {
      const ex = op.id && db.records[op.id];
      if (!ex || ex.del || ex.kind !== 'log') return;
      const rec = JSON.parse(JSON.stringify(ex));
      if (op.text != null && String(op.text).trim()) { rec.text = String(op.text).trim(); rec.en = ''; rec.enSrc = ''; }
      if (/^\d{4}-\d{2}-\d{2}$/.test(String(op.date || ''))) rec.date = String(op.date);
      if (op.slot === 1 || op.slot === 2) rec.slot = Number(op.slot);
      if (op.projectId || op.pcode || op.pname) {
        const proj = findProject(op.projectId, op.pcode, op.pname);
        if (proj) { rec.pid = proj.id; rec.pcode = proj.code || ''; rec.pname = proj.name || ''; }
        else {
          if (op.pcode != null) rec.pcode = String(op.pcode).trim();
          if (op.pname != null) rec.pname = String(op.pname).trim();
        }
      }
      saveRec(rec);
      applied.push('Обновлён отчёт ' + rec.date + ': ' + rec.text);
    } else if (type === 'delete_log') {
      const ex = op.id && db.records[op.id];
      if (!ex || ex.del || ex.kind !== 'log') return;
      remember(ex.id);
      if (ex.date) weeks[mondayYmd_(ex.date)] = true;
      db.rev += 1;
      db.records[ex.id] = { id: ex.id, kind: 'log', del: true, date: ex.date, u: stamp(ex.id), rv: db.rev };
      applied.push('Удалена запись отчёта: ' + (ex.text || ex.date));
    } else if (type === 'add_account') {
      const name = String(op.name || '').trim();
      const amount = Number(op.amount);
      if (!name || !isFinite(amount)) return;
      const cur = String(op.cur || 'RUB').toUpperCase();
      const rec = { id: aiNewId_('a'), kind: 'account', name: name, amount: Math.round(amount * 100) / 100, cur: cur, note: String(op.note || '').trim(), order: nextOrd('account'), createdAt: now + seq, at: now };
      saveRec(rec);
      applied.push('Счёт «' + name + '»: ' + fmt_(rec.amount) + ' ' + cur);
    } else if (type === 'update_account') {
      let ex = op.id && db.records[op.id];
      if ((!ex || ex.del || ex.kind !== 'account') && op.name) {
        const n = aiNorm_(op.name);
        ex = liveOf('account').filter(function (a) { return aiNorm_(a.name) === n || aiNorm_(a.name).indexOf(n) >= 0; })[0];
      }
      if (!ex || ex.del || ex.kind !== 'account') return;
      const rec = JSON.parse(JSON.stringify(ex));
      if (op.amount != null && isFinite(Number(op.amount))) {
        rec.amount = Math.round(Number(op.amount) * 100) / 100;
      } else if (op.delta != null && isFinite(Number(op.delta))) {
        rec.amount = Math.round(((Number(rec.amount) || 0) + Number(op.delta)) * 100) / 100;
      }
      if (op.cur) rec.cur = String(op.cur).toUpperCase();
      if (op.note != null) rec.note = String(op.note).trim();
      rec.at = now;
      saveRec(rec);
      applied.push('Счёт «' + rec.name + '»: ' + fmt_(rec.amount) + ' ' + (rec.cur || 'RUB'));
    } else if (type === 'add_payout') {
      const title = String(op.title || '').trim();
      const amount = Number(op.amount);
      if (!title || !isFinite(amount)) return;
      const cur = String(op.cur || 'RUB').toUpperCase();
      const confirmed = op.confirmed !== false;
      const due = /^\d{4}-\d{2}-\d{2}$/.test(String(op.due || '')) ? String(op.due) : '';
      const rec = {
        id: aiNewId_('py'),
        kind: 'payout',
        title: title,
        amount: Math.round(amount * 100) / 100,
        cur: cur,
        confirmed: confirmed,
        due: due,
        note: String(op.note || '').trim(),
        order: nextOrd('payout'),
        createdAt: now + seq
      };
      saveRec(rec);
      applied.push('Выплата «' + title + '»: +' + fmt_(rec.amount) + ' ' + cur + (confirmed ? ' (точно)' : ' (потенц.)'));
    } else if (type === 'update_payout') {
      let ex = op.id && db.records[op.id];
      if ((!ex || ex.del || ex.kind !== 'payout') && op.title) {
        const n = aiNorm_(op.title);
        ex = liveOf('payout').filter(function (p) { return aiNorm_(p.title) === n || aiNorm_(p.title).indexOf(n) >= 0; })[0];
      }
      if (!ex || ex.del || ex.kind !== 'payout') return;
      const rec = JSON.parse(JSON.stringify(ex));
      if (op.title != null && String(op.title).trim()) rec.title = String(op.title).trim();
      if (op.amount != null && isFinite(Number(op.amount))) rec.amount = Math.round(Number(op.amount) * 100) / 100;
      if (op.cur) rec.cur = String(op.cur).toUpperCase();
      if (typeof op.confirmed === 'boolean') rec.confirmed = op.confirmed;
      if (op.due != null) rec.due = /^\d{4}-\d{2}-\d{2}$/.test(String(op.due)) ? String(op.due) : '';
      if (op.note != null) rec.note = String(op.note).trim();
      saveRec(rec);
      applied.push('Обновлена выплата «' + rec.title + '»: ' + fmt_(rec.amount) + ' ' + (rec.cur || 'RUB'));
    } else if (type === 'delete_payout') {
      let ex = op.id && db.records[op.id];
      if ((!ex || ex.del || ex.kind !== 'payout') && op.title) {
        const n = aiNorm_(op.title);
        ex = liveOf('payout').filter(function (p) { return aiNorm_(p.title) === n || aiNorm_(p.title).indexOf(n) >= 0; })[0];
      }
      if (!ex || ex.del || ex.kind !== 'payout') return;
      remember(ex.id);
      db.rev += 1;
      db.records[ex.id] = { id: ex.id, kind: 'payout', del: true, u: stamp(ex.id), rv: db.rev };
      applied.push('Удалена выплата «' + (ex.title || '') + '»');
    } else if (type === 'receive_payout') {
      let ex = op.id && db.records[op.id];
      if ((!ex || ex.del || ex.kind !== 'payout') && op.title) {
        const n = aiNorm_(op.title);
        ex = liveOf('payout').filter(function (p) { return aiNorm_(p.title) === n || aiNorm_(p.title).indexOf(n) >= 0; })[0];
      }
      if (!ex || ex.del || ex.kind !== 'payout') return;
      let acc = op.accountId && db.records[op.accountId];
      if ((!acc || acc.del || acc.kind !== 'account') && op.accountName) {
        const n = aiNorm_(op.accountName);
        acc = liveOf('account').filter(function (a) { return aiNorm_(a.name) === n || aiNorm_(a.name).indexOf(n) >= 0; })[0];
      }
      remember(ex.id);
      db.rev += 1;
      db.records[ex.id] = { id: ex.id, kind: 'payout', del: true, u: stamp(ex.id), rv: db.rev };
      if (acc && !acc.del && acc.kind === 'account') {
        const rec = JSON.parse(JSON.stringify(acc));
        rec.amount = Math.round(((Number(rec.amount) || 0) + (Number(ex.amount) || 0)) * 100) / 100;
        rec.at = now;
        saveRec(rec);
        applied.push('Зачислено «' + ex.title + '» (+' + fmt_(ex.amount) + ') на «' + rec.name + '»');
      } else {
        applied.push('Отмечена полученной выплата «' + ex.title + '»');
      }
    } else if (type === 'add_expense') {
      const title = String(op.title || '').trim();
      const amount = Number(op.amount);
      if (!title || !isFinite(amount)) return;
      const cur = String(op.cur || 'RUB').toUpperCase();
      const dayNum = Number(op.day);
      const day = isFinite(dayNum) && dayNum >= 1 && dayNum <= 31 ? Math.round(dayNum) : null;
      const rec = {
        id: aiNewId_('ex'),
        kind: 'expense',
        title: title,
        amount: Math.round(amount * 100) / 100,
        cur: cur,
        day: day,
        note: String(op.note || '').trim(),
        order: nextOrd('expense'),
        createdAt: now + seq
      };
      saveRec(rec);
      applied.push('Трата/мес «' + title + '»: −' + fmt_(rec.amount) + ' ' + cur);
    } else if (type === 'update_expense') {
      let ex = op.id && db.records[op.id];
      if ((!ex || ex.del || ex.kind !== 'expense') && op.title) {
        const n = aiNorm_(op.title);
        ex = liveOf('expense').filter(function (e) { return aiNorm_(e.title) === n || aiNorm_(e.title).indexOf(n) >= 0; })[0];
      }
      if (!ex || ex.del || ex.kind !== 'expense') return;
      const rec = JSON.parse(JSON.stringify(ex));
      if (op.title != null && String(op.title).trim()) rec.title = String(op.title).trim();
      if (op.amount != null && isFinite(Number(op.amount))) rec.amount = Math.round(Number(op.amount) * 100) / 100;
      if (op.cur) rec.cur = String(op.cur).toUpperCase();
      if (op.day != null) {
        const dn = Number(op.day);
        rec.day = isFinite(dn) && dn >= 1 && dn <= 31 ? Math.round(dn) : null;
      }
      if (op.note != null) rec.note = String(op.note).trim();
      saveRec(rec);
      applied.push('Обновлена трата «' + rec.title + '»: ' + fmt_(rec.amount) + ' ' + (rec.cur || 'RUB'));
    } else if (type === 'delete_expense') {
      let ex = op.id && db.records[op.id];
      if ((!ex || ex.del || ex.kind !== 'expense') && op.title) {
        const n = aiNorm_(op.title);
        ex = liveOf('expense').filter(function (e) { return aiNorm_(e.title) === n || aiNorm_(e.title).indexOf(n) >= 0; })[0];
      }
      if (!ex || ex.del || ex.kind !== 'expense') return;
      remember(ex.id);
      db.rev += 1;
      db.records[ex.id] = { id: ex.id, kind: 'expense', del: true, u: stamp(ex.id), rv: db.rev };
      applied.push('Удалена трата «' + (ex.title || '') + '»');
    } else if (type === 'add_project') {
      const name = String(op.name || '').trim();
      if (!name) return;
      const rec = { id: aiNewId_('p'), kind: 'project', code: String(op.code || '').trim(), name: name, createdAt: now + seq };
      saveRec(rec);
      applied.push('Проект «' + name + '»');
    }
  });

  const undo = Object.keys(undoMap).map(function (id) { return [id, undoMap[id]]; });
  return { applied: applied, undo: undo };
}

function synthesizeTts_(rawText, voiceName) {
  const raw = String(rawText || '').replace(/[*_`#]/g, '').replace(/\s+/g, ' ').trim();
  if (!raw) return null;
  const text = raw.length > 650 ? raw.slice(0, 650) + '…' : raw;
  const voice = String(voiceName || GEMINI_DEFAULT_VOICE);
  const resp = geminiCall_(GEMINI_TTS_MODEL, {
    contents: [{ role: 'user', parts: [{ text: text }] }],
    generationConfig: {
      responseModalities: ['AUDIO'],
      speechConfig: { voiceConfig: { prebuiltVoiceConfig: { voiceName: voice } } }
    }
  });
  const parts = resp && resp.candidates && resp.candidates[0] && resp.candidates[0].content && resp.candidates[0].content.parts || [];
  for (let i = 0; i < parts.length; i++) {
    if (parts[i].inlineData && parts[i].inlineData.data) {
      return {
        mimeType: parts[i].inlineData.mimeType || 'audio/wav',
        data: parts[i].inlineData.data
      };
    }
  }
  return null;
}

function handleAi_(req) {
  if (!getGeminiKey_()) return json_({ ok: false, error: 'no_ai_key', message: 'Не задан ключ GEMINI_API_KEY в свойствах скрипта' });
  const text = String(req.text || '').trim();
  const audio = req.audio && req.audio.data ? req.audio : null;
  if (!text && !audio) return json_({ ok: false, error: 'empty', message: 'Пустой запрос' });

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(25000)) return json_({ ok: false, error: 'busy', message: 'Сервер занят, попробуйте через пару секунд' });
  try {
    const file = getDataFile_();
    const db = readDb_(file);
    const since = Number(req.since) || 0;
    const weeks = {};
    let changed = false;

    // Принимаем несинхронизированные локальные правки в том же запросе, чтобы не тратить лишний сетевой круг
    const incoming = Array.isArray(req.changes) ? req.changes : [];
    incoming.forEach(function (r) {
      if (!r || typeof r.id !== 'string' || !r.id || r.id.length > 200) return;
      const ex = db.records[r.id];
      if (!ex || (Number(r.u) || 0) > (Number(ex.u) || 0)) {
        if (r.kind === 'log') prepareLog_(r, ex, weeks);
        db.rev += 1;
        r.rv = db.rev;
        db.records[r.id] = r;
        changed = true;
      }
    });

    const todayYmd = /^\d{4}-\d{2}-\d{2}$/.test(String(req.today || ''))
      ? String(req.today)
      : Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
    const nowTime = String(req.nowTime || Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'HH:mm'));
    const deepLogs = !!audio || /отч[её]т|таймшит|недел|месяц|провер|пропуск|слот|час/i.test(text);
    const ctx = buildAiContext_(db, todayYmd, nowTime, deepLogs ? 24 : 8);

    const sysPrompt = [
      'Ты — быстрый персональный ИИ-помощник внутри личного органайзера Сергея.',
      'Твоя задача: понимать голосовые и текстовые команды на русском, СРАЗУ вносить нужные изменения в органайзер через массив ops, а также анализировать цели, рабочие отчёты (таймшит) и деньги.',
      'Отвечай строго валидным JSON без markdown-обёрток:',
      '{"heard":"если было аудио — краткая расшифровка речи пользователя, если пришёл текст — пустая строка","reply":"очень короткий живой ответ на русском (1-2 предложения, БЕЗ звёздочек markdown и списков с дефисами, чтобы мгновенно озвучивалось)","ops":[...]}',
      'Доступные операции в ops:',
      '- {"op":"add_group","name":"Название"}',
      '- {"op":"add_item","groupId":"id из groups или пусто","groupName":"название группы","title":"текст цели","details":"уточнение или пусто","focus":true/false}',
      '- {"op":"update_item","id":"id цели","title":"...","details":"...","focus":true/false,"archived":false}',
      '- {"op":"archive_item","id":"id цели"}',
      '- {"op":"add_log","date":"YYYY-MM-DD","slot":1 или 2,"projectId":"id из projects","pcode":"код","pname":"название","text":"что сделал по-русски"} (slot 1 = утро 9:00-13:00, slot 2 = день 13:30-17:30)',
      '- {"op":"update_log","id":"id записи","date":"YYYY-MM-DD","slot":1 или 2,"projectId":"...","text":"..."}',
      '- {"op":"delete_log","id":"id записи"}',
      '- {"op":"add_account","name":"название","amount":10000,"cur":"RUB","note":""}',
      '- {"op":"update_account","id":"id счёта","name":"название","amount":95000} ИЛИ {"op":"update_account","id":"id счёта","delta":-5000} (используй amount если назван новый остаток, delta если «потратил/прибавил/перевёл»)',
      '- {"op":"add_payout","title":"позиция по работе / за что выплата","amount":150000,"cur":"RUB","confirmed":true,"due":"YYYY-MM-DD или пусто","note":""} (confirmed: true — точно за проделанную работу, идёт в итог «с выплатами»; false — потенциальная)',
      '- {"op":"update_payout","id":"id выплаты","title":"...","amount":150000,"confirmed":true/false,"due":"...","note":"..."}',
      '- {"op":"delete_payout","id":"id выплаты"}',
      '- {"op":"receive_payout","id":"id выплаты","accountId":"id счёта","accountName":"название счёта"} (когда выплата пришла — удаляет из ожидаемых и прибавляет сумму на счёт)',
      '- {"op":"add_expense","title":"название фиксированной траты (подписка, кредит, аренда и т.п.)","amount":15000,"cur":"RUB","day":15,"note":""} (day — число месяца 1-31 или null)',
      '- {"op":"update_expense","id":"id траты","title":"...","amount":15000,"cur":"RUB","day":15,"note":"..."}',
      '- {"op":"delete_expense","id":"id траты"}',
      '- {"op":"add_project","code":"DBTOO...","name":"Название"}',
      'Правила:',
      '1) Всегда используй реальные id из контекста, если обновляешь/архивируешь существующую запись.',
      '2) Для рабочего отчёта: если время не уточнено — до 13:30 ставь slot 1, после 13:30 — slot 2. Если пользователь просит аналитику/сводку и ничего не менять — ops должен быть пустым [].',
      '3) Никогда не придумывай суммы и записи, которых пользователь не просил. Если запрос неясен — уточни одним коротким предложением и оставь ops: [].',
      'Актуальные данные органайзера:\n' + JSON.stringify(ctx)
    ].join('\n');

    const contents = [];
    const history = Array.isArray(req.history) ? req.history.slice(-4) : [];
    history.forEach(function (h) {
      if (!h || !h.text) return;
      contents.push({ role: h.role === 'model' ? 'model' : 'user', parts: [{ text: String(h.text) }] });
    });

    const userParts = [];
    if (audio && audio.data) {
      userParts.push({ inlineData: { mimeType: String(audio.mimeType || 'audio/webm'), data: String(audio.data) } });
    }
    if (text) {
      userParts.push({ text: text });
    } else {
      userParts.push({ text: 'Послушай голосовое сообщение пользователя, расшифруй в поле heard, выполни нужные действия в ops и коротко ответь в reply.' });
    }
    contents.push({ role: 'user', parts: userParts });

    const resp = geminiCall_(GEMINI_MODEL, {
      systemInstruction: { parts: [{ text: sysPrompt }] },
      contents: contents,
      generationConfig: {
        responseMimeType: 'application/json',
        temperature: 0.2
      }
    });

    const rawText = resp && resp.candidates && resp.candidates[0] && resp.candidates[0].content && resp.candidates[0].content.parts
      ? resp.candidates[0].content.parts.map(function (p) { return p.text || ''; }).join('')
      : '';
    let parsed;
    try {
      parsed = JSON.parse(rawText);
    } catch (err) {
      const m = rawText.match(/\{[\s\S]*\}/);
      parsed = m ? JSON.parse(m[0]) : { reply: rawText || 'Не удалось разобрать ответ модели', ops: [] };
    }

    const resOps = applyAiOps_(db, parsed.ops, weeks, todayYmd);
    if (resOps.applied.length > 0) changed = true;

    // Не блокируем голосовой ответ пересборкой Google Таблицы и .xlsx: помечаем недели как pending и возвращаем их клиенту для фонового вызова rebuild_ts
    const rebuildWeeks = Object.keys(weeks);
    rebuildWeeks.forEach(function (monday) {
      setTsRecord_(db, monday, { pending: true });
      changed = true;
    });
    if (changed) writeDb_(file, db);

    const out = [];
    if (changed) {
      Object.keys(db.records).forEach(function (id) {
        const r = db.records[id];
        if ((Number(r.rv) || 0) > since) out.push(r);
      });
    }

    const replyText = String(parsed.reply || 'Готово.').trim();
    let ttsObj = null;
    if (req.wantTts && replyText) {
      try { ttsObj = synthesizeTts_(replyText, req.voice); } catch (err) { ttsObj = null; }
    }

    return json_({
      ok: true,
      heard: String(parsed.heard || '').trim(),
      reply: replyText,
      applied: resOps.applied,
      undo: resOps.undo,
      rev: db.rev,
      records: out,
      rebuildWeeks: rebuildWeeks,
      tts: ttsObj
    });
  } catch (err) {
    return json_({ ok: false, error: 'ai_error', message: String(err && err.message || err) });
  } finally {
    lock.releaseLock();
  }
}

function handleTts_(req) {
  if (!getGeminiKey_()) return json_({ ok: false, error: 'no_ai_key' });
  try {
    const tts = synthesizeTts_(req.text, req.voice);
    if (tts && tts.data) return json_({ ok: true, mimeType: tts.mimeType, data: tts.data });
    return json_({ ok: false, error: 'no_audio' });
  } catch (err) {
    return json_({ ok: false, error: 'tts_error', message: String(err && err.message || err) });
  }
}
