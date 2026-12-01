/**
 * Література · 5 клас — прийом результатів уроків-квестів (сайт vadym-kulyk.github.io/5literature).
 * Код для Apps Script таблиці «5 lit» (Розширення → Apps Script → Code.gs).
 * Аркуші: «Результати» (рядок на учня й урок) і «Відповіді» (письмові відповіді).
 * Один учень + один урок = один рядок, який оновлюється (ключ: урок + клас + ім'я).
 */
const LIT_SHEET = 'Результати';
const LIT_TEXT_SHEET = 'Відповіді';
const LIT_HEAD = ['Ключ', 'Оновлено', 'Клас', 'Учень', 'Пара', 'Урок', 'Бали, %', 'Станцій виконано', 'Деталі', 'Скарби', 'Загадки', 'Таємна кімната', 'Сесія'];
const LIT_TEXT_HEAD = ['Ключ', 'Оновлено', 'Клас', 'Учень', 'Пара', 'Урок', 'Завдання', 'Рішення', 'Відповідь', 'Знаків'];

/**
 * Адмін-сторінка (vadym-kulyk.github.io/5literature/admin/) читає результати лише з правильним паролем.
 * Пароль зберігається в «Властивостях скрипту» (⚙️ Налаштування проєкту → Властивості скрипту → ADMIN_KEY),
 * а не в коді, тож у публічному репозиторії його не видно.
 * Після 10 неправильних спроб вхід блокується на 10 хвилин.
 */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (!p.key) return ContentService.createTextOutput('Таблиця «5 lit» готова приймати результати.');
  const cache = CacheService.getScriptCache();
  const fails = Number(cache.get('adminFails') || 0);
  if (fails >= 10) return litJson_({ ok: false, error: 'locked' });
  const want = String(PropertiesService.getScriptProperties().getProperty('ADMIN_KEY') || '');
  if (!want) return litJson_({ ok: false, error: 'no_key_set' });
  if (String(p.key) !== want) {
    cache.put('adminFails', String(fails + 1), 600);
    return litJson_({ ok: false, error: 'bad_key' });
  }
  cache.remove('adminFails');
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (p.del) litDelete_(ss, p.del);
  const read = (name, cols) => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastRow() < 2) return [];
    return sh.getRange(2, 1, sh.getLastRow() - 1, cols).getValues().filter((r) => r[0] !== '');
  };
  const results = read(LIT_SHEET, 13).map((r) => ({
    key: r[0], at: r[1], cls: r[2], name: r[3], pair: r[4], lesson: r[5], score: r[6],
    done: r[7], details: r[8], treasures: r[9], riddles: r[10], secret: r[11], sid: r[12]
  }));
  const texts = read(LIT_TEXT_SHEET, 10).map((r) => ({
    key: r[0], at: r[1], cls: r[2], name: r[3], pair: r[4], lesson: r[5], task: r[6], choice: r[7], text: r[8]
  }));
  return litJson_({ ok: true, now: new Date(), results: results, texts: texts });
}

/**
 * Видалення учня з адмін-сторінки: рядки з переданими ключами переносяться на аркуш «Кошик»
 * (звідти їх можна повернути вручну), а з «Результатів» і «Відповідей» прибираються.
 */
function litDelete_(ss, raw) {
  let keys = [];
  try { keys = JSON.parse(raw); } catch (err) { return; }
  if (!Array.isArray(keys) || !keys.length) return;
  const want = new Set(keys.slice(0, 200).map(String));
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    let bin = ss.getSheetByName('Кошик');
    if (!bin) {
      bin = ss.insertSheet('Кошик');
      bin.getRange(1, 1, 1, 3).setValues([['Видалено', 'З аркуша', 'Рядок (як був)']]).setFontWeight('bold').setBackground('#ff7a5e');
      bin.setFrozenRows(1);
    }
    [LIT_SHEET, LIT_TEXT_SHEET].forEach((name) => {
      const sh = ss.getSheetByName(name);
      if (!sh || sh.getLastRow() < 2) return;
      const n = sh.getLastRow() - 1, w = sh.getLastColumn();
      const vals = sh.getRange(2, 1, n, w).getValues();
      for (let i = vals.length - 1; i >= 0; i--) {
        if (want.has(String(vals[i][0]))) {
          bin.appendRow([new Date(), name].concat(vals[i]));
          sh.deleteRow(i + 2);
        }
      }
    });
  } finally {
    lock.releaseLock();
  }
}

function litJson_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const d = JSON.parse(e.postData.contents);
    if (!d || !d.lesson || !d.name) return litOut_('no name');
    const now = new Date();
    const name = litSafe_(d.name).slice(0, 60);
    const cls = litSafe_(d.cls).slice(0, 10);
    const pair = litSafe_(d.partner).slice(0, 60);
    const lesson = litSafe_(d.title || d.lesson).slice(0, 120);
    let key = [d.lesson, cls, String(d.name).trim().toLowerCase()].join('|').slice(0, 200);
    let details = (d.tasks || []).slice(0, 40).map((t) => litSafe_(t.t) + ': ' + litNum_(t.p) + '/' + litNum_(t.max)).join('\n');
    let done = (d.tasks || []).filter((t) => t.p > 0 && t.p === t.max).length + '/' + (d.tasks || []).length;
    let tr = litNum_(d.treasures) + '/7', rd = litNum_(d.riddles) + '/5';
    const sid = litSafe_(d.sid).slice(0, 20);
    const main = litSheet_(LIT_SHEET, LIT_HEAD, true);
    if (d.monitor) {
      // Моніторинг: якщо цей учень уже має рядок з іншої сесії (очистив браузер / інший пристрій),
      // нову сесію пишемо окремим рядком і не чіпаємо першу.
      done = litNum_(d.answered) + '/' + litNum_(d.total) + ' відповідей';
      tr = ''; rd = '';
      details = litSafe_(d.note) + '\n' + details;
      const prev = litFind_(main, key);
      if (prev && prev.sid && sid && prev.sid !== sid && prev.answered > 0) {
        key = key + '#' + sid;
        details = '⚠ ПОВТОРНИЙ ПОЧАТОК (очищено браузер або інший пристрій) — див. попередній рядок\n' + details;
      }
    }
    litUpsert_(main, [key, now, cls, name, pair, lesson, litNum_(d.score), done, details, tr, rd, d.secret ? 'так' : '', sid]);
    (d.texts || []).slice(0, 10).forEach((x) => {
      const a = litSafe_(x.a).slice(0, 5000);
      if (!a) return;
      litUpsert_(litSheet_(LIT_TEXT_SHEET, LIT_TEXT_HEAD, false), [key + '#' + x.id, now, cls, name, pair, lesson, litSafe_(x.t), litSafe_(x.choice), a, a.length]);
    });
    return litOut_('ok');
  } finally {
    lock.releaseLock();
  }
}

function litOut_(t) { return ContentService.createTextOutput(t); }
function litNum_(v) { return typeof v === 'number' && isFinite(v) ? v : 0; }
// захист від формул у тексті учня
function litSafe_(v) { const s = String(v == null ? '' : v).trim(); return /^[=+\-@]/.test(s) ? "'" + s : s; }

function litSheet_(name, head, isMain) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold').setBackground('#99cc00').setFontColor('#1e1b26').setWrap(true).setVerticalAlignment('middle');
    sh.setFrozenRows(1);
    sh.setRowHeight(1, 38);
    sh.hideColumns(1);
    sh.getRange('B:B').setNumberFormat('dd.MM.yyyy HH:mm');
    if (isMain) {
      sh.setFrozenColumns(4);
      sh.setColumnWidth(4, 160); sh.setColumnWidth(5, 140); sh.setColumnWidth(6, 230); sh.setColumnWidth(9, 320);
      sh.getRange('I:I').setWrap(true).setFontSize(9);
      sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule()
        .setGradientMinpointWithValue('#f4c7c3', SpreadsheetApp.InterpolationType.NUMBER, '0')
        .setGradientMidpointWithValue('#fce8b2', SpreadsheetApp.InterpolationType.NUMBER, '60')
        .setGradientMaxpointWithValue('#b7e1a1', SpreadsheetApp.InterpolationType.NUMBER, '100')
        .setRanges([sh.getRange('G2:G2000')]).build()]);
    } else {
      sh.setColumnWidth(7, 180); sh.setColumnWidth(9, 480);
      sh.getRange('I:I').setWrap(true);
    }
    const first = ss.getSheetByName('Аркуш1') || ss.getSheetByName('Sheet1');
    if (first && first.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(first);
  }
  return sh;
}

function litFind_(sh, key) {
  const n = sh.getLastRow();
  if (n < 2) return null;
  const vals = sh.getRange(2, 1, n - 1, 13).getValues();
  for (let i = 0; i < vals.length; i++) {
    if (String(vals[i][0]) === key) return { row: i + 2, sid: String(vals[i][12] || ''), answered: parseInt(String(vals[i][7]), 10) || 0 };
  }
  return null;
}

function litUpsert_(sh, row) {
  if (sh.getRange(1, row.length).getValue() === '') sh.getRange(1, row.length).setValue(LIT_HEAD[row.length - 1] || '').setFontWeight('bold');
  const n = sh.getLastRow();
  if (n > 1) {
    const keys = sh.getRange(2, 1, n - 1, 1).getValues();
    for (let i = 0; i < keys.length; i++) {
      if (String(keys[i][0]) === String(row[0])) { sh.getRange(i + 2, 1, 1, row.length).setValues([row]); return; }
    }
  }
  sh.appendRow(row);
}

/** Запусти один раз вручну (▶ Виконати), щоб створити аркуші й дати дозволи. */
function litSetup() {
  litSheet_(LIT_SHEET, LIT_HEAD, true);
  litSheet_(LIT_TEXT_SHEET, LIT_TEXT_HEAD, false);
}
