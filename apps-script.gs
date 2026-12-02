/**
 * Gym Duo → Google Sheets (синхронізація в реальному часі)
 *
 * 1. Відкрийте workout_test у Google Таблицях → Файл → «Зберегти як Google Таблиці».
 * 2. У НОВІЙ таблиці: Розширення → Apps Script → вставте цей код → Зберегти.
 * 3. Розгорнути → Нове розгортання → тип «Веб-застосунок»:
 *      Виконувати як: Я;  Хто має доступ: Усі.
 * 4. Скопіюйте URL, що закінчується на /exec, у вкладку «Google Sheets» застосунку.
 *    Після кожної зміни коду: Розгорнути → Керувати розгортаннями → ✏️ → Версія: Нова → Розгорнути.
 *
 * Що робить скрипт:
 *  • аркуш «App Log» — повний журнал (дата, вправа, тренажер, людина, підхід, вага, повторення, ✓);
 *  • аркуш «Full program» — вписує вагу (рядок тренажера) і повторення (рядок нижче)
 *    у колонки потрібної дати; якщо дати ще немає — додає нові 6 колонок праворуч.
 */
// ID Google Таблиці — частина посилання між /d/ і /edit
const SHEET_ID = '1P4jvsFukPg9GKyjyz_39KIvKc4ouBUKSkvEyjtrWpFw';
function ss_() { return SHEET_ID ? SpreadsheetApp.openById(SHEET_ID) : SpreadsheetApp.getActive(); }

// Секретний ключ: впишіть той самий ключ у застосунку (вкладка Google Sheets → «Секретний ключ»).
// Без правильного ключа скрипт нічого не читає і не записує.
const SECRET = '';
function authorized_(e) { return !SECRET || (e && e.parameter && e.parameter.key === SECRET); }

const GRID_SHEET = 'Full program';
const LOG_SHEET = 'App Log';
const ROW_DATE = 3, ROW_NUM = 4, ROW_TYPE = 5, ROW_WHO = 6, FIRST_DATA_COL = 5; // E
const TYPE_COLORS = { 'Full body': '#b6d7a8', 'Upper body': '#b4a7d6', 'Lower body': '#fff2cc' };
const WHO_COLORS = { MIRA: '#f4cccc', ULAHA: '#cfe2f3' };

function doGet(e) {
  if (!authorized_(e)) return json_({ ok: false, error: 'Невірний ключ' });
  if (e && e.parameter && e.parameter.action === 'pull') return json_({ ok: true, sessions: readGrid_(ss_()) });
  return json_({ ok: true, sheet: ss_().getName() });
}

/* ---------- Читання сітки «Full program» (для дописаних вручну даних) ---------- */
function readGrid_(ss) {
  const sh = ss.getSheetByName(GRID_SHEET) || ss.getSheets()[0];
  const tz = ss.getSpreadsheetTimeZone();
  const last = sh.getLastRow(), lastCol = sh.getLastColumn();
  if (last <= ROW_WHO || lastCol < FIRST_DATA_COL) return [];
  const V = sh.getRange(1, 1, last, lastCol).getValues();
  const num = v => { if (v === '' || v == null) return null; const n = Number(String(v).replace(',', '.')); return isNaN(n) ? null : n; };
  // рядки тренажерів: мітка в колонці D (не «повторення»), повторення — рядок нижче
  const machines = []; let ex = null;
  for (let r = ROW_WHO; r < last - 1; r++) {
    if (V[r][1] !== '') ex = { name: String(V[r][1]).trim(), en: String(V[r][2] || '').trim() };
    const label = String(V[r][3] || '').trim();
    if (ex && label && label.toLowerCase() !== 'повторення') machines.push({ r, ex, machine: label.replace(/^\(/, '') });
  }
  const sessions = [];
  for (let c = FIRST_DATA_COL - 1; c < lastCol; c++) {
    const dv = V[ROW_DATE - 1][c];
    if (dv === '' || dv == null) continue;
    const date = dateKey_(dv, tz);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) continue;
    const s = { date, type: String(V[ROW_TYPE - 1][c] || '').trim(), entries: [] };
    [0, 3].forEach(o => {
      let person = String(V[ROW_WHO - 1][c + o] || '').trim().toUpperCase();
      if (person !== 'MIRA' && person !== 'ULAHA') person = o === 0 ? 'MIRA' : 'ULAHA';
      machines.forEach(m => {
        const sets = [0, 1, 2].map(i => {
          if (c + o + i >= lastCol) return null;
          const w = num(V[m.r][c + o + i]), rp = num(V[m.r + 1][c + o + i]);
          return (w == null && rp == null) ? null : [w, rp];
        });
        if (sets.some(x => x)) s.entries.push({ exercise: m.ex.name, en: m.ex.en, machine: m.machine, person, sets });
      });
    });
    sessions.push(s);
  }
  return sessions;
}

function doPost(e) {
  if (!authorized_(e)) return json_({ ok: false, error: 'Невірний ключ' });
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(90000)) return json_({ ok: false, error: 'busy' });
  try {
    const body = JSON.parse(e.postData.contents);
    const rows = body.rows || [];
    const ss = ss_();
    writeLog_(ss, rows.filter(r => r.kind !== 'session'));
    writeGrid_(ss, rows);
    SpreadsheetApp.flush();
    return json_({ ok: true, n: rows.length });
  } catch (err) {
    return json_({ ok: false, error: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- App Log: читаємо все один раз, пишемо одним викликом ---------- */
function writeLog_(ss, rows) {
  if (!rows.length) return;
  const HDR = ['key', 'Дата', 'Тип', 'Вправа', 'English', 'Тренажер', 'Хто', 'Підхід', 'Вага, кг', 'Повторення', 'Виконано', 'Оновлено'];
  let sh = ss.getSheetByName(LOG_SHEET);
  if (!sh) { sh = ss.insertSheet(LOG_SHEET); sh.getRange(1, 1, 1, HDR.length).setValues([HDR]).setFontWeight('bold'); sh.setFrozenRows(1); sh.hideColumns(1); }
  const last = sh.getLastRow();
  const table = last > 1 ? sh.getRange(2, 1, last - 1, HDR.length).getValues() : [];
  const idx = {}; table.forEach((r, i) => idx[r[0]] = i);
  rows.forEach(r => {
    const vals = [r.key, r.date, r.type, r.exercise, r.en, r.machine, r.person, r.set,
      r.weight == null ? '' : r.weight, r.reps == null ? '' : r.reps, r.done ? '✓' : '', r.updated];
    if (idx[r.key] != null) table[idx[r.key]] = vals;
    else { idx[r.key] = table.length; table.push(vals); }
  });
  if (table.length) sh.getRange(2, 1, table.length, HDR.length).setValues(table);
}

/* ---------- Full program: сітка як у вихідній таблиці ---------- */
function norm_(s) { return String(s || '').toLowerCase().replace(/[^a-zа-яіїєґ0-9]/gi, ''); }
function dateKey_(v, tz) {
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  const m = String(v).trim().match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (m) return m[3] + '-' + ('0' + m[1]).slice(-2) + '-' + ('0' + m[2]).slice(-2);
  return String(v).trim();
}

function writeGrid_(ss, rows) {
  const sh = ss.getSheetByName(GRID_SHEET) || ss.getSheets()[0];
  const tz = ss.getSpreadsheetTimeZone();

  // 1) структура: колонки дат і рядки тренажерів (рідко щось додається)
  const colOf = {};
  rows.forEach(r => { if (!colOf[r.date]) colOf[r.date] = dateCol_(sh, r.date, r.type, tz); });
  const rowOf = {};
  rows.forEach(r => {
    if (r.kind === 'session') return;
    const k = r.exercise + '|' + r.machine;
    if (!rowOf[k]) rowOf[k] = machineRow_(sh, r.exercise, r.en, r.machine);
  });
  // якщо вставлялися рядки — номери могли зсунутися, тому перераховуємо
  Object.keys(rowOf).forEach(k => { const [ex, m] = k.split('|'); rowOf[k] = machineRow_(sh, ex, '', m, true); });

  // 2) значення: читаємо один раз, змінюємо в пам'яті, пишемо блоками по 6 колонок
  const last = sh.getLastRow(), top = ROW_WHO + 1;
  if (last < top) return;
  const touched = {};
  const blocks = {};
  rows.forEach(r => {
    if (r.kind === 'session') return;
    const col = colOf[r.date];
    if (!blocks[col]) {
      blocks[col] = {
        who: sh.getRange(ROW_WHO, col, 1, 6).getValues()[0],
        vals: sh.getRange(top, col, last - top + 1, 6).getValues()
      };
    }
    const b = blocks[col];
    let off = b.who.findIndex(w => String(w).trim().toUpperCase() === r.person);
    if (off < 0) off = r.person === 'MIRA' ? 0 : 3;
    const mr = rowOf[r.exercise + '|' + r.machine] - top;
    if (mr < 0 || mr + 1 >= b.vals.length) return;
    const c = off + (r.set - 1);
    b.vals[mr][c] = r.weight == null ? '' : r.weight;
    b.vals[mr + 1][c] = r.reps == null ? '' : r.reps;
    touched[col] = true;
  });
  Object.keys(touched).forEach(col => {
    sh.getRange(top, +col, blocks[col].vals.length, 6).setValues(blocks[col].vals);
  });
}

function dateCol_(sh, date, type, tz) {
  const lastCol = Math.max(sh.getLastColumn(), FIRST_DATA_COL);
  const vals = sh.getRange(ROW_DATE, 1, 1, lastCol).getValues()[0];
  for (let c = FIRST_DATA_COL - 1; c < vals.length; c++) {
    if (vals[c] !== '' && dateKey_(vals[c], tz) === date) {
      if (type) sh.getRange(ROW_TYPE, c + 1).setValue(type);
      return c + 1;
    }
  }
  // нова дата — 6 колонок після останньої заповненої
  const who = sh.getRange(ROW_WHO, 1, 1, lastCol).getValues()[0];
  // кінець останнього блоку: MIRA/ULAHA об'єднані по 3 колонки, дата — по 6
  let end = FIRST_DATA_COL - 1;
  who.forEach((v, i) => { if (v !== '') end = Math.max(end, i + 3); });
  vals.forEach((v, i) => { if (v !== '' && i >= FIRST_DATA_COL - 1) end = Math.max(end, i + 6); });
  const col = Math.max(end + 1, FIRST_DATA_COL);
  if (col + 6 > sh.getMaxColumns()) sh.insertColumnsAfter(sh.getMaxColumns(), col + 6 - sh.getMaxColumns());
  const last = sh.getLastRow();
  if (col - 6 >= FIRST_DATA_COL && last > ROW_WHO) {
    // форматування (кольори, сірі повторення) — як у попередньому тренуванні
    sh.getRange(ROW_WHO + 1, col - 6, last - ROW_WHO, 6)
      .copyTo(sh.getRange(ROW_WHO + 1, col, last - ROW_WHO, 6), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
    // колір цифр: вага — чорна, повторення (рядок під тренажером) — сірі
    const labels = sh.getRange(ROW_WHO + 1, 4, last - ROW_WHO, 1).getValues().map(r => String(r[0]).trim());
    const colors = labels.map((l, i) => {
      const isReps = l === 'повторення' || (l === '' && i > 0 && labels[i - 1] !== '' && labels[i - 1] !== 'повторення');
      return Array(6).fill(isReps ? '#999999' : '#000000');
    });
    sh.getRange(ROW_WHO + 1, col, last - ROW_WHO, 6).setFontColors(colors);
  }
  // розʼєднати все, що вже обʼєднано в зоні нового блоку (рядки 3–6)
  sh.getRange(ROW_DATE, col, ROW_WHO - ROW_DATE + 1, 6).getMergedRanges().forEach(m => m.breakApart());
  // дата в часовому поясі таблиці (інакше може зсунутися на день)
  const dt = Utilities.parseDate(date + ' 12:00', tz, 'yyyy-MM-dd HH:mm');
  const bg = TYPE_COLORS[type] || '#b6d7a8';
  let num = 0; sh.getRange(ROW_NUM, 1, 1, lastCol).getValues()[0].forEach(v => { if (typeof v === 'number') num = Math.max(num, v); });
  [[ROW_DATE, dt], [ROW_NUM, num + 1], [ROW_TYPE, type || '']].forEach(([row, v]) => {
    const rg = sh.getRange(row, col, 1, 6); rg.merge(); rg.setValue(v).setBackground(bg).setHorizontalAlignment('center');
  });
  sh.getRange(ROW_DATE, col).setNumberFormat('M/d/yyyy');
  [['MIRA', 0], ['ULAHA', 3]].forEach(([w, o]) => {
    const rg = sh.getRange(ROW_WHO, col + o, 1, 3); rg.merge(); rg.setValue(w).setBackground(WHO_COLORS[w]).setHorizontalAlignment('center');
  });
  return col;
}

function machineRow_(sh, exercise, en, machine, lookupOnly) {
  const last = sh.getLastRow();
  const data = sh.getRange(1, 1, last, 4).getValues(); // A..D
  const ne = norm_(exercise), nm = norm_(machine);
  let lastBlockEnd = -1;
  for (let i = ROW_WHO; i < data.length; i++) {
    if (norm_(data[i][1]) !== ne) continue;
    let end = i;
    for (let j = i; j < data.length; j++) {
      if (j > i && data[j][1] !== '') break;
      if (norm_(data[j][3]) === nm) return j + 1;
      if (data[j][3] !== '' || data[j][1] !== '') end = j;
    }
    lastBlockEnd = end + 1;
  }
  if (lookupOnly) return -1;
  if (lastBlockEnd > 0) {
    // тренажера ще немає у вправі — додати 2 рядки в кінець блоку
    sh.insertRowsAfter(lastBlockEnd, 2);
    sh.getRange(lastBlockEnd + 1, 4, 2, 1).setValues([[machine], ['повторення']]);
    return lastBlockEnd + 1;
  }
  // нова вправа — в кінець аркуша
  const r = last + 1;
  sh.getRange(r, 2, 2, 3).setValues([[exercise, en || '', machine], ['', '', 'повторення']]);
  return r;
}
