/**
 * さわでん 現場管理アプリ  Google Apps Script
 *
 * このファイルは Apps Script エディタに貼り付けるためのものです。
 * 貼り付けたあと、必ず「デプロイ → デプロイを管理 → 編集 → バージョン: 新バージョン」
 * で再デプロイしてください（再デプロイしないと反映されません）。
 * ウェブアプリの URL は変わりません。
 *
 * シートの列構成
 *   sites     … A:現場名
 *   workers   … A:作業者名
 *   rates     … A:作業者名 B:単価
 *   reports   … A:日付 B:現場名 C:作業者 D:作業時間 E:作業内容
 *                F:駐車場代 G:高速代 H:備考 I:ID J:カレンダーID K:お弁当
 *   schedules … A:ID B:日付 C:現場名 D:作業者 E:メモ
 *   costRates … A:作業者 B:現場名（空なら基本単価） C:単価（1日） D:税（外税/内税）
 *   contracts … A:現場名 B:請負金額 C:税（外税/内税） D:メモ
 *                E:管理番号 F:契約名 G:相手先 H:元（「契約書」なら契約書台帳から送られてきた行）
 *   expenses  … A:ID B:現場名 C:日付 D:内容 E:金額
 *   boardTemplates … A:ID B:種類（kind/place/note/witness/set） C:名前 D:中身（set のときだけ JSON）
 *   ※ costRates は請負経費管理用（作業者さんに払う単価）。請求書用の rates とは別。
 *
 * I列（ID）と J列（カレンダーID）は後から追加した列です。
 * 既存の日報には ID が無いので、reports を読み込んだときに自動で採番します（初回だけ）。
 */

const SHEET_ID = '1rH_3zr9JV6kin6sC71X21OObh--ZLr8qVRpeTDCZYWE';

const REPORT_HEADER = ['日付', '現場名', '作業者', '作業時間', '作業内容', '駐車場代', '高速代', '備考', 'ID', 'カレンダーID', 'お弁当'];
const REPORT_ID_COL = 9;     // I列
const REPORT_EVENT_COL = 10; // J列
const REPORT_BENTO_COL = 11; // K列（お弁当を作ってもらった日は 🍱 が入る）
const SCHEDULE_HEADER = ['ID', '日付', '現場名', '作業者', 'メモ'];

function doPost(e) {
  try {
    const data = JSON.parse(e.postData.contents);
    const action = data.action;
    if (action === 'addSite') return addItem('sites', data.value);
    else if (action === 'deleteSite') return deleteItem('sites', data.value);
    else if (action === 'addWorker') return addItem('workers', data.value);
    else if (action === 'deleteWorker') return deleteItem('workers', data.value);
    else if (action === 'saveReport') return saveReport(data);
    else if (action === 'updateReport') return updateReport(data);
    // 以前のバージョンは POST でも日報を削除できたので、そのまま受けられるように残す
    // （古いページが端末にキャッシュされていても動くように）
    else if (action === 'deleteReport') {
      return deleteReport(SpreadsheetApp.openById(SHEET_ID), data.id, data.date, data.site);
    }
    else if (action === 'addSchedule') return addSchedule(data);
    else if (action === 'addSchedules') return addSchedules(data.list);
    else if (action === 'deleteSchedule') return deleteSchedule(data.id);
    else if (action === 'saveCostRate') return saveCostRate(data);
    else if (action === 'saveContract') return saveContract(data);
    else if (action === 'syncContracts') return syncContracts(data.list);
    else if (action === 'addBoardTemplate') return addBoardTemplate(data);
    else if (action === 'deleteBoardTemplate') return deleteBoardTemplate(data.id);
    else if (action === 'addExpense') return addExpense(data);
    else if (action === 'deleteExpense') return deleteExpense(data.id);
    else return respond({ status: 'error', message: 'unknown action' });
  } catch(err) {
    return respond({ status: 'error', message: err.toString() });
  }
}

function doGet(e) {
  try {
    const type = e.parameter.type;
    const ss = SpreadsheetApp.openById(SHEET_ID);
    if (type === 'sites') {
      const sheet = getOrCreateSheet(ss, 'sites');
      const values = sheet.getDataRange().getValues().flat().filter(v => v !== '');
      return respond({ status: 'ok', data: values });
    } else if (type === 'workers') {
      const sheet = getOrCreateSheet(ss, 'workers');
      const values = sheet.getDataRange().getValues().flat().filter(v => v !== '');
      return respond({ status: 'ok', data: values });
    } else if (type === 'reports') {
      const sheet = getOrCreateSheet(ss, 'reports');
      ensureReportSheet(sheet);
      const rows = sheet.getDataRange().getValues();
      if (rows.length <= 1) return respond({ status: 'ok', data: [] });
      ensureReportIds(sheet, rows);
      const data = rows.slice(1).map(row => ({
        id: String(row[REPORT_ID_COL - 1] || ''),
        date: toDateStr(row[0]),
        site: row[1],
        workers: row[2],
        timeStr: row[3],
        tasks: row[4],
        parking: row[5],
        highway: row[6],
        notes: row[7],
        bento: !!row[REPORT_BENTO_COL - 1]
      }));
      return respond({ status: 'ok', data: data });
    } else if (type === 'schedules') {
      const sheet = getOrCreateSheet(ss, 'schedules');
      const rows = sheet.getDataRange().getValues();
      if (rows.length <= 1) return respond({ status: 'ok', data: [] });
      const data = rows.slice(1).filter(row => row[0]).map(row => ({
        id: String(row[0]),
        date: toDateStr(row[1]),
        site: row[2],
        workers: row[3] ? String(row[3]).split('、').filter(v => v !== '') : [],
        memo: row[4] || ''
      }));
      return respond({ status: 'ok', data: data });
    } else if (type === 'rates') {
      const sheet = getOrCreateSheet(ss, 'rates');
      const rows = sheet.getDataRange().getValues();
      const data = {};
      rows.forEach(row => { if (row[0]) data[String(row[0])] = row[1] || 0; });
      return respond({ status: 'ok', data: data });
    } else if (type === 'setRate') {
      const sheet = getOrCreateSheet(ss, 'rates');
      const worker = e.parameter.worker;
      const rate = e.parameter.rate;
      const rows = sheet.getDataRange().getValues();
      let found = false;
      for (let i = 0; i < rows.length; i++) {
        if (String(rows[i][0]) === worker) {
          sheet.getRange(i + 1, 2).setValue(rate);
          found = true;
          break;
        }
      }
      if (!found) sheet.appendRow([worker, rate]);
      return respond({ status: 'ok' });
    } else if (type === 'boardTemplates') {
      const rows = getHeaderedSheet(ss, 'boardTemplates', BOARD_TEMPLATE_HEADER).getDataRange().getValues().slice(1);
      const data = rows.filter(r => r[0] !== '').map(r => ({
        id: String(r[0]), type: String(r[1]), name: String(r[2]), value: String(r[3] || '')
      }));
      return respond({ status: 'ok', data: data });
    } else if (type === 'costData') {
      return respond({ status: 'ok', data: getCostData(ss) });
    } else if (type === 'deleteReport') {
      return deleteReport(ss, e.parameter.id, e.parameter.date, e.parameter.site);
    } else {
      return respond({ status: 'error', message: 'unknown type' });
    }
  } catch(err) {
    return respond({ status: 'error', message: err.toString() });
  }
}

/* ---------- 日報 ---------- */

// 同じ日付・同じ現場で、作業者が1人でもかぶっている日報を探す（2重登録の防止）。
// 見つかったら、かぶっている作業者名の配列を返す。無ければ null。
// excludeId … 修正のときは自分自身を除くために渡す
function findDuplicateReport(rows, date, site, workers, excludeId) {
  const names = splitWorkers(workers);
  for (let i = 1; i < rows.length; i++) {
    if (excludeId && String(rows[i][REPORT_ID_COL - 1] || '') === String(excludeId)) continue;
    if (toDateStr(rows[i][0]).replace(/\//g, '-') !== String(date)) continue;
    if (String(rows[i][1] || '').trim() !== String(site || '').trim()) continue;
    const overlap = splitWorkers(rows[i][2]).filter(w => names.indexOf(w) >= 0);
    if (overlap.length > 0) return overlap;
  }
  return null;
}

function splitWorkers(v) {
  return String(v || '').split('、').map(w => w.trim()).filter(w => w !== '');
}

function duplicateResponse(overlap) {
  // 画面側は message が 'duplicate:' で始まるかで判定し、後ろの作業者名を表示に使う
  return respond({ status: 'error', message: 'duplicate:' + overlap.join('、') });
}

function saveReport(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = getOrCreateSheet(ss, 'reports');
  ensureReportSheet(sheet);

  // 2台で同時に保存したときに、チェックをすり抜けて両方入らないようにする
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const overlap = findDuplicateReport(sheet.getDataRange().getValues(), data.date, data.site, data.workers, '');
    if (overlap) return duplicateResponse(overlap);
    return saveReportRow(sheet, data);
  } finally {
    lock.releaseLock();
  }
}

function saveReportRow(sheet, data) {
  const id = Utilities.getUuid();
  let eventId = '';
  try {
    const calendar = CalendarApp.getDefaultCalendar();
    const start = new Date(data.date + 'T00:00:00');
    const event = calendar.createAllDayEvent(data.title, start, { description: data.detail });
    eventId = event.getId();
  } catch(err) {
    // カレンダー登録に失敗しても、日報そのものは必ず保存する
  }

  sheet.appendRow([
    data.date, data.site, data.workers, data.timeStr, data.tasks,
    data.parking, data.highway, data.notes, id, eventId, data.bento ? '🍱' : ''
  ]);
  return respond({ status: 'ok', id: id, calendar: eventId !== '' });
}

// 集計アプリの「編集」から呼ばれる。ID で1行を特定して A〜H列を書き換え、
// 古いカレンダーの予定を消して、新しい内容で登録し直す（日付や現場名が変わっても追従するため）。
function updateReport(data) {
  if (!data.id) return respond({ status: 'error', message: 'id required' });
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = getOrCreateSheet(ss, 'reports');
  ensureReportSheet(sheet);
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    return updateReportRow(sheet, data);
  } finally {
    lock.releaseLock();
  }
}

function updateReportRow(sheet, data) {
  const rows = sheet.getDataRange().getValues();
  // 修正した結果、別の日報とかぶる場合も止める（自分自身は除く）
  const overlap = findDuplicateReport(rows, data.date, data.site, data.workers, data.id);
  if (overlap) return duplicateResponse(overlap);
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][REPORT_ID_COL - 1] || '') !== String(data.id)) continue;
    const rowNum = i + 1;

    // 先にシートを書き換える（カレンダーで失敗しても日報の修正は必ず残す）
    sheet.getRange(rowNum, 1, 1, 8).setValues([[
      data.date, data.site, data.workers, data.timeStr, data.tasks,
      data.parking, data.highway, data.notes
    ]]);

    // 古いページがキャッシュに残っていて bento を送ってこないときは、今の値を消さない
    if (data.bento !== undefined) {
      sheet.getRange(rowNum, REPORT_BENTO_COL).setValue(data.bento ? '🍱' : '');
    }

    deleteCalendarEvent(toDateStr(rows[i][0]), String(rows[i][1] || ''), String(rows[i][REPORT_EVENT_COL - 1] || ''));
    let eventId = '';
    try {
      const calendar = CalendarApp.getDefaultCalendar();
      const start = new Date(data.date + 'T00:00:00');
      const event = calendar.createAllDayEvent(data.title, start, { description: data.detail });
      eventId = event.getId();
    } catch(err) {}
    sheet.getRange(rowNum, REPORT_EVENT_COL).setValue(eventId);
    return respond({ status: 'ok', calendar: eventId !== '' });
  }
  return respond({ status: 'error', message: 'not found' });
}

function deleteReport(ss, id, date, site) {
  const sheet = getOrCreateSheet(ss, 'reports');
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    const rowId = String(rows[i][REPORT_ID_COL - 1] || '');
    const rowDate = toDateStr(rows[i][0]);
    const rowSite = String(rows[i][1] || '');
    // ID が渡されていれば ID だけで特定する。
    // 同じ日・同じ現場の日報が2件あっても取り違えない。
    const matched = id ? (rowId === String(id)) : (rowDate === date && rowSite === site);
    if (!matched) continue;
    deleteCalendarEvent(rowDate, rowSite, String(rows[i][REPORT_EVENT_COL - 1] || ''));
    sheet.deleteRow(i + 1);
    return respond({ status: 'ok' });
  }
  return respond({ status: 'error', message: 'not found' });
}

function deleteCalendarEvent(date, site, eventId) {
  try {
    const calendar = CalendarApp.getDefaultCalendar();
    // カレンダーIDが記録されていれば、その予定だけを確実に消す
    if (eventId) {
      const event = calendar.getEventById(eventId);
      if (event) { event.deleteEvent(); return; }
    }
    // 記録が無い古い日報は、これまでどおりタイトル一致で探す。
    // ただし日報1件の削除なので、消すのも1件だけにする。
    const targetDate = new Date(date + 'T00:00:00');
    const events = calendar.getEventsForDay(targetDate);
    const targetTitle = '日報 ' + site;
    for (let i = 0; i < events.length; i++) {
      if (events[i].getTitle() === targetTitle) {
        events[i].deleteEvent();
        return;
      }
    }
  } catch(err) {}
}

function ensureReportSheet(sheet) {
  if (sheet.getMaxColumns() < REPORT_HEADER.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), REPORT_HEADER.length - sheet.getMaxColumns());
  }
  if (sheet.getLastRow() === 0) {
    sheet.appendRow(REPORT_HEADER);
    return;
  }
  // 既存シートに ID / カレンダーID の見出しが無ければ追加する
  const header = sheet.getRange(1, 1, 1, REPORT_HEADER.length).getValues()[0];
  if (!header[REPORT_ID_COL - 1]) sheet.getRange(1, REPORT_ID_COL).setValue('ID');
  if (!header[REPORT_EVENT_COL - 1]) sheet.getRange(1, REPORT_EVENT_COL).setValue('カレンダーID');
  if (!header[REPORT_BENTO_COL - 1]) sheet.getRange(1, REPORT_BENTO_COL).setValue('お弁当');
}

// ID が無い既存の日報に採番する（初回の読み込みのときだけ書き込みが走る）
function ensureReportIds(sheet, rows) {
  const ids = [];
  let needsWrite = false;
  for (let i = 1; i < rows.length; i++) {
    let id = rows[i][REPORT_ID_COL - 1];
    if (!id) {
      id = Utilities.getUuid();
      rows[i][REPORT_ID_COL - 1] = id;
      needsWrite = true;
    }
    ids.push([id]);
  }
  if (needsWrite && ids.length > 0) {
    sheet.getRange(2, REPORT_ID_COL, ids.length, 1).setValues(ids);
  }
}

/* ---------- 予定表 ---------- */

function addSchedule(data) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = getOrCreateSheet(ss, 'schedules');
  ensureScheduleSheet(sheet);
  const id = Utilities.getUuid();
  sheet.appendRow([id, data.date, data.site, joinWorkers(data.workers), data.memo || '']);
  return respond({ status: 'ok', id: id });
}

// 端末に溜まっていた予定をまとめてスプレッドシートへ移すため
function addSchedules(list) {
  if (!list || list.length === 0) return respond({ status: 'ok', count: 0 });
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = getOrCreateSheet(ss, 'schedules');
  ensureScheduleSheet(sheet);
  const rows = list.map(s => [Utilities.getUuid(), s.date, s.site, joinWorkers(s.workers), s.memo || '']);
  sheet.getRange(sheet.getLastRow() + 1, 1, rows.length, SCHEDULE_HEADER.length).setValues(rows);
  return respond({ status: 'ok', count: rows.length });
}

function deleteSchedule(id) {
  if (!id) return respond({ status: 'error', message: 'id required' });
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = getOrCreateSheet(ss, 'schedules');
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return respond({ status: 'ok' });
    }
  }
  return respond({ status: 'error', message: 'not found' });
}

function ensureScheduleSheet(sheet) {
  if (sheet.getLastRow() === 0) sheet.appendRow(SCHEDULE_HEADER);
}

function joinWorkers(workers) {
  if (Array.isArray(workers)) return workers.join('、');
  return String(workers || '');
}

/* ---------- 請負経費管理 ---------- */

const COST_RATE_HEADER = ['作業者', '現場名', '単価', '税'];
// E〜H列は契約書台帳から送られてきた行だけに入る（H列が「契約書」）。手入力の行は空。
const CONTRACT_HEADER = ['現場名', '請負金額', '税', 'メモ', '管理番号', '契約名', '相手先', '元'];
const CONTRACT_FROM_LEDGER = '契約書';
const EXPENSE_HEADER = ['ID', '現場名', '日付', '内容', '金額'];

function getHeaderedSheet(ss, name, header) {
  const sheet = getOrCreateSheet(ss, name);
  if (sheet.getLastRow() === 0) sheet.appendRow(header);
  return sheet;
}

function normTax(v) {
  return v === '内税' ? '内税' : '外税';
}

// 単価・請負金額・材料費をまとめて返す（ページを開いたときの通信を1回で済ませる）
function getCostData(ss) {
  const rateRows = getHeaderedSheet(ss, 'costRates', COST_RATE_HEADER).getDataRange().getValues().slice(1);
  const contractRows = getHeaderedSheet(ss, 'contracts', CONTRACT_HEADER).getDataRange().getValues().slice(1);
  const expenseRows = getHeaderedSheet(ss, 'expenses', EXPENSE_HEADER).getDataRange().getValues().slice(1);
  return {
    rates: rateRows.filter(r => r[0] !== '').map(r => ({
      worker: String(r[0]), site: String(r[1] || ''), rate: Number(r[2]) || 0, tax: normTax(r[3])
    })),
    contracts: contractRows.filter(r => r[0] !== '').map(r => ({
      site: String(r[0]), amount: Number(r[1]) || 0, tax: normTax(r[2]), memo: String(r[3] || ''),
      contractId: String(r[4] || ''), contractName: String(r[5] || ''), partner: String(r[6] || ''),
      fromLedger: r[7] === CONTRACT_FROM_LEDGER
    })),
    expenses: expenseRows.filter(r => r[0] !== '').map(r => ({
      id: String(r[0]), site: String(r[1]), date: toDateStr(r[2]), item: String(r[3] || ''), amount: Number(r[4]) || 0
    }))
  };
}

// 単価を保存する。site が空なら基本単価、site があればその現場だけの単価（どちらも外税/内税を持つ）。現場の単価を空で保存すると行を消して基本単価に戻す。
function saveCostRate(data) {
  const worker = String(data.worker || '');
  const site = String(data.site || '');
  if (!worker) return respond({ status: 'error', message: 'worker required' });
  const empty = data.rate === '' || data.rate === null || data.rate === undefined;
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getHeaderedSheet(SpreadsheetApp.openById(SHEET_ID), 'costRates', COST_RATE_HEADER);
    const rows = sheet.getDataRange().getValues();
    let rowNum = 0;
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === worker && String(rows[i][1] || '') === site) { rowNum = i + 1; break; }
    }
    if (empty && site) {
      if (rowNum) sheet.deleteRow(rowNum);
      return respond({ status: 'ok' });
    }
    const values = [[worker, site, empty ? '' : Number(data.rate) || 0, normTax(data.tax)]];
    if (rowNum) sheet.getRange(rowNum, 1, 1, 4).setValues(values);
    else sheet.appendRow(values[0]);
    return respond({ status: 'ok' });
  } finally {
    lock.releaseLock();
  }
}

// 現場の請負金額を保存する（無ければ追加、あれば上書き）
function saveContract(data) {
  const site = String(data.site || '');
  if (!site) return respond({ status: 'error', message: 'site required' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getContractSheet();
    const rows = sheet.getDataRange().getValues();
    const values = [site, Number(data.amount) || 0, normTax(data.tax), String(data.memo || ''), '', '', '', ''];
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0]) === site) {
        // 契約書から来た金額は、契約書台帳のほうで直してもらう
        if (rows[i][7] === CONTRACT_FROM_LEDGER) return respond({ status: 'error', message: 'from ledger' });
        sheet.getRange(i + 1, 1, 1, CONTRACT_HEADER.length).setValues([values]);
        return respond({ status: 'ok' });
      }
    }
    sheet.appendRow(values);
    return respond({ status: 'ok' });
  } finally {
    lock.releaseLock();
  }
}

function getContractSheet() {
  const sheet = getHeaderedSheet(SpreadsheetApp.openById(SHEET_ID), 'contracts', CONTRACT_HEADER);
  // 以前の4列だけの見出しを、8列に広げておく
  if (sheet.getMaxColumns() < CONTRACT_HEADER.length) {
    sheet.insertColumnsAfter(sheet.getMaxColumns(), CONTRACT_HEADER.length - sheet.getMaxColumns());
  }
  sheet.getRange(1, 1, 1, CONTRACT_HEADER.length).setValues([CONTRACT_HEADER]);
  return sheet;
}

// パソコンの契約書台帳から、日報の現場名と紐づいた契約をまとめて受け取る。
// 契約書から来た行（H列「契約書」）はすべて入れ替える。同じ現場に手入力の行があれば契約書のほうを優先する。
// list … [{ site, amount, tax, contractId, contractName, partner }]
function syncContracts(list) {
  if (!Array.isArray(list)) return respond({ status: 'error', message: 'list required' });
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getContractSheet();
    const rows = sheet.getDataRange().getValues().slice(1).map(r => r.slice(0, CONTRACT_HEADER.length));
    const sites = new Set(list.map(c => String(c.site || '')));
    const keep = rows.filter(r => r[0] !== '' && r[7] !== CONTRACT_FROM_LEDGER && !sites.has(String(r[0])));
    const add = list.filter(c => c.site).map(c => [
      String(c.site), Number(c.amount) || 0, normTax(c.tax), '',
      String(c.contractId || ''), String(c.contractName || ''), String(c.partner || ''), CONTRACT_FROM_LEDGER
    ]);
    const all = keep.concat(add);
    if (sheet.getLastRow() > 1) sheet.getRange(2, 1, sheet.getLastRow() - 1, CONTRACT_HEADER.length).clearContent();
    if (all.length) sheet.getRange(2, 1, all.length, CONTRACT_HEADER.length).setValues(all);
    return respond({ status: 'ok', count: add.length });
  } finally {
    lock.releaseLock();
  }
}

// 材料費などの経費を1件追加する
function addExpense(data) {
  if (!data.site) return respond({ status: 'error', message: 'site required' });
  const sheet = getHeaderedSheet(SpreadsheetApp.openById(SHEET_ID), 'expenses', EXPENSE_HEADER);
  const id = Utilities.getUuid();
  // 日付は文字列のまま入れる（シートが勝手に日付型にしても toDateStr で戻せる）
  sheet.appendRow([id, String(data.site), String(data.date || ''), String(data.item || ''), Number(data.amount) || 0]);
  return respond({ status: 'ok', id: id });
}

function deleteExpense(id) {
  if (!id) return respond({ status: 'error', message: 'id required' });
  const sheet = getHeaderedSheet(SpreadsheetApp.openById(SHEET_ID), 'expenses', EXPENSE_HEADER);
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return respond({ status: 'ok' });
    }
  }
  return respond({ status: 'error', message: 'not found' });
}

/* ---------- 黒板カメラのテンプレート ---------- */

// 種類 … kind（工種）/ place（場所）/ note（備考）/ witness（立会者）は項目ごとの候補（名前が中身）
//         set は黒板まるごと（D列に中身の JSON）
const BOARD_TEMPLATE_HEADER = ['ID', '種類', '名前', '中身'];
const BOARD_TEMPLATE_TYPES = ['kind', 'place', 'note', 'witness', 'set'];

function addBoardTemplate(data) {
  const type = String(data.type || '');
  const name = String(data.name || '').trim();
  if (BOARD_TEMPLATE_TYPES.indexOf(type) < 0 || !name) return respond({ status: 'error', message: 'bad template' });
  const value = type === 'set' ? String(data.value || '') : '';
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sheet = getHeaderedSheet(SpreadsheetApp.openById(SHEET_ID), 'boardTemplates', BOARD_TEMPLATE_HEADER);
    const rows = sheet.getDataRange().getValues();
    // 同じ種類・同じ名前があれば、増やさずに中身だけ新しくする
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][1]) === type && String(rows[i][2]) === name) {
        sheet.getRange(i + 1, 4).setValue(value);
        return respond({ status: 'ok', id: String(rows[i][0]) });
      }
    }
    const id = Utilities.getUuid();
    sheet.appendRow([id, type, name, value]);
    return respond({ status: 'ok', id: id });
  } finally {
    lock.releaseLock();
  }
}

function deleteBoardTemplate(id) {
  if (!id) return respond({ status: 'error', message: 'id required' });
  const sheet = getHeaderedSheet(SpreadsheetApp.openById(SHEET_ID), 'boardTemplates', BOARD_TEMPLATE_HEADER);
  const rows = sheet.getDataRange().getValues();
  for (let i = rows.length - 1; i >= 1; i--) {
    if (String(rows[i][0]) === String(id)) {
      sheet.deleteRow(i + 1);
      return respond({ status: 'ok' });
    }
  }
  return respond({ status: 'error', message: 'not found' });
}

/* ---------- 共通 ---------- */

function addItem(sheetName, value) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = getOrCreateSheet(ss, sheetName);
  // 日報入力から誰でも現場を登録できるので、2台で同時に同じ名前を登録しても重複させない
  const exists = sheet.getDataRange().getValues().some(row => String(row[0]) === String(value));
  if (!exists) sheet.appendRow([value]);
  return respond({ status: 'ok' });
}

function deleteItem(sheetName, value) {
  const ss = SpreadsheetApp.openById(SHEET_ID);
  const sheet = getOrCreateSheet(ss, sheetName);
  const data = sheet.getDataRange().getValues();
  for (let i = data.length - 1; i >= 0; i--) {
    if (data[i][0] === value) {
      sheet.deleteRow(i + 1);
      break;
    }
  }
  return respond({ status: 'ok' });
}

function toDateStr(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy-MM-dd');
  return String(v || '');
}

function getOrCreateSheet(ss, name) {
  let sheet = ss.getSheetByName(name);
  if (!sheet) sheet = ss.insertSheet(name);
  return sheet;
}

function respond(obj) {
  const output = ContentService.createTextOutput(JSON.stringify(obj));
  output.setMimeType(ContentService.MimeType.JSON);
  return output;
}

function setup() {
  SpreadsheetApp.openById(SHEET_ID);
  CalendarApp.getDefaultCalendar();
}
