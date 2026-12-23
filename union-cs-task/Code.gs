/**
 * UNION CS / WORKSPACE  チーム共有タスク管理
 * スプレッドシートにバインドしたGASとして使います（README参照）。
 */
var TASK_SHEET = 'Tasks';
var CONFIG_SHEET = 'Config';
var MEMBER_SHEET = 'Members';
var HEADERS = ['id', 'title', 'description', 'source', 'status', 'requester',
  'assignee', 'dueType', 'due', 'tag', 'createdAt', 'completedAt', 'updatedAt', 'formKey',
  'createdBy', 'updatedBy'];
var STATUSES = [
  { key: '未分類', hint: '' , tone: '' },
  { key: '内容確認中', hint: '', tone: '' },
  { key: '制作中（集中対応）', hint: '納期が近い・優先して進める', tone: 'warm' },
  { key: '制作中（余裕あり）', hint: '納期に余裕あり・計画的に進める', tone: 'cool' },
  { key: 'レビュー待ち', hint: '', tone: '' },
  { key: '完了', hint: '', tone: '' }
];
var DEFAULT_CONFIG = [
  ['TEAM_NAME', 'UNION CS', 'チーム名（画面の見出しに表示）'],
  ['BANNER_FORM_URL', '', '「バナーを依頼」ボタンの遷移先（依頼フォームURL。空ならタスク追加画面を開く）'],
  ['FORM_SHEET_NAME', 'フォームの回答 1', '「回答を取り込む」で読むフォーム回答シート名'],
  ['FORM_TITLE_COL', '案件名', 'フォーム回答シートの見出し：案件名'],
  ['FORM_DESC_COL', '依頼内容', 'フォーム回答シートの見出し：内容'],
  ['FORM_REQUESTER_COL', '依頼者', 'フォーム回答シートの見出し：依頼者'],
  ['FORM_DUE_COL', '希望納期', 'フォーム回答シートの見出し：希望納期'],
  ['ASSIGNEES', '', '（Membersシートが空のときだけ使う）担当者候補。カンマ区切り']
];

function doGet() {
  ensureSheets_();
  return HtmlService.createTemplateFromFile('Index').evaluate()
    .setTitle('UNION CS タスク管理')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function ss_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (ss) return ss;
  var id = PropertiesService.getScriptProperties().getProperty('SPREADSHEET_ID');
  if (!id) throw new Error('スプレッドシートにバインドするか、スクリプトプロパティ SPREADSHEET_ID を設定してください。');
  return SpreadsheetApp.openById(id);
}

function ensureSheets_() {
  var ss = ss_();
  var t = ss.getSheetByName(TASK_SHEET);
  if (!t) {
    t = ss.insertSheet(TASK_SHEET);
    t.setFrozenRows(1);
  }
  // 見出し行を常に最新の列構成に揃える（列追加の移行用）
  var cur = t.getRange(1, 1, 1, HEADERS.length).getValues()[0];
  if (cur.join('|') !== HEADERS.join('|')) {
    t.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS]).setFontWeight('bold');
  }
  var c = ss.getSheetByName(CONFIG_SHEET);
  if (!c) {
    c = ss.insertSheet(CONFIG_SHEET);
    c.getRange(1, 1, 1, 3).setValues([['key', 'value', 'memo']]).setFontWeight('bold');
  }
  var have = {};
  c.getDataRange().getValues().forEach(function (r) { have[r[0]] = true; });
  DEFAULT_CONFIG.forEach(function (r) { if (!have[r[0]]) c.appendRow(r); });
  var m = ss.getSheetByName(MEMBER_SHEET);
  if (!m) {
    m = ss.insertSheet(MEMBER_SHEET);
    m.getRange(1, 1, 1, 3).setValues([['name', 'email', 'memo']]).setFontWeight('bold');
    m.appendRow(['岡崎', Session.getActiveUser().getEmail(), '例：表示名とGoogleアカウントのメールを1行ずつ追加']);
  }
  return { tasks: t, config: c, members: m };
}

function getMembers_() {
  var rows = ensureSheets_().members.getDataRange().getValues();
  var out = [];
  for (var i = 1; i < rows.length; i++) {
    if (rows[i][0]) out.push({ name: String(rows[i][0]).trim(), email: String(rows[i][1] || '').trim().toLowerCase() });
  }
  return out;
}

/** ログイン中の利用者。Membersに載っていれば表示名、なければメール */
function whoAmI_() {
  var email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  var name = '';
  getMembers_().forEach(function (m) { if (email && m.email === email) name = m.name; });
  return { email: email, name: name || (email ? email.split('@')[0] : '') };
}

function getConfig_() {
  var rows = ensureSheets_().config.getDataRange().getValues();
  var cfg = {};
  for (var i = 1; i < rows.length; i++) cfg[rows[i][0]] = String(rows[i][1]);
  return cfg;
}

function fmtDate_(v, withTime) {
  if (!v) return '';
  var d = (v instanceof Date) ? v : new Date(v);
  if (isNaN(d)) return String(v);
  return Utilities.formatDate(d, 'Asia/Tokyo', withTime ? 'yyyy/MM/dd HH:mm:ss' : 'yyyy-MM-dd');
}

function readTasks_() {
  var sh = ensureSheets_().tasks;
  var last = sh.getLastRow();
  if (last < 2) return [];
  var vals = sh.getRange(2, 1, last - 1, HEADERS.length).getValues();
  return vals.filter(function (r) { return r[0]; }).map(function (r) {
    var o = {};
    HEADERS.forEach(function (h, i) { o[h] = r[i]; });
    o.due = fmtDate_(o.due);
    o.createdAt = fmtDate_(o.createdAt, true);
    o.completedAt = fmtDate_(o.completedAt);
    o.updatedAt = fmtDate_(o.updatedAt, true);
    return o;
  });
}

/** 画面の初期表示用 */
function getData() {
  var cfg = getConfig_();
  var tasks = readTasks_();
  var lastUpdated = tasks.reduce(function (m, t) { return t.updatedAt > m ? t.updatedAt : m; }, '');
  var members = getMembers_().map(function (m) { return m.name; });
  if (!members.length) members = (cfg.ASSIGNEES || '').split(',').map(function (x) { return x.trim(); }).filter(String);
  return {
    team: cfg.TEAM_NAME || 'UNION CS',
    me: whoAmI_().name,
    bannerUrl: cfg.BANNER_FORM_URL || '',
    assignees: members,
    statuses: STATUSES,
    tasks: tasks,
    lastUpdated: lastUpdated ? lastUpdated.substring(0, 10).replace(/-/g, '/') : '',
    now: fmtDate_(new Date(), true),
    scriptUrl: ScriptApp.getService().getUrl()
  };
}

function findRow_(sh, id) {
  var last = sh.getLastRow();
  if (last < 2) return -1;
  var ids = sh.getRange(2, 1, last - 1, 1).getValues();
  for (var i = 0; i < ids.length; i++) if (ids[i][0] === id) return i + 2;
  return -1;
}

/** 追加・更新。task.id が空なら新規 */
function saveTask(task) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ensureSheets_().tasks;
    if (!task.title || !String(task.title).trim()) throw new Error('案件名は必須です。');
    var now = new Date();
    var row = task.id ? findRow_(sh, task.id) : -1;
    var cur = {};
    if (row > 0) {
      var v = sh.getRange(row, 1, 1, HEADERS.length).getValues()[0];
      HEADERS.forEach(function (h, i) { cur[h] = v[i]; });
    }
    var status = task.status || cur.status || '未分類';
    var completedAt = cur.completedAt || '';
    if (status === '完了' && !completedAt) completedAt = fmtDate_(now);
    if (status !== '完了') completedAt = '';
    var out = {
      id: cur.id || Utilities.getUuid(),
      title: String(task.title).trim(),
      description: task.description || '',
      source: cur.source || task.source || '手動追加',
      status: status,
      requester: task.requester || '',
      assignee: task.assignee || '',
      dueType: task.dueType || '期限',
      due: task.due || '',
      tag: task.tag || '',
      createdAt: cur.createdAt || now,
      completedAt: completedAt,
      updatedAt: now,
      formKey: cur.formKey || '',
      createdBy: cur.createdBy || whoAmI_().name,
      updatedBy: whoAmI_().name
    };
    var arr = HEADERS.map(function (h) { return out[h]; });
    if (row > 0) sh.getRange(row, 1, 1, HEADERS.length).setValues([arr]);
    else sh.appendRow(arr);
    return getData();
  } finally {
    lock.releaseLock();
  }
}

function moveTask(id, status) {
  var sh = ensureSheets_().tasks;
  var row = findRow_(sh, id);
  if (row < 0) throw new Error('タスクが見つかりません。');
  var v = sh.getRange(row, 1, 1, HEADERS.length).getValues()[0];
  var t = {};
  HEADERS.forEach(function (h, i) { t[h] = v[i]; });
  t.status = status;
  return saveTask(t);
}

function deleteTask(id) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var sh = ensureSheets_().tasks;
    var row = findRow_(sh, id);
    if (row > 0) {
      console.log('delete by ' + whoAmI_().email + ': ' + sh.getRange(row, 2).getValue());
      sh.deleteRow(row);
    }
    return getData();
  } finally {
    lock.releaseLock();
  }
}

/** Tasksシートを日時付きの別シートに複製 */
function backup() {
  var ss = ss_();
  var name = 'Backup_' + Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd_HHmmss');
  ensureSheets_().tasks.copyTo(ss).setName(name);
  return name;
}

/** フォーム回答シートから未取り込み分を Tasks に追加 */
function importResponses() {
  var cfg = getConfig_();
  var src = ss_().getSheetByName(cfg.FORM_SHEET_NAME);
  if (!src) throw new Error('フォーム回答シート「' + cfg.FORM_SHEET_NAME + '」が見つかりません（Configシートで設定）。');
  var vals = src.getDataRange().getValues();
  if (vals.length < 2) return { added: 0, data: getData() };
  var head = vals[0];
  var col = function (name) { return head.indexOf(name); };
  var cT = col(cfg.FORM_TITLE_COL), cD = col(cfg.FORM_DESC_COL),
      cR = col(cfg.FORM_REQUESTER_COL), cU = col(cfg.FORM_DUE_COL);
  if (cT < 0) throw new Error('見出し「' + cfg.FORM_TITLE_COL + '」が回答シートにありません。');
  var tasks = readTasks_();
  var seen = {};
  tasks.forEach(function (t) { if (t.formKey) seen[t.formKey] = true; });
  var sh = ensureSheets_().tasks, added = 0, now = new Date();
  for (var i = 1; i < vals.length; i++) {
    var r = vals[i];
    if (!r[cT]) continue;
    var key = 'row' + (i + 1) + '_' + fmtDate_(r[0], true);
    if (seen[key]) continue;
    var o = {
      id: Utilities.getUuid(), title: r[cT], description: cD >= 0 ? r[cD] : '',
      source: 'フォーム', status: '未分類', requester: cR >= 0 ? r[cR] : '',
      assignee: '', dueType: '希望', due: cU >= 0 ? fmtDate_(r[cU]) : '', tag: '',
      createdAt: now, completedAt: '', updatedAt: now, formKey: key,
      createdBy: 'フォーム', updatedBy: 'フォーム'
    };
    sh.appendRow(HEADERS.map(function (h) { return o[h]; }));
    added++;
  }
  return { added: added, data: getData() };
}

/** 任意：5分ごとの自動取り込みトリガーを作る（手動で1回実行） */
function installImportTrigger() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'importResponses') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('importResponses').timeBased().everyMinutes(5).create();
}
