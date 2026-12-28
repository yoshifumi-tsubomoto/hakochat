// ハコ日誌 配布用（2026/12/28 14:51:45 作成）。Copyright 坪本 吉史 / Apache License 2.0。直接編集せず、新しい版は貼り替えてください。
const SHEET = {
  CONFIG: '設定',
  MEMBERS: '部員',
  THEMES: 'テーマ',
  BELONG: '所属',
  DAYS: '活動日',
  LOG: '日誌',
  SYNCLOG: '同期ログ',
  PLAN: '全体予定',
  COMMENT: 'コメント',
  READ: '既読',
  MILESTONE: 'マイルストーン',
  TASK: 'タスク',
  TASKLOG: 'タスク履歴',
  TASKNOTIF: 'タスク知らせ',
  TASKTIME: 'タスク実績',
  HIDDEN: '非表示',
  AVAIL: '都合',
  TEAMPLAN: '班の予定',
};

const HEADERS = {
  [SHEET.CONFIG]: ['項目', '値', '説明'],

  [SHEET.MEMBERS]: ['部員ID', '区分', '学年', '組', '氏名', 'メール', '学校', '在籍', 'メモ', '土日'],

  [SHEET.THEMES]: ['テーマID', 'テーマ名', '状態', '表示順', '色', '開始日', '終了日', 'メモ', 'リーダー（正）', 'リーダー（副）'],
  [SHEET.BELONG]: ['氏名', 'テーマ名', 'メモ'],
  [SHEET.DAYS]: ['日付', '曜', '休日', '活動予定', '時間', '活動場所', '行事1', '行事2', '備考',
                 '自動判定', '手動設定', '活動', '出所', '同期日時'],
  [SHEET.LOG]: ['日付', '部員ID', 'テーマID', '予定', 'やったこと', '次回やること', '出欠', '持ち物',
                '更新者', '更新日時'],
  [SHEET.SYNCLOG]: ['実行日時', '読み込んだ月', '日数', '活動日数', '警告'],
  [SHEET.PLAN]: ['日付', '内容', '更新者', '更新日時'],
  [SHEET.COMMENT]: ['コメントID', '日付', '部員ID', '欄', '本文', '書いた人', '名前', '作成日時', '更新日時', '削除'],
  [SHEET.READ]: ['メール', 'スレッド', '既読日時'],
  [SHEET.MILESTONE]: ['ID', 'テーマID', '種類', '内容', '期限', '状態', '登録者', '登録日時', '更新日時', 'メモ'],
  [SHEET.TASK]: ['タスクID', 'テーマID', 'マイルストーンID', '内容', '完了の条件', '優先度', '担当', '確認中', 'やってみたい',
                 '見込み時間', '期限', '状態', '困っている', '作成者', '作成日時', '更新日時', '完了日時', '完了にした人', 'メモ', '残り時間', '元のタスク', '終わった分'],
  [SHEET.TASKLOG]: ['日時', 'メール', '名前', 'タスクID', '何をしたか', '前', '後'],

  [SHEET.HIDDEN]: ['メール', '種類', 'ID', '隠した日時'],

  [SHEET.AVAIL]: ['日付', '部員ID', '使える時間', 'メモ', '更新者', '更新日時'],

  [SHEET.TEAMPLAN]: ['日付', 'テーマID', '予定', '更新者', '更新日時'],
  [SHEET.TASKTIME]: ['日付', '部員ID', 'タスクID', '時間', 'メモ', '更新日時'],
  [SHEET.TASKNOTIF]: ['知らせID', '日時', '宛先', '種類', 'タスクID', '本文', '差出人', '既読日時'],
};

const DEFAULT_CONFIG = [
  ['予定表ID', '', '活動予定表（年間予定のシートがあるスプレッドシート）のファイルID'],
  ['予定シート名', '年間予定', '活動日の同期元。1日1行（月・日・曜・行事1・行事2・活動予定・時間・活動場所・備考）'],
  ['年度', new Date().getMonth() >= 3 ? new Date().getFullYear() : new Date().getFullYear() - 1, '4〜12月はこの年、1〜3月は翌年として日付を作る'],
  ['旧日誌ID', '', '（使う場合だけ）以前の日誌のファイルID。部員名簿の取り込みと「旧日誌を取り込む」に使う'],
  ['管理者メール', '', '教員として全員分を編集できるアカウント（カンマ区切り）。部員シートで区分=教員の人は書かなくてよい'],
  ['行事1の名前', '', '活動予定表の行事の列1の見出し（新しく作るとき・作り直すときに使う。空なら「学校行事」）'],
  ['行事2の名前', '', '活動予定表の行事の列2の見出し（空なら「（予備）」）'],
  ['平日の時間', 1, 'タスクの「使える時間」：平日の活動日1日あたりの時間'],
  ['休日の時間', 3, 'タスクの「使える時間」：土日・祝日の活動日1日あたりの時間（部員の「土日」が「なし」の人は0）'],
  ['担当を変えられる人', '全員', 'タスクの担当を変えられる人：「全員」（ほかの人を入れると本人に確認が届く）か「リーダーと先生」'],
];

const SEED_THEMES = [];

const THEME_STATES = ['進行中', '休止', '完了', '要確認'];

function onOpen() {
  const ss = SpreadsheetApp.getActive();
  ensureConfigDefaults_(ss);
  ensureHeaderColumns_(ss);
  const ui = SpreadsheetApp.getUi();
  const menu = ui.createMenu(APP_DEFAULT_NAME);
  if (!ss.getSheetByName(SHEET.CONFIG)) {

    menu.addItem('初期設定（最初にここから）', 'setupDatabase').addToUi();
    return;
  }
  const tools = ui.createMenu('活動予定表の作業')
    .addItem('月予定を保存（値だけの月シートを作る）', 'archiveMonthlyView')
    .addItem('月予定シートを作成', 'createMonthlyView')
    .addItem('月予定の色と文字を整える', 'fixMonthlyViewFormat');

  if (typeof buildAnnualFromMonthSheets === 'function') tools.addItem('年間予定を月別シートから作成（最初に1回）', 'buildAnnualFromMonthSheets');
  menu.addItem('活動日を今すぐ同期', 'syncActivityDays')
    .addItem('自動同期を1時間ごとにする', 'installHourlyTrigger')
    .addSeparator()
    .addSubMenu(tools)
    .addSeparator()
    .addItem('初期設定（名前・年度・活動予定表）', 'setupDatabase');
  if (typeof importOldJournal === 'function') menu.addItem('旧日誌を取り込む', 'importOldJournal');
  menu.addToUi();
}

function setupDatabase() {
  editorOnly_(); // 使ってよい人かを確かめる
  const ss = SpreadsheetApp.getActive();
  Object.keys(HEADERS).forEach(name => ensureSheet_(ss, name, HEADERS[name]));

  const blank = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (blank && blank.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(blank);

  ensureConfigDefaults_(ss);
  ensureHeaderColumns_(ss);
  importMembers_(ss);
  seedThemes_(ss);
  setValidations_(ss);
  ensureTimeZone_();
  ensureGuideSheet_(ss);
  openSetupWizard_();
}

function ensureSheet_(ss, name, headers) {
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#e8eef7');
    sh.setFrozenRows(1);
  }
  return sh;
}

function ensureHeaderColumns_(ss) {
  [SHEET.MEMBERS, SHEET.THEMES, SHEET.TASK].forEach(name => {
    const sh = ss.getSheetByName(name);
    if (!sh || sh.getLastColumn() === 0) return;
    const have = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
    HEADERS[name].filter(h => !have.includes(h)).forEach(h => {
      const col = sh.getLastColumn() + 1;
      sh.getRange(1, col).setValue(h).setFontWeight("bold").setBackground("#e8eef7");
      if (name === SHEET.MEMBERS && h === "土日") {
        sh.getRange(2, col, Math.max(sh.getMaxRows() - 1, 1), 1).setDataValidation(
          SpreadsheetApp.newDataValidation().requireValueInList(["あり", "なし"], true).setAllowInvalid(true).build());
        sh.getRange(1, col).setNote("「なし」にした部員（地域クラブに入っていない人など）は、土日・祝日の日ごとの画面に出ません。空は「あり」。");
      }
    });
  });
}

function ensureConfigDefaults_(ss) {
  const sh = ss.getSheetByName(SHEET.CONFIG);
  if (!sh) return; // 初期設定の前（新しいシート）は何もしない。メニューだけは出す
  const have = new Set(sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().map(r => String(r[0]).trim())
    : []);
  const missing = DEFAULT_CONFIG.filter(r => !have.has(r[0]));
  if (missing.length) sh.getRange(sh.getLastRow() + 1, 1, missing.length, 3).setValues(missing);
}

function getConfig_() {
  return memo_("config", getConfig0_);
}

function getConfig0_() {
  const values = sheetValues_(SHEET.CONFIG);
  const cfg = {};
  values.slice(1).forEach(r => { if (r[0]) cfg[String(r[0]).trim()] = r[1]; });
  return cfg;
}

function importMembers_(ss) {
  const sh = ss.getSheetByName(SHEET.MEMBERS);
  if (sh.getLastRow() > 1) return '部員：既存データがあるため取り込みませんでした';
  const oldId = String(getConfig_()['旧日誌ID'] || '').trim();
  if (!oldId) return '部員：「部員」シートに名簿を入力してください（部員ID・区分・学年・組・氏名・メール）';

  const src = SpreadsheetApp.openById(oldId).getSheetByName('氏名');
  if (!src) return '部員：旧日誌に「氏名」シートがないため取り込みませんでした';
  const rows = src.getDataRange().getValues().slice(1)
    .filter(r => String(r[2]).trim() !== '')
    .map((r, i) => {
      const grade = String(r[0]).trim();
      const isTeacher = grade.toUpperCase() === 'T';
      return [
        'M' + String(i + 1).padStart(3, '0'),
        isTeacher ? '教員' : '生徒',
        isTeacher ? '' : grade,
        r[1],
        normalizeName(r[2]),
        String(r[3]).trim(),
        '',
        true,
        '',
      ];
    });
  if (rows.length) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  sh.getRange(2, 8, Math.max(rows.length, 1), 1).insertCheckboxes();
  return `部員：${rows.length}名を取り込みました（在籍・学年を確認してください）`;
}

function seedThemes_(ss) {
  const sh = ss.getSheetByName(SHEET.THEMES);
  if (sh.getLastRow() > 1) return 'テーマ：既存データがあるため追加しませんでした';
  if (!SEED_THEMES.length) return 'テーマ：アプリの「テーマ」タブの「⚙ テーマを管理」から追加してください';
  const rows = SEED_THEMES.map((name, i) =>
    ['T' + String(i + 1).padStart(2, '0'), name, '要確認', i + 1, '', '', '', '旧日誌から仮登録']);
  sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows);
  return `テーマ：${rows.length}件を「要確認」で仮登録しました`;
}

function setValidations_(ss) {
  const members = ss.getSheetByName(SHEET.MEMBERS);
  const themes = ss.getSheetByName(SHEET.THEMES);
  const belong = ss.getSheetByName(SHEET.BELONG);
  const days = ss.getSheetByName(SHEET.DAYS);

  const wcol = members.getRange(1, 1, 1, members.getLastColumn()).getValues()[0].indexOf('土日') + 1;
  if (wcol > 0) members.getRange(2, wcol, Math.max(members.getMaxRows() - 1, 1), 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['あり', 'なし'], true).setAllowInvalid(true).build());
  themes.getRange('C2:C').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(THEME_STATES, true).build());
  belong.getRange('A2:A').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(members.getRange('E2:E'), true).build());
  belong.getRange('B2:B').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInRange(themes.getRange('B2:B'), true).build());
  days.getRange('K2:K').setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['あり', 'なし'], true).build());
}

function normalizeName(name) {
  return String(name).replace(/[\s　]+/g, ' ').trim();
}

function ensureTimeZone_() {
  const ss = SpreadsheetApp.getActive();
  const tz = Session.getScriptTimeZone();
  if (ss.getSpreadsheetTimeZone() === tz) return false;
  ss.setSpreadsheetTimeZone(tz);
  return true;
}

function showMessage_(msg) {
  try {
    SpreadsheetApp.getUi().alert(msg);
  } catch (e) {
    console.log(msg); // トリガー実行時はUIがない
  }
}

const WEEKDAYS = ['日', '月', '火', '水', '木', '金', '土'];
const ANNUAL_HEADERS = ['月', '日', '曜', '行事1', '行事2', '活動予定', '時間', '活動場所', '備  考'];

function syncActivityDays(quiet) {
  try {
    return syncActivityDays0_(quiet);
  } finally {
    sheetChanged_(SHEET.DAYS); // 表のキャッシュを捨てる
  }
}

function syncActivityDays0_(quiet) {
  const cfg = getConfig_();
  const nendo = Number(cfg['年度']);
  const scheduleId = String(cfg['予定表ID'] || '').trim();
  if (!scheduleId) {
    const msg = '活動予定表がまだ設定されていません。メニューの「ハコ日誌 → 初期設定」から設定してください。';
    if (quiet === true || quiet === 'auto') return msg;
    showMessage_(msg);
    return msg;
  }
  const src = SpreadsheetApp.openById(scheduleId);
  const holidays = readHolidays_(src);
  const tz = Session.getScriptTimeZone();
  const now = new Date();
  const sheetName = String(cfg['予定シート名'] || '年間予定');

  const annual = src.getSheetByName(sheetName);
  if (!annual) throw new Error(`活動予定表に「${sheetName}」シートがありません`);
  const { days, warnings } = readAnnualSchedule_(annual, nendo);

  const scheduled = new Map(); // 'yyyy-MM-dd' -> 行データ
  const months = new Set();
  days.forEach(d => {
    const key = Utilities.formatDate(d.date, tz, 'yyyy-MM-dd');
    if (scheduled.has(key)) warnings.push(`${d.month}/${d.day} が年間予定に2回あります（下の行を使用）`);
    const isHoliday = d.date.getDay() === 0 || d.date.getDay() === 6 || holidays.has(key);
    const judged = judgeActivity(d.plan, isHoliday);
    if (isHoliday && d.plan && !judged && !hasCross(d.plan)) {
      warnings.push(`${d.month}/${d.day} 休日の「${d.plan}」に〇△◎がないため活動なしと判定`);
    }
    months.add(d.month);
    scheduled.set(key, Object.assign({ isHoliday, judged }, d));
  });

  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.DAYS);
  if (ensureTimeZone_() && sh.getLastRow() > 1) {

    sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS[SHEET.DAYS].length).clearContent();
  }
  const existing = sh.getLastRow() > 1
    ? sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS[SHEET.DAYS].length).getValues()
    : [];
  const manual = new Map();
  const extraRows = [];
  const logDates = new Set(readLog_().map(r => r.date));
  existing.forEach(r => {
    if (!(r[0] instanceof Date)) return;
    const key = Utilities.formatDate(r[0], tz, 'yyyy-MM-dd');
    if (r[10]) manual.set(key, r[10]);

    if (!scheduled.has(key) && (r[10] || r[12] === '手動' || r[12] === '旧日誌' || logDates.has(key))) {
      extraRows.push([r[0], WEEKDAYS[r[0].getDay()], r[2], r[3], r[4], r[5], r[6], r[7], r[8],
                      r[9], r[10], null, r[12] || '手動', r[13]]);
    }
  });

  const rows = [];
  scheduled.forEach((v, key) => {
    rows.push([v.date, WEEKDAYS[v.date.getDay()], v.isHoliday, v.plan, v.time, v.place,
               v.demachi, v.shogawa, v.note, v.judged, manual.get(key) || '', null, '予定表', now]);
  });
  const all = rows.concat(extraRows).sort((a, b) => a[0] - b[0]);

  if (all.length) {
    all.forEach((r, i) => {
      const row = i + 2;
      r[11] = `=IF(K${row}="",J${row},K${row}="あり")`; // 手動設定があれば優先
    });
    sh.getRange(2, 1, all.length, all[0].length).setValues(all);
    sh.getRange(2, 1, all.length, 1).setNumberFormat('yyyy/mm/dd');
    sh.getRange(2, 14, all.length, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  }
  if (existing.length > all.length) {
    sh.getRange(all.length + 2, 1, existing.length - all.length, HEADERS[SHEET.DAYS].length).clearContent();
  }

  const activeCount = all.filter((r, i) => {
    const m = r[10];
    return m ? m === 'あり' : r[9] === true;
  }).length;

  const logSheet = SpreadsheetApp.getActive().getSheetByName(SHEET.SYNCLOG);
  const logRow = [now, Array.from(months).join(','), all.length, activeCount, warnings.join('\n')];
  let same = false;
  if (quiet === 'auto' && logSheet.getLastRow() > 1) {
    const last = logSheet.getRange(logSheet.getLastRow(), 1, 1, 5).getValues()[0];
    same = String(last[1]) === logRow[1] && Number(last[2]) === logRow[2] && Number(last[3]) === logRow[3]
      && String(last[4]) === logRow[4];
  }
  if (!same) logSheet.appendRow(logRow);

  const msg = `活動日：${sheetName}から${months.size}か月分（${all.length}日）を同期、うち活動日 ${activeCount}日`
    + (warnings.length ? `\n  ※確認が必要な日が${warnings.length}件あります（同期ログ参照）` : '');
  if (quiet === true || quiet === 'auto') return msg;
  showMessage_(msg);
  return msg;
}

function readAnnualSchedule_(sh, nendo) {
  const days = [];
  const warnings = [];
  if (sh.getLastRow() < 2) return { days, warnings };
  const range = sh.getRange(2, 1, sh.getLastRow() - 1, ANNUAL_HEADERS.length);
  const raw = range.getValues();
  const sheetTz = sh.getParent().getSpreadsheetTimeZone();
  range.getDisplayValues().forEach((r, i) => {
    if (!r[0] && !r[1]) return;

    const a = raw[i][0];
    const date = a instanceof Date
      ? keyToDate_(Utilities.formatDate(a, sheetTz, 'yyyy-MM-dd')) // セルに見えている日付で読む
      : makeDate_(nendo, Number(String(r[0]).trim()), Number(String(r[1]).trim()));
    const month = date ? date.getMonth() + 1 : r[0];
    const day = date ? date.getDate() : r[1];
    if (!date) { warnings.push(`年間予定 ${i + 2}行目：月「${r[0]}」日「${r[1]}」が日付として読めません`); return; }
    days.push({
      date, month, day,
      demachi: r[3], shogawa: r[4], plan: String(r[5]).trim(), time: r[6], place: r[7], note: r[8],
    });
  });
  return { days, warnings };
}

function makeDate_(nendo, month, day) {
  if (!Number.isInteger(month) || month < 1 || month > 12) return null;
  if (!Number.isInteger(day) || day < 1 || day > 31) return null;
  const year = month >= 4 ? nendo : nendo + 1;
  const date = new Date(year, month - 1, day);
  return date.getMonth() === month - 1 ? date : null; // 2/30 など
}

function keyToDate_(key) {
  const [y, m, d] = key.split('-').map(Number);
  return new Date(y, m - 1, d);
}

function dateForSheet_(key, ss) {
  return Utilities.parseDate(key, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
}

function judgeActivity(plan, isHoliday) {
  const p = String(plan || '').trim();
  if (hasCross(p)) return false;
  if (isHoliday) return /[〇○◯◎△]/.test(p);
  return true;
}

function hasCross(p) {
  return /[×✕✖╳xXｘＸ]/.test(p);
}

function readHolidays_(ss) {
  const set = new Set();
  const sh = ss.getSheetByName('祝日');
  if (!sh || sh.getLastRow() < 2) return set;
  const tz = ss.getSpreadsheetTimeZone(); // 祝日シートに見えている日付で読む
  sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues().forEach(([d]) => {
    if (d instanceof Date) set.add(Utilities.formatDate(d, tz, 'yyyy-MM-dd'));
  });
  return set;
}

const AUTO_SYNC_HANDLERS = ['syncActivityDaysAuto', 'syncActivityDaysNightly'];

function installHourlyTrigger() {
  editorOnly_(); // 使ってよい人かを確かめる
  installHourlyTrigger_();
  showMessage_('活動日を1時間ごとに自動同期するよう設定しました。\n年間予定を直すと、1時間以内にアプリに反映されます。急ぐときは「活動日を今すぐ同期」を使ってください。');
}

function installHourlyTrigger_() {
  ScriptApp.getProjectTriggers()
    .filter(t => AUTO_SYNC_HANDLERS.includes(t.getHandlerFunction()))
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('syncActivityDaysAuto').timeBased().everyHours(1).create();
}

function hasAutoSync_() {
  return ScriptApp.getProjectTriggers().some(t => AUTO_SYNC_HANDLERS.includes(t.getHandlerFunction()));
}

function syncActivityDaysAuto() {
  syncActivityDays('auto');

  try { syncChatAbsence_(); } catch (e) { Logger.log('ハコチャットの欠席連絡を読めませんでした：' + (e && e.message)); }

  try { warmCache_(); } catch (e) { Logger.log('表のキャッシュと日誌の目録を作れませんでした：' + (e && e.message)); }
}

function syncActivityDaysNightly() {
  syncActivityDays('auto');
}

function japaneseHolidays(year) {
  const pad = n => String(n).padStart(2, '0');
  const key = (m, d) => `${year}-${pad(m)}-${pad(d)}`;
  const nthMonday = (m, n) => {
    const first = new Date(year, m - 1, 1).getDay(); // 0=日
    const firstMon = 1 + ((8 - first) % 7);
    return firstMon + 7 * (n - 1);
  };
  const shunbun = Math.floor(20.8431 + 0.242194 * (year - 1980) - Math.floor((year - 1980) / 4));
  const shubun = Math.floor(23.2488 + 0.242194 * (year - 1980) - Math.floor((year - 1980) / 4));

  const map = new Map();
  const add = (m, d, name) => map.set(key(m, d), name);
  add(1, 1, '元日');
  add(1, nthMonday(1, 2), '成人の日');
  add(2, 11, '建国記念の日');
  add(2, 23, '天皇誕生日');
  add(3, shunbun, '春分の日');
  add(4, 29, '昭和の日');
  add(5, 3, '憲法記念日');
  add(5, 4, 'みどりの日');
  add(5, 5, 'こどもの日');
  add(7, nthMonday(7, 3), '海の日');
  add(8, 11, '山の日');
  add(9, nthMonday(9, 3), '敬老の日');
  add(9, shubun, '秋分の日');
  add(10, nthMonday(10, 2), 'スポーツの日');
  add(11, 3, '文化の日');
  add(11, 23, '勤労感謝の日');

  const dayKey = d => `${d.getFullYear()}-${pad(d.getMonth() + 1)}-${pad(d.getDate())}`;
  const base = new Map(map);
  for (let d = new Date(year, 0, 2); d.getFullYear() === year; d.setDate(d.getDate() + 1)) {
    const prev = new Date(d); prev.setDate(d.getDate() - 1);
    const next = new Date(d); next.setDate(d.getDate() + 1);
    if (!base.has(dayKey(d)) && d.getDay() !== 0 && base.has(dayKey(prev)) && base.has(dayKey(next))) {
      map.set(dayKey(d), '国民の休日');
    }
  }

  Array.from(base.keys()).forEach(k => {
    const [y, m, dd] = k.split('-').map(Number);
    const d = new Date(y, m - 1, dd);
    if (d.getDay() !== 0) return;
    const s = new Date(d);
    do { s.setDate(s.getDate() + 1); } while (map.has(dayKey(s)));
    if (s.getFullYear() === year) map.set(dayKey(s), '振替休日');
  });

  return Array.from(map.entries()).map(([k, name]) => ({ key: k, name })).sort((a, b) => (a.key < b.key ? -1 : 1));
}

function fiscalYearHolidays(nendo) {
  return japaneseHolidays(nendo).filter(h => h.key >= `${nendo}-04-01`)
    .concat(japaneseHolidays(nendo + 1).filter(h => h.key <= `${nendo + 1}-03-31`));
}

const MONTHLY_VIEW = '月予定';
const HOLIDAY_SHEET = '祝日';
const MONTH_FIRST_ROW = 4; // 月予定のデータ開始行
const MONTH_ROWS = 31;     // 4〜34行目（35行目より下は「お知らせ」欄）

function scheduleBook_() {
  const id = String(getConfig_()['予定表ID'] || '').trim();
  if (!id) throw new Error('活動予定表がまだ設定されていません。メニューの「初期設定」から設定してください。');
  return SpreadsheetApp.openById(id);
}

function confirm_(msg) {
  const ui = SpreadsheetApp.getUi();
  return ui.alert(msg, ui.ButtonSet.OK_CANCEL) === ui.Button.OK;
}

function eventNames_(cfg) {
  return [String(cfg['行事1の名前'] || '').trim() || '学校行事', String(cfg['行事2の名前'] || '').trim() || '（予備）'];
}

function annualHeaders_(cfg) {
  const h = ANNUAL_HEADERS.slice();
  const [e1, e2] = eventNames_(cfg);
  h[3] = e1;
  h[4] = e2;
  return h;
}

function createScheduleBook_(opts) {
  const cfg = getConfig_();
  const nendo = Number(opts.nendo || cfg['年度']);
  const name = opts.name || `${opts.orgName ? opts.orgName + ' ' : ''}活動予定表（${nendo}年度）`;
  const ss = SpreadsheetApp.create(name);
  ss.setSpreadsheetTimeZone(Session.getScriptTimeZone());

  buildHolidaySheet_(ss, nendo);
  const annual = buildAnnualSheet_(ss, nendo, cfg);
  buildMonthlySheet_(ss, annual.getName(), opts.orgName || '', cfg);

  const blank = ss.getSheetByName('シート1') || ss.getSheetByName('Sheet1');
  if (blank && ss.getSheets().length > 1) ss.deleteSheet(blank);
  ss.setActiveSheet(annual);
  ss.moveActiveSheet(1);

  if (opts.folderId) DriveApp.getFileById(ss.getId()).moveTo(DriveApp.getFolderById(opts.folderId));
  return ss;
}

function buildHolidaySheet_(ss, nendo) {
  const sh = ss.getSheetByName(HOLIDAY_SHEET) || ss.insertSheet(HOLIDAY_SHEET);
  const rows = fiscalYearHolidays(nendo).map(h => [dateForSheet_(h.key, ss), h.name]);
  sh.getRange(1, 1, 1, 2).setValues([['日付', '内容']]).setFontWeight('bold').setBackground('#e8eef7');
  if (rows.length) {
    sh.getRange(2, 1, rows.length, 2).setValues(rows);
    sh.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy/mm/dd');
  }
  sh.setFrozenRows(1);
  sh.setColumnWidth(1, 110);
  sh.setColumnWidth(2, 160);
  return sh;
}

function buildAnnualSheet_(ss, nendo, cfg) {
  const sheetName = String(cfg['予定シート名'] || '年間予定');
  const sh = ss.getSheetByName(sheetName) || ss.insertSheet(sheetName);
  const tz = Session.getScriptTimeZone();
  const dates = [];
  for (let d = new Date(nendo, 3, 1); d <= new Date(nendo + 1, 2, 31); d.setDate(d.getDate() + 1)) {
    dates.push([dateForSheet_(Utilities.formatDate(d, tz, 'yyyy-MM-dd'), ss)]);
  }
  const n = dates.length;
  sh.getRange(1, 1, 1, ANNUAL_HEADERS.length).setValues([annualHeaders_(cfg)]);
  sh.getRange(2, 1, n, 1).setValues(dates);
  sh.getRange(2, 2, n, 2).setFormulas(dates.map((_, i) => [`=A${i + 2}`, `=A${i + 2}`]));
  sh.getRange(2, 4, n, 6).setNumberFormat('@'); // 「8:30」などを時刻にしない
  formatAnnualSheet_(sh, n);
  return sh;
}

function formatAnnualSheet_(sh, n) {
  const all = sh.getRange(1, 1, n + 1, ANNUAL_HEADERS.length);
  const body = sh.getRange(2, 1, n, ANNUAL_HEADERS.length);

  all.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID)
    .setVerticalAlignment('middle').setFontWeight('normal');
  sh.setRowHeights(1, n + 1, 34);
  sh.getRange(1, 1, 1, ANNUAL_HEADERS.length).setHorizontalAlignment('center');

  sh.getRange(2, 1, n, 1).setNumberFormat('m').setHorizontalAlignment('center');
  sh.getRange(2, 2, n, 1).setNumberFormat('d').setHorizontalAlignment('center');
  sh.getRange(2, 3, n, 1).setNumberFormat('ddd').setHorizontalAlignment('center');
  sh.getRange(2, 4, n, 2).setHorizontalAlignment('left');   // 行事1・行事2
  sh.getRange(2, 6, n, 2).setHorizontalAlignment('center'); // 活動予定・時間
  sh.getRange(2, 8, n, 2).setHorizontalAlignment('left');   // 活動場所・備考

  [36, 33, 33, 140, 140, 80, 110, 150, 160].forEach((w, i) => sh.setColumnWidth(i + 1, w));
  sh.setFrozenRows(1);
  sh.setFrozenColumns(3);

  const green = '#b7e1cd';
  const rule = f => SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied(f)
    .setBackground(green).setRanges([body]).build();
  sh.setConditionalFormatRules([
    rule(`=COUNTIF(INDIRECT("${HOLIDAY_SHEET}!A:A"),$A2)>0`),
    rule('=WEEKDAY($A2)=1'),
    rule('=WEEKDAY($A2)=7'),
  ]);
}

function buildMonthlySheet_(ss, annualName, orgName, cfg) {
  const sh = ss.getSheetByName(MONTHLY_VIEW) || ss.insertSheet(MONTHLY_VIEW);
  const [e1, e2] = eventNames_(cfg);
  const last = MONTH_FIRST_ROW + MONTH_ROWS - 1;

  sh.getRange('A1:G1').merge().setValue(`${orgName ? orgName + ' ' : ''}活動予定表`).setFontSize(22).setFontWeight('bold')
    .setHorizontalAlignment('center').setVerticalAlignment('middle');
  sh.getRange('L1:M1').merge().setFormula('=TODAY()').setNumberFormat('yyyy/mm/dd').setHorizontalAlignment('right');
  sh.getRange('N1').setValue('現在');
  sh.getRange('A2:E2').merge().setValue('休日：○午前、△午後、◎全日、×なし').setFontSize(10)
    .setHorizontalAlignment('center').setVerticalAlignment('bottom');
  const tz = Session.getScriptTimeZone();
  const firstKey = Utilities.formatDate(new Date(), tz, 'yyyy-MM-01');
  sh.getRange('F2').setValue(dateForSheet_(firstKey, ss)).setNumberFormat('m"月"').setFontSize(28).setHorizontalAlignment('center');
  sh.getRange('J2:K2').merge().setFontSize(20).setHorizontalAlignment('center');
  sh.getRange('L2:N2').merge().setValue('月の予定').setVerticalAlignment('bottom');

  sh.getRange('A3:H3').setValues([['日', '曜', e1, e2, '活動予定', '時間', '活動場所', '備  考']]);
  sh.getRange('J3:N3').setValues([['日', '曜', e1, e2, '活動']]);
  [sh.getRange('A3:H3'), sh.getRange('J3:N3')].forEach(r => r.setFontWeight('bold').setHorizontalAlignment('center'));

  sh.getRange('A4').setFormula('=F2');
  sh.getRange('B4').setFormula('=A4');
  sh.getRange('J4').setFormula('=J2');
  sh.getRange('K4').setFormula('=J4');
  sh.getRange(MONTH_FIRST_ROW, 2, MONTH_ROWS - 1 + 1, 1).setFormulas(
    Array.from({ length: MONTH_ROWS }, (_, i) => [`=A${MONTH_FIRST_ROW + i}`]));
  sh.getRange(MONTH_FIRST_ROW, 11, MONTH_ROWS, 1).setFormulas(
    Array.from({ length: MONTH_ROWS }, (_, i) => [`=J${MONTH_FIRST_ROW + i}`]));
  [1, 10].forEach(c => sh.getRange(MONTH_FIRST_ROW, c, MONTH_ROWS, 1).setNumberFormat('d').setHorizontalAlignment('center'));
  [2, 11].forEach(c => sh.getRange(MONTH_FIRST_ROW, c, MONTH_ROWS, 1).setNumberFormat('ddd').setHorizontalAlignment('center'));
  sh.getRange(MONTH_FIRST_ROW, 5, MONTH_ROWS, 2).setHorizontalAlignment('center');
  sh.getRange(MONTH_FIRST_ROW, 14, MONTH_ROWS, 1).setHorizontalAlignment('center');

  [sh.getRange(3, 1, MONTH_ROWS + 1, 8), sh.getRange(3, 10, MONTH_ROWS + 1, 5)].forEach(r =>
    r.setBorder(true, true, true, true, true, true, '#000000', SpreadsheetApp.BorderStyle.SOLID).setVerticalAlignment('middle'));
  sh.setRowHeights(MONTH_FIRST_ROW, MONTH_ROWS, 30);
  [40, 36, 140, 140, 80, 110, 130, 160, 16, 40, 36, 120, 120, 60].forEach((w, i) => sh.setColumnWidth(i + 1, w));

  sh.getRange(last + 2, 1, 4, 14).merge().setValue('<お知らせ>').setVerticalAlignment('top').setWrap(true);

  setMonthlyFormulas_(sh, annualName);
  applyMonthlyViewFormat_(sh);
  return sh;
}

function setMonthlyFormulas_(sh, annualName) {
  const rows = MONTH_ROWS;
  const last = MONTH_FIRST_ROW + rows - 1;

  [sh.getRange(MONTH_FIRST_ROW, 3, rows, 6), sh.getRange(MONTH_FIRST_ROW, 12, rows, 3)].forEach(r => {
    r.breakApart().clearContent();
  });

  const dateFormulas = (col, firstCell) => Array.from({ length: rows - 1 }, (_, i) => {
    const prev = `${col}${MONTH_FIRST_ROW + i}`;
    return [`=IF(${prev}="","",IF(MONTH(${prev}+1)=MONTH(${firstCell}),${prev}+1,""))`];
  });
  sh.getRange(MONTH_FIRST_ROW + 1, 1, rows - 1, 1).setFormulas(dateFormulas('A', '$F$2'));
  sh.getRange(MONTH_FIRST_ROW + 1, 10, rows - 1, 1).setFormulas(dateFormulas('J', '$J$2'));

  const q = `'${annualName.replace(/'/g, "''")}'`;

  const lookup = (dateCol, firstCell, cols) => {
    const d = `$${dateCol}$4:$${dateCol}$${last}`;
    return `=ARRAYFORMULA(IF(IFERROR(MONTH(${d})<>MONTH(${firstCell}), TRUE), "", `
      + `IFERROR(VLOOKUP(${d}, ${q}!$A$2:$I, {${cols}}, FALSE)&"", "")))`;
  };
  sh.getRange('C4').setFormula(lookup('A', '$F$2', '4,5,6,7,8,9')); // 行事1・行事2・活動予定・時間・活動場所・備考
  sh.getRange('L4').setFormula(lookup('J', '$J$2', '4,5,6'));       // 行事1・行事2・活動
  sh.getRange('J2').setFormula('=EDATE($F$2,1)').setNumberFormat('m'); // 翌月は F2 から自動で
}

function createMonthlyView() {
  editorOnly_(); // 使ってよい人かを確かめる
  const cfg = getConfig_();
  const sheetName = String(cfg['予定シート名'] || '年間予定');
  const src = scheduleBook_();

  let sh = src.getSheetByName(MONTHLY_VIEW);
  if (!sh) {
    const template = src.getSheets().find(s => /^\d{1,2}月$/.test(s.getName().trim()));
    if (!template) {
      buildMonthlySheet_(src, sheetName, String(getAppSettings_().orgName || ''), cfg);
      showMessage_(`「${MONTHLY_VIEW}」シートを作りました。\nF2（月の欄）に月初めの日（例：2026/11/1）を入れると、その月と翌月の中身に切り替わります。`);
      return;
    }
    sh = template.copyTo(src).setName(MONTHLY_VIEW);
  }
  if (!(sh.getRange('F2').getValue() instanceof Date) || !String(sh.getRange('A4').getFormula()).startsWith('=')) {
    showMessage_('「月予定」の形が想定と違います（F2に月初めの日、A4に「=F2」の数式がある形を想定しています）。');
    return;
  }
  if (!confirm_(`「${MONTHLY_VIEW}」の行事〜備考（C〜H列）と、翌月の行事〜活動（L〜N列）を、`
    + `「${sheetName}」から自動で表示する数式に置き換えます。いま入っている値は消えます。\n`
    + 'あわせて、日付の列（A列・J列）を月末で止まる数式にします。よろしいですか？')) return;

  setMonthlyFormulas_(sh, sheetName);
  applyMonthlyViewFormat_(sh); // 色は固定をやめて日付に合わせる

  showMessage_(`「${MONTHLY_VIEW}」を設定しました。\n`
    + 'F2（月の欄）に月初めの日（例：2026/11/1）を入れると、その月と翌月の中身に切り替わります。');
}

function fixMonthlyViewFormat() {
  editorOnly_(); // 使ってよい人かを確かめる
  const view = scheduleBook_().getSheetByName(MONTHLY_VIEW);
  if (!view) { showMessage_(`「${MONTHLY_VIEW}」シートがありません。先に「月予定シートを作成」を実行してください。`); return; }
  applyMonthlyViewFormat_(view);
  showMessage_(`「${MONTHLY_VIEW}」の色と文字を整えました。\n土日・祝日（祝日シート）の行が、日付に合わせて自動で青くなります。`);
}

function applyMonthlyViewFormat_(sh) {
  const first = MONTH_FIRST_ROW;
  const rows = MONTH_ROWS;
  const blue = '#c9daf8';
  const left = sh.getRange(first, 1, rows, 8);   // A〜H
  const right = sh.getRange(first, 10, rows, 5); // J〜N
  [left, right].forEach(r => r.setBackground(null));

  [sh.getRange(first, 3, rows, 2), sh.getRange(first, 8, rows, 1), sh.getRange(first, 12, rows, 2)].forEach(r => {
    r.setFontSize(9).setWrap(true);
  });

  const rule = (range, col) => SpreadsheetApp.newConditionalFormatRule()
    .whenFormulaSatisfied(`=AND($${col}${first}<>"",OR(WEEKDAY($${col}${first})=1,WEEKDAY($${col}${first})=7,COUNTIF(INDIRECT("${HOLIDAY_SHEET}!A:A"),$${col}${first})>0))`)
    .setBackground(blue).setRanges([range]).build();

  const ours = [left.getA1Notation(), right.getA1Notation()];
  const others = sh.getConditionalFormatRules().filter(r => !r.getRanges().some(g => ours.includes(g.getA1Notation())));
  sh.setConditionalFormatRules(others.concat([rule(left, 'A'), rule(right, 'J')]));
}

function archiveMonthlyView() {
  editorOnly_(); // 使ってよい人かを確かめる
  const src = scheduleBook_();
  const view = src.getSheetByName(MONTHLY_VIEW);
  if (!view) { showMessage_(`「${MONTHLY_VIEW}」シートがありません。先に「月予定シートを作成」を実行してください。`); return; }
  const first = view.getRange('F2').getValue();
  if (!(first instanceof Date)) { showMessage_('月予定の F2 に、月初めの日（例：2026/11/1）を入れてください。'); return; }

  const base = `${Utilities.formatDate(first, src.getSpreadsheetTimeZone(), 'M')}月`;
  let name = base;
  for (let n = 2; src.getSheetByName(name); n++) name = `${base}_${n}`;

  const copy = view.copyTo(src).setName(name);
  const range = copy.getDataRange();
  range.copyTo(range, SpreadsheetApp.CopyPasteType.PASTE_VALUES, false);

  src.setActiveSheet(copy);
  src.moveActiveSheet(view.getIndex() + 1);
  showMessage_(`「${name}」として保存しました（値だけなので、年間予定を直しても変わりません）。`
    + (name !== base ? `\n同じ名前の「${base}」がすでにあったため、「${name}」にしました。` : ''));
}

function setConfigValue_(key, value) {
  try {
    return setConfigValue_0_(key, value);
  } finally {
    sheetChanged_(SHEET.CONFIG); // 表のキャッシュを捨てる
  }
}

function setConfigValue_0_(key, value) {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.CONFIG);
  const last = sh.getLastRow();
  const keys = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().map(r => String(r[0]).trim()) : [];
  const i = keys.indexOf(key);
  if (i >= 0) sh.getRange(i + 2, 2).setValue(value);
  else sh.getRange(last + 1, 1, 1, 2).setValues([[key, value]]);
}

function driveIdFrom_(s) {
  const t = String(s || '').trim();
  if (!t) return '';
  const m = t.match(/\/(?:folders|d)\/([\w-]{20,})/) || t.match(/[?&]id=([\w-]{20,})/) || t.match(/^([\w-]{20,})$/);
  return m ? m[1] : '';
}

function openSetupWizard_() {
  const html = HtmlService.createHtmlOutput(SETUP_HTML).setWidth(560).setHeight(640);
  SpreadsheetApp.getUi().showModalDialog(html, '初期設定');
}

function setupWizardInfo() {
  editorOnly_(); // 使ってよい人かを確かめる
  const cfg = getConfig_();
  const app = getAppSettings_();
  const [e1, e2] = eventNames_(cfg);
  const id = String(cfg['予定表ID'] || '').trim();
  let scheduleName = '';
  if (id) {
    try { scheduleName = SpreadsheetApp.openById(id).getName(); } catch (e) { scheduleName = '（開けません）'; }
  }
  return {
    appName: app.appName === APP_DEFAULT_NAME ? '' : app.appName,
    orgName: app.orgName,
    nendo: Number(cfg['年度']) || '',
    event1: cfg['行事1の名前'] ? e1 : '',
    event2: cfg['行事2の名前'] ? e2 : '',
    admin: String(cfg['管理者メール'] || '') || Session.getEffectiveUser().getEmail(),
    scheduleId: id,
    scheduleName,
    aiConsult: app.aiConsult,
  };
}

function setupWizardSave(p) {
  editorOnly_(); // 使ってよい人かを確かめる
  const clean = v => String(v == null ? '' : v).replace(/[\s　]+/g, ' ').trim();
  const nendo = Number(p.nendo);
  if (!Number.isInteger(nendo) || nendo < 2000 || nendo > 2100) throw new Error('年度は西暦の4けたで入れてください（例：2026）。');

  const props = PropertiesService.getScriptProperties();
  const appName = clean(p.appName).slice(0, 30);
  const orgName = clean(p.orgName).slice(0, 40);
  if (appName && appName !== APP_DEFAULT_NAME) props.setProperty('APP_NAME', appName); else props.deleteProperty('APP_NAME');
  if (orgName) props.setProperty('ORG_NAME', orgName); else props.deleteProperty('ORG_NAME');
  if (p.aiConsult) props.setProperty('AI_CONSULT', 'on'); else props.deleteProperty('AI_CONSULT');

  setConfigValue_('年度', nendo);
  setConfigValue_('行事1の名前', clean(p.event1).slice(0, 20));
  setConfigValue_('行事2の名前', clean(p.event2).slice(0, 20));
  setConfigValue_('管理者メール', clean(p.admin).replace(/\s*,\s*/g, ','));

  const msgs = [];
  let scheduleUrl = '';
  if (p.scheduleMode === 'new') {
    const folderId = driveIdFrom_(p.folder);
    if (p.folder && !folderId) throw new Error('フォルダのURLが読み取れません。フォルダを開いたときのアドレスを貼ってください（空欄ならマイドライブに作ります）。');
    const ss = createScheduleBook_({ nendo, orgName, folderId });
    setConfigValue_('予定表ID', ss.getId());
    scheduleUrl = ss.getUrl();
    msgs.push(`活動予定表「${ss.getName()}」を作りました${folderId ? '' : '（マイドライブ。部員と見るフォルダへ移してください）'}。`);
  } else if (p.scheduleMode === 'existing') {
    const id = driveIdFrom_(p.schedule);
    if (!id) throw new Error('活動予定表のURLが読み取れません。スプレッドシートを開いたときのアドレスを貼ってください。');
    let ss;
    try { ss = SpreadsheetApp.openById(id); } catch (e) { throw new Error('活動予定表が開けません。URLと、このアカウントで開けるかを確かめてください。'); }
    const cfg = getConfig_();
    const annualName = String(cfg['予定シート名'] || '年間予定');
    const added = [];
    if (!ss.getSheetByName(HOLIDAY_SHEET)) { buildHolidaySheet_(ss, nendo); added.push(HOLIDAY_SHEET); }
    if (!ss.getSheetByName(annualName)) { buildAnnualSheet_(ss, nendo, cfg); added.push(annualName); }
    if (!ss.getSheetByName(MONTHLY_VIEW)) { buildMonthlySheet_(ss, annualName, orgName, cfg); added.push(MONTHLY_VIEW); }
    setConfigValue_('予定表ID', id);
    scheduleUrl = ss.getUrl();
    msgs.push(`活動予定表「${ss.getName()}」をつなぎました${added.length ? `（${added.join('・')} シートを足しました）` : ''}。`);
  } else {
    const id = String(getConfig_()['予定表ID'] || '').trim();
    if (id) scheduleUrl = `https://docs.google.com/spreadsheets/d/${id}/edit`;
  }

  if (String(getConfig_()['予定表ID'] || '').trim()) {
    try { msgs.push(syncActivityDays(true)); } catch (e) { msgs.push('最初の同期でエラー：' + e.message); }
    try { installHourlyTrigger_(); msgs.push('活動日を1時間ごとに自動で同期します。'); } catch (e) { msgs.push('自動同期の設定でエラー：' + e.message); }
  } else {
    msgs.push('活動予定表がまだないので、同期はしていません。');
  }
  CacheService.getScriptCache().remove(SAFETY_CACHE_KEY_()); // 安全の確認をやり直す
  return { messages: msgs, scheduleUrl };
}

const SETUP_HTML = `<!DOCTYPE html><html><head><base target="_blank"><style>
body{font-family:"Noto Sans JP","Yu Gothic UI",sans-serif;font-size:14px;color:#1f2430;margin:0;padding:4px 6px}
h3{font-size:14px;margin:14px 0 4px;color:#2f6fdb}
[hidden]{display:none!important}
label{display:block;margin:6px 0;font-size:13px;color:#555}
input[type=text],input[type=number]{width:100%;box-sizing:border-box;border:1px solid #ccd;border-radius:6px;padding:6px 8px;font:inherit;color:#1f2430}
.row{display:flex;gap:8px}.row>label{flex:1}
.hint{font-size:12px;color:#6b7280;margin:2px 0}
.mode label{display:flex;gap:6px;align-items:flex-start;color:#1f2430}
.sub{margin-left:24px}
.err{color:#c0392b;min-height:1em}
.ok{background:#e8f5ee;border:1px solid #b6dcc6;border-radius:8px;padding:10px;margin-top:8px}
.place{background:#fff7e0;border:1px solid #ecd9a0;border-radius:8px;padding:8px 10px;margin:4px 0 6px;font-size:13px}.place ul{margin:4px 0 0;padding-left:18px}.place li{margin:2px 0}
button{font:inherit;border:0;background:#2f6fdb;color:#fff;border-radius:8px;padding:8px 18px;cursor:pointer}
button:disabled{opacity:.5}
</style></head><body>
<div id="form">
<div class="place"><b>ファイルの置き場所</b><ul>
<li><b>このファイル（DB）</b>：先生のマイドライブか、<b>先生だけがメンバーの共有ドライブ</b>に置きます。名簿・記録・出欠が入るので、<b>生徒と共有しないでください</b>（生徒がメンバーの共有ドライブにも置かない）。</li>
<li><b>活動予定表</b>：部員も見るので、部員と使うフォルダ（部の共有ドライブなど）に置きます（下の4で選びます）。</li>
</ul></div>
<h3>1. 名前</h3>
<div class="row"><label>アプリ名<input type="text" id="appName" maxlength="30" placeholder="ハコ日誌"></label>
<label>団体名（部活動名など）<input type="text" id="orgName" maxlength="40" placeholder="例：科学部"></label></div>
<h3>2. 年度と行事の列</h3>
<div class="row"><label>年度（4月はじまり）<input type="number" id="nendo" min="2000" max="2100"></label>
<label>行事の列1の名前<input type="text" id="event1" maxlength="20" placeholder="学校行事"></label>
<label>行事の列2の名前<input type="text" id="event2" maxlength="20" placeholder="（予備）"></label></div>
<p class="hint">活動予定表に「行事」の列が2つあります。2校で使うときは学校名、1校なら「学校行事」と「（予備）」のままで構いません。</p>
<h3>3. 管理者（先生）のメール</h3>
<label><input type="text" id="admin" placeholder="例：sensei@example.ed.jp"></label>
<p class="hint">全員分を編集できる先生です。複数ならカンマ（,）で区切ります。部員シートで区分を「教員」にした人も先生になります。</p>
<h3>4. 活動予定表（年間予定・祝日・月予定）</h3>
<div class="mode">
<label id="keepRow"><input type="radio" name="mode" value="keep"><span>今のまま使う：<b id="schName"></b></span></label>
<label><input type="radio" name="mode" value="new"><span>新しく作る</span></label>
<div class="sub"><input type="text" id="folder" placeholder="置くフォルダのURL（空欄ならマイドライブ）"><p class="hint">部員が見られるフォルダ（部の共有ドライブなど）がおすすめです。予定には個人情報を書かないでください。</p></div>
<label><input type="radio" name="mode" value="existing"><span>今ある活動予定表を使う</span></label>
<div class="sub"><input type="text" id="schedule" placeholder="活動予定表のURL"><p class="hint">「年間予定」「祝日」「月予定」のシートがなければ足します。</p></div>
</div>
<h3>5. 🤖 AI に相談（タスクの分け方）</h3>
<label class="mode" style="display:flex;gap:6px;color:#1f2430"><input type="checkbox" id="aiConsult"><span>使う</span></label>
<p class="hint">タスクの画面で、締切までのタスクの分け方を、学校で使ってよい AI（Gemini など）に聞く相談文を作ります。相談文には<b>日誌の本文</b>（最近3週間。名前は「部員A」などに置き換え、メール・出欠は入れない）が入り、使う人がコピーして AI に貼ります。<b>学校や市が、外部の AI に日誌の内容を渡してよいと決めているときだけ</b>入れてください。あとから「🎨 アプリの表示」でも変えられます。</p>
<p class="err" id="err"></p>
<button id="save">保存して準備する</button>
</div>
<div id="done" hidden></div>
<script>
const $=id=>document.getElementById(id);
google.script.run.withSuccessHandler(i=>{
 $('appName').value=i.appName;$('orgName').value=i.orgName;$('nendo').value=i.nendo;
 $('event1').value=i.event1;$('event2').value=i.event2;$('admin').value=i.admin;
 $('aiConsult').checked=!!i.aiConsult;
 if(i.scheduleId){$('schName').textContent=i.scheduleName;document.querySelector('[value=keep]').checked=true;}
 else{$('keepRow').hidden=true;document.querySelector('[value=new]').checked=true;}
}).setupWizardInfo();
$('save').onclick=()=>{
 const mode=(document.querySelector('[name=mode]:checked')||{}).value;
 if(mode==='existing'&&!$('schedule').value.trim()){$('err').textContent='活動予定表のURLを入れてください';return;}
 $('err').textContent='';$('save').disabled=true;$('save').textContent='準備しています…（1分ほどかかることがあります）';
 google.script.run.withSuccessHandler(r=>{
  $('form').hidden=true;const d=$('done');d.hidden=false;
  d.innerHTML='<div class="ok"><b>準備ができました</b><ul></ul></div><h3>このあとすること</h3><ol>'
   +'<li>置き場所を確かめる：このファイル（DB）は先生だけの場所（生徒と共有しない）、活動予定表は部員も見られるフォルダ</li>'
   +'<li>「部員」シートに名簿を入れる（部員ID・区分・学年・組・氏名・メール・在籍はチェックボックス）</li>'
   +'<li>拡張機能 → Apps Script → デプロイ → 新しいデプロイ → ウェブアプリ（自分として実行・学校の全員）</li>'
   +'<li>アプリを開き、「テーマ」タブの「⚙ テーマを管理」でテーマ（班）を作る</li></ol>';
  const ul=d.querySelector('ul');r.messages.forEach(m=>{const li=document.createElement('li');li.textContent=m;ul.appendChild(li);});
  if(r.scheduleUrl){const a=document.createElement('a');a.href=r.scheduleUrl;a.textContent='活動予定表を開く';d.appendChild(a);}
 }).withFailureHandler(e=>{$('save').disabled=false;$('save').textContent='保存して準備する';$('err').textContent=e.message||e;})
 .setupWizardSave({appName:$('appName').value,orgName:$('orgName').value,nendo:$('nendo').value,event1:$('event1').value,
  event2:$('event2').value,admin:$('admin').value,scheduleMode:mode,folder:$('folder').value,schedule:$('schedule').value,aiConsult:$('aiConsult').checked});
};
</script></body></html>`;

const GUIDE_SHEET = 'はじめに';
const GUIDE_URL = 'https://yoshifumi-tsubomoto.github.io/hakochat/hakonisshi/';

function ensureGuideSheet_(ss) {
  if (ss.getSheetByName(GUIDE_SHEET)) return;
  const sh = ss.insertSheet(GUIDE_SHEET, 0);
  const rows = [
    ['', APP_DEFAULT_NAME + ' はじめに'],
    ['', ''],
    ['', '■ ファイルの置き場所（いちばん大切です）'],
    ['', 'このファイル（DB）：先生のマイドライブか、先生だけがメンバーの共有ドライブに置く。名簿・記録・出欠が入るので、生徒と共有しない。生徒がメンバーの共有ドライブにも置かない（生徒が記録やプログラムを書き換えられてしまうため）。'],
    ['', '活動予定表：部員も見るので、部員と使うフォルダ（部の共有ドライブなど）に置くか、部員に「閲覧者」で共有する。予定には個人情報を書かない。'],
    ['', '置き場所に問題があると、アプリの先生の画面に「⚠ 確認してください」と出ます（直すと消えます）。'],
    ['', ''],
    ['', '■ 導入の手順（済んだらチェック）'],
    [false, 'メニュー「' + APP_DEFAULT_NAME + ' → 初期設定」で、名前・年度・管理者・活動予定表を設定する'],
    [false, '上の「ファイルの置き場所」のとおりに、このファイルと活動予定表を置く'],
    [false, '「部員」シートに名簿を入れる（部員ID・区分（生徒／教員）・学年・組・氏名・メール（学校のアカウント）・在籍（チェックボックス））'],
    [false, '拡張機能 → Apps Script → デプロイ → 新しいデプロイ → ウェブアプリ（次のユーザーとして実行：自分、アクセスできるユーザー：学校のドメイン内の全員）'],
    [false, 'アプリを開き、「テーマ」タブの「⚙ テーマを管理」でテーマ（班）を作る'],
    [false, 'アプリの URL を部員に配る。部員は最初に「所属テーマ」で自分の班を選ぶ'],
    ['', ''],
    ['', '■ ふだんのこと'],
    ['', '活動日は活動予定表の「年間予定」から1時間ごとに読み込みます。急ぐときはメニュー「' + APP_DEFAULT_NAME + ' → 活動日を今すぐ同期」。'],
    ['', '部員やテーマを直すときは、アプリの「テーマ」タブか、このファイルの「部員」「テーマ」「所属」シート。ほかのシートは手で直さない。'],
    ['', '手引き・新しい版：' + GUIDE_URL],
  ];
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  rows.forEach((r, i) => { if (r[0] === false) sh.getRange(i + 1, 1).insertCheckboxes(); });
  sh.setColumnWidth(1, 32).setColumnWidth(2, 900);
  sh.getRange(1, 2, rows.length, 1).setWrap(true).setVerticalAlignment('top');
  sh.getRange(1, 2).setFontSize(14).setFontWeight('bold');
  rows.forEach((r, i) => { if (/^■/.test(r[1])) sh.getRange(i + 1, 2).setFontWeight('bold').setBackground('#e8eef7'); });
  sh.getRange(4, 2).setBackground('#fff4e0');
  sh.setHiddenGridlines(true);
}

const SAFETY_TTL_SEC = 6 * 60 * 60;

function SAFETY_CACHE_KEY_() {
  return 'safety:' + SpreadsheetApp.getActive().getId();
}

function recheckSafety() {
  adminOnly_(); // 使ってよい人かを確かめる
  if (!me_().isTeacher) throw new Error('先生だけが使えます。');
  CacheService.getScriptCache().remove(SAFETY_CACHE_KEY_());
  return safetyWarnings_();
}

function safetyWarnings_() {
  const cache = CacheService.getScriptCache();
  const hit = cache.get(SAFETY_CACHE_KEY_());
  if (hit) return JSON.parse(hit);
  const list = checkSafety_();
  cache.put(SAFETY_CACHE_KEY_(), JSON.stringify(list), SAFETY_TTL_SEC);
  return list;
}

function checkSafety_() {
  const out = [];
  const cfg = getConfig_();
  const members = readTable_(SHEET.MEMBERS).filter(m => m['部員ID']);
  const lower = s => String(s || '').trim().toLowerCase();
  const students = new Set(members.filter(m => !isStaff_(m)).map(m => lower(m['メール'])).filter(Boolean));
  const teachers = new Set(members.filter(m => m['区分'] === '教員').map(m => lower(m['メール'])).filter(Boolean));
  String(cfg['管理者メール'] || '').split(/[,\s]+/).map(lower).filter(Boolean).forEach(e => teachers.add(e));
  teachers.add(lower(Session.getEffectiveUser().getEmail()));

  try {
    const file = DriveApp.getFileById(SpreadsheetApp.getActive().getId());
    const access = file.getSharingAccess();
    if (access !== DriveApp.Access.PRIVATE) {
      const what = access === DriveApp.Access.DOMAIN || access === DriveApp.Access.DOMAIN_WITH_LINK ? '学校（組織）の全員' : 'リンクを知っている人';
      out.push(`ハコ日誌DB（このアプリのデータ）が「${what}」に公開されています。共有の設定を「制限付き」にしてください。`);
    }
    const shared = file.getEditors().concat(file.getViewers()).map(u => lower(u.getEmail())).filter(Boolean);
    const owner = file.getOwner();
    if (owner) teachers.add(lower(owner.getEmail()));
    const stu = shared.filter(e => students.has(e));
    const others = shared.filter(e => !students.has(e) && !teachers.has(e));
    if (stu.length) {
      out.push(`ハコ日誌DB（このアプリのデータ）を生徒 ${stu.length}人と共有しています。生徒が記録を直接見たり書き換えたりできます。先生だけの場所（マイドライブか、先生だけの共有ドライブ）に置いてください。`);
    }
    if (others.length) {
      out.push(`ハコ日誌DB を先生以外の ${others.length}人と共有しています（${others.slice(0, 3).join('、')}${others.length > 3 ? ' ほか' : ''}）。先生だけにしてください（先生なら、部員シートで区分を「教員」にするか、設定の管理者メールに入れると、この表示は消えます）。`);
    }
  } catch (e) {

  }

  const id = String(cfg['予定表ID'] || '').trim();
  if (!id) {
    out.push('活動予定表がまだ設定されていません。ハコ日誌DB のメニュー「ハコ日誌 → 初期設定」から設定してください。');
  } else {
    try {
      const ss = SpreadsheetApp.openById(id);
      const name = String(cfg['予定シート名'] || '年間予定');
      if (!ss.getSheetByName(name)) out.push(`活動予定表に「${name}」シートがありません。初期設定で「今ある活動予定表を使う」を選び直すと足せます。`);
    } catch (e) {
      out.push('活動予定表が開けません（消された、作り直されてIDが変わった、などが考えられます）。ハコ日誌DB のメニュー「ハコ日誌 → 初期設定」で選び直してください。');
    }
    try {

      const f = DriveApp.getFileById(id);
      const owner = f.getOwner();
      if (owner && f.getSharingAccess() === DriveApp.Access.PRIVATE &&
          !f.getEditors().concat(f.getViewers()).some(u => lower(u.getEmail()) !== lower(owner.getEmail()))) {
        out.push('活動予定表を部員が開けません（先生だけのファイルになっています）。部員と使うフォルダ（部の共有ドライブなど）へ移すか、部員に「閲覧者」で共有してください。');
      }
    } catch (e) { /* 確かめられないときは出さない */ }
    try {
      if (!hasAutoSync_()) out.push('活動日の自動同期が設定されていません。ハコ日誌DB のメニュー「ハコ日誌 → 自動同期を1時間ごとにする」を実行してください。');
    } catch (e) { /* 確かめられないときは出さない */ }
  }
  return out;
}

const TZ = 'Asia/Tokyo';
const LOG_FIELDS = { themeId: 3, plan: 4, done: 5, next: 6, attend: 7, items: 8 }; // 日誌シートの列番号
const ATTEND_OPTIONS = ['出席', '欠席', '遅刻', '早退'];

const APP_ICON_URL = 'https://yoshifumi-tsubomoto.github.io/hakochat/hakonisshi/icon.png';

function doGet(e) {
  const t0 = Date.now();
  const t = HtmlService.createTemplateFromFile('index');
  let boot = '', old = false, show = false;

  const auth = loginInfo_();
  try {
    const p = (e && e.parameter) || {};
    AUTH_TOKEN_ = String(p.t || '');
    CALLER_ = null;
    GATE_OK_ = false;
    const email = callerEmail_();
    if (CALLER_.method === 'token') auth.token = AUTH_TOKEN_;
    if (!email) auth.needLogin = true;
    if (CALLER_.error) auth.error = CALLER_.error;
    old = p.perf === 'old';
    show = old || p.perf === 'show'; // ?perf=show：先生でなくても「⏱」を出す（開発版で部員として確かめるとき）
    if (!old) {
      const b = getBootstrap({ date: (!p.view || p.view === 'day') ? String(p.date || '') : '' });
      boot = JSON.stringify(b).replace(/</g, '\\u003c');
    }
  } catch (err) {
    const msg = String((err && err.message) || err);
    if (/^LOGIN:/.test(msg)) { auth.needLogin = true; auth.error = msg.slice(6); } else console.error('doGet bootstrap: ' + msg);
    boot = '';
  }
  t.bootJson = boot;

  t.perfJson = JSON.stringify({ start: t0, prep: Date.now() - t0, end: 'DOGET_END_MARK', old, show, auth }).replace(/</g, '\\u003c');
  const out = t.evaluate();
  out.setContent(out.getContent().replace('"DOGET_END_MARK"', String(Date.now())));
  try { out.setFaviconUrl(APP_ICON_URL); } catch (e) { /* アイコンがなくても開ける */ }
  return out
    .setTitle(getAppSettings_().appName)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

let PERF_ = null;
let MEMO_ = null;

function perfStart_(api, old) {
  if (PERF_) return false; // すでに計っている（getBootstrap の中の getDay など）
  PERF_ = { api, t0: Date.now(), last: Date.now(), reads: {}, calls: 0, rows: 0 };
  MEMO_ = old ? null : {}; // old：直す前と同じく、メモを使わない
  return true;
}

function perfRead_(name, rows) {
  if (!PERF_) return;

  const now = Date.now();
  const r = PERF_.reads[name] = PERF_.reads[name] || { rows: 0, ms: 0 };
  r.rows += rows;
  r.ms += now - PERF_.last;
  PERF_.last = now;
  PERF_.calls++;
  PERF_.rows += rows;
}

function perfEnd_(own, result) {
  if (!own || !PERF_) return result;
  const p = PERF_;
  PERF_ = null;
  MEMO_ = null;
  let bytes = 0;
  try { bytes = JSON.stringify(result).length; } catch (e) { bytes = -1; }
  const end = Date.now();
  const out = { api: p.api, ms: end - p.t0, end, rows: p.rows, calls: p.calls, bytes, reads: p.reads }; // end：サーバーの時計（画面の時計とのずれを見積もる）
  console.log('perf ' + JSON.stringify(out));
  if (result && typeof result === 'object' && !Array.isArray(result)) result._perf = out;
  return result;
}

function measured_(api, fn, old) {
  const own = perfStart_(api, old);
  try {
    const res = fn();
    if (own) tblFlush_();
    return perfEnd_(own, res);
  } finally {
    if (own) { PERF_ = null; MEMO_ = null; }
  }
}

function memo_(key, fn) {
  if (!MEMO_) return fn();
  if (!(key in MEMO_)) MEMO_[key] = fn();
  return MEMO_[key];
}

function include(name) {
  return HtmlService.createHtmlOutputFromFile(name).getContent();
}

const DKEY_MEMO_ = {};
function dkey_(d) {
  const t = d.getTime();
  return DKEY_MEMO_[t] || (DKEY_MEMO_[t] = Utilities.formatDate(d, TZ, 'yyyy-MM-dd'));
}

function parseKey_(key) {
  if (!/^\d{4}-\d{2}-\d{2}$/.test(key)) throw new Error('日付の形式が正しくありません');
  const [y, m, d] = key.split('-').map(Number);
  return new Date(y, m - 1, d);
}

function readTable_(name) {
  return memo_('table:' + name, () => {
    const values = sheetValues_(name);
    const headers = values[0];
    return values.slice(1).map(r => {
      const o = {};
      headers.forEach((h, i) => { o[h] = r[i]; });
      return o;
    });
  });
}

let MDHM_FAST_ = null;
function mdhm_(d) {
  if (MDHM_FAST_ === null) MDHM_FAST_ = Session.getScriptTimeZone() === TZ;
  if (!MDHM_FAST_) return Utilities.formatDate(d, TZ, 'M/d HH:mm');
  const p = n => (n < 10 ? '0' : '') + n;
  return (d.getMonth() + 1) + '/' + d.getDate() + ' ' + p(d.getHours()) + ':' + p(d.getMinutes());
}

function dkeyCached_(d) {
  return d instanceof Date ? dkey_(d) : '';
}

function logRow_(r, row) {
  return {
    row,
    date: dkeyCached_(r[0]),
    memberId: String(r[1]),
    themeId: String(r[2]),
    plan: String(r[3]),
    done: String(r[4]),
    next: String(r[5]),
    attend: String(r[6]),
    items: String(r[7]),
    updatedBy: String(r[8]),
    updatedAt: r[9] instanceof Date ? mdhm_(r[9]) : '',
  };
}

function readLog_() {
  return memo_('log', () => {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.LOG);
    if (sh.getLastRow() < 2) return [];
    const values = sh.getRange(2, 1, sh.getLastRow() - 1, HEADERS[SHEET.LOG].length).getValues();
    perfRead_(SHEET.LOG, values.length);
    return values.map((r, i) => logRow_(r, i + 2))
      .filter(r => r.date && r.memberId)
      .map(markSlot_());
  });
}

const TBL_PREFIX_ = 'tv1:';
const TBL_TTL_ = 2 * 60 * 60; // 毎時の同期で読み直して置き直す（warmCache_）ので、ふだんは切れない
const TBL_MAX_ = 900000; // これより大きい表はキャッシュしない
const TBL_SHEETS_ = () => [SHEET.CONFIG, SHEET.MEMBERS, SHEET.THEMES, SHEET.BELONG, SHEET.DAYS, SHEET.PLAN, SHEET.COMMENT,
  SHEET.READ, SHEET.MILESTONE, SHEET.TASK, SHEET.TASKLOG, SHEET.TASKNOTIF, SHEET.TASKTIME, SHEET.HIDDEN, SHEET.AVAIL, SHEET.TEAMPLAN];

function sheetValues_(name) {
  if (!MEMO_) return readSheetValues_(name);
  const key = 'vals:' + name;
  if (key in MEMO_) return MEMO_[key];
  if (!MEMO_.tbl) MEMO_.tbl = tblLoadAll_();
  let v = null;
  const s = MEMO_.tbl[name];
  if (s) {
    try { v = JSON.parse(s, (k, x) => (x && typeof x === 'object' && x.$d !== undefined ? new Date(x.$d) : x)); } catch (e) { v = null; }
    if (v) perfRead_(name + '(キャッシュ)', 0);
  }
  if (!v) {
    v = readSheetValues_(name);
    if (v && TBL_SHEETS_().includes(name)) (MEMO_.tblPut = MEMO_.tblPut || {})[name] = v;
  }
  MEMO_[key] = v;
  return v;
}

function sheetRows_(name, width) {
  const v = sheetValues_(name);
  if (!v || v.length < 2) return [];
  return v.slice(1).map(r => {
    if (r.length >= width) return r.length === width ? r : r.slice(0, width);
    return r.concat(new Array(width - r.length).fill(''));
  });
}

function readSheetValues_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) return null;
  const v = sh.getDataRange().getValues();
  perfRead_(name, v.length);
  return v;
}

function tblLoadAll_() {
  const out = {};
  try {
    const c = CacheService.getScriptCache();
    const heads = c.getAll(TBL_SHEETS_().map(n => TBL_PREFIX_ + n));
    const keys = [];
    Object.keys(heads).forEach(k => { for (let i = 0; i < Number(heads[k]); i++) keys.push(k + '.' + i); });
    const parts = keys.length ? c.getAll(keys) : {};
    Object.keys(heads).forEach(k => {
      let s = '';
      for (let i = 0; i < Number(heads[k]); i++) {
        if (parts[k + '.' + i] == null) return;
        s += parts[k + '.' + i];
      }
      out[k.slice(TBL_PREFIX_.length)] = s;
    });
  } catch (e) { /* キャッシュが使えなければシートから読む */ }
  return out;
}

function tblFlush_() {
  if (!MEMO_ || !MEMO_.tblPut) return;
  const map = {};
  Object.keys(MEMO_.tblPut).forEach(name => {
    const s = JSON.stringify(MEMO_.tblPut[name].map(r => r.map(x => (x instanceof Date ? { $d: x.getTime() } : x))));
    if (s.length > TBL_MAX_) return;
    const size = 90000, n = Math.ceil(s.length / size) || 1;
    map[TBL_PREFIX_ + name] = String(n);
    for (let i = 0; i < n; i++) map[TBL_PREFIX_ + name + '.' + i] = s.slice(i * size, (i + 1) * size);
  });
  MEMO_.tblPut = null;
  try { if (Object.keys(map).length) CacheService.getScriptCache().putAll(map, TBL_TTL_); } catch (e) { /* 置けなくてもよい */ }
}

function warmCache_() {
  measured_('warmCache', () => {
    MEMO_.tbl = {}; // キャッシュは使わず、シートから読む
    TBL_SHEETS_().forEach(n => sheetValues_(n));
    logIndex_(true);
    return {};
  });
}

function sheetChanged_(...names) {
  try {
    const list = names.length ? names : TBL_SHEETS_();
    CacheService.getScriptCache().removeAll(list.map(n => TBL_PREFIX_ + n));
  } catch (e) { /* 10分で切れる */ }
}

function onEdit(e) {
  try {
    const name = e && e.range ? e.range.getSheet().getName() : '';
    if (name && name !== SHEET.LOG) sheetChanged_(name);
  } catch (err) { /* 10分で切れる */ }
}

const LOGIDX_KEY_ = 'logIdx1';

function logIndex_(rebuild) {
  if (!rebuild && MEMO_ && MEMO_.logIdx) return MEMO_.logIdx;
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.LOG);
  const last = sh.getLastRow();
  let idx = rebuild ? null : cacheGetJson_(LOGIDX_KEY_);
  if (!idx || !idx.d || last < idx.n) idx = { n: 1, d: {} };
  if (last > idx.n) {
    const vals = sh.getRange(idx.n + 1, 1, last - idx.n, 1).getValues();
    perfRead_(SHEET.LOG + '(日付の列)', vals.length);
    vals.forEach((r, i) => {
      const k = dkeyCached_(r[0]);
      if (!k) return;
      const row = idx.n + 1 + i;
      const runs = idx.d[k] || (idx.d[k] = []);
      const lr = runs[runs.length - 1];
      if (lr && lr[1] === row - 1) lr[1] = row; else runs.push([row, row]);
    });
    idx.n = last;
    cachePutJson_(LOGIDX_KEY_, idx, 6 * 60 * 60);
  }
  if (MEMO_) MEMO_.logIdx = idx;
  return idx;
}

function rebuildLogIndex_() {
  logIndex_(true);
}

function readLogDates_(dates, full, retried) {
  const idx = logIndex_(!!retried);
  const want = new Set(dates);
  const runs = [];
  dates.forEach(k => (idx.d[k] || []).forEach(r => runs.push(r)));
  if (!runs.length) return [];
  runs.sort((a, b) => a[0] - b[0]);

  let blocks = [];
  runs.forEach(r => {
    const b = blocks[blocks.length - 1];
    if (b && r[0] - b[1] <= 60) b[1] = Math.max(b[1], r[1]); else blocks.push([r[0], r[1]]);
  });
  if (blocks.length > 8) blocks = [[blocks[0][0], blocks[blocks.length - 1][1]]];
  const expected = runs.reduce((s, r) => s + r[1] - r[0] + 1, 0);
  const width = full ? HEADERS[SHEET.LOG].length : 7;
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.LOG);
  const out = [];
  let found = 0;
  blocks.forEach(([a, b]) => {
    if (a > idx.n) return;
    const vals = sh.getRange(a, 1, Math.min(b, idx.n) - a + 1, width).getValues();
    perfRead_(SHEET.LOG + (full ? '(その日)' : '(その日・細い列)'), vals.length);
    vals.forEach((r, i) => {
      const k = dkeyCached_(r[0]);
      if (!want.has(k)) return;
      found++;
      if (!String(r[1])) return;
      if (full) out.push(logRow_(r, a + i));
      else out.push({ row: a + i, date: k, memberId: String(r[1]), themeId: String(r[2]), plan: String(r[3]), done: String(r[4]), next: String(r[5]), attend: String(r[6]) });
    });
  });
  if (found !== expected && !retried) return readLogDates_(dates, full, true); // 目録が古い → 作り直して読み直す
  return out.sort((x, y) => x.row - y.row);
}

function logDates_() {
  return Object.keys(logIndex_().d).sort();
}

function cachePutJson_(key, obj, sec) {
  const s = JSON.stringify(obj);
  const size = 90000;
  const n = Math.ceil(s.length / size) || 1;
  const map = { [key]: String(n) };
  for (let i = 0; i < n; i++) map[key + '.' + i] = s.slice(i * size, (i + 1) * size);
  try { CacheService.getScriptCache().putAll(map, sec); } catch (e) { /* 置けなくても、次に作り直すだけ */ }
}

function cacheGetJson_(key) {
  try {
    const c = CacheService.getScriptCache();
    const n = Number(c.get(key));
    if (!n) return null;
    const keys = [];
    for (let i = 0; i < n; i++) keys.push(key + '.' + i);
    const got = c.getAll(keys);
    let s = '';
    for (let i = 0; i < n; i++) {
      if (got[key + '.' + i] == null) return null;
      s += got[key + '.' + i];
    }
    return JSON.parse(s);
  } catch (e) {
    return null;
  }
}

function markSlot_() {
  const seen = new Set();
  return r => {
    const k = r.date + '|' + r.memberId;
    r.slot = seen.has(k) ? (r.themeId || 'row' + r.row) : '';
    seen.add(k);
    return r;
  };
}

function weekendOn_(v) {
  if (v === false) return false;
  return !/^(なし|無|×|✕|✖|x|no|false|0|平日のみ|いいえ)$/i.test(String(v == null ? "" : v).trim());
}

function isEnrolled_(v) {
  if (v === true) return true;
  return /^(✓|✔|☑|〇|○|◯|true|1|在籍|はい)$/i.test(String(v == null ? '' : v).trim());
}

const STAFF_KINDS_ = ['教員', '指導者'];
function isStaff_(m) { return STAFF_KINDS_.includes(String(m['区分'] || '').trim()); }

let AUTH_TOKEN_ = '';  // この呼び出しで画面が送ってきたトークン
let CALLER_ = null;    // { email, method: 'auto'|'token'|'none', error }
let GATE_OK_ = false;

function callerEmail_() {
  if (CALLER_) return CALLER_.email;
  let email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  let method = email ? 'auto' : 'none';
  let error = '';
  if (!email && AUTH_TOKEN_) {
    const r = verifyToken_(AUTH_TOKEN_);
    if (r.email) { email = String(r.email).toLowerCase(); method = 'token'; } else error = r.error;
  }
  CALLER_ = { email, method, error };
  return email;
}

function verifyToken_(token) {
  const secret = PropertiesService.getScriptProperties().getProperty('SHARED_SECRET');
  if (!secret) return { error: '学校の外からのログインは、まだ使えるようになっていません（先生にお知らせください）。' };
  const parts = String(token).split('.');
  if (parts.length !== 2) return { error: 'ログイン情報の形式が正しくありません。もう一度ログインしてください。' };
  const sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(parts[0], secret));
  if (sig !== parts[1]) return { error: 'ログイン情報を確かめられませんでした。もう一度ログインしてください。' };
  let payload;
  try {
    payload = JSON.parse(Utilities.newBlob(Utilities.base64DecodeWebSafe(parts[0])).getDataAsString('UTF-8'));
  } catch (e) {
    return { error: 'ログイン情報を読み取れません。もう一度ログインしてください。' };
  }
  if (!payload.email || !(payload.exp * 1000 > Date.now())) return { error: 'ログインの期限が切れました。もう一度ログインしてください。' };
  return { email: payload.email };
}

function gate_() {
  if (GATE_OK_) return;
  const email = callerEmail_();
  if (!email) throw new Error('LOGIN:' + (CALLER_.error || 'ログインしてください。学校の外のアカウントの方は「ログイン」から開いてください。'));
  if (CALLER_.method === 'token') {
    const m = readTable_(SHEET.MEMBERS).find(x => String(x['メール'] || '').trim().toLowerCase() === email);
    if (!m) throw new Error('LOGIN:このアカウント（' + email + '）は、部員・指導者の名簿にありません。先生にお知らせください。');
  }
  GATE_OK_ = true;
}

function adminOnly_() {
  gate_();
  const me = me_();
  if (!me.isTeacher || me.isCoach) throw new Error('この操作は先生だけができます。');
}

function editorOnly_() {
  const email = (Session.getActiveUser().getEmail() || '').toLowerCase();
  const owner = (Session.getEffectiveUser().getEmail() || '').toLowerCase();
  if (email && email === owner) return;
  if (email) {
    const cfg = getConfig_();
    const admins = String(cfg['管理者メール'] || '').toLowerCase().split(/[,\s]+/).filter(Boolean);
    const m = readTable_(SHEET.MEMBERS).find(x => String(x['メール'] || '').trim().toLowerCase() === email);
    if (admins.includes(email) || (m && String(m['区分']).trim() === '教員')) return;
  }
  throw new Error('この操作は、先生がスプレッドシートのメニューから行います。');
}

function apiFns_() {
  return {
    addComment, addTaskDrafts, addTaskTime, aiJournal, deleteComment,
    deleteMilestone, deleteTask, editComment, getBootstrap, getDay,
    getHistory, getTaskHistory, getTimeline, hideMilestone, importSchedule,
    markReadMany, markRead, markTaskNotifsRead, previewRetire, previewScheduleImport,
    recheckSafety, respondTask, retireList, retireMembers, saveAnnualDay,
    saveAppSettings, saveAvail, saveDayPlan, saveField, saveMemberThemes,
    saveMilestone, saveScheduleOrder, saveScheduleTeams, saveScheduleWidths, saveTask,
    saveTeamPlan, saveTheme, setMilestoneState, setTaskRemaining, setTaskState,
    setTaskStuck, splitTask, unsplitTask, wantTask, loginSettings, loginSecret, saveLoginUrl,
  };
}

function api(fn, token, args) {
  AUTH_TOKEN_ = String(token || '');
  CALLER_ = null;
  GATE_OK_ = false;
  const f = Object.prototype.hasOwnProperty.call(apiFns_(), fn) ? apiFns_()[fn] : null;
  if (typeof f !== 'function') throw new Error('使えない呼び出しです：' + fn);
  return f.apply(null, Array.isArray(args) ? args : []);
}

function currentUser_(members, cfg) {

  const email = callerEmail_();
  const admins = String(cfg['管理者メール'] || '').toLowerCase().split(/[,\s]+/).filter(Boolean);
  const m = email ? members.find(x => String(x['メール']).trim().toLowerCase() === email) : null;
  const kind = m ? String(m['区分'] || '').trim() : '';
  const admin = !!email && (admins.includes(email) || kind === '教員');
  return {
    email,
    memberId: m && !isStaff_(m) ? String(m['部員ID']) : '',
    name: m ? normalizeName(m['氏名']) : '',

    isTeacher: admin || (!!email && kind === '指導者'),
    isCoach: !admin && kind === '指導者',
  };
}

function getBootstrap(opt) {
  gate_(); // 使ってよい人かを確かめる
  opt = opt || {};
  return measured_('getBootstrap', () => bootstrap_(opt), opt.old);
}

function bootstrap_(opt) {
  ensureTimeZone_();
  const cfg = getConfig_();
  const allMembers = readTable_(SHEET.MEMBERS).filter(m => m['部員ID'] && m['氏名']);
  const students = allMembers.filter(m => !isStaff_(m) && isEnrolled_(m['在籍']));

  const themes = listThemes_();

  const memberThemes = readBelongMap_(students, themes);

  const today = dkey_(new Date());
  const logDates = opt.old ? null : logDates_();
  const logRows = opt.old ? readLog_() : logDates.map(date => ({ date }));
  const calendar = calendarDays_(); // 活動のない日も含めた全部の日（班の予定表）
  const days = bootDays_(logRows, calendar);
  const absentRows = opt.old ? logRows : readLogDates_(logDates.filter(d => d >= today), false);

  const names = {};
  allMembers.filter(m => !isStaff_(m)).forEach(m => { names[String(m['部員ID'])] = normalizeName(m['氏名']); });

  const me = currentUser_(allMembers, cfg);
  let warnings = [];
  if (me.isTeacher && !me.isCoach) { // 安全の確認は先生だけ（指導者には出さない）
    try { warnings = safetyWarnings_(); } catch (e) { warnings = []; }
  }
  return {
    me,
    warnings, // 先生だけ：安全の確認の結果
    links: {
      schedule: scheduleLink_(cfg),                                // 年間予定：全員に出す
      db: me.isTeacher && !me.isCoach ? SpreadsheetApp.getActive().getUrl() : '', // ハコ日誌DB：先生だけ（生徒には送らない）
    },
    members: students.map(m => ({ id: String(m['部員ID']), name: normalizeName(m['氏名']),
                                  grade: String(m['学年']), weekend: weekendOn_(m['土日']) })),
    names,
    milestones: getMilestones_(),
    hiddenMs: myHiddenMs_(me.email), // 自分の画面だけから隠した締切・目標
    tasks: getTasks_(),
    taskNotifs: taskNotifs_(me.email),
    avail: availView_(me),          // 都合（使える時間の例外）
    availHours: availHours_(cfg),   // 活動日1日あたりの使える時間（平日・休日）
    absent: futureAbsent_(absentRows), // これからの日の欠席
    taskAssignAll: String(cfg['担当を変えられる人'] || '全員').trim() !== 'リーダーと先生', // タスクの担当をだれでも変えられるか
    appSettings: me.isTeacher && !me.isCoach ? Object.assign(getAppSettings_(), teacherAppSettings_()) : getAppSettings_(),
    appUrl: ScriptApp.getService().getUrl() || '', // 「この日のリンク」用（CHATなどに貼る）
    themes,
    memberThemes,
    days,
    calendar,
    teamPlans: teamPlansView_(),            // 班の予定（その日にすること）
    scheduleTeams: myScheduleTeams_(me.email), // 班の予定表に並べる班（null＝まだ選んでいない）
    scheduleWidths: myScheduleWidths_(me.email), // 班の予定表の列の幅
    scheduleOrder: myScheduleOrder_(me.email),   // 班の予定表のチップの並び（null＝テーマの表示順）
    eventNames: eventNames_(cfg),           // 行事の列の名前（行事1・行事2）
    today: dkey_(new Date()),
    attendOptions: ATTEND_OPTIONS,
    firstDay: opt.old ? null : firstDay_(days, opt.date), // 最初に開く日の中身（画面がもう1回読みに行かなくてよいように）
  };
}

function firstDay_(days, key) {
  try {
    if (!days.length) return null;
    if (!/^d{4}-d{2}-d{2}$/.test(String(key || ''))) key = dkey_(new Date());
    let d = days.find(x => x.date === key);
    if (!d) {
      const past = days.filter(x => x.date < key);
      d = past.length ? past[past.length - 1] : days[0];
    }
    return getDay(d.date, { lite: true });
  } catch (e) {
    return null; // 画面の側で読み直す
  }
}

function bootDays_(logRows, calendar) {
  const logDates = new Set((logRows || readLog_()).map(r => r.date));
  return (calendar || calendarDays_()).filter(d => d.active || logDates.has(d.date));
}

function scheduleLink_(cfg) {
  const id = String(cfg['予定表ID'] || '').trim();
  if (!id) return '';
  const cache = CacheService.getScriptCache();
  const key = 'scheduleLink:' + id + ':' + dkey_(new Date());
  const hit = cache.get(key);
  if (hit) return hit;

  let link = `https://docs.google.com/spreadsheets/d/${id}/edit`;
  try {
    const ss = SpreadsheetApp.openById(id);
    const sh = ss.getSheetByName(String(cfg['予定シート名'] || '年間予定'));
    if (sh) {
      link += `#gid=${sh.getSheetId()}`; // 年間予定のシートを直接開く
      const row = todayRowOfAnnual_(sh, ss.getSpreadsheetTimeZone());
      if (row) link += `&range=D${row}`; // 今日の行（行事1の欄）を選んだ状態で開く
    }
    cache.put(key, link, 3 * 60 * 60);
  } catch (e) {

  }
  return link;
}

function todayRowOfAnnual_(sh, tz) {
  if (sh.getLastRow() < 2) return 0;
  const today = Utilities.formatDate(new Date(), tz, 'yyyy-MM-dd');
  const dates = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
  for (let i = 0; i < dates.length; i++) {
    const d = dates[i][0];
    if (d instanceof Date && Utilities.formatDate(d, tz, 'yyyy-MM-dd') >= today) return i + 2;
  }
  return 0;
}

const PREV_NEXT_DAYS = 40;

function getDay(dateKey, opt) {
  gate_(); // 使ってよい人かを確かめる
  opt = opt || {};
  return measured_('getDay', () => getDay_(dateKey, opt), opt.old);
}

function getDay_(dateKey, opt) {
  parseKey_(dateKey);

  const rows = opt.old ? readLog_() : readLogDates_(logDates_().filter(d => d < dateKey).slice(-PREV_NEXT_DAYS), false);

  const prevNext = {};
  rows.forEach(r => {
    if (r.date >= dateKey || !r.next.trim()) return;
    const k = r.memberId + '|' + r.themeId;
    const cur = prevNext[k];
    if (!cur || cur.date < r.date) prevNext[k] = { date: r.date, text: r.next };
  });
  const plan = readDayPlans_().get(dateKey);
  const me = me_();
  const cm = commentsFor_(c => c.date === dateKey, me);
  const out = {
    date: dateKey,
    entries: (opt.old ? rows.filter(r => r.date === dateKey) : readLogDates_([dateKey], true).map(markSlot_())).map(stripRow_),
    prevNext,
    dayPlan: plan ? plan.text : '',
    comments: cm.comments,
    notifs: cm.notifs,
  };
  if (!opt.lite || opt.old) {
    out.tasks = getTasks_();                 // 30秒ごとの読み込みで、タスクと知らせも新しくする
    out.taskNotifs = taskNotifs_(me.email);
    out.teamPlans = teamPlansView_();       // 班の予定もほかの人が書き換えるので一緒に新しくする
  }
  return out;
}

function readDayPlans_() {
  const map = new Map();
  const vals = sheetRows_(SHEET.PLAN, 2);
  if (!vals.length) return map;
  vals.forEach((r, i) => {
    if (r[0] instanceof Date) map.set(dkey_(r[0]), { row: i + 2, text: String(r[1]) });
  });
  return map;
}

function readBelongMap_(members, themes) {
  members = members || readTable_(SHEET.MEMBERS).filter(m => m['部員ID'] && m['氏名']);
  themes = themes || readTable_(SHEET.THEMES).filter(t => t['テーマID'] && t['テーマ名'])
    .map(t => ({ id: String(t['テーマID']), name: String(t['テーマ名']) }));
  const idByName = new Map(members.map(m => [normalizeName(m['氏名']), String(m['部員ID'])]));
  const themeIdByName = new Map(themes.map(t => [t.name.trim(), t.id]));
  const map = {};
  readTable_(SHEET.BELONG).forEach(b => {
    const mid = idByName.get(normalizeName(b['氏名']));
    const tid = themeIdByName.get(String(b['テーマ名']).trim());
    if (!mid || !tid) return;
    (map[mid] = map[mid] || []).push(tid);
  });
  return map;
}

function getHistory(filter) {
  gate_(); // 使ってよい人かを確かめる
  return measured_('getHistory', () => getHistory_(filter));
}

function getHistory_(filter) {
  const belong = filter.themeId ? readBelongMap_() : {};

  const rows = logInRange_(filter.from, filter.to).filter(r =>
    (!filter.memberId || r.memberId === filter.memberId) &&
    (!filter.themeId || r.themeId === filter.themeId ||
      (!r.themeId && (belong[r.memberId] || []).includes(filter.themeId))) &&
    (r.plan || r.done || r.next || r.attend));
  const keys = new Set(rows.map(r => r.date + '|' + r.memberId));
  const cm = commentsFor_(c => keys.has(c.date + '|' + c.memberId), me_());
  return {
    rows: rows.sort((a, b) => a.date < b.date ? 1 : a.date > b.date ? -1 : 0).map(stripRow_),
    comments: cm.comments,
    notifs: cm.notifs,
  };
}

function logInRange_(from, to) {
  const ok = v => /^\d{4}-\d{2}-\d{2}$/.test(String(v || ''));
  from = ok(from) ? from : '';
  to = ok(to) ? to : '';
  if (!from && !to) return readLog_();
  const dates = logDates_().filter(d => (!from || d >= from) && (!to || d <= to));
  return readLogDates_(dates, true).map(markSlot_());
}

function stripRow_(r) {
  const o = Object.assign({}, r);
  delete o.row;
  return o;
}

function saveDayPlan(p) {
  gate_(); // 使ってよい人かを確かめる
  const me = currentUser_(readTable_(SHEET.MEMBERS), getConfig_());
  if (!me.isTeacher && !me.memberId) throw new Error('全体の予定は部員と先生だけが編集できます。');
  const date = parseKey_(p.date);
  let text = String(p.text == null ? '' : p.text).slice(0, 5000);
  if (/^[=+\-@]/.test(text)) text = "'" + text; // 数式として解釈させない

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.PLAN, HEADERS[SHEET.PLAN]);
    const hit = readDayPlans_().get(p.date);
    const current = hit ? hit.text : '';
    if (p.base != null && current !== String(p.base)) return { conflict: true, latest: current };
    const row = hit ? hit.row : sh.getLastRow() + 1;
    const now = new Date();
    sh.getRange(row, 1).setValue(date).setNumberFormat('yyyy/mm/dd');
    sh.getRange(row, 2).setNumberFormat('@').setValue(text);
    sh.getRange(row, 3, 1, 2).setValues([[me.email, now]]);
    return { updatedAt: Utilities.formatDate(now, TZ, 'M/d HH:mm') };
  } finally {
    sheetChanged_(SHEET.PLAN); lock.releaseLock();
  }
}

function saveMemberThemes(p) {
  gate_(); // 使ってよい人かを確かめる
  const cfg = getConfig_();
  const members = readTable_(SHEET.MEMBERS);
  const me = currentUser_(members, cfg);
  if (!me.email) throw new Error('ログイン中のアカウントを確認できません。学校のアカウントで開き直してください。');
  if (!me.isTeacher && me.memberId !== p.memberId) throw new Error('自分の所属テーマだけ変更できます。');
  const m = members.find(x => String(x['部員ID']) === p.memberId && !isStaff_(x));
  if (!m) throw new Error('部員が見つかりません。');

  const themeName = new Map(readTable_(SHEET.THEMES)
    .filter(t => t['テーマID'] && t['テーマ名'])
    .map(t => [String(t['テーマID']), String(t['テーマ名']).trim()]));
  const ids = Array.from(new Set(p.themeIds || []));
  ids.forEach(id => { if (!themeName.has(id)) throw new Error('テーマが見つかりません: ' + id); });
  const name = normalizeName(m['氏名']);

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.BELONG);
    const width = HEADERS[SHEET.BELONG].length;
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, width).getValues() : [];
    const memo = new Map(); // この部員の既存行のメモは、同じテーマなら引き継ぐ
    const others = rows.filter(r => {
      if (!String(r[0]).trim()) return false;
      if (normalizeName(r[0]) !== name) return true;
      memo.set(String(r[1]).trim(), r[2]);
      return false;
    });
    const mine = ids.map(id => [m['氏名'], themeName.get(id), memo.get(themeName.get(id)) || '']);
    const all = others.concat(mine);
    if (rows.length) sh.getRange(2, 1, rows.length, width).clearContent();
    if (all.length) sh.getRange(2, 1, all.length, width).setValues(all);
  } finally {
    sheetChanged_(SHEET.BELONG); lock.releaseLock();
  }
  return ids;
}

const SLOT_FIELDS = ['plan', 'done', 'next']; // 足した行（別の班の振り返り）で書ける項目

function saveField(p) {
  gate_(); // 使ってよい人かを確かめる
  const cfg = getConfig_();
  const members = readTable_(SHEET.MEMBERS);
  const me = currentUser_(members, cfg);
  if (!me.email) throw new Error('ログイン中のアカウントを確認できません。学校のアカウントで開き直してください。');
  if (!me.isTeacher && me.memberId !== p.memberId) throw new Error('自分の欄だけ編集できます。');
  if (!(p.field in LOG_FIELDS)) throw new Error('保存できない項目です: ' + p.field);
  if (!members.some(m => String(m['部員ID']) === p.memberId)) throw new Error('部員が見つかりません。');
  const slot = String(p.slot || '');
  if (slot) {
    if (!SLOT_FIELDS.includes(p.field)) throw new Error('別の班の欄には、予定・やったこと・次回やることだけ書けます。');
    if (!readTable_(SHEET.THEMES).some(t => String(t['テーマID']) === slot)) throw new Error('テーマが見つかりません: ' + slot);
  }
  const date = parseKey_(p.date);

  let value = String(p.value == null ? '' : p.value).slice(0, 5000);
  if (p.field === 'attend' && value && !ATTEND_OPTIONS.includes(value)) throw new Error('出欠の値が正しくありません');
  if (/^[=+\-@]/.test(value)) value = "'" + value; // 数式として解釈させない

  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.LOG);
    const mine = readLogDates_([p.date], true).map(markSlot_()).filter(r => r.memberId === p.memberId); // その日の行だけ読む
    const main = mine.find(r => !r.slot);
    const now = new Date();
    const addRow = (themeId) => {
      const r = sh.getLastRow() + 1;
      sh.getRange(r, 1, 1, 3).setValues([[date, p.memberId, themeId]]);
      sh.getRange(r, 1).setNumberFormat('yyyy/mm/dd');
      return r;
    };

    if (!slot && p.field === 'themeId' && value && mine.some(r => r.slot && r.themeId === value)) {
      throw new Error('そのテーマは、この日の「別の班の振り返り」にすでにあります。');
    }
    let row;
    let wrote = slot;
    let movedTheme = '';
    if (slot) {
      const extra = mine.find(r => r.slot && r.themeId === slot);
      if (extra) {
        row = extra.row;
      } else if (main && main.themeId === slot) {
        row = main.row; // 最初の行がもともとその班だった
        wrote = '';
      } else {

        const mainTheme = main ? main.themeId : ((readBelongMap_()[p.memberId] || [])[0] || '');
        if (!main) addRow(mainTheme);
        if (mainTheme === slot) { row = sh.getLastRow(); wrote = ''; } else row = addRow(slot);
      }
    } else if (main) {
      row = main.row;

      const empty = !String(main.plan || '').trim() && !String(main.done || '').trim() && !String(main.next || '').trim();
      if (empty && ['plan', 'done', 'next'].includes(p.field) && String(value).trim()) {
        const own = readBelongMap_()[p.memberId] || [];
        if (own.length && !own.includes(main.themeId) && !mine.some(r => r.slot && r.themeId === own[0])) {
          sh.getRange(row, 3).setValue(own[0]);
          movedTheme = own[0];
        }
      }
    } else {

      const defaultTheme = p.field === 'themeId' ? '' : ((readBelongMap_()[p.memberId] || [])[0] || '');
      row = addRow(defaultTheme);
    }

    sh.getRange(row, LOG_FIELDS[p.field]).setNumberFormat('@').setValue(value);
    sh.getRange(row, 9, 1, 2).setValues([[me.email, now]]);
    sh.getRange(row, 10).setNumberFormat('yyyy/mm/dd hh:mm');
    return { updatedAt: Utilities.formatDate(now, TZ, 'M/d HH:mm'), updatedBy: me.email, slot: wrote, themeId: movedTheme || undefined };
  } finally {
    lock.releaseLock();
  }
}

const COMMENT_FIELDS = ['plan', 'done', 'next'];
const COMMENT_FIELD_RE = /^(plan|done|next)(@[A-Za-z0-9_-]{1,20})?$/; // 'done' または 'done@T05'
const NOTIF_LIMIT = 30;

function threadKey_(date, memberId, field) {
  return `${date}|${memberId}|${field}`;
}

function readComments_() {
  return memo_("comments", readComments0_);
}

function readComments0_() {
  const vals = sheetRows_(SHEET.COMMENT, HEADERS[SHEET.COMMENT].length);
  if (!vals.length) return [];
  return vals
    .map((r, i) => ({
      row: i + 2,
      id: String(r[0]),
      date: r[1] instanceof Date ? dkey_(r[1]) : '',
      memberId: String(r[2]),
      field: String(r[3]),
      text: String(r[4]),
      email: String(r[5]).toLowerCase(),
      name: String(r[6]),
      created: r[7] instanceof Date ? r[7].getTime() : 0,
      edited: r[8] instanceof Date,
      deleted: r[9] === true,
    }))
    .filter(c => c.id && c.date && !c.deleted);
}

function readMyReads_(email) {
  const map = new Map();
  const vals = sheetRows_(SHEET.READ, 3);
  if (!vals.length || !email) return map;
  vals.forEach((r, i) => {
    if (String(r[0]).toLowerCase() === email && r[2] instanceof Date) {
      map.set(String(r[1]), { row: i + 2, at: r[2].getTime() });
    }
  });
  return map;
}

function commentView_(c, me) {
  const mine = !!me.email && c.email === me.email;
  return {
    id: c.id, key: threadKey_(c.date, c.memberId, c.field),
    date: c.date, memberId: c.memberId, field: c.field,
    text: c.text, name: c.name,
    at: Utilities.formatDate(new Date(c.created), TZ, 'M/d HH:mm'),
    edited: c.edited, mine, canDelete: mine || me.isTeacher,
  };
}

function notifications_(comments, me) {
  if (!me.email) return [];
  const reads = readMyReads_(me.email);
  const myThreads = new Set(comments.filter(c => c.email === me.email).map(c => threadKey_(c.date, c.memberId, c.field)));
  return comments
    .filter(c => c.email !== me.email)
    .filter(c => {
      const key = threadKey_(c.date, c.memberId, c.field);
      if (c.memberId !== me.memberId && !myThreads.has(key)) return false;
      const read = reads.get(key);
      return !read || c.created > read.at;
    })
    .sort((a, b) => b.created - a.created)
    .slice(0, NOTIF_LIMIT)
    .map(c => commentView_(c, me));
}

function commentsFor_(pred, me) {
  const all = readComments_();
  return {
    comments: all.filter(pred).sort((a, b) => a.created - b.created).map(c => commentView_(c, me)),
    notifs: notifications_(all, me),
  };
}

function me_() {
  return currentUser_(readTable_(SHEET.MEMBERS), getConfig_());
}

function cleanText_(text) {
  let t = String(text == null ? '' : text).trim().slice(0, 2000);
  if (/^[=+\-@]/.test(t)) t = "'" + t; // 数式として解釈させない
  return t;
}

function addComment(p) {
  gate_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.email || (!me.memberId && !me.isTeacher)) throw new Error('コメントは部員と先生だけが書けます。');
  if (!COMMENT_FIELD_RE.test(String(p.field))) throw new Error('コメントできない欄です。');
  const date = parseKey_(p.date);
  const text = cleanText_(p.text);
  if (!text) throw new Error('コメントが空です。');

  const ss = SpreadsheetApp.getActive();
  const sh = ensureSheet_(ss, SHEET.COMMENT, HEADERS[SHEET.COMMENT]);
  const now = new Date();
  const id = Utilities.getUuid();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const row = sh.getLastRow() + 1;
    sh.getRange(row, 5).setNumberFormat('@');
    sh.getRange(row, 1, 1, 10).setValues([[id, date, p.memberId, p.field, text, me.email, me.name || me.email, now, '', false]]);
    sh.getRange(row, 2).setNumberFormat('yyyy/mm/dd');
    sh.getRange(row, 8, 1, 2).setNumberFormat('yyyy/mm/dd hh:mm');
  } finally {
    sheetChanged_(SHEET.COMMENT); lock.releaseLock();
  }
  markRead({ date: p.date, memberId: p.memberId, field: p.field }); // 自分で書いたスレッドは既読
  return commentView_({ id, date: p.date, memberId: p.memberId, field: p.field, text: String(p.text).trim(),
                        email: me.email, name: me.name || me.email, created: now.getTime(), edited: false }, me);
}

function editComment(p) {
  gate_(); // 使ってよい人かを確かめる
  try {
    return editComment0_(p);
  } finally {
    sheetChanged_(SHEET.COMMENT); // 表のキャッシュを捨てる
  }
}

function editComment0_(p) {
  const me = me_();
  const c = readComments_().find(x => x.id === p.id);
  if (!c) throw new Error('コメントが見つかりません（削除された可能性があります）。');
  if (c.email !== me.email) throw new Error('自分のコメントだけ直せます。');
  const text = cleanText_(p.text);
  if (!text) throw new Error('コメントが空です。消す場合は「削除」を押してください。');
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.COMMENT);
  sh.getRange(c.row, 5).setNumberFormat('@').setValue(text);
  sh.getRange(c.row, 9).setValue(new Date());
  return commentView_(Object.assign({}, c, { text: String(p.text).trim(), edited: true }), me);
}

function deleteComment(p) {
  gate_(); // 使ってよい人かを確かめる
  try {
    return deleteComment0_(p);
  } finally {
    sheetChanged_(SHEET.COMMENT); // 表のキャッシュを捨てる
  }
}

function deleteComment0_(p) {
  const me = me_();
  const c = readComments_().find(x => x.id === p.id);
  if (!c) return true;
  if (c.email !== me.email && !me.isTeacher) throw new Error('自分のコメントだけ消せます。');
  SpreadsheetApp.getActive().getSheetByName(SHEET.COMMENT).getRange(c.row, 10).setValue(true);
  return true;
}

function markReadMany(keys) {
  gate_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.email || !Array.isArray(keys) || !keys.length) return false;
  const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.READ, HEADERS[SHEET.READ]);
  const now = new Date();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const reads = readMyReads_(me.email);
    const add = [];
    keys.slice(0, 200).forEach(k => {
      const key = String(k);
      if (!/^\d{4}-\d{2}-\d{2}\|[^|]+\|(plan|done|next)(@[A-Za-z0-9_-]{1,20})?$/.test(key)) return;
      const hit = reads.get(key);
      if (hit) sh.getRange(hit.row, 3).setValue(now);
      else add.push([me.email, key, now]);
    });
    if (add.length) {
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 2, add.length, 1).setNumberFormat('@');
      sh.getRange(row, 1, add.length, 3).setValues(add);
    }
  } finally {
    sheetChanged_(SHEET.READ); lock.releaseLock();
  }
  return true;
}

function markRead(p) {
  gate_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.email) return false;
  const key = threadKey_(p.date, p.memberId, p.field);
  const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.READ, HEADERS[SHEET.READ]);
  const now = new Date();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const hit = readMyReads_(me.email).get(key);
    if (hit) {
      sh.getRange(hit.row, 3).setValue(now);
    } else {
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 2).setNumberFormat('@');
      sh.getRange(row, 1, 1, 3).setValues([[me.email, key, now]]);
    }
  } finally {
    sheetChanged_(SHEET.READ); lock.releaseLock();
  }
  return true;
}

const MS_ALL = 'ALL';
const MS_KINDS = ['大会・提出', '目標'];
const MS_STATES = ['予定', '完了', '中止'];

function readMilestones_() {
  const vals = sheetRows_(SHEET.MILESTONE, HEADERS[SHEET.MILESTONE].length);
  if (!vals.length) return [];
  return vals
    .map((r, i) => ({
      row: i + 2,
      id: String(r[0]),
      themeIds: splitThemeIds_(r[1]),
      kind: MS_KINDS.includes(String(r[2])) ? String(r[2]) : MS_KINDS[0],
      title: String(r[3]),
      due: r[4] instanceof Date ? dkey_(r[4]) : '',
      state: String(r[5] || '予定'),
      memo: String(r[9] || ''),
    }))
    .filter(m => m.id && m.due && m.state !== '削除');
}

function splitThemeIds_(v) {
  const ids = String(v || '').split(/[,、\s]+/).map(s => s.trim()).filter(Boolean);
  return ids.length ? Array.from(new Set(ids)) : [MS_ALL];
}

function getMilestones_() {
  return readMilestones_().map(m => ({
    id: m.id, themeIds: m.themeIds, kind: m.kind, title: m.title, due: m.due, state: m.state, memo: m.memo,
  }));
}

function canEditMilestone_(me, themeIds) {
  if (me.isTeacher) return true;
  if (!me.memberId || !themeIds.length || themeIds.includes(MS_ALL)) return false;
  const mine = readBelongMap_()[me.memberId] || [];
  return themeIds.every(t => mine.includes(t));
}

function saveMilestone(p) {
  gate_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.email) throw new Error('ログイン中のアカウントを確認できません。');
  let themeIds = Array.from(new Set((Array.isArray(p.themeIds) ? p.themeIds : [p.themeIds]).map(String).filter(Boolean)));
  if (!themeIds.length) throw new Error('テーマを1つ以上選んでください。');
  if (themeIds.includes(MS_ALL)) themeIds = [MS_ALL]; // 部全体は単独
  const known = new Set(readTable_(SHEET.THEMES).map(t => String(t['テーマID'])));
  if (themeIds.some(t => t !== MS_ALL && !known.has(t))) throw new Error('テーマが見つかりません。');
  if (!canEditMilestone_(me, themeIds)) {
    throw new Error(themeIds.includes(MS_ALL) ? '部全体の予定は先生だけが登録できます。' : '自分が所属するテーマだけ選べます。');
  }
  const themeId = themeIds.join(',');
  if (!MS_KINDS.includes(p.kind)) throw new Error('種類が正しくありません。');
  const state = MS_STATES.includes(p.state) ? p.state : '予定';
  const title = cleanText_(p.title).slice(0, 200);
  if (!title) throw new Error('内容を入れてください。');
  const due = parseKey_(p.due);

  const ss = SpreadsheetApp.getActive();
  const sh = ensureSheet_(ss, SHEET.MILESTONE, HEADERS[SHEET.MILESTONE]);
  const now = new Date();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    if (p.id) {
      const hit = readMilestones_().find(m => m.id === p.id);
      if (!hit) throw new Error('予定が見つかりません（削除された可能性があります）。');
      if (!canEditMilestone_(me, hit.themeIds)) throw new Error('この予定は変更できません（ほかのテーマも含むものは先生が変更します）。');
      sh.getRange(hit.row, 2).setNumberFormat('@');
      sh.getRange(hit.row, 4).setNumberFormat('@');
      sh.getRange(hit.row, 2, 1, 5).setValues([[themeId, p.kind, title, due, state]]);
      sh.getRange(hit.row, 9).setValue(now);
    } else {
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 2).setNumberFormat('@');
      sh.getRange(row, 4).setNumberFormat('@');
      sh.getRange(row, 1, 1, 10).setValues([[Utilities.getUuid(), themeId, p.kind, title, due, state, me.email, now, '', '']]);
    }
    sh.getRange(2, 5, sh.getLastRow() - 1, 1).setNumberFormat('yyyy/mm/dd');
  } finally {
    sheetChanged_(SHEET.MILESTONE); lock.releaseLock();
  }
  return getMilestones_();
}

function setMilestoneState(id, state) {
  gate_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.email) throw new Error('ログイン中のアカウントを確認できません。');
  if (!MS_STATES.includes(state)) throw new Error('状態が正しくありません。');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const hit = readMilestones_().find(m => m.id === String(id));
    if (!hit) throw new Error('予定が見つかりません（削除された可能性があります）。');
    if (!canEditMilestone_(me, hit.themeIds)) throw new Error('この予定は変更できません（ほかのテーマも含むものは先生が変更します）。');
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.MILESTONE);
    sh.getRange(hit.row, 6).setValue(state);
    sh.getRange(hit.row, 9).setValue(new Date());
  } finally {
    sheetChanged_(SHEET.MILESTONE); lock.releaseLock();
  }
  return getMilestones_();
}

function deleteMilestone(id) {
  gate_(); // 使ってよい人かを確かめる
  try {
    return deleteMilestone0_(id);
  } finally {
    sheetChanged_(SHEET.MILESTONE); // 表のキャッシュを捨てる
  }
}

function deleteMilestone0_(id) {
  const me = me_();
  const hit = readMilestones_().find(m => m.id === id);
  if (!hit) return getMilestones_();
  if (!canEditMilestone_(me, hit.themeIds)) throw new Error('この予定は削除できません。');
  SpreadsheetApp.getActive().getSheetByName(SHEET.MILESTONE).getRange(hit.row, 6).setValue('削除');
  return getMilestones_();
}

function getTimeline(p) {
  gate_(); // 使ってよい人かを確かめる
  return measured_("getTimeline", () => getTimeline_(p));
}

function getTimeline_(p) {
  parseKey_(p.from);
  parseKey_(p.to);
  const belong = readBelongMap_();
  const map = {};
  logInRange_(p.from, p.to).forEach(r => { // その期間の日誌だけ読む
    if (!(r.plan.trim() || r.done.trim() || r.next.trim())) return;
    const tids = r.themeId ? [r.themeId] : (belong[r.memberId] || []);
    tids.forEach(t => { (map[t] = map[t] || {})[r.date] = true; });
  });
  const out = {};
  Object.keys(map).forEach(t => { out[t] = Object.keys(map[t]).sort(); });
  return out;
}

function myHiddenMs_(email) {
  const vals = sheetRows_(SHEET.HIDDEN, 3);
  if (!vals.length || !email) return [];
  return vals
    .filter(r => String(r[0]).toLowerCase() === email && String(r[1]) === '締切')
    .map(r => String(r[2]));
}

function hideMilestone(id, on) {
  gate_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.email) throw new Error('ログイン中のアカウントを確認できません。');
  id = String(id);
  if (on && !readMilestones_().some(m => m.id === id)) throw new Error('締切・目標が見つかりません。');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.HIDDEN, HEADERS[SHEET.HIDDEN]);
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues() : [];
    const i = rows.findIndex(r => String(r[0]).toLowerCase() === me.email && String(r[1]) === '締切' && String(r[2]) === id);
    if (on && i < 0) {
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, 3).setNumberFormat('@');
      sh.getRange(row, 1, 1, 4).setValues([[me.email, '締切', id, new Date()]]);
      sh.getRange(row, 4).setNumberFormat('yyyy/mm/dd hh:mm');
    } else if (!on && i >= 0) {
      sh.deleteRow(i + 2);
    }
  } finally {
    sheetChanged_(SHEET.HIDDEN); lock.releaseLock();
  }
  return myHiddenMs_(me.email);
}

function calendarDays_() {
  const v = sheetValues_(SHEET.DAYS);
  if (!v || v.length < 2) return [];
  return readTable_(SHEET.DAYS)
    .filter(d => d['日付'] instanceof Date)
    .map(d => {
      const v = Object.values(d); // 行事の列は見出しの名前によらず、位置（G列＝行事1、H列＝行事2）で読む
      return {
        date: dkey_(d['日付']),
        wd: String(d['曜']),
        holiday: d['休日'] === true,
        active: d['活動'] === true,
        plan: String(d['活動予定']),
        time: String(d['時間']),
        place: String(d['活動場所']),
        event: String(v[6] || ''),
        event2: String(v[7] || ''),
        note: String(d['備考'] || ''),
      };
    })
    .sort((a, b) => (a.date < b.date ? -1 : 1));
}

function readTeamPlans_() {
  const vals = sheetRows_(SHEET.TEAMPLAN, 3);
  if (!vals.length) return [];
  return vals.map((r, i) => ({
    row: i + 2, date: r[0] instanceof Date ? dkey_(r[0]) : '', themeId: String(r[1] || '').trim(), text: String(r[2] || ''),
  })).filter(p => p.date && p.themeId);
}

function teamPlansView_() {
  return readTeamPlans_().filter(p => p.text.trim()).map(p => ({ date: p.date, themeId: p.themeId, text: p.text }));
}

function saveTeamPlan(date, themeId, text) {
  gate_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.email) throw new Error('ログイン中のアカウントを確認できません。');
  parseKey_(String(date));
  themeId = String(themeId || '');
  if (!themeId || themeId === MS_ALL || !listThemes_().some(t => t.id === themeId)) throw new Error('班が見つかりません。');
  if (!canEditMilestone_(me, [themeId])) throw new Error('この班の予定は、この班の部員と先生だけが書けます。');
  text = String(text == null ? '' : text).replace(/\r\n/g, '\n').trim().slice(0, 1000);
  if (/^[=+\-@]/.test(text)) text = "'" + text;
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    writeTeamPlan_(String(date), themeId, text, me.email);
  } finally {
    sheetChanged_(SHEET.TEAMPLAN); lock.releaseLock();
  }
  return teamPlansView_();
}

function writeTeamPlan_(date, themeId, text, email) {
  try {
    return writeTeamPlan_0_(date, themeId, text, email);
  } finally {
    sheetChanged_(SHEET.TEAMPLAN); // 表のキャッシュを捨てる
  }
}

function writeTeamPlan_0_(date, themeId, text, email) {
  const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.TEAMPLAN, HEADERS[SHEET.TEAMPLAN]);
  const hit = readTeamPlans_().find(p => p.date === date && p.themeId === themeId);
  if (!text) {
    if (hit) sh.deleteRow(hit.row);
    return;
  }
  const row = hit ? hit.row : sh.getLastRow() + 1;
  sh.getRange(row, 2, 1, 2).setNumberFormat('@');
  sh.getRange(row, 1, 1, 5).setValues([[parseKey_(date), themeId, text, email, new Date()]]);
  sh.getRange(row, 1).setNumberFormat('yyyy/mm/dd');
  sh.getRange(row, 5).setNumberFormat('yyyy/mm/dd hh:mm');
}

function myPref_(email, kind) {
  if (!email) return null;
  const rows = sheetRows_(SHEET.HIDDEN, 3)
    .filter(r => String(r[0]).toLowerCase() === email && String(r[1]) === kind);
  return rows.length ? String(rows[0][2]) : null;
}

function savePref_(kind, value) {
  const me = me_();
  if (!me.email) throw new Error('ログイン中のアカウントを確認できません。');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.HIDDEN, HEADERS[SHEET.HIDDEN]);
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 3).getValues() : [];
    const i = rows.findIndex(r => String(r[0]).toLowerCase() === me.email && String(r[1]) === kind);
    const row = i >= 0 ? i + 2 : sh.getLastRow() + 1;
    sh.getRange(row, 1, 1, 3).setNumberFormat('@');
    sh.getRange(row, 1, 1, 4).setValues([[me.email, kind, value, new Date()]]);
    sh.getRange(row, 4).setNumberFormat('yyyy/mm/dd hh:mm');
  } finally {
    sheetChanged_(SHEET.HIDDEN); lock.releaseLock();
  }
}

function myScheduleTeams_(email) {
  const v = myPref_(email, '並べる班');
  return v == null ? null : v.split(',').filter(Boolean);
}

function saveScheduleTeams(ids) {
  gate_(); // 使ってよい人かを確かめる
  const known = new Set(listThemes_().map(t => t.id));
  const list = (Array.isArray(ids) ? ids : []).map(String).filter(id => known.has(id)).slice(0, 30);
  savePref_('並べる班', list.join(','));
  return list;
}

function myScheduleOrder_(email) {
  const v = myPref_(email, '班の並び');
  return v == null ? null : v.split(',').filter(Boolean);
}

function saveScheduleOrder(ids) {
  gate_(); // 使ってよい人かを確かめる
  const known = new Set(listThemes_().map(t => t.id));
  const list = (Array.isArray(ids) ? ids : []).map(String).filter(id => known.has(id)).slice(0, 200);
  savePref_('班の並び', list.join(','));
  return list;
}

function myScheduleWidths_(email) {
  try { return JSON.parse(myPref_(email, '列の幅') || '{}'); } catch (e) { return {}; }
}

function saveScheduleWidths(widths) {
  gate_(); // 使ってよい人かを確かめる
  const out = {};
  Object.keys(widths || {}).slice(0, 40).forEach(k => {
    const w = Math.round(Number(widths[k]));
    if (/^[\w-]{1,40}$/.test(k) && w >= 40 && w <= 1200) out[k] = w;
  });
  savePref_('列の幅', JSON.stringify(out));
  return out;
}

function openAnnualSheet_(cfg) {
  const id = String(cfg['予定表ID'] || '').trim();
  if (!id) throw new Error('活動予定表（年間予定）がまだつながっていません。ハコ日誌DB のメニュー「初期設定」で、活動予定表を作るか、今あるものをつないでください。');
  const ss = SpreadsheetApp.openById(id);
  const name = String(cfg['予定シート名'] || '年間予定');
  const sh = ss.getSheetByName(name);
  if (!sh) throw new Error(`活動予定表に「${name}」シートがありません。`);
  return sh;
}

function annualRowOf_(sh, key, nendo) {
  if (sh.getLastRow() < 2) return 0;
  const tz = sh.getParent().getSpreadsheetTimeZone();
  const vals = sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues();
  for (let i = 0; i < vals.length; i++) {
    const a = vals[i][0];
    let k = '';
    if (a instanceof Date) k = Utilities.formatDate(a, tz, 'yyyy-MM-dd');
    else { const d = makeDate_(nendo, Number(a), Number(vals[i][1])); if (d) k = dkey_(d); }
    if (k === key) return i + 2;
  }
  return 0;
}

function saveAnnualDay(p) {
  gate_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.isTeacher) throw new Error('活動日と行事は、先生だけが直せます。');
  const key = String(p && p.date || '');
  parseKey_(key);
  const clean = v => { let t = String(v == null ? '' : v).replace(/\r\n/g, '\n').trim().slice(0, 200); if (/^[=+\-@]/.test(t)) t = "'" + t; return t; };
  const cfg = getConfig_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = openAnnualSheet_(cfg);
    const row = annualRowOf_(sh, key, Number(cfg['年度']));
    if (!row) throw new Error('年間予定にこの日の行が見つかりません（年度の範囲を確かめてください）。');
    sh.getRange(row, 4, 1, 6).setValues([[clean(p.event), clean(p.event2), clean(p.plan), clean(p.time), clean(p.place), clean(p.note)]]);
    SpreadsheetApp.flush();
  } finally {
    sheetChanged_(SHEET.DAYS, SHEET.PLAN, SHEET.TEAMPLAN); lock.releaseLock();
  }
  const msg = syncActivityDays(true);
  return { calendar: calendarDays_(), days: bootDays_(), message: msg };
}

const TEAM_COL_FIRST = 10; // 年間予定の J列から先が班の列

function normTheme_(s) {
  return String(s || '').replace(/[\s　]/g, '').replace(/班$/, '');
}

function guessTheme_(name, themes) {
  const n = normTheme_(name);
  if (!n) return '';
  const hit = themes.find(t => normTheme_(t.name) === n) ||
    themes.find(t => normTheme_(t.name).startsWith(n) || n.startsWith(normTheme_(t.name))) ||
    (n.length >= 2 ? themes.find(t => normTheme_(t.name).includes(n) || n.includes(normTheme_(t.name))) : null);
  return hit ? hit.id : '';
}

function previewScheduleImport() {
  adminOnly_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.isTeacher) throw new Error('取り込みは先生だけができます。');
  const cfg = getConfig_();
  const themes = listThemes_();
  const sh = openAnnualSheet_(cfg);
  const cols = [];
  const lastCol = sh.getLastColumn();
  if (lastCol >= TEAM_COL_FIRST && sh.getLastRow() > 1) {
    const keys = annualDateKeys_(sh, cfg);
    const head = sh.getRange(1, TEAM_COL_FIRST, 1, lastCol - TEAM_COL_FIRST + 1).getDisplayValues()[0];
    const body = sh.getRange(2, TEAM_COL_FIRST, sh.getLastRow() - 1, lastCol - TEAM_COL_FIRST + 1).getDisplayValues();
    head.forEach((h, j) => {

      const items = [];
      body.forEach((r, i) => { const t = String(r[j]).trim(); if (t && keys[i]) items.push({ date: keys[i], text: t.slice(0, 80) }); });
      if (!String(h).trim() && !items.length) return;
      cols.push({ col: TEAM_COL_FIRST + j, header: String(h).trim(), items, themeId: guessTheme_(h, themes) });
    });
  }
  const split = splitDayPlans_(themes);
  return {
    cols,
    themes: themes.map(t => ({ id: t.id, name: t.name })),
    dayPlans: split.moves.map(m => ({ date: m.date, themeId: m.themeId, text: m.text.slice(0, 80) })),
  };
}

function annualDateKeys_(sh, cfg) {
  const n = sh.getLastRow() - 1;
  if (n < 1) return [];
  const nendo = Number(cfg['年度']);
  const tz = sh.getParent().getSpreadsheetTimeZone();
  return sh.getRange(2, 1, n, 2).getValues().map(r => {
    const a = r[0];
    if (a instanceof Date) return Utilities.formatDate(a, tz, 'yyyy-MM-dd');
    const d = makeDate_(nendo, Number(a), Number(r[1]));
    return d ? dkey_(d) : '';
  });
}

function splitDayPlans_(themes) {
  const moves = [], keep = new Map();
  readDayPlans_().forEach((v, date) => {
    const rest = [];
    String(v.text || '').split(/\n/).forEach(line => {
      const m = line.match(/^\s*[・\-]?\s*([^：:]{1,20})[：:]\s*(.+)$/);
      const tid = m ? guessTheme_(m[1], themes) : '';
      if (tid) moves.push({ date, themeId: tid, text: m[2].trim() });
      else rest.push(line);
    });
    keep.set(date, { row: v.row, text: rest.join('\n').trim(), changed: rest.length !== String(v.text || '').split(/\n/).length });
  });
  return { moves, keep };
}

function importSchedule(p) {
  adminOnly_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.isTeacher) throw new Error('取り込みは先生だけができます。');
  const cfg = getConfig_();
  const themes = listThemes_();
  const known = new Set(themes.map(t => t.id));
  const ms = readMilestones_();
  const add = new Map(); // 'date|themeId' -> [文]

  const from = p && /^\d{4}-\d{2}-\d{2}$/.test(p.from || '') ? p.from : '';
  const to = p && /^\d{4}-\d{2}-\d{2}$/.test(p.to || '') ? p.to : '';
  const inRange = d => (!from || d >= from) && (!to || d <= to);
  const push = (date, tid, text) => {
    text = String(text || '').trim();
    if (!text || !inRange(date)) return false;
    if (ms.some(m => m.due === date && (m.themeIds.includes(tid)) && m.title.trim() === text)) return;
    const k = date + '|' + tid;
    if (!add.has(k)) add.set(k, []);
    if (!add.get(k).includes(text)) add.get(k).push(text);
    return true;
  };
  let fromCols = 0, fromPlans = 0;
  const map = (p && p.map) || {};
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const cols = Object.keys(map).filter(c => known.has(String(map[c])));
    if (cols.length) {
      const sh = openAnnualSheet_(cfg);
      const n = sh.getLastRow() - 1;
      if (n > 0) {
        const keys = annualDateKeys_(sh, cfg);
        cols.forEach(c => {
          const vals = sh.getRange(2, Number(c), n, 1).getDisplayValues();
          vals.forEach((r, i) => {
            if (!String(r[0]).trim() || !keys[i]) return;
            if (push(keys[i], String(map[c]), r[0])) fromCols++;
          });
        });
      }
    }
    if (p && p.splitDayPlans) {
      const split = splitDayPlans_(themes);
      split.moves.forEach(m => { if (push(m.date, m.themeId, m.text)) fromPlans++; });
      const psh = SpreadsheetApp.getActive().getSheetByName(SHEET.PLAN);
      split.keep.forEach((v, date) => {
        if (v.changed && psh && inRange(date)) psh.getRange(v.row, 2).setNumberFormat('@').setValue(v.text);
      });
    }

    const cur = new Map(readTeamPlans_().map(x => [x.date + '|' + x.themeId, x.text]));
    const stamp = new Set();
    add.forEach((texts, k) => {
      const old = cur.get(k) || '';
      const extra = texts.filter(t => !old.includes(t));
      if (!extra.length) return;
      cur.set(k, (old ? old + '\n' : '') + extra.join('\n'));
      stamp.add(k);
    });
    const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.TEAMPLAN, HEADERS[SHEET.TEAMPLAN]);
    const old = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 5).getValues() : [];
    const meta = new Map(old.filter(r => r[0] instanceof Date).map(r => [dkey_(r[0]) + '|' + String(r[1]), [r[3], r[4]]]));
    const nowAt = new Date();
    const rows = Array.from(cur.entries()).filter(([, t]) => String(t).trim()).sort((a, b) => (a[0] < b[0] ? -1 : 1))
      .map(([k, t]) => {
        const [d, tid] = k.split('|');
        const m = stamp.has(k) ? [me.email, nowAt] : (meta.get(k) || ['', '']);
        return [parseKey_(d), tid, t, m[0], m[1]];
      });
    if (old.length) sh.getRange(2, 1, old.length, 5).clearContent();
    if (rows.length) {
      sh.getRange(2, 2, rows.length, 2).setNumberFormat('@');
      sh.getRange(2, 1, rows.length, 5).setValues(rows);
      sh.getRange(2, 1, rows.length, 1).setNumberFormat('yyyy/mm/dd');
      sh.getRange(2, 5, rows.length, 1).setNumberFormat('yyyy/mm/dd hh:mm');
    }
  } finally {
    sheetChanged_(SHEET.DAYS, SHEET.PLAN, SHEET.TEAMPLAN); lock.releaseLock();
  }
  return { teamPlans: teamPlansView_(), fromCols, fromPlans };
}

const THEME_COLS = 8; // テーマID・テーマ名・状態・表示順・色・開始日・終了日・メモ

function listThemes_() {
  return readTable_(SHEET.THEMES)
    .filter(t => t['テーマID'] && t['テーマ名'])
    .sort((a, b) => (Number(a['表示順']) || 999) - (Number(b['表示順']) || 999))
    .map(t => ({
      id: String(t['テーマID']),
      name: String(t['テーマ名']).trim(),
      state: String(t['状態']),
      color: String(t['色'] || ''),
      order: Number(t['表示順']) || '',
      leaders: [t['リーダー（正）'], t['リーダー（副）']].map(v => String(v || '').trim()).filter(Boolean), // [正, 副]
    }));
}

function saveTheme(p) {
  adminOnly_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.isTeacher) throw new Error('テーマの追加・変更は先生だけができます。');
  const name = String(p.name || '').replace(/[\s　]+/g, ' ').trim().slice(0, 50);
  if (!name) throw new Error('テーマ名を入れてください。');
  if (/^[=+\-@]/.test(name)) throw new Error('テーマ名の最初に = + - @ は使えません。');
  const state = THEME_STATES.includes(p.state) ? p.state : '進行中';
  const order = p.order === '' || p.order == null ? '' : Number(p.order);
  if (order !== '' && !Number.isFinite(order)) throw new Error('表示順は数字で入れてください。');
  const color = /^#[0-9a-f]{6}$/i.test(p.color || '') ? p.color : '';

  const students = new Set(readTable_(SHEET.MEMBERS).filter(m => m['部員ID'] && !isStaff_(m)).map(m => String(m['部員ID'])));
  const lead = (Array.isArray(p.leaders) ? p.leaders : []).slice(0, 2).map(v => String(v || '')).map(v => students.has(v) ? v : '');
  if (lead[0] && lead[0] === lead[1]) lead[1] = '';
  if (!lead[0] && lead[1]) { lead[0] = lead[1]; lead[1] = ''; }

  const ss = SpreadsheetApp.getActive();
  const sh = ss.getSheetByName(SHEET.THEMES);
  ensureHeaderColumns_(ss); // リーダーの列がまだなければ足す
  const head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(h => String(h).trim());
  const leadCol = head.indexOf('リーダー（正）') + 1;
  const writeLeaders = row => { if (leadCol > 0 && Array.isArray(p.leaders)) sh.getRange(row, leadCol, 1, 2).setNumberFormat('@').setValues([[lead[0] || '', lead[1] || '']]); };
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, THEME_COLS).getValues() : [];
    if (rows.some(r => String(r[1]).trim() === name && String(r[0]) !== String(p.id || ''))) {
      throw new Error(`「${name}」というテーマはすでにあります。`);
    }

    if (p.id) {
      const i = rows.findIndex(r => String(r[0]) === String(p.id));
      if (i < 0) throw new Error('テーマが見つかりません。');
      const oldName = String(rows[i][1]).trim();
      sh.getRange(i + 2, 2, 1, 4).setValues([[name, state, order, color]]);
      writeLeaders(i + 2);
      if (oldName && oldName !== name) renameThemeInBelong_(ss, oldName, name);
    } else {
      const maxNo = Math.max(0, ...rows.map(r => {
        const m = String(r[0]).match(/^T(\d+)$/);
        return m ? Number(m[1]) : 0;
      }));
      const id = 'T' + String(maxNo + 1).padStart(2, '0');
      const ord = order === '' ? rows.length + 1 : order;
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 1, 1, THEME_COLS).setValues([[id, name, state, ord, color, '', '', '']]);
      writeLeaders(row);
    }
  } finally {
    sheetChanged_(SHEET.THEMES, SHEET.BELONG); lock.releaseLock();
  }
  return listThemes_();
}

function renameThemeInBelong_(ss, oldName, newName) {
  try {
    return renameThemeInBelong_0_(ss, oldName, newName);
  } finally {
    sheetChanged_(SHEET.BELONG); // 表のキャッシュを捨てる
  }
}

function renameThemeInBelong_0_(ss, oldName, newName) {
  const sh = ss.getSheetByName(SHEET.BELONG);
  if (!sh || sh.getLastRow() < 2) return;
  const range = sh.getRange(2, 2, sh.getLastRow() - 1, 1);
  const vals = range.getValues();
  let changed = false;
  vals.forEach(r => { if (String(r[0]).trim() === oldName) { r[0] = newName; changed = true; } });
  if (changed) range.setValues(vals);
}

const TASK_STATES = ['未着手', '進行中', '完了', '中止'];
const TASK_PRIORITIES = ['必ず', 'できれば', '余裕があれば'];
const TASK_SPLIT = '分けた'; // 「✂ 分ける」で細かく分けた元のタスク。画面の「状態」からは選べない
const TASK_COLS = 22;
const TASK_NOTIF_LIMIT = 30;

function readTasks_() {
  const vals = sheetRows_(SHEET.TASK, TASK_COLS);
  if (!vals.length) return [];
  const ids = v => String(v || '').split(/[,、\s]+/).map(s => s.trim()).filter(Boolean);
  return vals
    .map((r, i) => ({
      row: i + 2,
      id: String(r[0]),
      themeId: String(r[1] || MS_ALL),
      msId: String(r[2] || ''),
      title: String(r[3]),
      cond: String(r[4] || ''),
      priority: TASK_PRIORITIES.includes(String(r[5])) ? String(r[5]) : 'できれば',
      assignees: ids(r[6]),
      pending: ids(r[7]),
      wants: ids(r[8]),
      est: r[9] === '' || r[9] == null || !Number.isFinite(Number(r[9])) ? '' : Number(r[9]),
      due: r[10] instanceof Date ? dkey_(r[10]) : '',
      state: String(r[11] || '未着手'),
      stuck: String(r[12] || ''),
      createdBy: String(r[13] || '').toLowerCase(),
      created: r[14] instanceof Date ? r[14].getTime() : 0,
      updated: r[15] instanceof Date ? r[15].getTime() : 0,
      doneAt: r[16] instanceof Date ? r[16].getTime() : 0,
      doneBy: String(r[17] || ''),
      memo: String(r[18] || ''),

      remain: r[19] === '' || r[19] == null || !Number.isFinite(Number(r[19])) ? '' : Number(r[19]),
      parent: String(r[20] || ''),   // 元のタスクのID（「✂ 分ける」で作ったもの）
      doneNote: String(r[21] || ''), // 分けたときに、もう終わっていたこと（元のタスクに書く）
    }))
    .filter(t => t.id && t.state !== '削除');
}

function writeTask_(sh, t) {
  try {
    return writeTask_0_(sh, t);
  } finally {
    sheetChanged_(SHEET.TASK); // 表のキャッシュを捨てる
  }
}

function writeTask_0_(sh, t) {
  const row = [t.id, t.themeId, t.msId, t.title, t.cond, t.priority, t.assignees.join(','), t.pending.join(','),
    t.wants.join(','), t.est, t.due ? parseKey_(t.due) : '', t.state, t.stuck, t.createdBy,
    t.created ? new Date(t.created) : '', t.updated ? new Date(t.updated) : '', t.doneAt ? new Date(t.doneAt) : '',
    t.doneBy, t.memo, t.remain === undefined ? '' : t.remain, t.parent || '', t.doneNote || ''];
  [2, 3, 4, 5, 7, 8, 9, 13, 19, 21, 22].forEach(c => sh.getRange(t.row, c).setNumberFormat('@')); // 文字として入れる
  sh.getRange(t.row, 1, 1, TASK_COLS).setValues([row]);
  sh.getRange(t.row, 11).setNumberFormat('yyyy/mm/dd');
  sh.getRange(t.row, 15, 1, 3).setNumberFormat('yyyy/mm/dd hh:mm');
}

function taskContext_() {
  const members = readTable_(SHEET.MEMBERS).filter(m => m['部員ID'] && m['氏名']);
  const cfg = getConfig_();
  const me = currentUser_(members, cfg);
  const email = {}, name = {};
  members.forEach(m => {
    const id = String(m['部員ID']);
    email[id] = String(m['メール'] || '').trim().toLowerCase();
    name[id] = normalizeName(m['氏名']);
  });
  const nameByEmail = {};
  members.forEach(m => { const e = String(m['メール'] || '').trim().toLowerCase(); if (e) nameByEmail[e] = normalizeName(m['氏名']); });
  const admins = String(cfg['管理者メール'] || '').toLowerCase().split(/[,\s]+/).filter(Boolean);
  const teachers = Array.from(new Set(admins.concat(members.filter(m => m['区分'] === '教員')
    .map(m => String(m['メール'] || '').trim().toLowerCase()).filter(Boolean))));
  const leaders = {};
  listThemes_().forEach(t => { leaders[t.id] = t.leaders; });
  const studentIds = new Set(members.filter(m => !isStaff_(m) && isEnrolled_(m['在籍'])).map(m => String(m['部員ID'])));
  const assignAll = String(cfg['担当を変えられる人'] || '全員').trim() !== 'リーダーと先生';
  return { me, email, name, nameByEmail, teachers, leaders, studentIds, assignAll };
}

function isLeader_(ctx, themeId) {
  return !!ctx.me.memberId && (ctx.leaders[themeId] || []).includes(ctx.me.memberId);
}
function canManageTask_(ctx, t) {
  return ctx.me.isTeacher || isLeader_(ctx, t.themeId) || (!!ctx.me.email && t.createdBy === ctx.me.email);
}
function canWorkTask_(ctx, t) {
  return canManageTask_(ctx, t) || (!!ctx.me.memberId && t.assignees.includes(ctx.me.memberId));
}
function canAssignTask_(ctx, themeId) {
  if (ctx.me.isTeacher) return true;
  if (!ctx.me.memberId) return false;
  return ctx.assignAll || isLeader_(ctx, themeId);
}

function readTaskHistory_() {
  const vals = sheetRows_(SHEET.TASKLOG, 7);
  if (!vals.length) return [];
  return vals.map(r => ({
    at: r[0] instanceof Date ? r[0].getTime() : 0,
    email: String(r[1]).toLowerCase(), name: String(r[2]), taskId: String(r[3]),
    action: String(r[4]), before: String(r[5]), after: String(r[6]),
  })).filter(h => h.taskId);
}

function taskView_(ctx, t, assignedByMe) {
  const nm = e => ctx.nameByEmail[e] || e;
  return {
    id: t.id, themeId: t.themeId, msId: t.msId, title: t.title, cond: t.cond, priority: t.priority,
    assignees: t.assignees, pending: t.pending, wants: t.wants, est: t.est, due: t.due, state: t.state, stuck: t.stuck,
    createdByName: nm(t.createdBy), createdByMe: !!ctx.me.email && t.createdBy === ctx.me.email,
    assignedByMe: !!assignedByMe,
    created: t.created ? Utilities.formatDate(new Date(t.created), TZ, 'M/d') : '',
    doneAt: t.doneAt ? Utilities.formatDate(new Date(t.doneAt), TZ, 'yyyy-MM-dd') : '',
    doneBy: t.doneBy,
    createdKey: t.created ? Utilities.formatDate(new Date(t.created), TZ, 'yyyy-MM-dd') : '', // バーンアップ用
    doneMs: t.doneAt, // 完了の列を新しい順に並べる用
    spent: (ctx.spent && ctx.spent[t.id]) || 0,           // 実施時間の合計
    mySpent: (ctx.mySpent && ctx.mySpent[t.id]) || {},    // 自分が記録した時間（日付 → 時間）
    remain: t.remain !== '' ? t.remain : (t.est !== '' ? Math.max(0, t.est - ((ctx.spent && ctx.spent[t.id]) || 0)) : ''),
    remainSet: t.remain !== '',
    parent: t.parent, doneNote: t.doneNote,
    ai: t.memo === 'AI案', // 🤖 AI の案から足したもの
    lastMove: (ctx.lastMove && ctx.lastMove[t.id]) || '',     // 最後に動いた日（履歴・時間の記録）
    stuckSince: t.stuck ? ((ctx.stuckSince && ctx.stuckSince[t.id]) || '') : '', // 🆘 を付けた日
    canManage: canManageTask_(ctx, t), canWork: canWorkTask_(ctx, t), canAssign: canAssignTask_(ctx, t.themeId),
  };
}

function getTasks_(ctx) {
  ctx = ctx && ctx.me ? ctx : taskContext_();
  const mine = new Set();

  ctx.lastMove = {};
  ctx.stuckSince = {};
  const day = ms => Utilities.formatDate(new Date(ms), TZ, 'yyyy-MM-dd');
  readTaskHistory_().forEach(h => {
    if (ctx.me.email && h.email === ctx.me.email && h.action === '担当に入れた' && h.after && h.after !== ctx.me.memberId) mine.add(h.taskId);
    if (!h.at) return;
    const d = day(h.at);
    if (!ctx.lastMove[h.taskId] || ctx.lastMove[h.taskId] < d) ctx.lastMove[h.taskId] = d;
    if (h.action === '困っている') ctx.stuckSince[h.taskId] = d; // 古い順に並んでいるので、最後に付けた日が残る
  });
  ctx.spent = {};
  ctx.mySpent = {};
  readTaskTimes_().forEach(r => {
    if (!ctx.lastMove[r.taskId] || ctx.lastMove[r.taskId] < r.date) ctx.lastMove[r.taskId] = r.date;
    ctx.spent[r.taskId] = (ctx.spent[r.taskId] || 0) + r.hours;
    if (r.memberId === ctx.me.memberId) {
      const m = ctx.mySpent[r.taskId] = ctx.mySpent[r.taskId] || {};
      m[r.date] = (m[r.date] || 0) + r.hours;
    }
  });
  return readTasks_().map(t => taskView_(ctx, t, mine.has(t.id)));
}

function taskNotifs_(email) {
  const vals = sheetRows_(SHEET.TASKNOTIF, 8);
  if (!vals.length || !email) return [];
  const old = Date.now() - 7 * 86400000;
  return vals
    .filter(r => String(r[2]).toLowerCase() === email && r[1] instanceof Date)
    .map(r => ({ id: String(r[0]), at: r[1].getTime(), kind: String(r[3]), taskId: String(r[4]), text: String(r[5]),
      from: String(r[6]), read: r[7] instanceof Date }))
    .filter(n => !n.read || n.at > old)
    .sort((a, b) => b.at - a.at)
    .slice(0, TASK_NOTIF_LIMIT)
    .map(n => Object.assign(n, { at: Utilities.formatDate(new Date(n.at), TZ, 'M/d HH:mm') }));
}

function logTask_(ctx, taskId, action, before, after) {
  try {
    return logTask_0_(ctx, taskId, action, before, after);
  } finally {
    sheetChanged_(SHEET.TASKLOG); // 表のキャッシュを捨てる
  }
}

function logTask_0_(ctx, taskId, action, before, after) {
  const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.TASKLOG, HEADERS[SHEET.TASKLOG]);
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 2, 1, 6).setNumberFormat('@');
  sh.getRange(row, 1, 1, 7).setValues([[new Date(), ctx.me.email, ctx.me.name || ctx.me.email, taskId, action,
    String(before == null ? '' : before), String(after == null ? '' : after)]]);
  sh.getRange(row, 1).setNumberFormat('yyyy/mm/dd hh:mm');
}

function notifyTask_(ctx, emails, kind, t, text) {
  try {
    return notifyTask_0_(ctx, emails, kind, t, text);
  } finally {
    sheetChanged_(SHEET.TASKNOTIF); // 表のキャッシュを捨てる
  }
}

function notifyTask_0_(ctx, emails, kind, t, text) {
  const to = Array.from(new Set(emails.filter(e => e && e !== ctx.me.email)));
  if (!to.length) return;
  const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.TASKNOTIF, HEADERS[SHEET.TASKNOTIF]);
  const now = new Date();
  const row = sh.getLastRow() + 1;
  sh.getRange(row, 2, to.length, 1).setNumberFormat('yyyy/mm/dd hh:mm');
  sh.getRange(row, 3, to.length, 5).setNumberFormat('@');
  sh.getRange(row, 1, to.length, 8).setValues(to.map(e => [Utilities.getUuid(), now, e, kind, t.id, text,
    ctx.me.name || ctx.me.email, '']));
}

function leaderEmails_(ctx, themeId) {
  return (ctx.leaders[themeId] || []).map(id => ctx.email[id]).filter(Boolean);
}

function shortTitle_(s) {
  return s.length > 30 ? s.slice(0, 30) + '…' : s;
}

function findTask_(id) {
  const t = readTasks_().find(x => x.id === String(id));
  if (!t) throw new Error('タスクが見つかりません（削除された可能性があります）。');
  return t;
}

function notSplit_(t) {
  if (t.state === TASK_SPLIT) throw new Error('このタスクは、もう細かく分けてあります。分けたタスクのほうを変えてください。');
}

function taskLock_(fn) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function applyAssignees_(ctx, t, next) {
  const before = t.assignees.slice();
  const added = next.filter(id => !before.includes(id));
  const removed = before.filter(id => !next.includes(id));
  added.forEach(id => {

    const self = id === ctx.me.memberId;
    if (!self && !t.wants.includes(id)) {
      if (!t.pending.includes(id)) t.pending.push(id);
      notifyTask_(ctx, [ctx.email[id]], '依頼', t,
        `${ctx.me.name || '先生'}さんが、あなたを「${shortTitle_(t.title)}」の担当に入れました。引き受けられるか答えてください`);
    } else if (!self) {

      notifyTask_(ctx, [ctx.email[id]], '担当になった', t,
        `「${shortTitle_(t.title)}」の担当になりました（${ctx.me.name || '先生'}さんが選びました）`);
    }
    t.wants = t.wants.filter(x => x !== id);
    logTask_(ctx, t.id, '担当に入れた', '', id);
  });
  removed.forEach(id => {
    t.pending = t.pending.filter(x => x !== id);
    if (id !== ctx.me.memberId) {
      notifyTask_(ctx, [ctx.email[id]], '外れた', t, `「${shortTitle_(t.title)}」の担当から外れました（${ctx.me.name || '先生'}さんが変更）`);
    }
    logTask_(ctx, t.id, '担当から外した', id, '');
  });
  t.assignees = next;
}

function saveTask(p) {
  gate_(); // 使ってよい人かを確かめる
  const ctx = taskContext_();
  if (!ctx.me.email || (!ctx.me.memberId && !ctx.me.isTeacher)) throw new Error('タスクは部員と先生だけが足せます。');
  const themeId = String(p.themeId || MS_ALL);
  if (themeId !== MS_ALL && !listThemes_().some(t => t.id === themeId)) throw new Error('班が見つかりません。');
  const title = cleanText_(p.title).replace(/\s*\n\s*/g, ' ').slice(0, 80);
  if (!title) throw new Error('内容を入れてください。');
  const cond = cleanText_(p.cond).replace(/\s*\n\s*/g, ' ').slice(0, 120);
  const priority = TASK_PRIORITIES.includes(p.priority) ? p.priority : 'できれば';
  let est = p.est === '' || p.est == null ? '' : Math.round(Number(p.est) * 2) / 2;
  if (est !== '' && (!Number.isFinite(est) || est < 0 || est > 100)) throw new Error('見込み時間は 0〜100 の数で入れてください。');
  if (est === 0) est = '';
  const due = p.due ? (parseKey_(p.due), String(p.due)) : '';
  const msId = String(p.msId || '');
  if (msId && !readMilestones_().some(m => m.id === msId)) throw new Error('つながる締切・目標が見つかりません。');
  const rawAssignees = Array.from(new Set((p.assignees || []).map(String)));

  return taskLock_(() => {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.TASK, HEADERS[SHEET.TASK]);
    const now = Date.now();
    if (p.id) {
      const t = findTask_(p.id);
      notSplit_(t);
      if (!canWorkTask_(ctx, t) && !canAssignTask_(ctx, t.themeId)) throw new Error('このタスクは変更できません。');
      const changes = [];
      const set = (key, label, v, fmt) => {
        if (String(t[key]) === String(v)) return;
        changes.push([label, fmt ? fmt(t[key]) : t[key], fmt ? fmt(v) : v]);
        t[key] = v;
      };
      if (canWorkTask_(ctx, t)) {
        if (themeId !== t.themeId && !canManageTask_(ctx, t)) throw new Error('班を変えられるのは、作った人・リーダー・先生だけです。');
        set('themeId', '班を変更', themeId);
        set('title', '内容を変更', title);
        set('cond', '完了の条件を変更', cond);
        set('priority', '優先度を変更', priority);
        set('est', '見込み時間を変更', est);
        set('due', '期限を変更', due);
        set('msId', 'つながる締切を変更', msId);
      }
      const assignees = rawAssignees.filter(id => ctx.studentIds.has(id) || t.assignees.includes(id)); // 在籍でなくなった人もそのまま残せる
      const same = assignees.length === t.assignees.length && assignees.every(id => t.assignees.includes(id));
      if (!same) {
        if (!canAssignTask_(ctx, t.themeId)) throw new Error('担当を変えられるのは、その班のリーダーと先生だけです。');
        applyAssignees_(ctx, t, assignees);
      }
      changes.forEach(c => logTask_(ctx, t.id, c[0], c[1], c[2]));
      t.updated = now;
      writeTask_(sh, t);
    } else {
      const assignees = rawAssignees.filter(id => ctx.studentIds.has(id));
      if (assignees.some(id => id !== ctx.me.memberId) && !canAssignTask_(ctx, themeId)) {
        throw new Error('ほかの人を担当に入れられるのは、その班のリーダーと先生だけです。');
      }
      const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
      const maxNo = Math.max(0, ...rows.map(r => { const m = String(r[0]).match(/^K(\d+)$/); return m ? Number(m[1]) : 0; }));
      const t = { row: sh.getLastRow() + 1, id: 'K' + String(maxNo + 1).padStart(4, '0'), themeId, msId, title, cond, priority,
        assignees: [], pending: [], wants: [], est, due, state: '未着手', stuck: '', createdBy: ctx.me.email,
        created: now, updated: now, doneAt: 0, doneBy: '', memo: '', remain: '' };
      logTask_(ctx, t.id, '作成', '', title);
      applyAssignees_(ctx, t, assignees);
      writeTask_(sh, t);
    }
    return { tasks: getTasks_(ctx) };
  });
}

function setTaskState(id, state) {
  gate_(); // 使ってよい人かを確かめる
  const ctx = taskContext_();
  if (!TASK_STATES.includes(state)) throw new Error('状態が正しくありません。');
  return taskLock_(() => {
    const t = findTask_(id);
    notSplit_(t);
    if (!canWorkTask_(ctx, t)) throw new Error('このタスクの状態は、担当・作った人・リーダー・先生が変えられます。');
    if (state === '中止' && !canManageTask_(ctx, t)) throw new Error('中止にできるのは、作った人・リーダー・先生だけです。');
    if (t.state === state) return { tasks: getTasks_(ctx) };
    logTask_(ctx, t.id, '状態を変更', t.state, state);
    t.state = state;

    if (state === '完了' || state === '中止') t.pending = [];
    if (state === '完了') {
      t.doneAt = Date.now();
      t.doneBy = ctx.me.name || ctx.me.email;
      t.stuck = '';

      const assigners = readTaskHistory_().filter(h => h.taskId === t.id && h.action === '担当に入れた').map(h => h.email);
      notifyTask_(ctx, leaderEmails_(ctx, t.themeId).concat([t.createdBy], assigners), '完了', t,
        `「${shortTitle_(t.title)}」が完了しました（${t.doneBy}さん）`);
    } else {
      t.doneAt = 0;
      t.doneBy = '';
    }
    t.updated = Date.now();
    writeTask_(SpreadsheetApp.getActive().getSheetByName(SHEET.TASK), t);
    return { tasks: getTasks_(ctx) };
  });
}

function respondTask(id, accept) {
  gate_(); // 使ってよい人かを確かめる
  const ctx = taskContext_();
  return taskLock_(() => {
    const t = findTask_(id);
    const me = ctx.me.memberId;
    if (!me || !t.pending.includes(me)) return { tasks: getTasks_(ctx) };
    t.pending = t.pending.filter(x => x !== me);
    if (accept) {
      logTask_(ctx, t.id, '引き受けた', '', me);
    } else {
      t.assignees = t.assignees.filter(x => x !== me);
      logTask_(ctx, t.id, 'むずかしい', me, '');
      const by = readTaskHistory_().filter(h => h.taskId === t.id && h.action === '担当に入れた' && h.after === me).pop();
      notifyTask_(ctx, [by ? by.email : t.createdBy].concat(leaderEmails_(ctx, t.themeId)), 'むずかしい', t,
        `${ctx.me.name}さんは「${shortTitle_(t.title)}」の担当がむずかしいそうです。担当から外れました`);
    }
    t.updated = Date.now();
    writeTask_(SpreadsheetApp.getActive().getSheetByName(SHEET.TASK), t);
    return { tasks: getTasks_(ctx) };
  });
}

function wantTask(id, on) {
  gate_(); // 使ってよい人かを確かめる
  const ctx = taskContext_();
  const me = ctx.me.memberId;
  if (!me) throw new Error('「やってみたい」は部員だけが押せます。');
  return taskLock_(() => {
    const t = findTask_(id);
    notSplit_(t);
    if (t.assignees.includes(me)) return { tasks: getTasks_(ctx) };
    const has = t.wants.includes(me);
    if (on && !has) {
      t.wants.push(me);
      logTask_(ctx, t.id, 'やってみたい', '', me);
      notifyTask_(ctx, leaderEmails_(ctx, t.themeId).concat([t.createdBy]), 'やってみたい', t,
        `${ctx.me.name}さんが「${shortTitle_(t.title)}」をやってみたいそうです`);
    } else if (!on && has) {
      t.wants = t.wants.filter(x => x !== me);
      logTask_(ctx, t.id, 'やってみたいを取り消し', me, '');
    } else {
      return { tasks: getTasks_(ctx) };
    }
    t.updated = Date.now();
    writeTask_(SpreadsheetApp.getActive().getSheetByName(SHEET.TASK), t);
    return { tasks: getTasks_(ctx) };
  });
}

function setTaskStuck(id, reason) {
  gate_(); // 使ってよい人かを確かめる
  const ctx = taskContext_();
  const text = cleanText_(reason).replace(/\s*\n\s*/g, ' ').slice(0, 60);
  return taskLock_(() => {
    const t = findTask_(id);
    if (!canWorkTask_(ctx, t)) throw new Error('このタスクは、担当・作った人・リーダー・先生が変えられます。');
    notSplit_(t);
    if (t.stuck === text) return { tasks: getTasks_(ctx) };
    logTask_(ctx, t.id, text ? '困っている' : '困っているを取り消し', t.stuck, text);
    t.stuck = text;
    if (text) {
      notifyTask_(ctx, leaderEmails_(ctx, t.themeId).concat(ctx.teachers), '困っている', t,
        `🆘「${shortTitle_(t.title)}」：${text}（${ctx.me.name || ctx.me.email}さん）`);
    }
    t.updated = Date.now();
    writeTask_(SpreadsheetApp.getActive().getSheetByName(SHEET.TASK), t);
    return { tasks: getTasks_(ctx) };
  });
}

function deleteTask(id) {
  gate_(); // 使ってよい人かを確かめる
  try {
    return deleteTask0_(id);
  } finally {
    sheetChanged_(SHEET.TASK); // 表のキャッシュを捨てる
  }
}

function deleteTask0_(id) {
  const ctx = taskContext_();
  return taskLock_(() => {
    const t = findTask_(id);
    notSplit_(t); // かけた時間の記録と、分けたタスクの「元」が残っているため
    if (!canManageTask_(ctx, t)) throw new Error('削除できるのは、作った人・リーダー・先生だけです。');
    logTask_(ctx, t.id, '削除', t.title, '');
    SpreadsheetApp.getActive().getSheetByName(SHEET.TASK).getRange(t.row, 12).setValue('削除');
    return { tasks: getTasks_(ctx) };
  });
}

function getTaskHistory(id) {
  gate_(); // 使ってよい人かを確かめる
  const ctx = taskContext_();
  const nm = v => String(v).split(',').filter(Boolean).map(x => ctx.name[x] || RETIRED_LABEL_).join('・'); // 名簿にいない部員ID＝退会したメンバー
  return readTaskHistory_().filter(h => h.taskId === String(id)).map(h => ({
    at: Utilities.formatDate(new Date(h.at), TZ, 'M/d HH:mm'), name: h.name, action: h.action,
    before: /担当|むずかしい|引き受け|やってみたい/.test(h.action) ? nm(h.before) : h.before,
    after: /担当|むずかしい|引き受け|やってみたい/.test(h.action) ? nm(h.after) : h.after,
  }));
}

function markTaskNotifsRead(ids) {
  gate_(); // 使ってよい人かを確かめる
  try {
    return markTaskNotifsRead0_(ids);
  } finally {
    sheetChanged_(SHEET.TASKNOTIF); // 表のキャッシュを捨てる
  }
}

function markTaskNotifsRead0_(ids) {
  const me = me_();
  if (!me.email || !Array.isArray(ids) || !ids.length) return true;
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.TASKNOTIF);
  if (!sh || sh.getLastRow() < 2) return true;
  const want = new Set(ids.map(String));
  const now = new Date();
  taskLock_(() => {
    if (PERF_) perfRead_(sh.getName(), sh.getLastRow() - 1);
    sh.getRange(2, 1, sh.getLastRow() - 1, 8).getValues().forEach((r, i) => {
      if (want.has(String(r[0])) && String(r[2]).toLowerCase() === me.email && !(r[7] instanceof Date)) {
        sh.getRange(i + 2, 8).setValue(now).setNumberFormat('yyyy/mm/dd hh:mm');
      }
    });
  });
  return true;
}

const SPLIT_MAX = 15; // 一度に分けられる数

function splitTask(id, p) {
  gate_(); // 使ってよい人かを確かめる
  const ctx = taskContext_();
  p = p || {};
  const line = (v, n) => cleanText_(v).replace(/\s*\n\s*/g, ' ').slice(0, n);
  const items = (Array.isArray(p.items) ? p.items : []).map(x => {
    const est = x.est === '' || x.est == null ? '' : Math.round(Number(x.est) * 2) / 2;
    if (est !== '' && (!Number.isFinite(est) || est < 0 || est > 100)) throw new Error('時間は 0〜100 の数で入れてください。');
    return { title: line(x.title, 80), est: est === 0 ? '' : est, who: Array.from(new Set((Array.isArray(x.who) ? x.who : []).map(String).filter(Boolean))) };
  }).filter(x => x.title);
  const doneNote = line(p.doneNote, 120);
  if (items.length > SPLIT_MAX) throw new Error(`一度に分けられるのは${SPLIT_MAX}個までです。`);
  return taskLock_(() => {
    const t = findTask_(id);
    if (!canWorkTask_(ctx, t)) throw new Error('このタスクを分けられるのは、担当・作った人・リーダー・先生です。');
    const again = t.state === TASK_SPLIT;
    if (!again && t.state !== '未着手' && t.state !== '進行中') throw new Error('終わったタスクは分けられません。');
    if (!again && !items.length) throw new Error('これからやる分を書いてください。全部終わっているときは「✓ 完了」を押してください。');
    if (!again && items.length < 2 && !doneNote) throw new Error('2つ以上に分けるか、「もう終わった分」を書いてください。');
    if (again && !items.length && doneNote === t.doneNote) return { tasks: getTasks_(ctx) };
    items.forEach(x => x.who.forEach(m => {
      if (!ctx.studentIds.has(m)) throw new Error('担当に選んだ部員が見つかりません。');
      if (m === ctx.me.memberId || t.assignees.includes(m)) return;
      if (!canAssignTask_(ctx, t.themeId)) throw new Error('ほかの人を担当に入れられるのは、その班のリーダーと先生だけです。');
    }));
    const ss = SpreadsheetApp.getActive();
    ensureHeaderColumns_(ss); // 「元のタスク」「終わった分」の見出しがまだないとき
    const sh = ss.getSheetByName(SHEET.TASK);
    const rows = sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues();
    let no = Math.max(0, ...rows.map(r => { const m = String(r[0]).match(/^K(\d+)$/); return m ? Number(m[1]) : 0; }));
    const now = Date.now();
    items.forEach(x => {
      no++;
      const c = { row: sh.getLastRow() + 1, id: 'K' + String(no).padStart(4, '0'), themeId: t.themeId, msId: t.msId, title: x.title, cond: '',
        priority: t.priority, assignees: [], pending: [], wants: x.who.length ? [] : t.wants.slice(), est: x.est, due: t.due, state: '未着手', stuck: '',
        createdBy: ctx.me.email, created: now, updated: now, doneAt: 0, doneBy: '', memo: '', remain: '', parent: t.id, doneNote: '' };
      logTask_(ctx, c.id, '作成（✂ 分けた）', t.title, x.title);

      x.who.filter(m => t.assignees.includes(m)).forEach(m => {
        c.assignees.push(m);
        if (t.pending.includes(m)) c.pending.push(m);
        logTask_(ctx, c.id, '担当に入れた', '', m);
      });
      if (x.who.length > c.assignees.length) {
        c.wants = t.wants.slice(); // 元のタスクで手を挙げていた人なら、確認なしで担当になる
        applyAssignees_(ctx, c, x.who);
        c.wants = [];
      }
      writeTask_(sh, c);
    });
    if (items.length) {
      logTask_(ctx, t.id, again ? '分けたタスクを足した' : TASK_SPLIT, again ? '' : t.state, items.map(x => x.title).join('／'));
      notifyTask_(ctx, t.assignees.concat(t.wants).map(m => ctx.email[m]).concat([t.createdBy]), TASK_SPLIT, t,
        again ? `「${shortTitle_(t.title)}」に、分けたタスクが${items.length}個足されました` : `「${shortTitle_(t.title)}」が${items.length}個のタスクに分かれました`);
    }
    if (doneNote !== t.doneNote) logTask_(ctx, t.id, '終わった分を変更', t.doneNote, doneNote);
    t.doneNote = doneNote;
    if (!again) {
      t.state = TASK_SPLIT;
      t.doneAt = now; // 分けた日（バーンアップで、この日からは「かけた時間」だけを元のタスクの量にする）
      t.doneBy = ctx.me.name || ctx.me.email;
    }
    t.updated = now;
    writeTask_(sh, t);
    return { tasks: getTasks_(ctx) };
  });
}

function unsplitTask(id) {
  gate_(); // 使ってよい人かを確かめる
  const ctx = taskContext_();
  return taskLock_(() => {
    const t = findTask_(id);
    if (t.state !== TASK_SPLIT) return { tasks: getTasks_(ctx) };
    if (!canWorkTask_(ctx, t)) throw new Error('元に戻せるのは、担当・作った人・リーダー・先生です。');
    const kids = readTasks_().filter(c => c.parent === t.id);
    const timed = new Set(readTaskTimes_().map(r => r.taskId));
    const used = kids.find(c => c.state !== '未着手' || timed.has(c.id));
    if (used) throw new Error(`「${shortTitle_(used.title)}」をもう始めているので、元に戻せません。`);
    if (kids.some(c => !canManageTask_(ctx, c))) throw new Error('元に戻せるのは、分けた人・リーダー・先生だけです。');
    const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.TASK);
    kids.forEach(c => { logTask_(ctx, c.id, '削除', c.title, ''); sh.getRange(c.row, 12).setValue('削除'); });
    const log = readTaskHistory_().filter(h => h.taskId === t.id && h.action === TASK_SPLIT).pop();
    t.state = log && log.before === '未着手' ? '未着手' : '進行中';
    t.doneAt = 0;
    t.doneBy = '';
    t.updated = Date.now();
    logTask_(ctx, t.id, '分けるのをやめた', '', '');
    writeTask_(sh, t); // 表のキャッシュもここで捨てる
    return { tasks: getTasks_(ctx) };
  });
}

function readTaskTimes_() {
  const vals = sheetRows_(SHEET.TASKTIME, 4);
  if (!vals.length) return [];
  return vals.map((r, i) => ({
    row: i + 2, date: r[0] instanceof Date ? dkey_(r[0]) : '', memberId: String(r[1]), taskId: String(r[2]),
    hours: Number(r[3]) || 0,
  })).filter(r => r.date && r.taskId && r.hours);
}

function addTaskTime(id, date, hours) {
  gate_(); // 使ってよい人かを確かめる
  try {
    return addTaskTime0_(id, date, hours);
  } finally {
    sheetChanged_(SHEET.TASKTIME, SHEET.TASK); // 表のキャッシュを捨てる
  }
}

function addTaskTime0_(id, date, hours) {
  const ctx = taskContext_();
  const me = ctx.me.memberId;
  if (!me) throw new Error('時間は担当の部員が入れます。');
  parseKey_(date);
  const h = Math.round(Number(hours) * 2) / 2;
  if (!h || Math.abs(h) > 8) throw new Error('時間が正しくありません。');
  return taskLock_(() => {
    const t = findTask_(id);
    if (!t.assignees.includes(me)) throw new Error('自分が担当しているタスクだけ、時間を入れられます。');
    const ss = SpreadsheetApp.getActive();
    const sh = ensureSheet_(ss, SHEET.TASKTIME, HEADERS[SHEET.TASKTIME]);
    const all = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues() : [];
    const i = all.findIndex(r => r[0] instanceof Date && dkey_(r[0]) === date && String(r[1]) === me && String(r[2]) === t.id);
    const cur = i >= 0 ? Number(all[i][3]) || 0 : 0;
    const next = Math.max(0, cur + h);
    const used = next - cur;
    if (!used) return { tasks: getTasks_(ctx) };
    if (i >= 0) {
      sh.getRange(i + 2, 4, 1, 3).setValues([[next, '', new Date()]]);
    } else {
      const row = sh.getLastRow() + 1;
      sh.getRange(row, 2, 1, 2).setNumberFormat('@');
      sh.getRange(row, 1, 1, 6).setValues([[parseKey_(date), me, t.id, next, '', new Date()]]);
      sh.getRange(row, 1).setNumberFormat('yyyy/mm/dd');
    }
    logTask_(ctx, t.id, '時間を記録', '', `${date} ${used > 0 ? '＋' : ''}${used}時間`);
    if (t.remain !== '') t.remain = Math.max(0, t.remain - used);
    if (used > 0 && t.state === '未着手') { logTask_(ctx, t.id, '状態を変更', '未着手', '進行中'); t.state = '進行中'; }
    t.updated = Date.now();
    writeTask_(ss.getSheetByName(SHEET.TASK), t);
    return { tasks: getTasks_(ctx) };
  });
}

function setTaskRemaining(id, hours) {
  gate_(); // 使ってよい人かを確かめる
  const ctx = taskContext_();
  const h = Math.round(Number(hours) * 2) / 2;
  if (!Number.isFinite(h) || h < 0 || h > 100) throw new Error('残り時間は 0〜100 の数で入れてください。');
  return taskLock_(() => {
    const t = findTask_(id);
    notSplit_(t);
    if (!canWorkTask_(ctx, t)) throw new Error('このタスクは、担当・作った人・リーダー・先生が変えられます。');
    if (t.remain === h) return { tasks: getTasks_(ctx) };
    logTask_(ctx, t.id, '残り時間を変更', t.remain === '' ? '' : t.remain + '時間', h + '時間');
    t.remain = h;
    t.updated = Date.now();
    writeTask_(SpreadsheetApp.getActive().getSheetByName(SHEET.TASK), t);
    return { tasks: getTasks_(ctx) };
  });
}

function availHours_(cfg) {
  const num = (v, d) => (v === '' || v == null || !Number.isFinite(Number(v)) ? d : Math.max(0, Number(v)));
  return { weekday: num(cfg['平日の時間'], 1), holiday: num(cfg['休日の時間'], 3) };
}

function readAvail_() {
  const vals = sheetRows_(SHEET.AVAIL, 6);
  if (!vals.length) return [];
  return vals.map((r, i) => {
    const h = String(r[2] == null ? '' : r[2]).trim();
    return {
      row: i + 2,
      date: r[0] instanceof Date ? dkey_(r[0]) : '',
      memberId: String(r[1] || '').trim(),
      hours: /^(来られない|休み|欠席|×|✕|x)$/i.test(h) ? 0 : h === '' ? NaN : Number(h),
      memo: String(r[3] || ''),
      raw: r,
    };
  }).filter(a => a.date && a.memberId && Number.isFinite(a.hours));
}

function availView_(me) {
  const from = dkey_(new Date(Date.now() - 7 * 86400000));
  return readAvail_().filter(a => a.date >= from).map(a => ({
    date: a.date, memberId: a.memberId, hours: a.hours,
    memo: me.isTeacher || a.memberId === me.memberId ? a.memo : '',
  }));
}

function futureAbsent_(logRows) {
  const today = dkey_(new Date());
  return logRows.filter(r => r.date >= today && r.attend === '欠席').map(r => r.date + '|' + r.memberId);
}

function saveAvail(memberId, rows) {
  gate_(); // 使ってよい人かを確かめる
  const members = readTable_(SHEET.MEMBERS).filter(m => m['部員ID'] && m['氏名']);
  const me = currentUser_(members, getConfig_());
  memberId = String(memberId || '').trim();
  if (!me.email) throw new Error('ログイン中のアカウントを確認できません。');
  if (!me.isTeacher && me.memberId !== memberId) throw new Error('入れられるのは自分の都合だけです。');
  if (!members.some(m => String(m['部員ID']) === memberId && !isStaff_(m))) throw new Error('部員が見つかりません。');
  if (!Array.isArray(rows) || rows.length > 100) throw new Error('入れ方が正しくありません。');
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.AVAIL, HEADERS[SHEET.AVAIL]);
    const n = Math.max(sh.getLastRow() - 1, 0);
    let all = n ? sh.getRange(2, 1, n, 6).getValues() : [];
    const now = new Date();
    rows.forEach(x => {
      const date = parseKey_(String(x.date || ''));
      const key = dkey_(date);
      all = all.filter(r => !(r[0] instanceof Date && dkey_(r[0]) === key && String(r[1]).trim() === memberId));
      if (x.hours === '' || x.hours == null) return;
      const h = Number(x.hours);
      if (!Number.isFinite(h) || h < 0 || h > 12 || Math.round(h * 2) !== h * 2) throw new Error('時間は 0〜12 の 0.5 きざみで入れてください。');
      let memo = String(x.memo || '').trim().slice(0, 100);
      if (/^[=+\-@]/.test(memo)) memo = "'" + memo;
      all.push([date, memberId, h, memo, me.email, now]);
    });
    all.sort((a, b) => (a[0] instanceof Date ? a[0].getTime() : 0) - (b[0] instanceof Date ? b[0].getTime() : 0));
    if (n) sh.getRange(2, 1, n, 6).clearContent();
    if (all.length) {
      sh.getRange(2, 2, all.length, 1).setNumberFormat('@');
      sh.getRange(2, 1, all.length, 6).setValues(all);
      sh.getRange(2, 1, all.length, 1).setNumberFormat('yyyy/mm/dd');
      sh.getRange(2, 6, all.length, 1).setNumberFormat('yyyy/mm/dd hh:mm');
    }
  } finally {
    sheetChanged_(SHEET.AVAIL); lock.releaseLock();
  }
  return availView_(me);
}

function addTaskDrafts(p) {
  gate_(); // 使ってよい人かを確かめる
  try {
    return addTaskDrafts0_(p);
  } finally {
    sheetChanged_(SHEET.TASK, SHEET.TASKLOG); // 表のキャッシュを捨てる
  }
}

function addTaskDrafts0_(p) {
  const ctx = taskContext_();
  if (!ctx.me.email || (!ctx.me.memberId && !ctx.me.isTeacher)) throw new Error('タスクは部員と先生だけが足せます。');
  if (!aiConsultOn_()) throw new Error('「AI に相談」は使わない設定になっています。');
  const themeId = String(p && p.themeId || MS_ALL);
  if (themeId !== MS_ALL && !listThemes_().some(x => x.id === themeId)) throw new Error('班が見つかりません。');
  const msId = String(p && p.msId || '');
  if (msId && !readMilestones_().some(m => m.id === msId)) throw new Error('つながる締切・目標が見つかりません。');
  const items = (p && Array.isArray(p.items) ? p.items : []).map(x => {
    const title = cleanText_(x.title).replace(/\s*\n\s*/g, ' ').slice(0, 80);
    let est = x.est === '' || x.est == null ? '' : Math.round(Number(x.est) * 2) / 2;
    if (est !== '' && (!Number.isFinite(est) || est <= 0 || est > 100)) est = '';
    return { title, est, priority: TASK_PRIORITIES.includes(x.priority) ? x.priority : 'できれば',
      cond: cleanText_(x.cond).replace(/\s*\n\s*/g, ' ').slice(0, 120) };
  }).filter(x => x.title);
  if (!items.length) throw new Error('足すタスクがありません。');
  if (items.length > 30) throw new Error('一度に足せるのは30件までです。');
  return taskLock_(() => {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.TASK, HEADERS[SHEET.TASK]);
    const rows = sh.getLastRow() > 1 ? sh.getRange(2, 1, sh.getLastRow() - 1, 1).getValues() : [];
    let no = Math.max(0, ...rows.map(r => { const m = String(r[0]).match(/^K(\d+)$/); return m ? Number(m[1]) : 0; }));
    const now = Date.now();
    items.forEach(x => {
      no++;
      const task = { row: sh.getLastRow() + 1, id: 'K' + String(no).padStart(4, '0'), themeId, msId, title: x.title, cond: x.cond,
        priority: x.priority, assignees: [], pending: [], wants: [], est: x.est, due: '', state: '未着手', stuck: '',
        createdBy: ctx.me.email, created: now, updated: now, doneAt: 0, doneBy: '', memo: 'AI案', remain: '' };
      logTask_(ctx, task.id, '作成（🤖 AI の案から）', '', x.title);
      writeTask_(sh, task);
    });
    return { tasks: getTasks_(ctx) };
  });
}

const AI_JOURNAL_DAYS = 21; // 最近3週間
const AI_JOURNAL_MAX = 60;  // 多すぎるときは新しいほうから

function aiJournal(themeId) {
  gate_(); // 使ってよい人かを確かめる
  const members = readTable_(SHEET.MEMBERS).filter(m => m['部員ID'] && m['氏名']);
  const me = currentUser_(members, getConfig_());
  if (!me.memberId && !me.isTeacher) throw new Error('部員と先生だけが使えます。');
  if (!aiConsultOn_()) throw new Error('「AI に相談」は使わない設定になっています（先生が「🎨 アプリの表示」で入れられます）。');
  themeId = String(themeId || MS_ALL);
  const from = dkey_(new Date(Date.now() - AI_JOURNAL_DAYS * 86400000));
  const belong = readBelongMap_();
  let rows = readLog_().filter(r => r.date >= from && (r.plan || r.done || r.next) &&
    (themeId === MS_ALL || r.themeId === themeId || (!r.themeId && (belong[r.memberId] || []).includes(themeId))))
    .sort((a, b) => (a.date < b.date ? -1 : a.date > b.date ? 1 : a.memberId < b.memberId ? -1 : 1));
  if (rows.length > AI_JOURNAL_MAX) rows = rows.slice(-AI_JOURNAL_MAX);

  const label = {};
  let n = 0;
  const nextLabel = () => { const i = n++; return '部員' + String.fromCharCode(65 + (i % 26)) + (i >= 26 ? Math.floor(i / 26) : ''); };
  rows.forEach(r => { if (!label[r.memberId]) label[r.memberId] = nextLabel(); });
  const pairs = [];
  const seen = {};
  members.forEach(m => {
    const id = String(m['部員ID']);
    const teacher = isStaff_(m);
    if (!teacher && !label[id]) label[id] = nextLabel();
    const to = teacher ? (String(m['区分']).trim() === '指導者' ? '指導者' : '先生') : label[id];
    const full = normalizeName(m['氏名']);
    const parts = full.split(' ');
    const add = (from, word) => { if (from && from.length >= 2) { pairs.push([from, word]); seen[from] = (seen[from] || 0) + 1; } };
    if (teacher) { add(full.replace(/ /g, '') + '先生', '先生'); add(parts[0] + '先生', '先生'); }
    add(full, to);
    add(full.replace(/ /g, ''), to);
    if (parts.length > 1) { add(parts[0], to); add(parts[1], to); }

    parts.filter(p => p.length === 1).forEach(p => ['さん', 'くん', 'ちゃん'].forEach(k => add(p + k, to + k)));
  });

  const map = pairs.map(([f, t]) => [f, seen[f] > 1 ? '（名前）' : t]).sort((a, b) => b[0].length - a[0].length);
  const clean = s => {
    let t = String(s || '').replace(/[\w.+-]+@[\w-]+\.[\w.-]+/g, '（メール）').replace(/\s*\n\s*/g, ' ').trim();
    map.forEach(([f, to]) => { t = t.split(f).join(to); });
    return t.length > 200 ? t.slice(0, 200) + '…' : t;
  };
  return {
    days: AI_JOURNAL_DAYS,
    rows: rows.map(r => ({ date: r.date, who: label[r.memberId], plan: clean(r.plan), done: clean(r.done), next: clean(r.next) })),
  };
}

const CHAT_ABS_BY = 'ハコチャット'; // 都合シートの「更新者」。この行だけを自動で書き換える
const CHAT_ABS_MEMO = { 欠席: 'ハコチャットの欠席連絡（欠席）', 遅刻: 'ハコチャットの欠席連絡（遅刻）', 早退: 'ハコチャットの欠席連絡（早退）' };

function chatDataId_() {
  return PropertiesService.getScriptProperties().getProperty('CHAT_DATA_ID') || '';
}

function checkChatData_(url) {
  const s = String(url || '').trim();
  const m = s.match(/\/d\/([\w-]{20,})/) || s.match(/^([\w-]{20,})$/);
  if (!m) throw new Error('ハコチャットのデータのスプレッドシートの URL（https://docs.google.com/spreadsheets/d/… の形）を貼ってください。');
  let ss;
  try { ss = SpreadsheetApp.openById(m[1]); } catch (e) {
    throw new Error('そのスプレッドシートを開けませんでした。ハコチャットを公開した先生のアカウントで、このアプリも公開しているか確かめてください。');
  }
  const posts = ss.getSheetByName('投稿');
  const head = posts && posts.getLastColumn() ? posts.getRange(1, 1, 1, posts.getLastColumn()).getValues()[0].map(String) : [];
  if (!head.includes('欠席：生徒ID') || !head.includes('欠席：日付')) throw new Error('そのスプレッドシートには、ハコチャットの欠席連絡（「投稿」シートの「欠席：日付」の列）が見つかりません。ハコチャットの左下の「データのスプレッドシート」から開いた URL を貼ってください。');
  return m[1];
}

function readByHeader_(sh) {
  if (!sh || sh.getLastRow() < 2) return [];
  const v = sh.getDataRange().getValues();
  const head = v[0].map(h => String(h).trim());
  return v.slice(1).map(r => { const o = {}; head.forEach((h, i) => { o[h] = r[i]; }); return o; });
}

function syncChatAbsence_() {
  const id = chatDataId_();
  if (!id) return null;
  const chat = SpreadsheetApp.openById(id);
  const today = dkey_(new Date());

  const chatMail = new Map(readByHeader_(chat.getSheetByName('メンバー'))
    .map(r => [String(r['ID'] || '').trim(), String(r['メールアドレス'] || '').trim().toLowerCase()]).filter(x => x[0] && x[1]));

  const members = readTable_(SHEET.MEMBERS).filter(m => m['部員ID'] && m['氏名'] && !isStaff_(m));
  const midByMail = new Map(members.map(m => [String(m['メール'] || '').trim().toLowerCase(), String(m['部員ID'])]).filter(x => x[0]));
  const weekendOff = new Set(members.filter(m => String(m['土日']).trim() === 'なし').map(m => String(m['部員ID'])));
  const cfg = getConfig_();
  const H = availHours_(cfg);
  const cal = new Map(calendarDays_().map(d => [d.date, d]));
  const isHoliday = k => { const d = cal.get(k); if (d && (d.holiday || d.wd === '土' || d.wd === '日')) return true; const w = parseKey_(k).getDay(); return w === 0 || w === 6; };
  const baseHours = (k, mid) => (isHoliday(k) ? (weekendOff.has(mid) ? 0 : H.holiday) : H.weekday);
  const half = h => Math.round(h) / 2; // 半分を 0.5 きざみに（1→0.5、3→1.5）

  const want = new Map(); // '日付|部員ID' → { hours, memo }
  let skipped = 0;
  readByHeader_(chat.getSheetByName('投稿')).forEach(p => {
    const raw = p['欠席：日付'];
    if (!raw || String(p['削除'] || '').trim()) return;
    const date = raw instanceof Date ? dkey_(raw) : (String(raw).trim().match(/^\d{4}-\d{2}-\d{2}$/) || [''])[0];
    if (!date || date < today) return;
    const kind = String(p['欠席：種類'] || '').trim();
    if (!CHAT_ABS_MEMO[kind]) return;
    const mid = midByMail.get(chatMail.get(String(p['欠席：生徒ID'] || '').trim()) || '');
    if (!mid) { skipped++; return; } // ハコ日誌の部員と結びつかない（メールアドレスがちがう・部員でない）
    const hours = kind === '欠席' ? 0 : half(baseHours(date, mid));
    const k = date + '|' + mid;
    const cur = want.get(k);
    if (!cur || hours < cur.hours) want.set(k, { hours, memo: CHAT_ABS_MEMO[kind] });
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const sh = ensureSheet_(SpreadsheetApp.getActive(), SHEET.AVAIL, HEADERS[SHEET.AVAIL]);
    const n = Math.max(sh.getLastRow() - 1, 0);
    const all = n ? sh.getRange(2, 1, n, 6).getValues() : [];
    const keyOf = r => (r[0] instanceof Date ? dkey_(r[0]) : '') + '|' + String(r[1]).trim();
    const isAuto = r => String(r[4]).trim() === CHAT_ABS_BY;

    const manual = new Set(all.filter(r => !isAuto(r)).map(keyOf));

    const oldAuto = new Map(all.filter(r => isAuto(r) && r[0] instanceof Date && dkey_(r[0]) >= today).map(r => [keyOf(r), r]));
    const next = all.filter(r => !(isAuto(r) && r[0] instanceof Date && dkey_(r[0]) >= today));
    let added = 0;
    const now = new Date();
    want.forEach((w, k) => {
      if (manual.has(k)) return;
      const old = oldAuto.get(k);
      if (old && Number(old[2]) === w.hours && String(old[3]) === w.memo) { next.push(old); return; } // 変わっていない
      const [date, mid] = k.split('|');
      next.push([parseKey_(date), mid, w.hours, w.memo, CHAT_ABS_BY, now]);
      if (!old) added++;
    });
    const removed = [...oldAuto.keys()].filter(k => !want.has(k) || manual.has(k)).length;
    const sig = rows => rows.map(r => keyOf(r) + '|' + r[2] + '|' + r[3]).sort().join('\n');
    const changed = sig(next) !== sig(all);
    if (changed) {
      next.sort((a, b) => (a[0] instanceof Date ? a[0].getTime() : 0) - (b[0] instanceof Date ? b[0].getTime() : 0));
      if (n) sh.getRange(2, 1, n, 6).clearContent();
      if (next.length) {
        sh.getRange(2, 1, next.length, 6).setValues(next);
        sh.getRange(2, 1, next.length, 1).setNumberFormat('yyyy/mm/dd');
        sh.getRange(2, 6, next.length, 1).setNumberFormat('yyyy/mm/dd hh:mm');
      }
    }
    return { added, removed, skipped };
  } finally {
    sheetChanged_(SHEET.AVAIL); lock.releaseLock();
  }
}

function clearChatAbsence_() {
  const sh = SpreadsheetApp.getActive().getSheetByName(SHEET.AVAIL);
  if (!sh || sh.getLastRow() < 2) return;
  const today = dkey_(new Date());
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const n = sh.getLastRow() - 1;
    const all = sh.getRange(2, 1, n, 6).getValues();
    const next = all.filter(r => !(String(r[4]).trim() === CHAT_ABS_BY && r[0] instanceof Date && dkey_(r[0]) >= today));
    if (next.length === all.length) return;
    sh.getRange(2, 1, n, 6).clearContent();
    if (next.length) sh.getRange(2, 1, next.length, 6).setValues(next);
  } finally {
    sheetChanged_(SHEET.AVAIL); lock.releaseLock();
  }
}

const RETIRED_LABEL_ = '（退会したメンバー）';

function retireList() {
  adminOnly_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.isTeacher) throw new Error('先生だけが使えます。');
  return readTable_(SHEET.MEMBERS)
    .filter(m => m['部員ID'] && m['区分'] !== '教員')
    .map(m => ({ id: String(m['部員ID']), name: normalizeName(m['氏名']), grade: String(m['学年'] || ''), coach: String(m['区分']).trim() === '指導者',
      enrolled: isEnrolled_(m['在籍']) }))
    .sort((a, b) => (a.enrolled - b.enrolled) || b.grade.localeCompare(a.grade) || a.id.localeCompare(b.id));
}

function previewRetire(ids) {
  adminOnly_(); // 使ってよい人かを確かめる
  return retire_(ids, true);
}

function retireMembers(ids) {
  adminOnly_(); // 使ってよい人かを確かめる
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    return retire_(ids, false);
  } finally {
    sheetChanged_(); // 表のキャッシュを全部捨てる
    lock.releaseLock();
  }
}

function retire_(ids, dryRun) {
  const me = me_();
  if (!me.isTeacher) throw new Error('先生だけが使えます。');
  ids = Array.from(new Set((ids || []).map(String).filter(Boolean)));
  if (!ids.length) throw new Error('部員を選んでください。');
  const members = readTable_(SHEET.MEMBERS).filter(m => ids.includes(String(m['部員ID'])));
  if (members.some(m => m['区分'] === '教員')) throw new Error('先生は選べません。');
  if (members.length !== ids.length) throw new Error('名簿にいない部員が含まれています。画面を開き直してください。');

  const idSet = new Set(ids);
  const emails = new Set(members.map(m => String(m['メール'] || '').trim().toLowerCase()).filter(Boolean));
  const names = new Set(members.map(m => normalizeName(m['氏名'])).filter(Boolean));
  const isEmail = v => emails.has(String(v || '').trim().toLowerCase());
  const isName = v => names.has(normalizeName(v)) || isEmail(v); // 名前の列には、名前がないときメールが入っている
  const ss = SpreadsheetApp.getActive();
  const counts = [];

  const fix = (label, sheetName, cols, drop) => {
    const sh = ss.getSheetByName(sheetName);
    if (!sh || sh.getLastRow() < 2) return;
    const n = sh.getLastRow() - 1;
    const width = Math.max(sh.getLastColumn(), ...Object.keys(cols || {}).map(Number));
    const vals = sh.getRange(2, 1, n, width).getValues();
    let replaced = 0;
    const dropRows = [];
    vals.forEach((r, i) => { if (drop && drop(r)) dropRows.push(i + 2); });
    Object.keys(cols || {}).forEach(c => {
      const col = Number(c);
      let changed = false;
      const out = vals.map((r, i) => {
        const v = r[col - 1];
        if (dropRows.includes(i + 2)) return [v];
        const nv = cols[c](v);
        if (nv === undefined || nv === v) return [v];
        changed = true;
        replaced++;
        return [nv];
      });
      if (changed && !dryRun) sh.getRange(2, col, n, 1).setValues(out);
    });
    if (!dryRun) {

      for (let i = dropRows.length - 1; i >= 0;) {
        let j = i;
        while (j > 0 && dropRows[j - 1] === dropRows[j] - 1) j--;
        sh.deleteRows(dropRows[j], dropRows[i] - dropRows[j] + 1);
        i = j - 1;
      }
    }
    if (replaced || dropRows.length) counts.push({ label, replaced, dropped: dropRows.length });
  };

  const blankEmail = v => (isEmail(v) ? '' : undefined);
  const labelName = v => (isName(v) ? RETIRED_LABEL_ : undefined);

  fix('コメント', SHEET.COMMENT, { 6: blankEmail, 7: labelName });
  fix('タスクの履歴', SHEET.TASKLOG, { 2: blankEmail, 3: labelName });

  const rawNames = members.map(m => String(m['氏名'] || '').trim()).concat(Array.from(names)).filter(x => x.length >= 2);
  const inText = v => { let t = String(v == null ? '' : v); let hit = false; rawNames.forEach(nm => { if (t.includes(nm)) { t = t.split(nm).join(RETIRED_LABEL_); hit = true; } }); return hit ? t : undefined; };
  fix('タスクの知らせ', SHEET.TASKNOTIF, { 6: inText, 7: labelName }, r => isEmail(r[2]));
  fix('タスク', SHEET.TASK, { 14: blankEmail, 18: labelName });
  fix('日誌の更新者', SHEET.LOG, { 9: blankEmail });
  fix('都合', SHEET.AVAIL, { 5: blankEmail }, r => idSet.has(String(r[1]).trim()));
  fix('全体予定の更新者', SHEET.PLAN, { 3: blankEmail });
  fix('班の予定の更新者', SHEET.TEAMPLAN, { 4: blankEmail });
  fix('締切・目標の登録者', SHEET.MILESTONE, { 7: blankEmail });
  fix('既読', SHEET.READ, {}, r => isEmail(r[0]));
  fix('非表示・画面の設定', SHEET.HIDDEN, {}, r => isEmail(r[0]));
  fix('所属', SHEET.BELONG, {}, r => names.has(normalizeName(r[0])));

  const tsh = ss.getSheetByName(SHEET.THEMES);
  if (tsh && tsh.getLastColumn()) {
    const head = tsh.getRange(1, 1, 1, tsh.getLastColumn()).getValues()[0].map(h => String(h).trim());
    const cols = {};
    ['リーダー（正）', 'リーダー（副）'].forEach(h => {
      const c = head.indexOf(h) + 1;
      if (c) cols[c] = v => (idSet.has(String(v).trim()) ? '' : undefined);
    });
    fix('テーマのリーダー', SHEET.THEMES, cols);
  }

  fix('名簿（部員）', SHEET.MEMBERS, {}, r => idSet.has(String(r[0]).trim()));

  return { members: members.map(m => normalizeName(m['氏名'])), counts, done: !dryRun };
}

function loginSettings() {
  adminOnly_(); // 使ってよい人かを確かめる
  const p = PropertiesService.getScriptProperties();
  return {
    loginUrl: p.getProperty('LOGIN_URL') || '',
    appUrl: ScriptApp.getService().getUrl() || '',
    hasSecret: !!p.getProperty('SHARED_SECRET'),
  };
}

function loginSecret() {
  adminOnly_(); // 使ってよい人かを確かめる
  const p = PropertiesService.getScriptProperties();
  let s = p.getProperty('SHARED_SECRET');
  if (!s) {
    s = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
    p.setProperty('SHARED_SECRET', s);
  }
  return s;
}

function saveLoginUrl(url) {
  adminOnly_(); // 使ってよい人かを確かめる
  url = String(url || '').trim();
  if (url && !/^https:\/\/script\.google\.com\/[^\s"'<>]+\/exec$/.test(url)) {
    throw new Error('ログイン用アプリの URL は https://script.google.com/…/exec の形です。');
  }
  const p = PropertiesService.getScriptProperties();
  if (url) p.setProperty('LOGIN_URL', url); else p.deleteProperty('LOGIN_URL');
  return loginSettings();
}

function loginInfo_() {
  return { loginUrl: PropertiesService.getScriptProperties().getProperty('LOGIN_URL') || '' };
}

const APP_DEFAULT_NAME = 'ハコ日誌';
const APP_LINK_MAX = 3;

const APP_COLORS = {
  navy: { name: '紺', side: '#0f2550', side2: '#2b5cb8', accent: '#2563c9', glow: '#5b9dff', active: '#2f5a8f' },
  blue: { name: '青', side: '#0b3d91', side2: '#1e88e5', accent: '#1a73e8', glow: '#4fc3f7', active: '#2f6cc4' },
  teal: { name: '青緑', side: '#064e4a', side2: '#0ea5a0', accent: '#0e8c7e', glow: '#2dd4bf', active: '#1d7f88' },
  green: { name: '緑', side: '#0f4d2c', side2: '#22a35a', accent: '#16a34a', glow: '#4ade80', active: '#367a53' },
  olive: { name: '若草', side: '#3a5a12', side2: '#7cb518', accent: '#5f8f12', glow: '#a3e635', active: '#66792b' },
  brown: { name: '琥珀', side: '#6b3a0a', side2: '#d4880f', accent: '#b45309', glow: '#fbbf24', active: '#7d5636' },
  orange: { name: '橙', side: '#7a2a0c', side2: '#f0652a', accent: '#ea580c', glow: '#fb923c', active: '#ad5a24' },
  red: { name: '紅', side: '#6d1235', side2: '#e0457b', accent: '#db2777', glow: '#f472b6', active: '#a03246' },
  pink: { name: 'ピンク', side: '#9d174d', side2: '#f06ab0', accent: '#d6336c', glow: '#f9a8d4', active: '#c2185b' },
  purple: { name: '紫', side: '#3b1c7a', side2: '#7c4dff', accent: '#7c3aed', glow: '#c084fc', active: '#664a9c' },
  gray: { name: '夜空', side: '#0f172a', side2: '#4338ca', accent: '#4f46e5', glow: '#818cf8', active: '#565e69' },
  'plain-navy': { name: '紺（落ち着いた）', plain: true, side: '#1f3a5f', active: '#2f5a8f', accent: '#1a73e8' },
  'plain-blue': { name: '青（落ち着いた）', plain: true, side: '#1c4f9c', active: '#2f6cc4', accent: '#1a73e8' },
  'plain-amber': { name: 'アンバー（落ち着いた）', plain: true, side: '#7c4a03', active: '#9a5d07', accent: '#b45309' },
  'plain-red': { name: '赤（落ち着いた）', plain: true, side: '#7a1f2b', active: '#9a2a38', accent: '#b91c1c' },
};

function getAppSettings_() {
  const p = PropertiesService.getScriptProperties();
  let links = [];
  try { links = JSON.parse(p.getProperty('APP_LINKS') || '[]'); } catch (e) { links = []; }
  const color = p.getProperty('THEME_COLOR') || '';
  return {
    appName: p.getProperty('APP_NAME') || APP_DEFAULT_NAME,
    orgName: p.getProperty('ORG_NAME') || '',
    color: APP_COLORS[color] ? color : '',
    colors: APP_COLORS,
    links: Array.isArray(links) ? links.filter(l => l && l.name && /^https:\/\//.test(l.url)).slice(0, APP_LINK_MAX) : [],
    aiConsult: aiConsultOn_(),
  };
}

function aiConsultOn_() {
  return PropertiesService.getScriptProperties().getProperty('AI_CONSULT') === 'on';
}

function saveAppSettings(s) {
  adminOnly_(); // 使ってよい人かを確かめる
  const me = me_();
  if (!me.isTeacher) throw new Error('アプリの表示は先生だけが変えられます。');
  const clean = v => String(v == null ? '' : v).replace(/[\s　]+/g, ' ').trim();
  const appName = clean(s.appName).slice(0, 30);
  const orgName = clean(s.orgName).slice(0, 40);
  const color = APP_COLORS[s.color] ? s.color : '';
  const links = (Array.isArray(s.links) ? s.links : [])
    .map(l => ({ name: clean(l && l.name).slice(0, 20), url: String((l && l.url) || '').trim() }))
    .filter(l => l.name || l.url)
    .slice(0, APP_LINK_MAX);
  links.forEach(l => {
    if (!l.name) throw new Error('リンクの名前を入れてください。');
    if (!/^https:\/\/[^\s"'<>]+$/.test(l.url)) throw new Error(`「${l.name}」のURLは https:// で始まる形で入れてください。`);
  });

  const p = PropertiesService.getScriptProperties();
  const put = (k, v) => (v ? p.setProperty(k, v) : p.deleteProperty(k));
  put('APP_NAME', appName && appName !== APP_DEFAULT_NAME ? appName : '');
  put('ORG_NAME', orgName);
  put('THEME_COLOR', color);
  put('APP_LINKS', links.length ? JSON.stringify(links) : '');
  if (typeof s.aiConsult === 'boolean') put('AI_CONSULT', s.aiConsult ? 'on' : '');

  let chatSync = null;
  if (typeof s.chatData === 'string') {
    const was = p.getProperty('CHAT_DATA_ID') || '';
    const id = s.chatData.trim() ? checkChatData_(s.chatData) : '';
    put('CHAT_DATA_ID', id);
    if (id) chatSync = syncChatAbsence_(); // つないだらすぐ読む
    else if (was) clearChatAbsence_();      // 切ったら、自動で入れた今日からあとの都合を消す
  }
  return Object.assign(getAppSettings_(), teacherAppSettings_(), { chatSync });
}

function teacherAppSettings_() {
  const id = PropertiesService.getScriptProperties().getProperty('CHAT_DATA_ID') || '';
  return { chatData: id ? 'https://docs.google.com/spreadsheets/d/' + id + '/edit' : '' };
}
