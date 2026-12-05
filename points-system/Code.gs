/**
 * 數學班點數系統（Google Apps Script）
 *
 * 設計原則：
 *  1. 「紀錄」分頁是唯一的真實資料（流水帳，只新增、不修改、不刪除）。
 *  2. 「餘額」分頁只是方便查詢的快取，隨時可以從「紀錄」重算回來。
 *  3. 按錯不刪除，而是新增一筆反向的「更正」紀錄。
 *  4. 所有寫入都會先上鎖，避免兩位老師同時按造成資料互相覆蓋。
 *  5. 每天晚上自動備份整份試算表，每月另存一份 Excel 檔。
 */

// ───────────────────────── 基本設定 ─────────────────────────

const TZ = 'Asia/Taipei';

const SN = {
  SETTINGS: '設定',
  STAFF: '老師',
  STUDENTS: '學生',
  ITEMS: '項目',
  LEDGER: '紀錄',
  BALANCE: '餘額',
  CARDS: '查詢卡'
};

const H = {
  SETTINGS: ['設定項目', '值', '說明'],
  STAFF: ['名稱', '角色', 'PIN碼', '啟用'],
  STUDENTS: ['學號', '姓名', '暱稱', '班級', '查詢碼', '狀態', '加入日期', '備註'],
  ITEMS: ['類型', '名稱', '點數', '啟用'],
  LEDGER: ['紀錄編號', '時間', '學號', '姓名', '班級', '類型', '項目', '點數', '操作人', '備註', '更正對象'],
  BALANCE: ['學號', '姓名', '班級', '目前點數', '累計加點', '累計扣點', '累計兌換', '最後更新']
};

// 紀錄分頁欄位位置（從 0 開始）
const L = { ID: 0, TIME: 1, SID: 2, NAME: 3, CLS: 4, TYPE: 5, ITEM: 6, PTS: 7, OP: 8, NOTE: 9, REF: 10 };

const TYPES = ['加點', '扣點', '兌換'];

const DEFAULT_SETTINGS = [
  ['系統名稱', '高竿文理數學點數', '顯示在網頁最上方'],
  ['兌換目標名稱', '飲料', '家長頁面進度條的目標'],
  ['兌換目標點數', 1000, '家長頁面進度條的目標點數'],
  ['排行榜', '開', '開／關：家長頁面是否顯示「班級本月前幾名」'],
  ['排行榜人數', 5, ''],
  ['櫃檯自訂點數上限', 200, '非「管理者」使用自訂點數時，單次最多可加／扣幾點'],
  ['備份保留天數', 60, '每日備份保留幾天（每月的 Excel 備份會永久保留）'],
  ['備份資料夾ID', '', '系統自動建立，請勿修改']
];

const DEFAULT_ITEMS = [
  ['加點', '準時到班', 10, '是'],
  ['加點', '作業準時繳交', 10, '是'],
  ['加點', '作業全對', 20, '是'],
  ['加點', '訂正完成', 10, '是'],
  ['加點', '主動回答', 10, '是'],
  ['加點', '上台講解', 20, '是'],
  ['加點', '小考進步10分以上', 50, '是'],
  ['加點', '小考滿分', 50, '是'],
  ['加點', '整月全勤', 100, '是'],
  ['扣點', '未帶作業或講義', 10, '是'],
  ['扣點', '經提醒仍干擾上課', 20, '是'],
  ['兌換', '小文具', 200, '是'],
  ['兌換', '抽獎一次', 300, '是'],
  ['兌換', '飲料', 1000, '是']
];

// ───────────────────────── 試算表選單 ─────────────────────────

function onOpen() {
  SpreadsheetApp.getUi().createMenu('⭐ 點數系統')
    .addItem('① 初始化系統（第一次使用）', 'setupSystem')
    .addItem('② 補齊學號與查詢碼', 'fillStudentIds')
    .addSeparator()
    .addItem('產生家長查詢卡', 'makeParentCards')
    .addItem('顯示網頁網址', 'showWebUrl')
    .addSeparator()
    .addItem('立即備份', 'backupNow')
    .addItem('從紀錄重算餘額（修復用）', 'rebuildBalances')
    .addItem('封存舊紀錄（每年暑假一次）', 'archiveOldRecords')
    .addToUi();
}

// ───────────────────────── 初始化 ─────────────────────────

function setupSystem() {
  const ss = SpreadsheetApp.getActive();
  ss.setSpreadsheetTimeZone(TZ);

  const staffDefaults = [
    ['主任', '管理者', randomDigits_(6), '是'],
    ['櫃檯老師A', '櫃檯', randomDigits_(6), '是'],
    ['櫃檯老師B', '櫃檯', randomDigits_(6), '是'],
    ['櫃檯老師C', '櫃檯', randomDigits_(6), '是']
  ];

  ensureSheet_(SN.SETTINGS, H.SETTINGS, DEFAULT_SETTINGS, []);
  const staffSheet = ensureSheet_(SN.STAFF, H.STAFF, staffDefaults, [3]);
  const stuSheet = ensureSheet_(SN.STUDENTS, H.STUDENTS, [], [1, 5]);
  const itemSheet = ensureSheet_(SN.ITEMS, H.ITEMS, DEFAULT_ITEMS, []);
  const ledger = ensureSheet_(SN.LEDGER, H.LEDGER, [], [1, 3]);
  const balance = ensureSheet_(SN.BALANCE, H.BALANCE, [], [1]);

  // 下拉選單，減少打錯字
  setListValidation_(staffSheet, 2, ['管理者', '櫃檯']);
  setListValidation_(staffSheet, 4, ['是', '否']);
  setListValidation_(stuSheet, 6, ['在學', '畢業', '離班']);
  setListValidation_(itemSheet, 1, TYPES);
  setListValidation_(itemSheet, 4, ['是', '否']);

  ledger.getRange('B:B').setNumberFormat('yyyy/mm/dd hh:mm');
  balance.getRange('H:H').setNumberFormat('yyyy/mm/dd hh:mm');
  stuSheet.getRange('G:G').setNumberFormat('yyyy/mm/dd');

  // 保護「紀錄」與「餘額」：人工修改時會跳出警告
  [ledger, balance].forEach(function (sh) {
    const existing = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    if (existing.length === 0) {
      sh.protect()
        .setDescription('由系統自動維護，請勿手動修改。要修正點數請在網頁上用「更正」。')
        .setWarningOnly(true);
    }
  });

  // 刪掉預設的空白工作表
  ['工作表1', 'Sheet1'].forEach(function (n) {
    const sh = ss.getSheetByName(n);
    if (sh && sh.getLastRow() === 0 && ss.getSheets().length > 1) ss.deleteSheet(sh);
  });

  installDailyBackup_();
  backupFolder_();

  SpreadsheetApp.getUi().alert(
    '初始化完成！',
    '接下來請：\n' +
    '1. 到「老師」分頁修改老師名稱（PIN 碼已隨機產生，可自行更改）。\n' +
    '2. 到「學生」分頁填入「姓名」和「班級」（暱稱可不填）。\n' +
    '3. 從選單執行「② 補齊學號與查詢碼」。\n' +
    '4. 依照設定說明部署成網頁。\n\n' +
    '每日自動備份已開啟（每晚 23 點）。',
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function ensureSheet_(name, headers, defaults, textCols) {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(name);
  if (!sh) sh = ss.insertSheet(name);
  (textCols || []).forEach(function (c) { sh.getRange(1, c, sh.getMaxRows(), 1).setNumberFormat('@'); });
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers])
      .setFontWeight('bold').setBackground('#fde9c9');
    sh.setFrozenRows(1);
    if (defaults && defaults.length) {
      sh.getRange(2, 1, defaults.length, headers.length).setValues(defaults);
    }
  }
  return sh;
}

function setListValidation_(sh, col, list) {
  const rule = SpreadsheetApp.newDataValidation().requireValueInList(list, true).setAllowInvalid(false).build();
  sh.getRange(2, col, sh.getMaxRows() - 1, 1).setDataValidation(rule);
}

// ───────────────────────── 學生資料 ─────────────────────────

/** 幫只填了姓名的學生補上學號、查詢碼、狀態、加入日期 */
function fillStudentIds() {
  withLock_(function () {
    const sh = sheet_(SN.STUDENTS);
    const last = sh.getLastRow();
    if (last < 2) {
      SpreadsheetApp.getUi().alert('「學生」分頁還沒有資料，請先填入姓名和班級。');
      return;
    }
    const range = sh.getRange(2, 1, last - 1, H.STUDENTS.length);
    const data = range.getValues();
    let maxN = 0;
    const usedCodes = {};
    data.forEach(function (r) {
      const m = String(r[0]).match(/^S(\d+)$/);
      if (m) maxN = Math.max(maxN, Number(m[1]));
      if (r[4]) usedCodes[String(r[4])] = true;
    });
    let added = 0;
    const missingClass = [];
    data.forEach(function (r) {
      const name = String(r[1]).trim();
      if (!name) return;
      if (!r[0]) {
        maxN++;
        r[0] = 'S' + ('000' + maxN).slice(-4);
        added++;
      }
      if (!r[4]) {
        let code;
        do { code = randomDigits_(6); } while (usedCodes[code]);
        usedCodes[code] = true;
        r[4] = code;
      }
      if (!r[5]) r[5] = '在學';
      if (!r[6]) r[6] = new Date();
      if (!String(r[3]).trim()) missingClass.push(name);
    });
    range.setValues(data);
    syncBalanceRows_();
    let msg = '完成！新增了 ' + added + ' 位學生的學號。';
    if (missingClass.length) msg += '\n\n以下學生還沒填班級：' + missingClass.join('、');
    SpreadsheetApp.getUi().alert(msg);
  });
}

/** 確保每位學生在「餘額」分頁都有一列，並同步姓名、班級 */
function syncBalanceRows_() {
  const students = studentMap_();
  const sh = sheet_(SN.BALANCE);
  const data = sh.getDataRange().getValues();
  const idx = {};
  for (let i = 1; i < data.length; i++) idx[data[i][0]] = i;
  Object.keys(students).forEach(function (sid) {
    const s = students[sid];
    if (idx[sid] === undefined) {
      data.push([sid, s.name, s.cls, 0, 0, 0, 0, '']);
      idx[sid] = data.length - 1;
    } else {
      data[idx[sid]][1] = s.name;
      data[idx[sid]][2] = s.cls;
    }
  });
  if (data.length > 1) sh.getRange(2, 1, data.length - 1, H.BALANCE.length).setValues(data.slice(1));
}

/** 產生一張可以列印、剪下發給家長的查詢卡清單 */
function makeParentCards() {
  const ss = SpreadsheetApp.getActive();
  let sh = ss.getSheetByName(SN.CARDS);
  if (!sh) sh = ss.insertSheet(SN.CARDS);
  sh.clear();
  const url = ScriptApp.getService().getUrl() || '（尚未部署網頁）';
  const rows = [['班級', '姓名', '學號', '查詢碼', '查詢網址']];
  const students = studentMap_();
  Object.keys(students).forEach(function (sid) {
    const s = students[sid];
    if (s.status === '在學') rows.push([s.cls, s.name, sid, s.code, url]);
  });
  sh.getRange(1, 1, rows.length, 5).setNumberFormat('@').setValues(rows);
  sh.getRange(1, 1, 1, 5).setFontWeight('bold').setBackground('#fde9c9');
  if (rows.length > 2) sh.getRange(2, 1, rows.length - 1, 5).sort([1, 3]);
  sh.autoResizeColumns(1, 4);
  ss.setActiveSheet(sh);
  SpreadsheetApp.getUi().alert('已產生「查詢卡」分頁，共 ' + (rows.length - 1) + ' 位學生，可直接列印。');
}

function showWebUrl() {
  const url = ScriptApp.getService().getUrl();
  SpreadsheetApp.getUi().alert(url
    ? '家長查詢網址：\n' + url + '\n\n老師／櫃檯網址：\n' + url + '?staff=1'
    : '還沒有部署成網頁，請依照設定說明的步驟部署。');
}

// ───────────────────────── 網頁入口 ─────────────────────────

function doGet(e) {
  const t = HtmlService.createTemplateFromFile('Index');
  t.staffMode = !!(e && e.parameter && e.parameter.staff === '1');
  t.appName = getSettings_()['系統名稱'] || '點數系統';
  return t.evaluate()
    .setTitle(t.appName)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, maximum-scale=1');
}

// ───────────────────────── 老師／櫃檯 API ─────────────────────────

function staffLogin(pin) {
  pin = String(pin || '').trim();
  checkRate_('login', 10);
  const staff = sheetObjects_(SN.STAFF).filter(function (s) {
    return s['啟用'] !== '否' && String(s['PIN碼']).trim() === pin && String(s['名稱']).trim();
  })[0];
  if (!pin || !staff) {
    addFail_('login', 600);
    Utilities.sleep(800);
    throw new Error('PIN 碼錯誤');
  }
  const user = { name: String(staff['名稱']).trim(), role: String(staff['角色']).trim() };
  const token = Utilities.getUuid();
  CacheService.getScriptCache().put('tok_' + token, JSON.stringify(user), 21600); // 6 小時
  return { token: token, user: user };
}

function staffLogout(token) {
  CacheService.getScriptCache().remove('tok_' + token);
  return true;
}

function staffBootstrap(token) {
  const user = auth_(token);
  const settings = getSettings_();
  const students = studentsWithBalance_();
  const classes = [];
  students.forEach(function (s) { if (s.cls && classes.indexOf(s.cls) < 0) classes.push(s.cls); });
  return {
    user: user,
    appName: settings['系統名稱'],
    customLimit: Number(settings['櫃檯自訂點數上限']) || 200,
    items: activeItems_(),
    students: students,
    classes: classes
  };
}

/** 加點或扣點（可一次多位學生） */
function applyPoints(token, req) {
  const user = auth_(token);
  return withLock_(function () {
    const type = req.type;
    if (type !== '加點' && type !== '扣點') throw new Error('類型錯誤');
    let pts, itemName;
    if (req.custom) {
      pts = Math.round(Number(req.custom.points));
      const reason = String(req.custom.reason || '').trim();
      if (!(pts > 0)) throw new Error('點數必須是大於 0 的整數');
      if (!reason) throw new Error('自訂點數請填寫原因');
      const limit = Number(getSettings_()['櫃檯自訂點數上限']) || 200;
      if (user.role !== '管理者' && pts > limit) throw new Error('自訂點數單次最多 ' + limit + ' 點');
      itemName = '自訂：' + reason;
    } else {
      const it = findItem_(type, req.item);
      if (!it) throw new Error('找不到項目：' + req.item);
      pts = it.points;
      itemName = it.name;
    }
    const students = studentMap_();
    const sids = uniq_(req.sids || []);
    if (!sids.length) throw new Error('請先選擇學生');
    sids.forEach(function (sid) {
      if (!students[sid]) throw new Error('找不到學號 ' + sid);
    });
    const signed = type === '加點' ? pts : -pts;
    appendEntries_(sids.map(function (sid) {
      return { sid: sid, type: type, item: itemName, points: signed, op: user.name, note: req.note || '' };
    }), students);
    return { count: sids.length, item: itemName, points: signed, balances: balancesFor_(sids) };
  });
}

/** 兌換獎品 */
function redeemItem(token, sid, itemName) {
  const user = auth_(token);
  return withLock_(function () {
    const it = findItem_('兌換', itemName);
    if (!it) throw new Error('找不到兌換項目：' + itemName);
    const students = studentMap_();
    if (!students[sid]) throw new Error('找不到學號 ' + sid);
    const bal = balancesFor_([sid])[sid] || 0;
    if (bal < it.points) throw new Error('點數不足：目前 ' + bal + ' 點，需要 ' + it.points + ' 點');
    appendEntries_([{ sid: sid, type: '兌換', item: it.name, points: -it.points, op: user.name, note: '' }], students);
    return { item: it.name, points: -it.points, balances: balancesFor_([sid]) };
  });
}

/** 更正（反向沖銷）一筆紀錄 */
function correctEntry(token, entryId, reason) {
  const user = auth_(token);
  return withLock_(function () {
    reason = String(reason || '').trim();
    if (!reason) throw new Error('請填寫更正原因');
    const ledger = sheet_(SN.LEDGER);
    const found = ledger.getRange('A:A').createTextFinder(entryId).matchEntireCell(true).findNext();
    if (!found) throw new Error('找不到這筆紀錄');
    const row = ledger.getRange(found.getRow(), 1, 1, H.LEDGER.length).getValues()[0];
    if (row[L.REF]) throw new Error('這筆本身就是更正紀錄，不能再更正');
    if (String(row[L.ITEM]).indexOf('期初結轉') === 0) throw new Error('結轉紀錄不能更正');
    const already = ledger.getRange('K:K').createTextFinder(entryId).matchEntireCell(true).findNext();
    if (already) throw new Error('這筆紀錄已經更正過了');
    if (user.role !== '管理者' && row[L.OP] !== user.name) throw new Error('只能更正自己登記的紀錄，其他人的請找管理者');
    const sid = row[L.SID];
    appendEntries_([{
      sid: sid, type: row[L.TYPE], item: '更正：' + row[L.ITEM], points: -Number(row[L.PTS]),
      op: user.name, note: reason, ref: entryId
    }], studentMap_());
    return { sid: sid, balances: balancesFor_([sid]) };
  });
}

function getStudentDetail(token, sid) {
  auth_(token);
  const s = studentMap_()[sid];
  if (!s) throw new Error('找不到學號 ' + sid);
  const bal = balanceRow_(sid);
  return {
    sid: sid, name: s.name, nick: s.nick, cls: s.cls,
    balance: bal.current, earned: bal.earned, deducted: bal.deducted, redeemed: bal.redeemed,
    records: recordsForStudent_(sid, 60, true),
    rewards: activeItems_().filter(function (i) { return i.type === '兌換'; })
  };
}

/** 這位老師最近的操作，方便發現按錯時馬上更正 */
function getMyRecent(token) {
  const user = auth_(token);
  const rows = tailLedger_(800);
  const corrected = {};
  rows.forEach(function (r) { if (r[L.REF]) corrected[r[L.REF]] = true; });
  const mine = rows.filter(function (r) { return r[L.OP] === user.name; }).slice(-30).reverse();
  return mine.map(function (r) { return recordToClient_(r, corrected, true); });
}

// ───────────────────────── 家長查詢 API ─────────────────────────

function parentLookup(sid, code) {
  sid = String(sid || '').trim().toUpperCase();
  code = String(code || '').trim();
  if (/^\d+$/.test(sid)) sid = 'S' + ('000' + sid).slice(-4); // 允許只輸入數字
  checkRate_('p_' + sid, 5);
  checkRate_('p_all', 60);
  const s = studentMap_()[sid];
  if (!s || !code || String(s.code) !== code) {
    addFail_('p_' + sid, 900);
    addFail_('p_all', 600);
    Utilities.sleep(800);
    throw new Error('學號或查詢碼不正確');
  }
  const settings = getSettings_();
  const bal = balanceRow_(sid);
  const lbOn = settings['排行榜'] === '開';
  return {
    appName: settings['系統名稱'],
    name: s.name, nick: s.nick, cls: s.cls,
    balance: bal.current, earned: bal.earned, redeemed: bal.redeemed,
    goalName: settings['兌換目標名稱'] || '飲料',
    goal: Number(settings['兌換目標點數']) || 1000,
    records: recordsForStudent_(sid, 30, false),
    leaderboard: lbOn ? classLeaderboard_(s.cls, Number(settings['排行榜人數']) || 5) : null
  };
}

function classLeaderboard_(cls, n) {
  const cache = CacheService.getScriptCache();
  const key = 'lb_' + Utilities.base64EncodeWebSafe(Utilities.newBlob(cls).getBytes());
  const hit = cache.get(key);
  if (hit) return JSON.parse(hit);
  const now = new Date();
  const monthStart = new Date(now.getFullYear(), now.getMonth(), 1);
  const students = studentMap_();
  const sums = {};
  tailLedger_(12000).forEach(function (r) {
    const t = r[L.TIME];
    if (!(t instanceof Date) || t < monthStart) return;
    if (r[L.TYPE] !== '加點') return;
    const s = students[r[L.SID]];
    if (!s || s.cls !== cls || s.status !== '在學') return;
    sums[r[L.SID]] = (sums[r[L.SID]] || 0) + Number(r[L.PTS]);
  });
  const list = Object.keys(sums)
    .filter(function (sid) { return sums[sid] > 0; })
    .sort(function (a, b) { return sums[b] - sums[a]; })
    .slice(0, n)
    .map(function (sid) {
      const s = students[sid];
      return { display: s.nick || maskName_(s.name), points: sums[sid] };
    });
  const result = { month: (now.getMonth() + 1) + ' 月', list: list };
  cache.put(key, JSON.stringify(result), 600);
  return result;
}

// ───────────────────────── 帳務核心 ─────────────────────────

function appendEntries_(entries, students) {
  const ledger = sheet_(SN.LEDGER);
  const now = new Date();
  const stamp = Utilities.formatDate(now, TZ, 'yyMMddHHmmss');
  const rows = entries.map(function (e, i) {
    const s = students[e.sid] || { name: '', cls: '' };
    const id = 'R' + stamp + ('00' + i).slice(-3) + Math.random().toString(36).slice(2, 5).toUpperCase();
    return [id, now, e.sid, s.name, s.cls, e.type, e.item, e.points, e.op, e.note || '', e.ref || ''];
  });
  ledger.getRange(ledger.getLastRow() + 1, 1, rows.length, H.LEDGER.length).setValues(rows);
  applyToBalances_(rows, students);
  return rows;
}

function applyToBalances_(rows, students) {
  const sh = sheet_(SN.BALANCE);
  const data = sh.getDataRange().getValues();
  const idx = {};
  for (let i = 1; i < data.length; i++) idx[data[i][0]] = i;
  rows.forEach(function (r) {
    const sid = r[L.SID];
    let i = idx[sid];
    if (i === undefined) {
      const s = students[sid] || { name: '', cls: '' };
      data.push([sid, s.name, s.cls, 0, 0, 0, 0, '']);
      i = idx[sid] = data.length - 1;
    }
    addToBalance_(data[i], r[L.TYPE], Number(r[L.PTS]));
    data[i][7] = r[L.TIME];
  });
  sh.getRange(2, 1, data.length - 1, H.BALANCE.length).setValues(data.slice(1));
}

function addToBalance_(b, type, p) {
  b[3] = Number(b[3]) + p;                              // 目前點數
  if (type === '加點') b[4] = Number(b[4]) + p;          // 累計加點
  else if (type === '扣點') b[5] = Number(b[5]) - p;     // 累計扣點（正數）
  else if (type === '兌換') b[6] = Number(b[6]) - p;     // 累計兌換（正數）
}

/** 從「紀錄」完整重算「餘額」：資料出問題時的修復工具 */
function rebuildBalances() {
  const result = withLock_(function () { return rebuildBalances_(); });
  SpreadsheetApp.getUi().alert(
    '重算完成！',
    '共 ' + result.total + ' 位學生，其中 ' + result.changed + ' 位的點數和原本不同，已修正。' +
    (result.changed ? '\n\n有差異的學號：' + result.changedIds.slice(0, 30).join('、') : '\n\n全部一致，資料健康 👍'),
    SpreadsheetApp.getUi().ButtonSet.OK
  );
}

function rebuildBalances_() {
  const students = studentMap_();
  const ledger = sheet_(SN.LEDGER);
  const last = ledger.getLastRow();
  const rows = last > 1 ? ledger.getRange(2, 1, last - 1, H.LEDGER.length).getValues() : [];
  const map = {};
  Object.keys(students).forEach(function (sid) {
    map[sid] = [sid, students[sid].name, students[sid].cls, 0, 0, 0, 0, ''];
  });
  rows.forEach(function (r) {
    const sid = r[L.SID];
    if (!sid) return;
    if (!map[sid]) map[sid] = [sid, r[L.NAME], r[L.CLS], 0, 0, 0, 0, ''];
    addToBalance_(map[sid], r[L.TYPE], Number(r[L.PTS]) || 0);
    map[sid][7] = r[L.TIME];
  });
  const sh = sheet_(SN.BALANCE);
  const old = sh.getDataRange().getValues();
  const oldMap = {};
  for (let i = 1; i < old.length; i++) oldMap[old[i][0]] = Number(old[i][3]);
  const out = Object.keys(map).sort().map(function (sid) { return map[sid]; });
  const changedIds = out.filter(function (r) { return oldMap[r[0]] !== r[3]; }).map(function (r) { return r[0]; });
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, H.BALANCE.length).clearContent();
  if (out.length) sh.getRange(2, 1, out.length, H.BALANCE.length).setValues(out);
  return { total: out.length, changed: changedIds.length, changedIds: changedIds };
}

// ───────────────────────── 備份與封存 ─────────────────────────

function backupNow() {
  const r = doBackup_();
  SpreadsheetApp.getUi().alert('備份完成！\n檔名：' + r.name + '\n位置：雲端硬碟「點數系統備份」資料夾');
}

/** 每天晚上由觸發條件自動執行 */
function dailyBackup() {
  doBackup_();
}

function doBackup_() {
  const ss = SpreadsheetApp.getActive();
  const folder = backupFolder_();
  const now = new Date();
  const name = ss.getName() + '_備份_' + Utilities.formatDate(now, TZ, 'yyyy-MM-dd_HHmm');
  DriveApp.getFileById(ss.getId()).makeCopy(name, folder);

  // 每月一份 Excel 檔（永久保留，也不依賴 Google 格式）
  const monthName = ss.getName() + '_月備份_' + Utilities.formatDate(now, TZ, 'yyyy-MM') + '.xlsx';
  if (!folder.getFilesByName(monthName).hasNext()) {
    try {
      const url = 'https://docs.google.com/spreadsheets/d/' + ss.getId() + '/export?format=xlsx';
      const blob = UrlFetchApp.fetch(url, {
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }
      }).getBlob().setName(monthName);
      folder.createFile(blob);
    } catch (err) {
      console.error('Excel 月備份失敗：' + err);
    }
  }

  // 清除過期的每日備份
  const keepDays = Number(getSettings_()['備份保留天數']) || 60;
  const cutoff = new Date(now.getTime() - keepDays * 86400000);
  const files = folder.getFiles();
  while (files.hasNext()) {
    const f = files.next();
    if (f.getName().indexOf('_備份_') >= 0 && f.getDateCreated() < cutoff) f.setTrashed(true);
  }
  return { name: name };
}

function backupFolder_() {
  const sh = sheet_(SN.SETTINGS);
  const data = sh.getDataRange().getValues();
  let rowIdx = -1;
  for (let i = 1; i < data.length; i++) if (data[i][0] === '備份資料夾ID') rowIdx = i;
  const id = rowIdx >= 0 ? String(data[rowIdx][1]).trim() : '';
  if (id) {
    try {
      const f = DriveApp.getFolderById(id);
      if (!f.isTrashed()) return f;
    } catch (e) { /* 資料夾不存在，重新建立 */ }
  }
  const folder = DriveApp.createFolder('點數系統備份');
  if (rowIdx >= 0) sh.getRange(rowIdx + 1, 2).setValue(folder.getId());
  else sh.appendRow(['備份資料夾ID', folder.getId(), '系統自動建立，請勿修改']);
  return folder;
}

function installDailyBackup_() {
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (t.getHandlerFunction() === 'dailyBackup') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('dailyBackup').timeBased().everyDays(1).atHour(23).inTimezone(TZ).create();
}

/**
 * 封存舊紀錄：把某日期以前的紀錄搬到另一個檔案，
 * 並在「紀錄」裡為每位學生留下「期初結轉」，點數完全不變。
 */
function archiveOldRecords() {
  const ui = SpreadsheetApp.getUi();
  const res = ui.prompt('封存舊紀錄',
    '請輸入截止日期（這天「以前」的紀錄會被搬到封存檔），格式例如：2027-08-01\n' +
    '執行前系統會先自動備份一次。', ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  const m = res.getResponseText().trim().match(/^(\d{4})-(\d{1,2})-(\d{1,2})$/);
  if (!m) { ui.alert('日期格式不正確'); return; }
  const cutoff = new Date(Number(m[1]), Number(m[2]) - 1, Number(m[3]));

  doBackup_();
  const msg = withLock_(function () {
    const ledger = sheet_(SN.LEDGER);
    const last = ledger.getLastRow();
    if (last < 2) return '目前沒有紀錄。';
    const rows = ledger.getRange(2, 1, last - 1, H.LEDGER.length).getValues();
    const oldRows = rows.filter(function (r) { return r[L.TIME] instanceof Date && r[L.TIME] < cutoff; });
    const keepRows = rows.filter(function (r) { return !(r[L.TIME] instanceof Date && r[L.TIME] < cutoff); });
    if (!oldRows.length) return '這個日期以前沒有紀錄，不需要封存。';

    const before = snapshotBalances_();

    // 1. 寫入封存檔
    const label = Utilities.formatDate(cutoff, TZ, 'yyyy-MM-dd');
    const archive = SpreadsheetApp.create(SpreadsheetApp.getActive().getName() + '_紀錄封存_' + label + '以前');
    const ash = archive.getSheets()[0].setName('紀錄');
    ash.getRange(1, 1, 1, H.LEDGER.length).setValues([H.LEDGER]).setFontWeight('bold');
    ash.getRange(2, 1, oldRows.length, H.LEDGER.length).setValues(oldRows);
    DriveApp.getFileById(archive.getId()).moveTo(backupFolder_());

    // 2. 每位學生、每種類型各留一筆結轉
    const sums = {};
    oldRows.forEach(function (r) {
      const k = r[L.SID] + '|' + r[L.TYPE];
      if (!sums[k]) sums[k] = { sid: r[L.SID], name: r[L.NAME], cls: r[L.CLS], type: r[L.TYPE], pts: 0 };
      sums[k].pts += Number(r[L.PTS]) || 0;
    });
    const carry = Object.keys(sums).filter(function (k) { return sums[k].pts !== 0; }).map(function (k, i) {
      const s = sums[k];
      return ['C' + label.replace(/-/g, '') + ('0000' + i).slice(-5), new Date(cutoff.getTime() - 1000),
        s.sid, s.name, s.cls, s.type, '期初結轉（' + label + '以前）', s.pts, '系統', '封存檔：' + archive.getUrl(), ''];
    });

    // 3. 重寫「紀錄」
    const newRows = carry.concat(keepRows);
    ledger.getRange(2, 1, last - 1, H.LEDGER.length).clearContent();
    if (newRows.length) ledger.getRange(2, 1, newRows.length, H.LEDGER.length).setValues(newRows);

    // 4. 驗證：重算後每個人的點數必須和封存前一模一樣
    rebuildBalances_();
    const after = snapshotBalances_();
    const diff = Object.keys(before).filter(function (sid) { return before[sid] !== after[sid]; });
    if (diff.length) {
      return '⚠️ 封存後有 ' + diff.length + ' 位學生點數不一致，請到「點數系統備份」資料夾用剛剛的備份還原，並聯絡協助。';
    }
    return '封存完成！搬走 ' + oldRows.length + ' 筆紀錄，留下 ' + carry.length + ' 筆結轉，所有學生點數驗證一致。\n封存檔：' + archive.getUrl();
  });
  ui.alert(msg);
}

function snapshotBalances_() {
  const data = sheet_(SN.BALANCE).getDataRange().getValues();
  const m = {};
  for (let i = 1; i < data.length; i++) m[data[i][0]] = Number(data[i][3]);
  return m;
}

// ───────────────────────── 讀取輔助 ─────────────────────────

function sheet_(name) {
  const sh = SpreadsheetApp.getActive().getSheetByName(name);
  if (!sh) throw new Error('找不到「' + name + '」分頁，請先執行「初始化系統」');
  return sh;
}

function sheetObjects_(name) {
  const data = sheet_(name).getDataRange().getValues();
  const head = data[0];
  return data.slice(1).map(function (r) {
    const o = {};
    head.forEach(function (h, i) { o[h] = r[i]; });
    return o;
  });
}

function getSettings_() {
  const o = {};
  try {
    sheetObjects_(SN.SETTINGS).forEach(function (r) { o[r['設定項目']] = r['值']; });
  } catch (e) { /* 尚未初始化 */ }
  return o;
}

function studentMap_() {
  const m = {};
  sheetObjects_(SN.STUDENTS).forEach(function (r) {
    const sid = String(r['學號']).trim();
    if (!sid) return;
    m[sid] = {
      name: String(r['姓名']).trim(), nick: String(r['暱稱']).trim(), cls: String(r['班級']).trim(),
      code: String(r['查詢碼']).trim(), status: String(r['狀態']).trim() || '在學'
    };
  });
  return m;
}

function studentsWithBalance_() {
  const bal = snapshotBalances_();
  const out = [];
  sheetObjects_(SN.STUDENTS).forEach(function (r) {
    const sid = String(r['學號']).trim();
    if (!sid || (String(r['狀態']).trim() || '在學') !== '在學') return;
    out.push({
      sid: sid, name: String(r['姓名']).trim(), nick: String(r['暱稱']).trim(),
      cls: String(r['班級']).trim(), balance: bal[sid] || 0
    });
  });
  return out;
}

function balanceRow_(sid) {
  const data = sheet_(SN.BALANCE).getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === sid) {
      return { current: Number(data[i][3]), earned: Number(data[i][4]), deducted: Number(data[i][5]), redeemed: Number(data[i][6]) };
    }
  }
  return { current: 0, earned: 0, deducted: 0, redeemed: 0 };
}

function balancesFor_(sids) {
  const all = snapshotBalances_();
  const o = {};
  sids.forEach(function (sid) { o[sid] = all[sid] || 0; });
  return o;
}

function activeItems_() {
  return sheetObjects_(SN.ITEMS)
    .filter(function (r) { return r['啟用'] !== '否' && TYPES.indexOf(r['類型']) >= 0 && String(r['名稱']).trim() && Number(r['點數']) > 0; })
    .map(function (r) { return { type: r['類型'], name: String(r['名稱']).trim(), points: Math.round(Number(r['點數'])) }; });
}

function findItem_(type, name) {
  return activeItems_().filter(function (i) { return i.type === type && i.name === name; })[0] || null;
}

/** 讀取「紀錄」最後 n 列 */
function tailLedger_(n) {
  const sh = sheet_(SN.LEDGER);
  const last = sh.getLastRow();
  if (last < 2) return [];
  const start = Math.max(2, last - n + 1);
  return sh.getRange(start, 1, last - start + 1, H.LEDGER.length).getValues();
}

/** 用搜尋找出某位學生的紀錄（資料量大也很快） */
function recordsForStudent_(sid, limit, forStaff) {
  const sh = sheet_(SN.LEDGER);
  if (sh.getLastRow() < 2) return [];
  const cells = sh.getRange(2, L.SID + 1, sh.getLastRow() - 1, 1)
    .createTextFinder(sid).matchEntireCell(true).findAll();
  // 只取最後 limit 筆，並一次讀進整段，避免逐列讀取太慢
  const rowNums = cells.map(function (c) { return c.getRow(); }).slice(-limit);
  if (!rowNums.length) return [];
  const first = rowNums[0];
  const block = sh.getRange(first, 1, rowNums[rowNums.length - 1] - first + 1, H.LEDGER.length).getValues();
  const rows = rowNums.map(function (rn) { return block[rn - first]; });
  const corrected = {};
  rows.forEach(function (r) { if (r[L.REF]) corrected[r[L.REF]] = true; });
  return rows.slice(-limit).reverse().map(function (r) { return recordToClient_(r, corrected, forStaff); });
}

function recordToClient_(r, corrected, forStaff) {
  const o = {
    time: r[L.TIME] instanceof Date ? Utilities.formatDate(r[L.TIME], TZ, 'yyyy/MM/dd HH:mm') : String(r[L.TIME]),
    type: r[L.TYPE], item: r[L.ITEM], points: Number(r[L.PTS])
  };
  if (forStaff) {
    o.id = r[L.ID];
    o.sid = r[L.SID];
    o.name = r[L.NAME];
    o.op = r[L.OP];
    o.note = r[L.NOTE];
    o.isCorrection = !!r[L.REF];
    o.corrected = !!corrected[r[L.ID]];
  }
  return o;
}

// ───────────────────────── 安全與工具 ─────────────────────────

function auth_(token) {
  const v = token && CacheService.getScriptCache().get('tok_' + token);
  if (!v) throw new Error('登入已過期，請重新輸入 PIN 碼');
  return JSON.parse(v);
}

function withLock_(fn) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) throw new Error('系統忙碌中，請幾秒後再試一次');
  try {
    return fn();
  } finally {
    SpreadsheetApp.flush();
    lock.releaseLock();
  }
}

/** 防止有人一直猜 PIN 碼或查詢碼 */
function checkRate_(key, max) {
  const n = Number(CacheService.getScriptCache().get('fail_' + key) || 0);
  if (n >= max) throw new Error('嘗試次數太多，請 15 分鐘後再試');
}

function addFail_(key, seconds) {
  const c = CacheService.getScriptCache();
  const n = Number(c.get('fail_' + key) || 0) + 1;
  c.put('fail_' + key, String(n), seconds);
}

function randomDigits_(n) {
  let s = String(1 + Math.floor(Math.random() * 9));
  while (s.length < n) s += Math.floor(Math.random() * 10);
  return s;
}

function maskName_(name) {
  name = String(name || '');
  if (name.length <= 1) return name;
  if (name.length === 2) return name[0] + '○';
  return name[0] + '○'.repeat(name.length - 2) + name[name.length - 1];
}

function uniq_(arr) {
  const seen = {};
  return arr.filter(function (x) { if (seen[x]) return false; seen[x] = true; return true; });
}
