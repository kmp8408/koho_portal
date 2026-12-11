/******************************************************
* 広報募集部ポータルくん v1.17.0 GAS（骨子）
* - 認証: 共通ユーザーマスター（G列=広報募集部権限）
*   権限は admin / kouhou / user / 空欄。「空欄」と「user」は別物（2026-12-05 KMP確認）:
*   ポータルへのログインはマスター登録者全員ができるが、事前相談くんを使えるのは
*   G列が user / kouhou / admin の人だけ。空欄の人は事前相談くんにアクセスできない。
*   - admin : すべて可（ユーザー編集含む）
*   - kouhou: 塾相談リスト・加点リスト・判定基準・学校リスト・集計 の参照/編集可
*   - user  : 事前相談の入力・確認に加え、管理・設定の「閲覧のみ」可
*             （判定基準・加点リスト・学校リスト・集計は見られるが、編集はできない。
*              編集系アクションはサーバー側でも kouhou 以上に制限する）
* - 判定基準と加点は、データ用スプレッドシートの別シート「判定基準」「加点リスト」に置き、
*   クライアントは getMasterData / getSettings で受け取って参照する（コードに固定しない）
* - 事前相談くんの登録は LockService で直列化し、連番の重複・行の競合を防ぐ
* - 登録と同時にバックアップシートへも追記する（二重保存）
* データ用スプレッドシートのタブ:
* 塾相談list / 学校リスト / 加点リスト / 判定基準 / 記録 / 記録バックアップ / カウンタ
* （移行期の互換: 学校リストが無ければ「中学list」、加点リストが無ければ「加点対象校」を読む）
******************************************************/
const MASTER_ID = '13JBfr-KKv5CIDzYJ0TfyL_OkPjNspNqlf90FMXQbpTA'; // 共通ユーザーマスター
const DATA_ID = '1370hL35YNMJBLyuCz8Fkwzgg9dAMrmKBJ4lRMFHMgFk'; // 事前相談くんデータ
const MASTER_SHEET = 'ユーザーマスター';

/* 判定基準シートが無い場合の初期値（Excelの現行基準）。シートがあればそちらが優先。 */
const DEFAULT_CRITERIA = {
  naishin: [
    { five: 22, nine: null, mathMin: 4 },
    { five: 20, nine: null, mathMin: null },
    { five: 15, nine: 27, mathMin: null },
    { five: 23, nine: null, mathMin: 4 },
    { five: 21, nine: null, mathMin: null },
    { five: 16, nine: 28, mathMin: null }
  ],
  jitsute: [100, 75, 1, 110, 85, 25],
  tokutaiNaishin: [
    { five: 23, label: 'C特待KG' },
    { five: 22, label: 'C特待エグゼ' }
  ],
  tokutaiJitsute: [
    { raw: 130, label: '特待A：10万' },
    { raw: 120, label: '特待B：5万' }
  ]
};

function doPost(e) {
  const body = JSON.parse(e.postData.contents);
  const fn = { login, changePassword, getUsers, saveUsers, getPortalLinks, savePortalLinks,
    getMasterData, registerRecords, getRecordsBySchool, updateRecord, deleteRecord, initializeRecords, exportRecordsData, addSchool,
    getSettings, saveCriteria, saveKatenList, getJukuList, getJukuFull, uploadJukuList, clearJukuList, manualBackup, getSummary, getSchools, renameSchool, saveSchoolsBulk }[body.action];
  if (!fn) return out({ status: 'error', message: 'unknown action' });
  try { return out(fn(body)); }
  catch (err) { return out({ status: 'error', message: String(err) }); }
}
function out(obj) { return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON); }

function masterRows() {
  const sh = SpreadsheetApp.openById(MASTER_ID).getSheetByName(MASTER_SHEET);
  return sh.getDataRange().getValues(); // 0行目=ヘッダ
}
function findUser(rows, userId) { return rows.findIndex(r => String(r[0]) === String(userId)); }
function roleOf(userId) {
  const rows = masterRows(); const i = findUser(rows, userId);
  if (i < 0) return null;
  return rows[i][6] || ''; // G列（広報募集部権限）。空欄は空欄のまま（userとは別）
}
function isKouhouOrAdmin(userId) { const r = roleOf(userId); return r === 'admin' || r === 'kouhou'; }
function hasJizenAccess(userId) { const r = roleOf(userId); return r === 'user' || r === 'kouhou' || r === 'admin'; }
function nameOf(userId) {
  const rows = masterRows(); const i = findUser(rows, userId);
  return i >= 0 ? rows[i][2] : '';
}

/* アクセスログ: データ用スプレッドシートの「アクセスログ」タブに日時・ID・氏名・ステータスを残す */
function logAccess_(userId, teacherName, status) {
  try {
    const ss = dataSS();
    let sh = ss.getSheetByName('アクセスログ');
    if (!sh) { sh = ss.insertSheet('アクセスログ'); sh.appendRow(['日時', 'ユーザーID', '氏名', 'ステータス']); }
    sh.appendRow([new Date(), userId, teacherName || '', status]);
  } catch (e) { /* ログ記録の失敗でログイン自体は止めない */ }
}
function login({ userId, password }) {
  const rows = masterRows(); const i = findUser(rows, userId);
  if (i < 0 || String(rows[i][1]) !== String(password)) {
    logAccess_(userId, i >= 0 ? rows[i][2] : '', 'ログイン失敗');
    return { status: 'error', message: 'IDまたはパスワードが違います' };
  }
  const role = rows[i][6] || ''; // G列。空欄はポータルのログインのみ可
  logAccess_(userId, rows[i][2], 'ログイン成功' + (role ? ' (' + role + ')' : ''));
  let portalLinks = [];
  try { portalLinks = readPortalLinks_(dataSS()); } catch (e) { /* リンクが読めなくてもログインは通す */ }
  return { status: 'ok', teacherName: rows[i][2], role, portalLinks,
    permissions: { koho: role, canUseJizen: role === 'user' || role === 'kouhou' || role === 'admin',
      canEditUsers: role === 'admin', canManageSettings: role === 'admin' || role === 'kouhou' } };
}

/* ---------- ポータルリンク集（自由リンク。教務部ポータルくんの「外部リンク」と同じ形式） ----------
   保存先: データ用スプレッドシートの「ポータルリンク」タブ（タイトル/URL/説明文/アイコン/更新日時/更新者）。
   閲覧はマスター登録者全員、編集は admin のみ。 */
function readPortalLinks_(ss) {
  const sh = ss.getSheetByName('ポータルリンク');
  if (!sh) return [];
  return sh.getDataRange().getValues().slice(1)
    .filter(r => r[0] && r[1])
    .map(r => ({ title: r[0], url: r[1], desc: r[2] || '', icon: r[3] || '🔗' }));
}
function getPortalLinks({ userId }) {
  const rows = masterRows();
  if (findUser(rows, userId) < 0) return { status: 'error', message: 'ユーザーが見つかりません' };
  return { status: 'ok', portalLinks: readPortalLinks_(dataSS()) };
}
function savePortalLinks({ userId, links }) {
  if (roleOf(userId) !== 'admin') return { status: 'error', message: '権限がありません' };
  if (!Array.isArray(links)) return { status: 'error', message: 'リンク形式が不正です' };
  for (const l of links) {
    if (!l.title || !l.url) return { status: 'error', message: 'リンク名とURLの両方を入力してください' };
    if (!/^https?:\/\//i.test(l.url)) return { status: 'error', message: 'URLは http:// または https:// から始めてください（' + l.title + '）' };
  }
  const ss = dataSS();
  let sh = ss.getSheetByName('ポータルリンク');
  if (!sh) { sh = ss.insertSheet('ポータルリンク'); sh.appendRow(['タイトル', 'URL', '説明文', 'アイコン', '更新日時', '更新者']); }
  const now = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm');
  const editor = nameOf(userId);
  const rows = [['タイトル', 'URL', '説明文', 'アイコン', '更新日時', '更新者']]
    .concat(links.map(l => [l.title, l.url, l.desc || '', l.icon || '🔗', now, editor]));
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 6).setValues(rows);
  SpreadsheetApp.flush();
  return { status: 'ok', message: 'リンク一覧を保存しました' };
}
function changePassword({ userId, newPassword }) {
  const ss = SpreadsheetApp.openById(MASTER_ID);
  const sh = ss.getSheetByName(MASTER_SHEET); const rows = masterRows();
  const i = findUser(rows, userId); if (i < 0) return { status: 'error' };
  sh.getRange(i + 1, 2).setValue(newPassword);
  return { status: 'ok' };
}
function getUsers({ userId }) {
  const rows = masterRows(); const i = findUser(rows, userId);
  const isAdmin = i >= 0 && rows[i][6] === 'admin';
  if (!isAdmin) return { status: 'error', message: '権限がありません' };
  return { status: 'ok', canEdit: true,
    users: rows.slice(1).map(r => ({ userId: r[0], password: r[1], name: r[2], kohoRole: r[6] || '' })) };
}
function saveUsers({ userId, users }) {
  const rows = masterRows(); const i = findUser(rows, userId);
  if (i < 0 || rows[i][6] !== 'admin') return { status: 'error', message: '権限がありません' };
  const sh = SpreadsheetApp.openById(MASTER_ID).getSheetByName(MASTER_SHEET);
  // 権限値として admin / kouhou / user / 空欄 を想定（広報募集部権限=G列のみ更新）
  users.forEach(u => { const j = findUser(rows, u.userId); if (j >= 0) sh.getRange(j + 1, 7).setValue(u.kohoRole); });
  return { status: 'ok' };
}

/* ---------- 事前相談くん ---------- */
function dataSS() { return SpreadsheetApp.openById(DATA_ID); }
function sheetOr(ss, names) { // 最初に見つかったシートを返す（新名→旧名の順で互換）
  for (const n of names) { const sh = ss.getSheetByName(n); if (sh) return sh; }
  return null;
}

/* 「判定基準」シート: A=キー, B=値, C=ラベル のキー値形式
   キー例: naishin_0_five / naishin_0_nine / naishin_0_math / jitsute_0 /
          tokutai_naishin_0_five / tokutai_naishin_0_label /
          tokutai_jitsute_0_raw  / tokutai_jitsute_0_label（実テ特待は加点なし値で判定。コース合否は加点あり） */
function readCriteria(ss) {
  const sh = ss.getSheetByName('判定基準');
  if (!sh) return JSON.parse(JSON.stringify(DEFAULT_CRITERIA));
  const kv = {};
  sh.getDataRange().getValues().slice(1).forEach(r => { if (r[0]) kv[r[0]] = { value: r[1], label: r[2] }; });
  const num = k => (kv[k] && kv[k].value !== '' && kv[k].value != null) ? Number(kv[k].value) : null;
  const crit = JSON.parse(JSON.stringify(DEFAULT_CRITERIA));
  for (let i = 0; i < 6; i++) {
    if (kv['naishin_' + i + '_five']) crit.naishin[i] = { five: num('naishin_' + i + '_five'), nine: num('naishin_' + i + '_nine'), mathMin: num('naishin_' + i + '_math') };
    if (kv['jitsute_' + i]) crit.jitsute[i] = num('jitsute_' + i);
  }
  crit.tokutaiNaishin = [0, 1].filter(i => kv['tokutai_naishin_' + i + '_five'])
    .map(i => ({ five: num('tokutai_naishin_' + i + '_five'), label: (kv['tokutai_naishin_' + i + '_label'] || {}).label || '' }));
  crit.tokutaiJitsute = [0, 1].filter(i => kv['tokutai_jitsute_' + i + '_raw'])
    .map(i => ({ raw: num('tokutai_jitsute_' + i + '_raw'), label: (kv['tokutai_jitsute_' + i + '_label'] || {}).label || '' }));
  return crit;
}
function criteriaToRows(crit) {
  const rows = [['キー', '値', 'ラベル']];
  crit.naishin.forEach((r, i) => {
    rows.push(['naishin_' + i + '_five', r.five, ''], ['naishin_' + i + '_nine', r.nine, ''], ['naishin_' + i + '_math', r.mathMin, '']);
  });
  crit.jitsute.forEach((v, i) => rows.push(['jitsute_' + i, v, '']));
  crit.tokutaiNaishin.forEach((r, i) => { rows.push(['tokutai_naishin_' + i + '_five', r.five, ''], ['tokutai_naishin_' + i + '_label', '', r.label]); });
  crit.tokutaiJitsute.forEach((r, i) => { rows.push(['tokutai_jitsute_' + i + '_raw', r.raw, ''], ['tokutai_jitsute_' + i + '_label', '', r.label]); });
  return rows;
}
function readKaten(ss) {
  const sh = sheetOr(ss, ['加点リスト', '加点対象校']);
  const katen = {}; const list = [];
  if (sh) sh.getDataRange().getValues().slice(1).forEach(r => {
    if (r[0] && r[1] !== '' && r[1] != null) { katen[r[0]] = Number(r[1]); list.push([r[0], Number(r[1])]); }
  });
  return { katen, list };
}
function readJuku(ss) {
  return ss.getSheetByName('塾相談list').getDataRange().getValues().slice(1)
    .filter(r => r[5]).map(r => ({ name: r[5], furigana: r[1], sex: r[10], school: r[21], juku: r[24], room: r[25],
      note: r[39], id: r[40], marks: [42, 43, 44, 45, 46, 47].map(c => !!r[c - 1]), biko: r[47], hope: r[48] }));
}

function getMasterData({ userId }) {
  if (!hasJizenAccess(userId)) return { status: 'error', message: '事前相談くんの利用権限がありません' };
  const ss = dataSS();
  const schoolSh = sheetOr(ss, ['学校リスト', '中学list']);
  const schools = schoolSh ? schoolSh.getDataRange().getValues().slice(1).map(r => r[0]).filter(String) : [];
  const { katen, list } = readKaten(ss);
  return { status: 'ok', schools, katen, katenList: list, criteria: readCriteria(ss), juku: readJuku(ss) };
}

/* ---------- kouhou / admin 用: 設定の参照・編集と集計 ---------- */
function getSettings({ userId }) {
  if (!hasJizenAccess(userId)) return { status: 'error', message: '事前相談くんの利用権限がありません' }; // 閲覧は user/kouhou/admin 可
  const ss = dataSS();
  const { list } = readKaten(ss);
  return { status: 'ok', canEdit: isKouhouOrAdmin(userId), criteria: readCriteria(ss), katenList: list, schools: getSchoolObjects(ss), jukuCount: readJuku(ss).length };
}
function saveCriteria({ userId, criteria }) {
  if (!isKouhouOrAdmin(userId)) return { status: 'error', message: '権限がありません' };
  const ss = dataSS();
  let sh = ss.getSheetByName('判定基準');
  if (!sh) sh = ss.insertSheet('判定基準');
  const rows = criteriaToRows(criteria);
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 3).setValues(rows);
  SpreadsheetApp.flush();
  return { status: 'ok' };
}
function saveKatenList({ userId, katenList }) {
  if (!isKouhouOrAdmin(userId)) return { status: 'error', message: '権限がありません' };
  const ss = dataSS();
  let sh = ss.getSheetByName('加点リスト');
  if (!sh) sh = ss.insertSheet('加点リスト');
  const rows = [['学校名', '加点']].concat(katenList);
  sh.clearContents();
  sh.getRange(1, 1, rows.length, 2).setValues(rows);
  SpreadsheetApp.flush();
  return { status: 'ok' };
}
function getJukuList({ userId }) {
  if (!isKouhouOrAdmin(userId)) return { status: 'error', message: '権限がありません' };
  return { status: 'ok', juku: readJuku(dataSS()) };
}
/* 塾リストタブ用: 塾相談list の全項目をそのまま返す（kouhou/admin のみ） */
function getJukuFull({ userId }) {
  if (!isKouhouOrAdmin(userId)) return { status: 'error', message: '権限がありません' };
  const values = dataSS().getSheetByName('塾相談list').getDataRange().getValues();
  return { status: 'ok', headers: values[0], rows: values.slice(1) };
}
/* 塾リストタブ用: CSVアップロードで塾相談listを丸ごと差し替える（kouhou/admin のみ）。
   見出し行が現在のシートと完全一致する場合だけ受け付ける。 */
function uploadJukuList({ userId, rows }) {
  if (!isKouhouOrAdmin(userId)) return { status: 'error', message: '権限がありません' };
  if (!Array.isArray(rows) || rows.length < 2) return { status: 'error', message: 'CSVデータが空です' };
  const ss = dataSS();
  const sh = ss.getSheetByName('塾相談list');
  const headers = sh.getDataRange().getValues()[0];
  const inHeader = rows[0].map(v => String(v == null ? '' : v).trim());
  if (inHeader.length !== headers.length || !headers.every((h, i) => String(h).trim() === inHeader[i])) {
    return { status: 'error', message: 'CSVの見出し行が現在の塾相談リストと一致しません。全項目のCSVをダウンロードして編集してください' };
  }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const out = [headers];
    for (let i = 1; i < rows.length; i++) {
      const r = rows[i] || [];
      const row = headers.map((_, c) => (r[c] == null ? '' : r[c]));
      if (row.every(v => String(v).trim() === '')) continue;
      out.push(row);
    }
    if (out.length < 2) return { status: 'error', message: 'データ行がありません' };
    sh.clearContents();
    sh.getRange(1, 1, out.length, headers.length).setValues(out);
    SpreadsheetApp.flush();
    ss.getSheetByName('記録バックアップ').appendRow(['塾リスト一括編集', new Date(), userId, (out.length - 1) + '件に差し替え']);
    return { status: 'ok', count: out.length - 1 };
  } finally {
    lock.releaseLock();
  }
}
/* 塾リストタブ用: 塾相談listを全消去する（admin のみ）。見出し行は残す。 */
function clearJukuList({ userId }) {
  if (!isAdmin(userId)) return { status: 'error', message: '権限がありません' };
  const ss = dataSS();
  const sh = ss.getSheetByName('塾相談list');
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const count = Math.max(0, sh.getLastRow() - 1);
    if (count > 0) {
      sh.deleteRows(2, count);
      SpreadsheetApp.flush();
    }
    ss.getSheetByName('記録バックアップ').appendRow(['塾リスト全消去', new Date(), userId, count + '件を全消去']);
    return { status: 'ok', count };
  } finally {
    lock.releaseLock();
  }
}
function getSummary({ userId }) {
  if (!hasJizenAccess(userId)) return { status: 'error', message: '事前相談くんの利用権限がありません' }; // 集計の閲覧は user/kouhou/admin 可
  const sh = dataSS().getSheetByName('記録');
  const recs = sh.getDataRange().getValues().slice(1)
    .map(r => { try { return JSON.parse(r[3] || '{}'); } catch (e) { return {}; } });
  const bySchool = {};
  recs.forEach(d => { if (d.school) bySchool[d.school] = (bySchool[d.school] || 0) + 1; });
  const pass = key => recs.filter(d => d.final && d.final[key] === '〇').length; // 最終決定は「〇」「当日次第」の2種類のみ
  // コース別ピボット（行=コース、列=専願/併願、各セルは人数＋男女内訳。最終決定＝〇を数える）
  const cntCell = list => ({ total: list.length,
    male: list.filter(d => d.sex === '男').length, female: list.filter(d => d.sex === '女').length });
  const pivot = {};
  ['kangaku', 'exe', 'tokushin'].forEach(key => {
    const s = recs.filter(d => d.shibo === '専願' && d.final && d.final[key] === '〇');
    const h = recs.filter(d => d.shibo === '併願' && d.final && d.final[key] === '〇');
    pivot[key] = { sen: cntCell(s), hei: cntCell(h), subtotal: cntCell(s.concat(h)) };
  });
  const allS = ['kangaku', 'exe', 'tokushin'].flatMap(k => recs.filter(d => d.shibo === '専願' && d.final && d.final[k] === '〇'));
  const allH = ['kangaku', 'exe', 'tokushin'].flatMap(k => recs.filter(d => d.shibo === '併願' && d.final && d.final[k] === '〇'));
  pivot.subtotal = { sen: cntCell(allS), hei: cntCell(allH), grand: cntCell(allS.concat(allH)) }; // 最終決定は1人1コースのみなので重複なし
  const spellingDiff = recs.filter(d => d.jukuSpellingDiff)
    .map(d => ({ school: d.school, name: d.name, jukuName: d.jukuLinkedName || '' }));
  return { status: 'ok', total: recs.length, bySchool, pivot, spellingDiff,
    pass: { kangaku: pass('kangaku'), exe: pass('exe'), tokushin: pass('tokushin') } };
}

/* 登録：複数ブース同時利用でも競合しないよう、採番〜追記をロック内で一括処理する。
   1回の「この学校は終了」で、その学校の全生徒を1ロックで登録する。 */
function registerRecords({ userId, records, batchId }) {
  if (!hasJizenAccess(userId)) return { status: 'error', message: '事前相談くんの利用権限がありません' };
  const lock = LockService.getScriptLock();
  lock.waitLock(30000); // 最大30秒待って直列化
  try {
    const ss = dataSS();
    const main = ss.getSheetByName('記録');
    const backup = ss.getSheetByName('記録バックアップ');
    const counter = ss.getSheetByName('カウンタ');
    /* 二重登録防止: クライアントが登録内容から作った batchId を「登録バッチ」シートで照合する。
       保存完了直後に通信が切れて同じ内容が再送されても、2回目は書き込まずに
       前回の連番を duplicate:true で返す（ロックの中で照合するので同時再送でも安全）。 */
    let batchSh = ss.getSheetByName('登録バッチ');
    if (!batchSh) { batchSh = ss.insertSheet('登録バッチ'); batchSh.appendRow(['バッチID', '登録日時', '登録者', '開始連番', '終了連番', '件数']); }
    if (batchId) {
      const hit = batchSh.getDataRange().getValues().find(r => r[0] === batchId);
      if (hit) return { status: 'ok', duplicate: true, firstSeq: hit[3], lastSeq: hit[4] };
    }
    let seq = Number(counter.getRange('A1').getValue() || 0);
    const now = new Date();
    const recorderName = nameOf(userId);
    // 誰が記録したかをレコード（JSON）の中にも入れる（シートの登録者列にも userId が入る）
    const rows = records.map(rec => { seq++;
      const withRecorder = Object.assign({}, rec, { registeredBy: userId, registeredByName: recorderName,
        registeredAt: Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss') });
      return [seq, now, userId, JSON.stringify(withRecorder)]; });
    if (rows.length) {
      main.getRange(main.getLastRow() + 1, 1, rows.length, 4).setValues(rows);
      backup.getRange(backup.getLastRow() + 1, 1, rows.length, 4).setValues(rows); // 二重保存
      counter.getRange('A1').setValue(seq);
      if (batchId) batchSh.appendRow([batchId, now, userId, rows[0][0], seq, rows.length]);
    }
    SpreadsheetApp.flush();
    return { status: 'ok', firstSeq: rows.length ? rows[0][0] : null, lastSeq: seq };
  } finally { lock.releaseLock(); }
}

function getRecordsBySchool({ userId, school }) {
  if (!hasJizenAccess(userId)) return { status: 'error', message: '事前相談くんの利用権限がありません' };
  const sh = dataSS().getSheetByName('記録');
  return { status: 'ok', records: sh.getDataRange().getValues().slice(1)
    .map(r => ({ seq: r[0], registeredAt: r[1], userId: r[2], data: JSON.parse(r[3] || '{}') }))
    .filter(x => x.data.school === school) };
}

/* 訂正：連番で対象行を特定し、同じくロックしてから書き換える（バックアップにも訂正履歴を残す） */
function updateRecord({ userId, seq, data }) {
  if (!hasJizenAccess(userId)) return { status: 'error', message: '事前相談くんの利用権限がありません' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = dataSS(); const sh = ss.getSheetByName('記録');
    const vals = sh.getDataRange().getValues();
    const idx = vals.findIndex(r => r[0] === seq);
    if (idx < 0) return { status: 'error', message: '対象レコードがありません' };
    // 訂正した人もレコードに残す（元の記録者 registeredBy はそのまま）
    data.updatedBy = userId; data.updatedByName = nameOf(userId);
    data.updatedAt = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    sh.getRange(idx + 1, 4).setValue(JSON.stringify(data));
    ss.getSheetByName('記録バックアップ').appendRow([seq, new Date(), '訂正', JSON.stringify(data)]);
    SpreadsheetApp.flush();
    return { status: 'ok' };
  } finally { lock.releaseLock(); }
}

/* 削除：連番で対象行を特定し、記録シートから行ごと削除する（kouhou/admin のみ）。
   連番はカウンタで採番しているため、削除した番号は欠番となり再利用されない。
   バックアップには削除した内容と削除者を残す。 */
function deleteRecord({ userId, seq }) {
  if (!isKouhouOrAdmin(userId)) return { status: 'error', message: '権限がありません' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = dataSS(); const sh = ss.getSheetByName('記録');
    const vals = sh.getDataRange().getValues();
    const idx = vals.findIndex(r => r[0] === seq);
    if (idx < 0) return { status: 'error', message: '対象レコードがありません' };
    let deleted = {};
    try { deleted = JSON.parse(vals[idx][3] || '{}'); } catch (e) { deleted = {}; }
    deleted.deletedBy = userId; deleted.deletedByName = nameOf(userId);
    deleted.deletedAt = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss');
    sh.deleteRow(idx + 1);
    ss.getSheetByName('記録バックアップ').appendRow([seq, new Date(), '削除', JSON.stringify(deleted)]);
    SpreadsheetApp.flush();
    return { status: 'ok' };
  } finally { lock.releaseLock(); }
}

function isAdmin(userId) { return roleOf(userId) === 'admin'; }

/* 初期化（admin のみ）: 登録レコードまわりだけをまっさらに戻す。
   記録・記録バックアップ・登録バッチのデータ行を消し、カウンタを0に戻す。
   判定基準・加点リスト・学校リスト・塾相談リストには触らない。
   登録バッチも消すのは、初期化後に同じ内容を登録し直せるようにするため。 */
function initializeRecords({ userId }) {
  if (!isAdmin(userId)) return { status: 'error', message: '権限がありません' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = dataSS();
    const clearData = name => {
      const sh = ss.getSheetByName(name);
      if (!sh) return 0;
      const n = sh.getLastRow() - 1;
      if (n > 0) sh.deleteRows(2, n);
      return Math.max(n, 0);
    };
    const count = clearData('記録');
    clearData('記録バックアップ');
    clearData('登録バッチ');
    ss.getSheetByName('カウンタ').getRange('A1').setValue(0);
    SpreadsheetApp.flush();
    ss.getSheetByName('記録バックアップ').appendRow(['初期化', new Date(), userId, 'レコード初期化（' + count + '件削除）']);
    return { status: 'ok', count };
  } finally { lock.releaseLock(); }
}

/* 全レコード出力（admin のみ）: 記録を1行=1生徒に展開した表データを返す。
   .xlsx ファイル自体は画面側で組み立てる（UrlFetchApp の追加権限が要らないようにするため）
   v1.7.0: 内申点の科目別・実力テストの科目別詳細・加点などを追加し、入力データと判定のすべてを出すようにした */
function exportRecordsData({ userId }) {
  if (!isAdmin(userId)) return { status: 'error', message: '権限がありません' };
  const ss = dataSS();
  const vals = ss.getSheetByName('記録').getDataRange().getValues().slice(1);
  const courses = ['専：関学', '専：エグゼ', '専：特進', '併：関学', '併：エグゼ', '併：特進'];
  const subs9 = ['国語', '社会', '数学', '理科', '英語', '音楽', '美術', '保体', '技術'];
  const subs5 = ['国語', '社会', '数学', '理科', '英語'];
  const header = ['連番', '登録日時', '記録者', '学校名', '氏名', '性別', '区分', '塾名・教室名', '相談ID',
    '内申（2学期のみ）5教科', '内申（2学期のみ）9教科', '内申（1・2学期）5教科', '内申（1・2学期）9教科',
    '実力テスト1回目 合計', '実力テスト1回目 平均', '実力テスト2回目 合計', '実力テスト2回目 平均', '実力テスト3回目 合計', '実力テスト3回目 平均']
    .concat(courses.map(c => '内申判定 ' + c))
    .concat(courses.map(c => '実力テスト判定 ' + c))
    .concat(['特待（内申）', '特待（実力テスト）'])
    .concat(courses.map(c => '塾相談 ' + c))
    .concat(['最終決定 関学', '最終決定 エグゼ', '最終決定 特進', '事由', '属性', '備考', '塾相談リストの氏名', '表記差異', '最終修正者', '最終修正日時'])
    .concat(['加点'])
    .concat(subs9.map(x => '内申（2学期のみ）' + x))
    .concat(subs9.map(x => '内申（1・2学期）' + x))
    .concat([1, 2, 3].flatMap(n => ['実力テスト' + n + '回目 合計－平均＋加点', '実力テスト' + n + '回目 加点なし（特待判定用）']))
    .concat([1, 2, 3].flatMap(n => subs5.map(x => '実力テスト' + n + '回目 ' + x)))
    .concat([1, 2, 3].flatMap(n => subs5.map(x => '実力テスト' + n + '回目 ' + x + ' 平均')));
  const rows = [header];
  vals.forEach(r => {
    let d = {};
    try { d = JSON.parse(r[3] || '{}'); } catch (e) { d = {}; }
    const nb = Array.isArray(d.naishin) ? d.naishin : [];
    const bT2 = nb.length >= 2 ? nb[0] : null;
    const b12 = nb.length >= 2 ? nb[1] : (nb[0] || null);
    const jt = i => (d.jitsute && d.jitsute[i]) || {};
    const attrs = d.attrs ? [['カトリック', d.attrs.catholic], ['兄弟', d.attrs.sibling], ['卒業生', d.attrs.grad]].filter(x => x[1]).map(x => x[0]).join('・') : '';
    const subVals = b => subs9.map((_, k) => (b && Array.isArray(b.subs) && b.subs[k] != null) ? b.subs[k] : '');
    const diffRaw = [0, 1, 2].flatMap(i => { const s = jt(i); return [s.diff != null ? s.diff : '', s.raw != null ? s.raw : '']; });
    const detPart = key => [0, 1, 2].flatMap(i => {
      const det = jt(i).detail || {};
      const arr = Array.isArray(det[key]) ? det[key] : [];
      return subs5.map((_, k) => arr[k] != null ? arr[k] : '');
    });
    rows.push([r[0], r[1] ? Utilities.formatDate(new Date(r[1]), 'Asia/Tokyo', 'yyyy/MM/dd HH:mm:ss') : '', d.registeredByName || r[2] || '',
      d.school || '', d.name || '', d.sex || '', d.shibo || '', d.jukuName || '', d.soudanId || '',
      bT2 ? (bT2.five != null ? bT2.five : '') : '', bT2 ? (bT2.nine != null ? bT2.nine : '') : '',
      b12 ? (b12.five != null ? b12.five : '') : '', b12 ? (b12.nine != null ? b12.nine : '') : '',
      jt(0).total != null ? jt(0).total : '', jt(0).avg != null ? jt(0).avg : '',
      jt(1).total != null ? jt(1).total : '', jt(1).avg != null ? jt(1).avg : '',
      jt(2).total != null ? jt(2).total : '', jt(2).avg != null ? jt(2).avg : '']
      .concat(courses.map((c, i) => (d.judgeNaishin || [])[i] || ''))
      .concat(courses.map((c, i) => (d.judgeJitsute || [])[i] || ''))
      // 特待（内申）=C特待は専願のみ（v1.17.0）: 併願・区分未選択のレコードでは「（専願のみ）」を付ける。
      // 特待（実力テスト）=A/Bは併願でも可のため変更なし。
      .concat([(d.tokutaiNaishin && d.shibo !== '専願') ? '（専願のみ）' + d.tokutaiNaishin : (d.tokutaiNaishin || ''), d.tokutaiJitsute || ''])
      .concat(courses.map((c, i) => (Array.isArray(d.judgeJuku) && d.judgeJuku[i]) ? '○' : ''))
      .concat([(d.final || {}).kangaku || '', (d.final || {}).exe || '', (d.final || {}).tokushin || '', d.jiyu || '',
        attrs, d.biko || d.comment || '', d.jukuLinkedName || '', d.jukuSpellingDiff ? 'あり' : '', d.updatedByName || '', d.updatedAt || ''])
      .concat([d.katen != null ? d.katen : ''])
      .concat(subVals(bT2))
      .concat(subVals(b12))
      .concat(diffRaw)
      .concat(detPart('scores'))
      .concat(detPart('avgs')));
  });
  // 列の並び替え（v1.8.1）: 主要項目を先頭に集め、残りのフィールドは従来の順序のまま後ろに続ける
  const lead = ['連番', '学校名', '氏名', '性別', '区分', '最終決定 関学', '最終決定 エグゼ', '最終決定 特進', '事由', '備考', '特待（内申）', '特待（実力テスト）'];
  const leadIdx = lead.map(name => header.indexOf(name)).filter(i => i >= 0);
  const order = leadIdx.concat(header.map((_, i) => i).filter(i => !leadIdx.includes(i)));
  const sorted = rows.map(row => order.map(i => row[i]));
  return { status: 'ok', count: sorted.length - 1, headers: sorted[0], rows: sorted.slice(1) };
}

/* 表記ゆれ正規化（検索・照合専用。保存データは元の表記のまま）:
   異体字・旧字体を標準形に寄せ、空白・中点を除いて比較する */
function normalizeKey_(s) {
  const MAP = { '﨑': '崎', '斎': '斉', '齊': '斉', '邉': '辺', '邊': '辺', '髙': '高', '廣': '広', '澤': '沢', '瀧': '滝', '濱': '浜', '國': '国', '櫻': '桜', '榮': '栄', '藏': '蔵', '嶋': '島', '舘': '館', 'ヶ': 'ケ', 'ヵ': 'カ' };
  return String(s || '').normalize('NFKC').split('').map(c => MAP[c] || c).join('').replace(/\s+/g, '').replace(/・/g, '');
}
function getSchoolObjects(ss) {
  const sh = sheetOr(ss, ['学校リスト', '中学list']);
  if (!sh) return [];
  return sh.getDataRange().getValues().slice(1).filter(r => r[0])
    .map(r => ({ name: r[0], isNew: r[4] === '新規', registeredAt: r[5] || null }));
}
function getSchools({ userId, onlyNew }) {
  if (!hasJizenAccess(userId)) return { status: 'error', message: '事前相談くんの利用権限がありません' }; // 閲覧は user/kouhou/admin 可（改名は renameSchool で kouhou 以上）
  const schools = getSchoolObjects(dataSS());
  return { status: 'ok', schools: onlyNew ? schools.filter(s => s.isNew) : schools };
}
function addSchool({ userId, name, force }) {
  if (!hasJizenAccess(userId)) return { status: 'error', message: '事前相談くんの利用権限がありません' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = dataSS();
    let sh = sheetOr(ss, ['学校リスト', '中学list']);
    if (!sh) sh = ss.insertSheet('学校リスト');
    const names = sh.getDataRange().getValues().map(r => r[0]);
    if (names.includes(name)) return { status: 'ok', existed: true };
    // 表記ゆれで既存校と一致しそうなら、勝手に登録せずクライアントに確認させる
    const similar = names.find(n => n && normalizeKey_(n) === normalizeKey_(name));
    if (similar && !force) return { status: 'similar', similar };
    sh.appendRow([name, '', '', '', '新規', new Date()]); // E列=登録区分, F列=登録日時
    return { status: 'ok' };
  } finally { lock.releaseLock(); }
}

/* 学校名の付け替え本体（ロック取得済みの前提）: 学校リスト・記録JSON・塾相談list・加点リストを追随させる */
function doRenameSchool_(ss, oldName, newName) {
  const sh = sheetOr(ss, ['学校リスト', '中学list']);
  if (!sh) throw new Error('学校リストがありません');
  const vals = sh.getDataRange().getValues();
  const idx = vals.findIndex(r => r[0] === oldName);
  if (idx < 0) throw new Error('対象の学校がありません: ' + oldName);
  if (vals.some(r => r[0] === newName)) throw new Error('その学校名は既にあります: ' + newName);
  sh.getRange(idx + 1, 1).setValue(newName);
  const rec = ss.getSheetByName('記録');
  const rvals = rec.getDataRange().getValues();
  let fixed = 0;
  for (let i = 1; i < rvals.length; i++) {
    try {
      const d = JSON.parse(rvals[i][3] || '{}');
      if (d.school === oldName) { d.school = newName; rec.getRange(i + 1, 4).setValue(JSON.stringify(d)); fixed++; }
    } catch (e) { /* 壊れた行は触らない */ }
  }
  const juku = ss.getSheetByName('塾相談list');
  const jvals = juku.getDataRange().getValues();
  for (let i = 1; i < jvals.length; i++) {
    if (jvals[i][21] === oldName) juku.getRange(i + 1, 22).setValue(newName);
  }
  const katenSh = sheetOr(ss, ['加点リスト', '加点対象校']);
  if (katenSh) {
    const kvals = katenSh.getDataRange().getValues();
    for (let i = 1; i < kvals.length; i++) {
      if (kvals[i][0] === oldName) katenSh.getRange(i + 1, 1).setValue(newName);
    }
  }
  return fixed;
}

/* 学校名の訂正（kouhou/admin）: 学校リストを直し、記録JSON・塾相談list・加点リストの学校名も追随させる */
function renameSchool({ userId, oldName, newName }) {
  if (!isKouhouOrAdmin(userId)) return { status: 'error', message: '権限がありません' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = dataSS();
    const fixed = doRenameSchool_(ss, oldName, newName);
    ss.getSheetByName('記録バックアップ').appendRow(['学校名訂正', new Date(), userId, oldName + ' -> ' + newName]);
    SpreadsheetApp.flush();
    return { status: 'ok', fixedRecords: fixed };
  } catch (err) { return { status: 'error', message: String(err && err.message || err) }; }
  finally { lock.releaseLock(); }
}

/* 学校リストの一括編集（kouhou/admin）: CSVアップロード用。
   rows = [{oldName, name}]。oldName があれば改名（記録・塾相談list・加点リストも追随）、
   oldName が空なら学校を追加する。削除はしない（誤削除防止）。全体を検証してから適用する。 */
function saveSchoolsBulk({ userId, rows }) {
  if (!isKouhouOrAdmin(userId)) return { status: 'error', message: '権限がありません' };
  if (!Array.isArray(rows) || !rows.length) return { status: 'error', message: '変更がありません' };
  const lock = LockService.getScriptLock(); lock.waitLock(30000);
  try {
    const ss = dataSS();
    const sh = sheetOr(ss, ['学校リスト', '中学list']);
    if (!sh) return { status: 'error', message: '学校リストがありません' };
    const names = new Set(sh.getDataRange().getValues().slice(1).map(r => r[0]).filter(String));
    // 先に全体を検証する（途中で失敗して中途半端に保存されるのを防ぐ）
    const seenNew = new Set();
    for (const row of rows) {
      const oldName = String(row.oldName || ''), name = String(row.name || '').trim();
      if (!name) return { status: 'error', message: '学校名が空の行があります' };
      if (seenNew.has(name)) return { status: 'error', message: '学校名が重複しています: ' + name };
      seenNew.add(name);
      if (oldName) {
        if (!names.has(oldName)) return { status: 'error', message: '対象の学校がありません: ' + oldName };
        if (name !== oldName && names.has(name)) return { status: 'error', message: 'その学校名は既にあります: ' + name };
      } else if (names.has(name)) return { status: 'error', message: 'その学校名は既にあります: ' + name };
      if (oldName && name !== oldName) { names.delete(oldName); names.add(name); }
      else if (!oldName) names.add(name);
    }
    let renamed = 0, added = 0, fixedRecords = 0;
    for (const row of rows) {
      const oldName = String(row.oldName || ''), name = String(row.name || '').trim();
      if (oldName && name !== oldName) { fixedRecords += doRenameSchool_(ss, oldName, name); renamed++; }
      else if (!oldName) { sh.appendRow([name, '', '', '', '', '']); added++; }
    }
    ss.getSheetByName('記録バックアップ').appendRow(['学校リスト一括編集', new Date(), userId, '改名' + renamed + '件・追加' + added + '件']);
    SpreadsheetApp.flush();
    return { status: 'ok', renamed, added, fixedRecords };
  } finally { lock.releaseLock(); }
}

/* 初期セットアップ（エディタから1回だけ手動実行想定）:
   「判定基準」「加点リスト」シートが無ければ作り、判定基準には現行の初期値を入れる。
   加点リストが空で旧「加点対象校」があれば、その内容を引き継ぐ。既存データは上書きしない。 */
function setupSettingsSheets() {
  const ss = dataSS();
  if (!ss.getSheetByName('判定基準')) {
    const sh = ss.insertSheet('判定基準');
    const rows = criteriaToRows(DEFAULT_CRITERIA);
    sh.getRange(1, 1, rows.length, 3).setValues(rows);
  }
  if (!ss.getSheetByName('加点リスト')) {
    const sh = ss.insertSheet('加点リスト');
    sh.appendRow(['学校名', '加点']);
    const old = ss.getSheetByName('加点対象校');
    if (old) old.getDataRange().getValues().slice(1).forEach(r => { if (r[0]) sh.appendRow([r[0], r[1]]); });
  }
  ['学校リスト', '塾相談list', '記録', '記録バックアップ', 'カウンタ', '登録バッチ', 'アクセスログ'].forEach(n => {
    if (!ss.getSheetByName(n)) ss.insertSheet(n);
  });
  const accessSh = ss.getSheetByName('アクセスログ');
  if (accessSh.getLastRow() === 0) accessSh.appendRow(['日時', 'ユーザーID', '氏名', 'ステータス']);
  const batchSh = ss.getSheetByName('登録バッチ');
  if (batchSh.getLastRow() === 0) batchSh.appendRow(['バッチID', '登録日時', '登録者', '開始連番', '終了連番', '件数']);
  ['記録', '記録バックアップ'].forEach(n => {
    const sh = ss.getSheetByName(n);
    if (sh.getLastRow() === 0) sh.appendRow(['連番', '登録日時', '登録者', 'データJSON']);
  });
  const counter = ss.getSheetByName('カウンタ');
  if (counter.getRange('A1').getValue() === '') counter.getRange('A1').setValue(0);
}

/* 日次バックアップ（時間主導型トリガーで毎日1回想定）：
   データ用スプレッドシート全体のコピーを「事前相談バックアップ」フォルダに日付付きで保存する */
function runBackup_(withTime) {
  const file = DriveApp.getFileById(DATA_ID);
  const folders = DriveApp.getFoldersByName('事前相談バックアップ');
  const folder = folders.hasNext() ? folders.next() : DriveApp.createFolder('事前相談バックアップ');
  const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', withTime ? 'yyyy-MM-dd_HHmm' : 'yyyy-MM-dd');
  const name = `広報募集部ポータルくん_データ_${stamp}`;
  file.makeCopy(name, folder);
  return name;
}
function dailyBackup() { runBackup_(false); }
/* 手動バックアップ（admin のみ）: データシートのコピーをバックアップフォルダに作る */
function manualBackup({ userId }) {
  if (!isAdmin(userId)) return { status: 'error', message: '権限がありません' };
  return { status: 'ok', fileName: runBackup_(true) };
}
