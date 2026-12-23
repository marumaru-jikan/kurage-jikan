/**
 * 海月時間　先生用スプレッドシート（Google Apps Script）
 *
 * ・生徒のアプリから届いた記録を「記録」シートに1行ずつ追加します（doPost）
 * ・先生用ページ（teacher.html）から、先生キーを付けて記録を読み出します（doGet）
 *   先生は、自分が担当している生徒の記録だけを見られます。
 *
 * ふだんの管理（先生・生徒・担当の登録）は「海月管理」アプリから行えます。シートを直接さわる必要はありません。
 * 最初に setup を1回実行すると、次の3つのシートと、管理者のキーができます（キーは実行ログに出ます）。
 *   「先生」シート … A列 先生キー（先生ごとの合言葉）、B列 先生の名前、C列 管理者（○を入れると全員を見られる）
 *   「担当」シート … A列 生徒番号（生徒ID）、B列 呼び名（メモ）、C列 担当の先生（先生の名前。2人以上はスペースで区切る）、D列 パスワード
 *   生徒は、ここに登録された生徒IDとパスワードでないと、海月時間を使えません。
 *   「記録」シート … 生徒から届いた記録（自動でたまる）
 *   例）「担当」シート　A101｜Bくん｜A先生　／　B205｜Cさん｜A先生　／　B206｜Eさん｜D先生
 *       → A先生はBくんとCさん、D先生はEさんだけが見られる
 */
const SHEET = '記録';
const TSHEET = '先生';
const THEAD = ['先生キー', '先生の名前', '管理者（○で全員を見られる）'];
const ASHEET = '担当';
const AHEAD = ['生徒番号', '呼び名（メモ）', '担当の先生（2人以上はスペースで区切る）', 'パスワード'];
const HEAD = ['日時', '生徒番号', '呼び名', '学校', '教科', '単元', 'しずく', 'タイトル', '種類', '正答', '問題数', '正答率', '時間(秒)'];

function sheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SHEET);
  if (!sh) {
    sh = ss.insertSheet(SHEET);
    sh.appendRow(HEAD);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, HEAD.length).setFontWeight('bold').setBackground('#D3E8F3');
  }
  return sh;
}

/* 生徒のアプリから届いた記録を追加する */
function doPost(e) {
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const items = Array.isArray(body.items) ? body.items.slice(0, 200) : [];
    const reg = registered_();
    const rows = items.filter(it => !reg || reg[String(it.code || '').toUpperCase()]).map(it => {
      const code = String(it.code || '').toUpperCase().slice(0, 10);
      const total = Number(it.total) || 0, score = Number(it.score) || 0;
      return [
        it.at ? new Date(it.at) : new Date(), code, String(it.name || '').slice(0, 20), code.charAt(0),
        String(it.subject || ''), String(it.unit || ''), String(it.lesson || ''), String(it.title || ''),
        it.kind === 'read' ? '読む' : (total ? 'テスト・練習' : ''),
        total ? score : '', total || '', total ? Math.round(score / total * 100) : '', Number(it.sec) || ''
      ];
    });
    if (rows.length) {
      const sh = sheet_();
      sh.getRange(sh.getLastRow() + 1, 1, rows.length, HEAD.length).setValues(rows);
    }
    return ContentService.createTextOutput('ok');
  } finally {
    lock.releaseLock();
  }
}

/* 海月管理（kanri.html）からの読み出し・書きかえ */
function doGet(e) {
  const p = (e && e.parameter) || {};
  if (p.op === 'login' || p.op === 'check') return json_(studentLogin_(String(p.code || ''), String(p.pw || '')));
  const t = teacher_(String(p.key || ''));
  if (!t) return json_({ error: 'key' });
  const op = String(p.op || 'records');
  if (op === 'me') return json_({ teacher: t.name, admin: t.admin });
  if (op === 'records') {
    const values = sheet_().getDataRange().getValues();
    values.shift();
    const rows = values
      .filter(r => r[1] && canSee_(t, String(r[1]).toUpperCase()))
      .map(r => ({
        at: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
        code: r[1], name: r[2], school: r[3], subject: r[4], unit: r[5], lesson: r[6], title: r[7],
        kind: r[8], score: r[9], total: r[10], pct: r[11], sec: r[12]
      }));
    return json_({ rows: rows, teacher: t.name, admin: t.admin });
  }
  if (!t.admin) return json_({ error: 'admin' });
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet(), tsh = tSheet_(), ash = aSheet_();
    const T = tsh.getDataRange().getValues().slice(1).filter(r => String(r[0]).trim() || String(r[1]).trim());
    const A = ash.getDataRange().getValues().slice(1).filter(r => String(r[0]).trim());
    const writeT = () => { tsh.getRange(2, 1, Math.max(tsh.getLastRow() - 1, 1), 3).clearContent(); if (T.length) tsh.getRange(2, 1, T.length, 3).setValues(T.map(r => [r[0], r[1], r[2]])); };
    const writeA = () => { ash.getRange(2, 1, Math.max(ash.getLastRow() - 1, 1), 4).clearContent(); if (A.length) ash.getRange(2, 1, A.length, 4).setValues(A.map(r => [r[0], r[1], r[2], r[3] || ''])); };
    const split = v => String(v || '').split(/[\s,、，・\/]+/).map(x => x.trim()).filter(Boolean);
    const isAdm = v => /[○〇◯oO1]/.test(String(v || ''));
    if (op === 'saveTeacher') {
      const old = String(p.old || ''), name = String(p.name || '').trim(), key = String(p.tkey || '').trim(), adm = p.admin === '1' ? '○' : '';
      if (!name || !key) return json_({ error: '名前とキーを入れてください' });
      if (T.some(r => String(r[1]).trim() === name && String(r[1]).trim() !== old)) return json_({ error: '同じ名前の先生がいます' });
      if (T.some(r => String(r[0]).trim() === key && String(r[1]).trim() !== old)) return json_({ error: '同じキーの先生がいます' });
      if (old === t.name && !adm) return json_({ error: '自分の管理者は外せません' });
      const row = T.find(r => String(r[1]).trim() === old);
      if (row) { row[0] = key; row[1] = name; row[2] = adm; } else T.push([key, name, adm]);
      if (old && old !== name) { A.forEach(r => { r[2] = split(r[2]).map(x => x === old ? name : x).join(' '); }); writeA(); }
      writeT();
    } else if (op === 'delTeacher') {
      const name = String(p.name || '');
      if (name === t.name) return json_({ error: '自分は消せません' });
      const i = T.findIndex(r => String(r[1]).trim() === name);
      if (i >= 0) T.splice(i, 1);
      A.forEach(r => { r[2] = split(r[2]).filter(x => x !== name).join(' '); });
      writeT(); writeA();
    } else if (op === 'saveStudent') {
      const old = String(p.old || '').toUpperCase(), code = String(p.code || '').trim().toUpperCase(), name = String(p.name || '').trim(), ts = split(p.teachers).join(' '), pw = String(p.pw || '').trim();
      if (!/^[A-Z][1-9][0-9]{2}$/.test(code)) return json_({ error: '生徒IDを確かめてください（アルファベット1文字＋数字3けた、例 A101）' });
      if (pw.length < 4) return json_({ error: 'パスワードは4文字以上にしてください' });
      if (A.some(r => String(r[0]).trim().toUpperCase() === code && code !== old)) return json_({ error: 'この生徒番号はもう登録されています' });
      const row = A.find(r => String(r[0]).trim().toUpperCase() === (old || code));
      if (row) { row[0] = code; row[1] = name; row[2] = ts; row[3] = pw; } else A.push([code, name, ts, pw]);
      writeA();
    } else if (op === 'delStudent') {
      const code = String(p.code || '').toUpperCase();
      const i = A.findIndex(r => String(r[0]).trim().toUpperCase() === code);
      if (i >= 0) A.splice(i, 1);
      writeA();
    } else if (op !== 'state') {
      return json_({ error: 'op' });
    }
    const last = {};
    const rec = sheet_().getDataRange().getValues().slice(1);
    for (const r of rec) { const c = String(r[1] || '').toUpperCase(); if (!c) continue; const at = r[0] instanceof Date ? r[0].getTime() : 0; if (!last[c] || at >= last[c].at) last[c] = { at: at, name: String(r[2] || '') }; }
    const known = {};
    const students = A.map(r => { const c = String(r[0]).trim().toUpperCase(); known[c] = true; return { code: c, name: String(r[1] || ''), teachers: split(r[2]), pw: String(r[3] || ''), last: last[c] ? last[c].at : 0 }; });
    const unknown = Object.keys(last).filter(c => !known[c]).map(c => ({ code: c, name: last[c].name, last: last[c].at }));
    return json_({ teacher: t.name, admin: true,
      teachers: T.map(r => ({ key: String(r[0]), name: String(r[1]), admin: isAdm(r[2]) })),
      students: students, unknown: unknown });
  } finally {
    lock.releaseLock();
  }
}


/* 生徒のログイン（生徒ID＋パスワード） */
function studentLogin_(code, pw) {
  code = code.trim().toUpperCase(); pw = pw.trim();
  if (!code || !pw) return { ok: false, reason: 'ng' };
  const cache = CacheService.getScriptCache(), ck = 'fail_' + code, fails = Number(cache.get(ck) || 0);
  if (fails >= 10) return { ok: false, reason: 'wait' };
  const ash = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ASHEET);
  const rows = ash ? ash.getDataRange().getValues().slice(1) : [];
  const r = rows.find(x => String(x[0]).trim().toUpperCase() === code);
  if (r && String(r[3] || '').trim() && String(r[3]).trim() === pw) { cache.remove(ck); return { ok: true, code: code, name: String(r[1] || '') }; }
  cache.put(ck, String(fails + 1), 600);
  return { ok: false, reason: 'ng' };
}

/* 登録されている生徒ID（だれも登録されていなければ null＝すべて受け付ける） */
function registered_() {
  const ash = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(ASHEET);
  if (!ash || ash.getLastRow() < 2) return null;
  const o = {};
  ash.getDataRange().getValues().slice(1).forEach(r => { const c = String(r[0] || '').trim().toUpperCase(); if (c) o[c] = true; });
  return o;
}

function tSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(TSHEET);
  if (!sh) { sh = ss.insertSheet(TSHEET); sh.appendRow(THEAD); sh.setFrozenRows(1); sh.getRange(1, 1, 1, THEAD.length).setFontWeight('bold').setBackground('#D3E8F3'); sh.setColumnWidths(1, 3, 220); }
  return sh;
}
function aSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(ASHEET);
  if (!sh) { sh = ss.insertSheet(ASHEET); sh.appendRow(AHEAD); sh.setFrozenRows(1); sh.getRange(1, 1, 1, AHEAD.length).setFontWeight('bold').setBackground('#D3E8F3'); sh.setColumnWidths(1, 4, 200); }
  else if (sh.getRange(1, 4).getValue() !== AHEAD[3]) sh.getRange(1, 4).setValue(AHEAD[3]).setFontWeight('bold').setBackground('#D3E8F3');
  return sh;
}

/* 「先生」シートから、キーに合う先生をさがし、担当の生徒をまとめる */
function teacher_(key) {
  key = key.trim();
  if (!key) return null;
  const ss = SpreadsheetApp.getActiveSpreadsheet(), sh = ss.getSheetByName(TSHEET);
  if (!sh) return null;
  const me = sh.getDataRange().getValues().slice(1).find(r => String(r[0]).trim() && String(r[0]).trim() === key);
  if (!me) return null;
  const name = String(me[1] || '').trim(), admin = /[○〇◯oO1]/.test(String(me[2] || ''));
  const codes = {};
  const ash = ss.getSheetByName(ASHEET);
  if (ash && name) {
    for (const r of ash.getDataRange().getValues().slice(1)) {
      const code = String(r[0] || '').trim().toUpperCase();
      const ts = String(r[2] || '').split(/[\s,、，・\/]+/).map(x => x.trim()).filter(Boolean);
      if (code && ts.indexOf(name) >= 0) codes[code] = true;
    }
  }
  return { name: name, admin: admin, codes: codes };
}

/* 見られる生徒かどうか */
function canSee_(t, code) { return t.admin || !!t.codes[code]; }

/* 最初に1回だけ実行：シートを作り、管理者のキーを決めます（実行ログにキーが出ます） */
function setup() {
  sheet_(); aSheet_();
  const sh = tSheet_();
  if (sh.getLastRow() < 2) {
    const key = 'kanri-' + Utilities.getUuid().slice(0, 8);
    sh.appendRow([key, '管理者', '○']);
    Logger.log('管理者のキー：' + key + '　（海月管理にログインするときに使います。「先生」シートでも確認できます）');
  } else {
    Logger.log('「先生」シートはもうあります。管理者のキーは「先生」シートで確認してください。');
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* 動作確認用：エディタで実行すると、テストの記録が1行入ります */
function test() {
  doPost({ postData: { contents: JSON.stringify({ items: [{ code: 'A999', name: 'テスト', subject: '数学', unit: '数1 正の数・負の数', lesson: '1-1', title: 'テスト', score: 4, total: 5, sec: 120, at: new Date().toISOString() }] }) } });
}
