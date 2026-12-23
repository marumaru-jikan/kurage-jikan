/**
 * 海月時間　先生用スプレッドシート（Google Apps Script）
 *
 * ・生徒のアプリから届いた記録を「記録」シートに1行ずつ追加します（doPost）
 * ・先生用ページ（teacher.html）から、先生キーを付けて記録を読み出します（doGet）
 *
 * だれがどの生徒を見られるかは「先生」シートで決めます（最初に setup を実行すると作られます）。
 *   A列 先生キー　　　：先生用ページで入れる合言葉（先生ごとにちがうものを）
 *   B列 先生の名前　　：先生用ページに表示されます
 *   C列 見られる生徒　：学校の記号（例 A）か生徒番号（例 A101）を、スペースかカンマで区切って並べる。* はすべて
 *   D列 見られない生徒：C列のうち、見せたくない生徒番号（例 B205）
 *   例）A先生 → C列「A101 B205」　　D先生 → C列「B」、D列「B205」
 */
const SHEET = '記録';
const TSHEET = '先生';
const THEAD = ['先生キー', '先生の名前', '見られる生徒（学校の記号・生徒番号）', '見られない生徒（生徒番号）'];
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
    const rows = items.map(it => {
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

/* 先生用ページに記録を返す（先生キーで、見られる生徒をしぼる） */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const t = teacher_(String(p.key || ''));
  if (!t) return json_({ error: 'key' });
  const values = sheet_().getDataRange().getValues();
  values.shift();
  const rows = values
    .filter(r => r[1] && canSee_(t, String(r[1]).toUpperCase()))
    .map(r => ({
      at: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      code: r[1], name: r[2], school: r[3], subject: r[4], unit: r[5], lesson: r[6], title: r[7],
      kind: r[8], score: r[9], total: r[10], pct: r[11], sec: r[12]
    }));
  return json_({ rows: rows, teacher: t.name });
}

/* 「先生」シートから、キーに合う先生をさがす */
function teacher_(key) {
  key = key.trim();
  if (!key) return null;
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(TSHEET);
  if (!sh) return null;
  const list = sh.getDataRange().getValues().slice(1);
  for (const r of list) {
    if (String(r[0]).trim() && String(r[0]).trim() === key) {
      return { name: String(r[1] || ''), allow: tokens_(r[2]), deny: tokens_(r[3]) };
    }
  }
  return null;
}
function tokens_(v) { return String(v || '').toUpperCase().split(/[\s,、，・\/]+/).filter(Boolean); }

/* 見られる生徒かどうか（学校の記号＝生徒番号の1文字目、または生徒番号そのもの） */
function canSee_(t, code) {
  if (t.deny.indexOf(code) >= 0) return false;
  return t.allow.some(a => a === '*' || a === code || (a.length === 1 && code.charAt(0) === a));
}

/* 最初に1回だけ実行：「記録」「先生」シートを作ります */
function setup() {
  sheet_();
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss.getSheetByName(TSHEET)) {
    const sh = ss.insertSheet(TSHEET);
    sh.appendRow(THEAD);
    sh.appendRow(['（ここに管理者のキー）', '管理者', '*', '']);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, THEAD.length).setFontWeight('bold').setBackground('#D3E8F3');
    sh.setColumnWidths(1, 4, 220);
  }
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* 動作確認用：エディタで実行すると、テストの記録が1行入ります */
function test() {
  doPost({ postData: { contents: JSON.stringify({ items: [{ code: 'A999', name: 'テスト', subject: '数学', unit: '数1 正の数・負の数', lesson: '1-1', title: 'テスト', score: 4, total: 5, sec: 120, at: new Date().toISOString() }] }) } });
}
