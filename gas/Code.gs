/**
 * 海月時間　先生用スプレッドシート（Google Apps Script）
 *
 * ・生徒のアプリから届いた記録を「記録」シートに1行ずつ追加します（doPost）
 * ・先生用ページ（teacher.html）から、先生キーを付けて記録を読み出します（doGet）
 *
 * 先生キーは「プロジェクトの設定」→「スクリプト プロパティ」に
 *   プロパティ名：TEACHER_KEYS
 *   値　　　　　：キー:学校の記号 をカンマ区切りで（* はすべての学校。2校以上は記号を続けて書く）
 *   例　　　　　：nagi-admin:*, toyosaka2027:A, minami-chu:BC
 * のように登録します。
 */
const SHEET = '記録';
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

/* 先生用ページに記録を返す（先生キーで、見られる学校をしぼる） */
function doGet(e) {
  const p = (e && e.parameter) || {};
  const allow = allowedSchools_(String(p.key || ''));
  if (!allow) return json_({ error: 'key' });
  const values = sheet_().getDataRange().getValues();
  values.shift();
  const rows = values
    .filter(r => r[1] && (allow === '*' || allow.indexOf(String(r[3])) >= 0))
    .map(r => ({
      at: r[0] instanceof Date ? r[0].toISOString() : String(r[0]),
      code: r[1], name: r[2], school: r[3], subject: r[4], unit: r[5], lesson: r[6], title: r[7],
      kind: r[8], score: r[9], total: r[10], pct: r[11], sec: r[12]
    }));
  return json_({ rows: rows, schools: allow });
}

function allowedSchools_(key) {
  if (!key) return null;
  const conf = PropertiesService.getScriptProperties().getProperty('TEACHER_KEYS') || '';
  for (const pair of conf.split(',')) {
    const i = pair.indexOf(':');
    if (i < 0) continue;
    const k = pair.slice(0, i).trim(), v = pair.slice(i + 1).trim().toUpperCase();
    if (k && k === key) return v === '*' ? '*' : v.replace(/[^A-Z]/g, '').split('');
  }
  return null;
}

function json_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

/* 動作確認用：エディタで実行すると、テストの記録が1行入ります */
function test() {
  doPost({ postData: { contents: JSON.stringify({ items: [{ code: 'A999', name: 'テスト', subject: '数学', unit: '数1 正の数・負の数', lesson: '1-1', title: 'テスト', score: 4, total: 5, sec: 120, at: new Date().toISOString() }] }) } });
}
