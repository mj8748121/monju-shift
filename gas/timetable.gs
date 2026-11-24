// 文殊ダッシュボード連携：集団授業の時間割シート → ダッシュボード
// 10分ごとに今週・来週の時間割シート（シート名＝その週の月曜日「11月23日」など）を読み、
// ダッシュボード（Firebase）に入れておきます。端末のブラウザから直接シートを読めない場合の対策です。
const TT_SS_ID = '13EQ_hRjnpaaDBtxd4L9E5OlUzbAcUFiXqcalVdUIJGU';

function syncTimetable() {
  const ss = SpreadsheetApp.openById(TT_SS_ID);
  const sheets = ss.getSheets();
  const token = ScriptApp.getOAuthToken();
  const today = new Date(Utilities.formatDate(new Date(), 'Asia/Tokyo', "yyyy-MM-dd'T'00:00:00"));
  const mon = new Date(today); mon.setDate(today.getDate() - ((today.getDay() + 6) % 7));
  const out = {};
  [0, 7, -7].forEach(function (off) {
    const d = new Date(mon); d.setDate(mon.getDate() + off);
    const base = (d.getMonth() + 1) + '月' + d.getDate() + '日';
    const names = [base, base + 'から', base + 'の週', '時間割（' + base + 'の週）'];
    const sh = sheets.filter(function (s) { return names.indexOf(s.getName().trim()) >= 0; })[0];
    const key = Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd');
    out[key] = sh ? { name: sh.getName(), rows: sh.getDataRange().getDisplayValues(), at: Date.now() } : null;
  });
  Object.keys(out).forEach(function (k) {
    const res = UrlFetchApp.fetch(DB_URL + '/monju_dash/timetable/' + k + '.json?access_token=' + token,
      { method: 'put', contentType: 'application/json', payload: JSON.stringify(out[k]), muteHttpExceptions: true });
    if (res.getResponseCode() !== 200) console.error(k + ' ' + res.getResponseCode() + ' ' + res.getContentText());
  });
  console.log(Object.keys(out).map(function (k) { return k + ':' + (out[k] ? out[k].name : 'なし'); }).join(' / '));
}

// 最初に1回だけ実行：10分ごとの自動実行を設定（ほかの自動実行には触れません）
function setupTimetable() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'syncTimetable') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('syncTimetable').timeBased().everyMinutes(10).create();
  syncTimetable();
}
