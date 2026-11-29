// ============================================================
// めいじ応援ナビ連携.gs
// 「カレンダー登録」スプレッドシートの「予定一覧」シートを読み、
// 応援ナビ（PWA）が使えるJSON形式で返すための小さな追加コードです。
// 既存の CreateSchedule には一切触りません。
//
// 予定一覧の列（確認済みの構成）:
//   A: 開催日（開始日）  B: 開始時刻  C: 開催日（終了日）
//   D: 団体名/イベント名（/で結合）  E: 会場名/会場住所（/で結合）
//   F: （予備：そのまま extra として返す）
//
// v2（2026-11-28、ウェブアプリのバージョン5としてデプロイ済み）: 「中止」行の除外に対応。
//   「フォームの回答 1」の備考（L列）が「中止」で始まる行は、
//   予定一覧の同じ行番号の行を配信対象から外す。
//   （「中止」はカレンダー同期だけに効く仕組みだったため、
//     フィード側でも同じ判定を持つようにした。）
//   あわせて、会場・住所が #N/A 等のエラー文字列の場合は空欄にする。
// ============================================================

function doGet(e) {
  var out = naviBuildEvents_();
  return ContentService
    .createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

// テスト用：Apps Scriptのエディタからこの関数を実行すると、
// 実行ログに件数と先頭3件のJSONが出ます（デプロイ前に確認するため）。
function naviTest() {
  var out = naviBuildEvents_();
  Logger.log('件数: ' + out.events.length);
  Logger.log(JSON.stringify(out.events.slice(0, 3), null, 2));
}

function naviBuildEvents_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName('予定一覧');
  if (!sh) return { updated: new Date().toISOString(), events: [], error: '予定一覧シートが見つかりません' };

  // 「フォームの回答 1」の備考（L列）が「中止」で始まる行番号の集合を作る
  var cancelledRows = {};
  var form = ss.getSheetByName('フォームの回答 1');
  if (form) {
    var lastRow = form.getLastRow();
    if (lastRow >= 2) {
      var remarks = form.getRange(2, 12, lastRow - 1, 1).getValues(); // L列
      for (var j = 0; j < remarks.length; j++) {
        var note = String(remarks[j][0] || '').trim();
        if (note.indexOf('中止') === 0) cancelledRows[j + 2] = true; // シートの行番号
      }
    }
  }

  var tz = Session.getScriptTimeZone() || 'Asia/Tokyo';
  var values = sh.getDataRange().getValues();
  var events = [];

  for (var i = 1; i < values.length; i++) { // 1行目は見出しとして飛ばす
    if (cancelledRows[i + 1]) continue; // 中止行は配信しない（予定一覧とフォームは行番号が対応）
    var r = values[i];
    var startDate = r[0];
    if (!startDate) continue; // 日付のない行は対象外
    if (typeof startDate === 'string' && startDate.charAt(0) === '#') continue; // #REF! 等の数式エラー行は対象外

    var dParts = String(r[3] || '').split('/');
    var eParts = String(r[4] || '').split('/');

    events.push({
      startDate: (startDate instanceof Date) ? Utilities.formatDate(startDate, tz, 'yyyy-MM-dd') : String(startDate),
      startTime: naviFmtTime_(r[1], tz),
      endDate: (r[2] instanceof Date) ? Utilities.formatDate(r[2], tz, 'yyyy-MM-dd') : String(r[2] || ''),
      team: (dParts[0] || '').trim(),
      title: dParts.slice(1).join('/').trim(),
      venue: naviCleanCell_((eParts[0] || '').trim()),
      address: naviCleanCell_(eParts.slice(1).join('/').trim()),
      extra: String(r[5] || '')
    });
  }

  // 日付順に並べる
  events.sort(function (a, b) { return (a.startDate + a.startTime) < (b.startDate + b.startTime) ? -1 : 1; });

  return { updated: new Date().toISOString(), events: events };
}

// #N/A や #REF! などのエラー文字列は表示に使えないので空欄にする
function naviCleanCell_(s) {
  if (!s) return '';
  if (s.charAt(0) === '#') return '';
  return s;
}

function naviFmtTime_(v, tz) {
  if (!v) return '';
  if (v instanceof Date) return Utilities.formatDate(v, tz, 'HH:mm');
  return String(v);
}

/**
 * 診断用（2026-11-28）: 予定一覧の各行が、フォームの回答 1 の何行目を参照しているかをログに出す。
 * 問題が解決したら、この関数と naviDiagnose 範囲の行は削除してよい。
 */
function naviDiagnose() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var list = ss.getSheetByName('予定一覧');
  var form = ss.getSheetByName('フォームの回答 1');
  var last = list.getLastRow();
  var formulas = list.getRange(1, 1, last, 6).getFormulas();
  var values = list.getRange(1, 1, last, 6).getValues();
  var formNotes = form.getRange(1, 12, form.getLastRow(), 1).getValues();
  var out = [];
  var from = 100, to = Math.min(last, 145);
  for (var r = from; r <= to; r++) {
    var f = (formulas[r - 1] || []).join(' ');
    var m = f.match(/フォームの回答 1'?!?\$?[A-Z]+\$?(\d+)/);
    var frow = m ? parseInt(m[1], 10) : null;
    var note = (frow && formNotes[frow - 1]) ? String(formNotes[frow - 1][0] || '') : '';
    var d = values[r - 1][0];
    var dstr = (d instanceof Date) ? Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy-MM-dd') : String(d);
    out.push('一覧' + r + '行 → フォーム' + (frow || '不明') + '行 / ' + dstr + ' / ' +
      String(values[r - 1][3] || '').substring(0, 34) + ' / 備考先頭: ' + note.substring(0, 8));
  }
  Logger.log(out.join('\n'));
}
