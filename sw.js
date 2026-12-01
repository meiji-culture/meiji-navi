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
//
// v7（2026-12-01）: 「現在の成績」リンクをトーナメント表にも広げた。
//   standings にURL、standingsLabel に「星取表」「トーナメント表」などの種別を返す。
//   バレーボール全カレの連盟公式「試合結果」ページ（トーナメント表・日別結果）を追加。
//
// v6（2026-12-01）: リーグ戦の「現在の成績（星取表）」リンクを standings として追加。
//   団体名＋イベント名のキーワードでリーグを判定し、連盟の星取表URLを返す。
//   アプリの「見どころ」の近くに「現在の成績（星取表）を見る」ボタンが出る。
//   星取表のURLはシーズンごとに変わるものが多いので、シーズンが始まる前に
//   下の対応表（naviStandings_）のURLを確認・差し替えること。
//
// v5（2026-11-30、ウェブアプリの新バージョンとしてデプロイ済み・動作検証済み）: 明大スポーツ新聞部（meisupo.net）の部別ページへのリンクを meisupo として追加。
//   団体名（＋イベント名）から部を判定し、体育会の部がある場合だけURLを返す。
//   アプリの「見どころ」画面に「明大スポーツ新聞部の記事を読む」ボタンが出る。
//   文化系など明スポに対応ページがない団体は空欄（ボタンは出ない）。
//
// v4（2026-11-30、ウェブアプリのバージョン8としてデプロイ済み・内容検証済み）: 「中止」判定を、予定一覧の数式が参照しているフォーム行ベースに変更。
//   naviDiagnose の結果、予定一覧の135行目に参照先のない #REF! 行が1行あり、
//   136行目以降は「一覧の行番号＝フォームの行番号」が1行ずれていることが判明。
//   行番号の同一視では、一覧136行（OTA JAZZ・フォーム135行）が誤って除外され、
//   一覧137行（中止済みのテスト行・フォーム136行）が配信され続けていた。
//   数式から参照先のフォーム行を取り出して判定し、取れない行は従来どおり同一視する。
//
// v3（2026-11-30、ウェブアプリのバージョン7としてデプロイ済み）: 「変更行」への対応として重複整理を追加。
//   予定の変更は、フォームの回答 1 の末尾に新しい行を追記する方式のため、
//   予定一覧には旧行と新行が並ぶ。カレンダー同期側は新しい行を残すので、
//   フィード側も「開催日＋団体名＋イベント名」が同じ行は、
//   予定一覧で一番後ろにある行（＝新しい行）だけを配信する。
//   並び順の都合で、重複整理は「中止」判定より先に行う
//   （新しい行が残ったうえで、その行が中止なら予定ごと配信しない）。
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
  var formulas = sh.getDataRange().getFormulas();

  // まず全行を読み取り用に整える（行番号も保持する）
  var rows = [];
  for (var i = 1; i < values.length; i++) { // 1行目は見出しとして飛ばす
    var r = values[i];
    var startDate = r[0];
    if (!startDate) continue; // 日付のない行は対象外
    if (typeof startDate === 'string' && startDate.charAt(0) === '#') continue; // #REF! 等の数式エラー行は対象外

    var dParts = String(r[3] || '').split('/');
    var eParts = String(r[4] || '').split('/');

    // 「中止」判定に使うフォーム行：数式が参照している行を優先し、取れなければ一覧の行番号と同一視
    var fRow = i + 1;
    var fText = (formulas[i] || []).join(' ');
    var fMatch = fText.match(/フォームの回答 1'?!?\$?[A-Z]+\$?(\d+)/);
    if (fMatch) fRow = parseInt(fMatch[1], 10);

    rows.push({
      rowNum: fRow, // 中止判定に使うフォームの回答 1 の行番号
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

  // 重複整理：開催日＋団体名＋イベント名が同じ行は、最後の行だけを残す（変更行対応）
  var lastIndexByKey = {};
  for (var k = 0; k < rows.length; k++) {
    lastIndexByKey[rows[k].startDate + '|' + rows[k].team + '|' + rows[k].title] = k;
  }

  var events = [];
  for (var m = 0; m < rows.length; m++) {
    var row = rows[m];
    if (lastIndexByKey[row.startDate + '|' + row.team + '|' + row.title] !== m) continue; // 旧行は配信しない
    if (cancelledRows[row.rowNum]) continue; // 中止行は配信しない（rowNum は数式から引いたフォーム行）
    events.push({
      startDate: row.startDate,
      startTime: row.startTime,
      endDate: row.endDate,
      team: row.team,
      title: row.title,
      venue: row.venue,
      address: row.address,
      extra: row.extra,
      meisupo: naviMeisupo_(row.team, row.title),
      standings: naviStandings_(row.team, row.title).url,
      standingsLabel: naviStandings_(row.team, row.title).label
    });
  }

  // 日付順に並べる
  events.sort(function (a, b) { return (a.startDate + a.startTime) < (b.startDate + b.startTime) ? -1 : 1; });

  return { updated: new Date().toISOString(), events: events };
}

// 「現在の成績」ページ（星取表・トーナメント表など）のURLを引く。
// [部のキーワード, 大会名のキーワード, URL, ボタンの種別名] の順に判定。
// URLは大会・シーズンごとに変わることがあるため、追加・差し替えは公式ページで確認してから。
function naviStandings_(team, title) {
  var s = String(team || '') + ' ' + String(title || '');
  var rules = [
    // 関東大学ラグビー対抗戦Aグループ（2026年度。シート番号は年度ごとに変わる）
    ['ラグビー', '対抗戦', 'https://www.rugby.or.jp/univ/sheet/2904/', '星取表'],
    // 全日本バレーボール大学選手権（全カレ）の連盟公式・試合結果ページ（2026年度）
    ['バレーボール', '全日本バレーボール大学選手権', 'https://volleyball-u.jp/ajuic/2026/11/29/18982/', 'トーナメント表']
  ];
  for (var i = 0; i < rules.length; i++) {
    if (s.indexOf(rules[i][0]) >= 0 && s.indexOf(rules[i][1]) >= 0) {
      return { url: rules[i][2], label: rules[i][3] };
    }
  }
  return { url: '', label: '' };
}

// 明大スポーツ新聞部の部別ページ（https://meisupo.net/club/<番号>/）を引く。
// 団体名＋イベント名の中のキーワードで判定する。具体的なものから順に見ること。
function naviMeisupo_(team, title) {
  if (String(team || '').indexOf('体育会') < 0) return ''; // 明スポが扱うのは体育会の部のみ（公認団体は対象外）
  var s = String(team || '') + ' ' + String(title || '');
  var joshi = s.indexOf('女子') >= 0;
  var rules = [
    ['少林寺拳法', 50], ['アイスホッケー', 26], ['フィギュア', 27], ['スピード', 25],
    ['競泳', 15], ['水球', 16],
    ['準硬式野球', 37], ['硬式野球', 14], ['硬式庭球', 11], ['ソフトテニス', 43],
    ['アメリカンフットボール', 36], ['アメフト', 36],
    ['バレーボール', 33], ['バスケットボール', joshi ? 30 : 28], ['ラクロス', joshi ? 56 : 55],
    ['サッカー', 19], ['ラグビー', 20], ['ハンドボール', 40], ['ホッケー', 21],
    ['バドミントン', 44], ['ウエイトリフティング', 46], ['ボードセーリング', 54],
    ['ワンダーフォーゲル', 45], ['ローバースカウト', 51],
    ['競走', 12], ['柔道', 8], ['剣道', 9], ['相撲', 10], ['弓道', 13], ['馬術', 17],
    ['射撃', 18], ['山岳', 22], ['ボクシング', 23], ['スキー', 24], ['端艇', 7],
    ['自動車', 31], ['航空', 32], ['卓球', 34], ['レスリング', 35], ['体操', 38],
    ['空手', 39], ['フェンシング', 41], ['ヨット', 42], ['ゴルフ', 47], ['拳法', 48],
    ['合気道', 49], ['アーチェリー', 52], ['自転車', 53], ['応援団', 58]
  ];
  for (var i = 0; i < rules.length; i++) {
    if (s.indexOf(rules[i][0]) >= 0) return 'https://meisupo.net/club/' + rules[i][1] + '/';
  }
  return '';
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
