/**
 * @OnlyCurrentDoc
 * 上の1行は、承認のときに、このスプレッドシートだけを扱う権限を求めるための印。
 *
 * .Pro 2ヶ月コース 14章　Googleスプレッドシートを扱うAPI（配布用のGASのプログラム）
 *
 * 受講生の方へ
 *   このファイルは読まなくてかまいません。書き換えもしません。
 *   中身を全部コピーして、スプレッドシートの「拡張機能」から開いた
 *   Apps Script の画面に貼り付け、ウェブアプリとして公開して使います。
 *
 * Botのコードを書く生成AIへ（このAPIの使い方）
 *   このAPIは、このスクリプトが付いているスプレッドシートを読み書きします。
 *   各シート（表）の1行目を見出しとして扱います。
 *
 *   表の一覧
 *     GET  {GAS_URL}
 *     -> {"ok": true, "sheets": ["顧客", "商談記録"]}
 *
 *   表を読む
 *     GET  {GAS_URL}?sheet=表の名前
 *     -> {"ok": true, "sheet": "表の名前",
 *         "header": ["列名", ...],
 *         "rows": [{"列名": "値", ...}, ...]}
 *     値はすべて文字列で、セルに表示されている形のまま返します。
 *     日付も表示の形の文字列で、表の書式によって「2027-01-07」にも「2027/01/07」にもなります。
 *     どちらの形でも読めるように書いてください。
 *     全部の列が空の行と、見出しが空の列は含みません。表が空のときは header も rows も空です。
 *
 *   1行書き足す
 *     POST {GAS_URL}
 *     本文（JSON）: {"sheet": "表の名前", "row": ["値", ...]}
 *       row は1行目の見出しと同じ並びの配列。見出しより短いときは残りの列を空にします。
 *       見出しより長いときは受け付けません。
 *       {"列名": "値"} の形のオブジェクトも受け付けます（見出しにない列名は受け付けません）。
 *       値は文字列か数か真偽値（true / false）で送ります。全部の値が空の行は受け付けません。
 *     -> {"ok": true, "sheet": "表の名前", "row": ["書き足した値", ...]}
 *     値は、スプレッドシートに手で入力したときと同じように読まれます
 *     （「2027-01-07」は日付、「1200」は数になります）。
 *     「=」「+」「-」「@」で始まる値は、数式として動かないように先頭に「'」を付けて
 *     文字として書きます（「-500」のような数だけの値は数のまま書きます）。
 *
 *   失敗したとき
 *     -> {"ok": false, "error": "理由"}
 *     HTTPの状態コードは失敗のときも200です。ok を見て判断してください。
 *
 *   呼ぶ側の注意
 *     応答はいったん script.googleusercontent.com へリダイレクト（302）されます。
 *     リダイレクトを追う設定で呼んでください。POST の 302 は GET で追います
 *     （Python の標準ライブラリ urllib.request は初めからそう動きます）。
 *     公開の設定が違うときなどは、JSON ではなく HTML のページが返ります。
 *     JSON として読めない回答は失敗として扱ってください。
 *     回答には数秒かかることがあります。待つ時間の上限を決めて呼んでください。
 *     パラメータ名 c と sid は Google の予約語なので使いません。
 *
 *   安全について
 *     公開のアドレスを知っている人は誰でも表を読み書きできます。
 *     アドレスは APIキーと同じ扱いにし、環境変数 GAS_URL にだけ置いてください。
 *     このAPIは行を消したり書き換えたりしません。できるのは読むことと、末尾に1行足すことだけです。
 */

/** 表を読む。sheet を付けないときは表の一覧を返す。 */
function doGet(e) {
  try {
    var name = e && e.parameter && e.parameter.sheet ? String(e.parameter.sheet) : '';
    var book = SpreadsheetApp.getActiveSpreadsheet();

    if (!name) {
      return reply_({ ok: true, sheets: sheetNames_(book) });
    }

    var sheet = book.getSheetByName(name);
    if (!sheet) {
      return reply_({ ok: false, error: noSheet_(name, book) });
    }

    // 何も書かれていない表でも getDataRange は1つのセルを返すので、先に空かどうかを見る
    if (sheet.getLastRow() === 0 || sheet.getLastColumn() === 0) {
      return reply_({ ok: true, sheet: name, header: [], rows: [] });
    }

    var values = sheet.getDataRange().getDisplayValues();
    var header = values[0].map(function (h) { return String(h).trim(); });
    var rows = [];
    for (var i = 1; i < values.length; i++) {
      var line = values[i];
      var empty = line.every(function (v) { return String(v).trim() === ''; });
      if (empty) continue;
      var row = {};
      for (var j = 0; j < header.length; j++) {
        if (header[j] === '') continue;
        row[header[j]] = line[j];
      }
      rows.push(row);
    }
    return reply_({ ok: true, sheet: name, header: header, rows: rows });
  } catch (err) {
    return reply_({ ok: false, error: '表を読めませんでした: ' + err });
  }
}

/** 表の末尾に1行書き足す。 */
function doPost(e) {
  var lock = null;
  try {
    if (!e || !e.postData || !e.postData.contents) {
      return reply_({ ok: false, error: '本文が空です。{"sheet": "表の名前", "row": [...]} を送ってください。' });
    }

    var body;
    try {
      body = JSON.parse(e.postData.contents);
    } catch (parseError) {
      return reply_({ ok: false, error: '本文をJSONとして読めませんでした。' });
    }
    if (!body || typeof body !== 'object' || Array.isArray(body)) {
      return reply_({ ok: false, error: '本文は {"sheet": "表の名前", "row": [...]} の形で送ってください。' });
    }

    if (typeof body.sheet !== 'string' || body.sheet === '') {
      return reply_({ ok: false, error: 'sheet（表の名前）がありません。' });
    }
    var name = body.sheet;
    var book = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = book.getSheetByName(name);
    if (!sheet) {
      return reply_({ ok: false, error: noSheet_(name, book) });
    }

    // 同時に2つ届いても行が重ならないように、見出しを読むところから足し終えるまでを1つずつ行う
    lock = LockService.getScriptLock();
    if (!lock.tryLock(10000)) {
      lock = null;
      return reply_({ ok: false, error: 'ほかの書き足しと重なりました。少し待ってから送り直してください。' });
    }

    var lastColumn = sheet.getLastColumn();
    if (sheet.getLastRow() === 0 || lastColumn === 0) {
      return reply_({ ok: false, error: '「' + name + '」の1行目に見出しがありません。' });
    }
    var header = sheet.getRange(1, 1, 1, lastColumn).getDisplayValues()[0]
      .map(function (h) { return String(h).trim(); });

    var row = toRow_(body.row, header);
    if (row.error) {
      return reply_({ ok: false, error: row.error });
    }

    sheet.appendRow(row.values);
    SpreadsheetApp.flush();
    keepAsText_(sheet, row.values);
    return reply_({ ok: true, sheet: name, row: row.values });
  } catch (err) {
    return reply_({ ok: false, error: '書き足せませんでした: ' + err });
  } finally {
    if (lock) {
      try { lock.releaseLock(); } catch (releaseError) { /* 返せなくても、実行が終われば自動で外れる */ }
    }
  }
}

/** 送られた row を、見出しの並びの配列にそろえる。 */
function toRow_(input, header) {
  var values = [];
  var i;
  var cell;

  if (Array.isArray(input)) {
    if (input.length > header.length) {
      return { error: 'row の数（' + input.length + '）が見出しの数（' + header.length + '）より多いです。' };
    }
    for (i = 0; i < header.length; i++) {
      cell = toCell_(i < input.length ? input[i] : '');
      if (cell.error) return { error: cell.error };
      values.push(cell.value);
    }
  } else if (input && typeof input === 'object') {
    var keys = Object.keys(input);
    for (i = 0; i < keys.length; i++) {
      if (keys[i] === '' || header.indexOf(keys[i]) === -1) {
        return { error: '「' + keys[i] + '」という見出しの列がありません。' };
      }
    }
    for (i = 0; i < header.length; i++) {
      var has = header[i] !== '' && Object.prototype.hasOwnProperty.call(input, header[i]);
      cell = toCell_(has ? input[header[i]] : '');
      if (cell.error) return { error: cell.error };
      values.push(cell.value);
    }
  } else {
    return { error: 'row は配列（[...]）か、列名と値の組（{...}）で送ってください。' };
  }

  var allEmpty = values.every(function (v) { return String(v).trim() === ''; });
  if (allEmpty) {
    return { error: 'row の値がすべて空です。' };
  }
  return { values: values };
}

/** 1つのセルに入れる値を整える。数式として動く書き方を止める。 */
function toCell_(value) {
  if (value === null || value === undefined) return { value: '' };
  if (typeof value === 'number' || typeof value === 'boolean') return { value: value };
  if (typeof value !== 'string') {
    return { error: 'row の値は文字列か数で送ってください。' };
  }
  var head = value.replace(/^\s+/, '').charAt(0);
  var plainNumber = /^\s*[+-]?\d+(\.\d+)?\s*$/.test(value);
  if (head === '=' || head === '@' || ((head === '+' || head === '-') && !plainNumber)) {
    return { value: "'" + value };
  }
  return { value: value };
}

/**
 * 足した行に数式が残っていないかを確かめる。残っていたら、そのセルを文字に書き直す。
 * toCell_ で止めているが、スプレッドシートの側の読み方が変わったときの備え。
 */
function keepAsText_(sheet, values) {
  var rowNumber = sheet.getLastRow();
  var formulas = sheet.getRange(rowNumber, 1, 1, values.length).getFormulas()[0];
  for (var j = 0; j < formulas.length; j++) {
    if (formulas[j] === '') continue;
    var text = String(values[j]);
    if (text.charAt(0) === "'") text = text.substring(1);
    sheet.getRange(rowNumber, j + 1).setNumberFormat('@').setValue(text);
    // ロックを返す前に、書き直しを確定させる
    SpreadsheetApp.flush();
  }
}

function sheetNames_(book) {
  return book.getSheets().map(function (s) { return s.getName(); });
}

function noSheet_(name, book) {
  return '「' + name + '」という名前の表（シート）がありません。今ある表: ' + sheetNames_(book).join('、');
}

/** JSON で返す。 */
function reply_(obj) {
  return ContentService
    .createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}
