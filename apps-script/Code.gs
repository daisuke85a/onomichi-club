/**
 * おのみち部活さがし — Apps Script 側
 *
 * 使い方（README.md にも書いています）
 *  1. スプレッドシートを新規作成 → 拡張機能 → Apps Script
 *  2. このファイルの内容を Code.gs に、index.html を「HTML」ファイルとして追加
 *  3. 一度 setupSheet() を実行（見出しとサンプル行、入力規則が作られます）
 *  4. デプロイ → 新しいデプロイ → 種類「ウェブアプリ」
 *       実行ユーザー: 自分 ／ アクセスできるユーザー: 全員
 *  5. Google サイト → 挿入 → Apps Script → このデプロイを選ぶ
 */

// 掲載データのシート名。変えても動きますが（下の getDataSheet_ を参照）、
// 新しく作るときはこの名前になります
const SHEET_NAME = 'クラブ・イベント一覧';

// シート名が変わっていても、この3つの見出しがあれば掲載データのシートと判断します
const SHEET_KEY_HEADERS = ['公開', '種別', '名称'];

// チェックボックスや入力規則をあらかじめ用意しておく行数
const CHECKBOX_ROWS = 500;

const HEADERS = [
  '公開', '種別', '名称',
  '種目', '活動のレベル', '部員数', '部員メンバー構成',
  '地域', '活動場所', '活動日時', '料金(会費)', '備考(準備物・必要経費・保険費用等)',
  '体験入会', '体験期間・回数', '体験入会料', '体験時の持ち物',
  '中学生へのメッセージ', '連絡先', 'URL', '問い合わせ先',
];

const CONTACT_COL = '問い合わせ先';

// 地域のプルダウンの選択肢。実際に使う地名に合わせて増減してください
const AREAS = ['旧尾道', '向島', '因島', '生口島', '御調'];

// しぼりこみに使うチェックボックス列。TRUE なら該当
const FLAG_COLS = ['体験入会'];

// 無くても動く列。見張り（Health.gs）はこれらが欠けていても異常としません。
// 必須は「公開」「種別」「名称」だけで、他は空でも掲載できます
const OPTIONAL_COLS = HEADERS.filter(h => SHEET_KEY_HEADERS.indexOf(h) === -1);

function doGet() {
  return HtmlService.createHtmlOutputFromFile('index')
    .setTitle('おのみち部活さがし')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/**
 * 掲載データのシートを返す。
 *
 * 名前で見つからないときは、1行目の見出しで見分ける。
 * 「1枚目のシート」を当てにすると、「引き継ぎ」など別のシートを
 * 読んでしまうため、当て推量はせず、見つからなければ止める。
 */
function getDataSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();

  const byName = ss.getSheetByName(SHEET_NAME);
  if (byName) return byName;

  const found = ss.getSheets().filter(sh => {
    const lastCol = sh.getLastColumn();
    if (lastCol < SHEET_KEY_HEADERS.length) return false;
    const headers = sh.getRange(1, 1, 1, lastCol).getDisplayValues()[0].map(h => String(h).trim());
    return SHEET_KEY_HEADERS.every(h => headers.indexOf(h) !== -1);
  });

  if (found.length === 1) return found[0];
  if (found.length > 1) {
    throw new Error('掲載データらしいシートが' + found.length + '枚あります（'
      + found.map(sh => sh.getName()).join('、') + '）。1枚だけにしてください。');
  }
  throw new Error('掲載データのシートが見つかりません。1行目に「'
    + SHEET_KEY_HEADERS.join('」「') + '」の見出しがあるシートを用意してください。');
}

/** シートを読み、1行を1オブジェクトにして返す（内部用。問い合わせ先メールを含むので外に出さない） */
function readSheet_() {
  const sheet = getDataSheet_();

  // getDisplayValues: 日付や金額を、シートに表示されている文字のまま受け取る
  const values = sheet.getDataRange().getDisplayValues();
  const headers = values[0].map(h => String(h).trim());

  return values.slice(1)
    .map((row, i) => {
      const obj = { _row: i + 2 }; // シート上の実際の行番号（1行目は見出し）
      headers.forEach((h, j) => { obj[h] = String(row[j] || '').trim(); });
      return obj;
    })
    // 「名称」が入っている行だけを本物のデータとみなす。
    // チェックボックスを入れた列は空行でも 'FALSE' が入るため、
    // 「どれかの列が空でない」では空行を拾ってしまう
    .filter(obj => String(obj['名称'] || '').trim() !== '')
    .filter(obj => String(obj['公開'] || '').toUpperCase() !== 'FALSE');
}

/**
 * ブラウザ側（index.html）から google.script.run.getClubs() で呼ばれる。
 *
 * 団体の問い合わせ先メールは落とし、問い合わせ可能かどうか（_canContact）
 * だけを渡す。画面側で隠すだけでは開発者ツールから見えてしまうため、
 * ここで落とすことが重要。
 */
function getClubs() {
  // 秘密にすべき列。ブラウザには一切送らない
  const SECRET_COLS = [CONTACT_COL];

  return readSheet_().map(obj => {
    const out = {};
    Object.keys(obj).forEach(k => { if (SECRET_COLS.indexOf(k) === -1) out[k] = obj[k]; });

    // チェックボックスは 'TRUE'/'FALSE' の文字列で返るので、真偽値にして渡す
    out._flags = {};
    FLAG_COLS.forEach(f => {
      out._flags[f] = String(obj[f] || '').toUpperCase() === 'TRUE';
      delete out[f];
    });

    // 問い合わせ先が入っているかどうかだけを渡す。アドレスそのものは渡さない
    // （カードに出すとスパム収集の的になるため。送信は submitContact() がサーバー側で行う）
    out._canContact = isEmail_(obj[CONTACT_COL]);

    return out;
  });
}

// 列を足したときの説明書き（右上に小さな印が付き、マウスを乗せると出ます）
const COLUMN_NOTES = {
  '活動のレベル': '例：初心者歓迎／経験者中心／大会を目指す。カードに出ます。',
  '部員数': '例：15人（男子9・女子6）。',
  '部員メンバー構成': '例：中1 5人／中2 6人／中3 4人。学年や男女の内訳を書いてください。',
  '地域': 'プルダウンから選びます（旧尾道・向島・因島・生口島・御調など）。しぼりこみに使われます。一覧に無い地名は直接入力もできます。',
  '料金(会費)': '例：月3,000円／無料。書いた文字がそのまま出ます。',
  '備考(準備物・必要経費・保険費用等)': 'ユニフォーム代、保険料、遠征費など、会費以外にかかるものを書いてください。',
  '体験入会': '入る前に見学や体験ができるならチェック。イベントは入れなくても「あり」扱いです。しぼりこみに使われます。',
  '体験期間・回数': '例：2回まで無料／1か月。',
  '体験入会料': '例：無料／1回500円。',
  '体験時の持ち物': '例：運動着、体育館シューズ、飲み物。',
  '中学生へのメッセージ': '団体から中学生へのひとこと。「くわしく見る」を開くと出ます。',
  '連絡先': 'サイトに出しても良い連絡先。例：山波公民館（37-8226）。カードに表示されるので、団体の了承を得たものだけを入れてください。個人の携帯番号などは避けてください。',
  '問い合わせ先': 'サイトのフォームから届く問い合わせ・申し込みの送り先メールアドレス。団体の了承を得たものだけを入れてください。空欄なら、その団体のカードにフォームは出ません。画面には表示されません。',
};

const COLUMN_WIDTHS = {
  '名称': 260, '種目': 120, '活動のレベル': 150, '部員数': 120, '部員メンバー構成': 200,
  '地域': 100, '活動場所': 220, '活動日時': 220, '料金(会費)': 140, '備考(準備物・必要経費・保険費用等)': 280,
  '体験入会': 90, '体験期間・回数': 150, '体験入会料': 120, '体験時の持ち物': 200,
  '中学生へのメッセージ': 360, '連絡先': 200, 'URL': 240, '問い合わせ先': 220,
};

/**
 * 既に運用しているシートに、まだ無い列を右端に足す（手動で実行）。
 * HEADERS に項目が増えたら、これを1回実行すれば追いつきます。
 */
function addMissingColumns() {
  const sheet = getDataSheet_();
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0].map(h => String(h).trim());

  const missing = HEADERS.filter(h => headers.indexOf(h) === -1);
  if (!missing.length) {
    throw new Error('足りない列はありません。');
  }

  let col = sheet.getLastColumn();
  missing.forEach(name => {
    col += 1;
    const cell = sheet.getRange(1, col);
    cell.setValue(name).setFontWeight('bold').setBackground('#DFECF2');
    sheet.setColumnWidth(col, COLUMN_WIDTHS[name] || 160);
    if (COLUMN_NOTES[name]) cell.setNote(COLUMN_NOTES[name]);
    if (name === '地域') {
      const n = Math.max(Math.min(sheet.getMaxRows() - 1, CHECKBOX_ROWS), 1);
      sheet.getRange(2, col, n, 1).setDataValidation(
        SpreadsheetApp.newDataValidation().requireValueInList(AREAS, true).setAllowInvalid(true).build());
    }
    if (FLAG_COLS.indexOf(name) !== -1) {
      const n = Math.max(Math.min(sheet.getMaxRows() - 1, CHECKBOX_ROWS), 1);
      sheet.getRange(2, col, n, 1).insertCheckboxes();
    }
  });

  SpreadsheetApp.getActiveSpreadsheet().toast('追加した列：' + missing.join('、'), 'おのみち部活さがし', 8);
}


/** 初回だけ手動で実行：シート・見出し・入力規則・サンプル行を作る */
function setupSheet() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sheet = ss.getSheetByName(SHEET_NAME);
  if (!sheet) sheet = ss.insertSheet(SHEET_NAME);
  if (sheet.getLastRow() > 0) {
    throw new Error('「' + SHEET_NAME + '」にすでにデータがあります。空にしてから実行してください。');
  }

  sheet.getRange(1, 1, 1, HEADERS.length).setValues([HEADERS])
    .setFontWeight('bold').setBackground('#DFECF2');
  sheet.setFrozenRows(1);

  const sample = [
    [true, 'クラブ', '尾道シーサイド・バスケットクラブ U15', 'バスケットボール', '初心者歓迎', '15人（男子9・女子6）',
      '中1 5人／中2 6人／中3 4人', '旧尾道', '長江中学校 体育館', '週2日（火・木 19:00〜21:00）', '月3,000円',
      'ユニフォーム代 8,000円（初回のみ）、スポーツ保険 800円／年',
      true, '2回まで', '無料', '運動着、体育館シューズ、飲み物',
      '部活動の受け皿として2026年春に発足しました。経験者も初心者も歓迎です。',
      '長江公民館（0848-37-0000）', 'https://example.com/seaside-bb', 'seaside-bb@example.com'],
    [true, 'クラブ', '尾道卓球クラブ', '卓球', '経験者中心・大会を目指す', '12人（男子5・女子7）',
      '小5 2人／中1 4人／中2 3人／中3 3人', '旧尾道', '尾道市総合体育館 サブアリーナ', '週1日（土 9:00〜12:00）', '月2,000円',
      'ラケットは貸出あり。大会参加費は都度実費。',
      true, '1か月', '1回 500円', '運動着、体育館シューズ',
      '基礎から丁寧に教えます。小学生の受け入れもしています。',
      '尾道市総合体育館（0848-20-0000）', 'https://example.com/ono-tt-form', 'ono-tt@example.com'],
    [true, 'イベント', 'バドミントン無料体験会', '体験会', '初心者歓迎', '—',
      '—', '旧尾道', '尾道市総合体育館', '2026年10月25日（日）13:00〜15:00', '無料',
      '持ち物以外に必要なものはありません。',
      true, '1回', '無料', '運動着、体育館シューズ、飲み物',
      'ラケットは貸出あり。体験後、クラブへの参加相談もできます。',
      '尾道市バドミントン協会（0848-20-0001）', '', 'badminton@example.com'],
    [false, 'クラブ', '（非公開のテスト行）', 'サッカー', '', '', '', '旧尾道', 'びんご運動公園', '週3日', '月6,000円', '',
      false, '', '', '', '「公開」のチェックを外すとサイトに出ません。', '', '', ''],
  ];
  sheet.getRange(2, 1, sample.length, HEADERS.length).setValues(sample);

  const MAX = CHECKBOX_ROWS; // 入力規則をかけておく行数
  // 公開：チェックボックス
  sheet.getRange(2, 1, MAX, 1).insertCheckboxes();
  // 種別：プルダウン
  sheet.getRange(2, 2, MAX, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(['クラブ', 'イベント'], true).setAllowInvalid(false).build());

  // 地域：プルダウン（一覧に無い地名も入力できるようにしておく）
  const areaCol = HEADERS.indexOf('地域') + 1;
  if (areaCol > 0) {
    sheet.getRange(2, areaCol, MAX, 1).setDataValidation(
      SpreadsheetApp.newDataValidation().requireValueInList(AREAS, true).setAllowInvalid(true).build());
  }

  // 列幅
  HEADERS.forEach((name, i) => sheet.setColumnWidth(i + 1, COLUMN_WIDTHS[name] || 120));
  // 長い文章の列は折り返す
  ['部員メンバー構成', '備考(準備物・必要経費・保険費用等)', '体験時の持ち物', '中学生へのメッセージ'].forEach(name => {
    const i = HEADERS.indexOf(name);
    if (i !== -1) sheet.getRange(2, i + 1, MAX, 1).setWrap(true);
  });

  // しぼりこみ用の列はチェックボックス
  FLAG_COLS.forEach(name => {
    const i = HEADERS.indexOf(name);
    if (i !== -1) sheet.getRange(2, i + 1, MAX, 1).insertCheckboxes();
  });

  // 分かりにくい列に説明書きを付ける
  Object.keys(COLUMN_NOTES).forEach(name => {
    const i = HEADERS.indexOf(name);
    if (i !== -1) sheet.getRange(1, i + 1).setNote(COLUMN_NOTES[name]);
  });
}
