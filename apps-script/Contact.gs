/**
 * おのみち部活さがし — サイトからの問い合わせ・申し込み
 *
 * 画面のフォームから google.script.run.submitContact() で呼ばれ、
 * その団体の「問い合わせ先」宛にメールを送ります。
 *
 * お名前・ご連絡先・本文はどこにも保存しません。スプレッドシートに溜まると、
 * ファイルが外に出たときの被害が大きいためです。中身はメールだけで扱います。
 *
 * 代わりに「送信記録」シートへ、日時・種別・団体名・結果だけを残します。
 * 何件来ているか、失敗が続いていないかを、後任者がシートを見るだけで
 * 追えるようにするためです（実行ログは一定期間で消え、気づかれにくい）。
 *
 * 団体のメールアドレスはブラウザに一切渡していません（Code.gs の getClubs を参照）。
 * 宛先はここでシートから引き直すため、送信先を外から指定することはできません。
 */

// 送信記録のシート。個人を特定できる情報は入れません（下の LOG_HEADERS を参照）
const LOG_SHEET = '送信記録';
const LOG_HEADERS = ['日時', '種別', '団体名', '結果'];
const LOG_WARNING = 'この記録に、お名前・ご連絡先・お問い合わせ内容を足さないでください。'
  + '中身はメールだけで扱う、と利用者に約束しています。';

const CONTACT = {
  // 運用者にも控えを送る（試用中は true 推奨。届いているか確認できます）
  ccOperator: true,

  // 濫用対策。1時間あたりの上限
  maxPerClubPerHour: 5,
  maxTotalPerHour: 30,

  // フォームを開いてから送信までの最短秒数（これより速いものは機械とみなす）
  minFillSeconds: 3,

  // 入力の長さ上限
  maxNameLength: 100,
  maxContactLength: 200,
  maxMessageLength: 2000,
};

/**
 * フォームの送信を受け取る。
 *
 * @param {Object} p {row, type:'inquiry'|'apply', name, contact, message, hp, openedAt}
 * @return {{ok: boolean, message: string}}
 */
function submitContact(p) {
  p = p || {};

  // --- 罠フィールド。人には見えない欄に何か入っていたら機械 ---
  // 送信できたように見せて、実際には何もしない（相手に検知させないため）
  if (String(p.hp || '').trim() !== '') {
    return { ok: true, message: '送信しました。' };
  }

  // --- 速すぎる送信をはじく ---
  const elapsed = (Date.now() - Number(p.openedAt || 0)) / 1000;
  if (!(elapsed >= CONTACT.minFillSeconds)) {
    return { ok: false, message: '送信が早すぎます。少し時間をおいてお試しください。' };
  }

  // --- 入力の確認 ---
  const type = (p.type === 'apply') ? 'apply' : 'inquiry';
  const label = (type === 'apply') ? 'お申し込み' : 'お問い合わせ';

  const name = clean_(p.name, CONTACT.maxNameLength);
  const contact = clean_(p.contact, CONTACT.maxContactLength);
  const message = clean_(p.message, CONTACT.maxMessageLength);

  // 画面側のチェックは迂回できるため、同意はここでも必ず確認する
  if (p.agree !== true) {
    return { ok: false, message: '「上記に同意します」にチェックを入れてください。' };
  }

  if (!name) return { ok: false, message: 'お名前を入力してください。' };
  if (!contact) return { ok: false, message: 'ご連絡先を入力してください。' };
  if (!message) return { ok: false, message: (type === 'apply' ? '申し込み内容' : 'お問い合わせ内容') + 'を入力してください。' };

  // --- 宛先はシートから引き直す（外から指定させない） ---
  const club = readSheet_().filter(o => o._row === Number(p.row))[0];
  if (!club) return { ok: false, message: 'この団体は現在受け付けていません。' };

  const to = String(club[CONTACT_COL] || '').trim();
  if (!isEmail_(to)) return { ok: false, message: 'この団体は現在受け付けていません。' };

  const clubName = club['名称'] || '（名称未設定）';

  // --- 送信回数の上限。重複送信も防ぐため鍵をかけて数える ---
  const lock = LockService.getScriptLock();
  try {
    lock.waitLock(10000);
  } catch (err) {
    return { ok: false, message: '混み合っています。少し時間をおいてお試しください。' };
  }

  try {
    const over = overLimit_(club._row);
    if (over) return { ok: false, message: over };

    // --- 送信 ---
    const now = new Date();
    const stamp = Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy年M月d日 HH:mm');
    const body = [
      'おのみち部活さがし のページから、' + label + 'が届きました。',
      '',
      '■ 団体名',
      clubName,
      '',
      '■ お名前',
      name,
      '',
      '■ ご連絡先',
      contact,
      '',
      '■ ' + (type === 'apply' ? '申し込み内容' : 'お問い合わせ内容'),
      message,
      '',
      '■ 受付日時',
      stamp,
      '',
      '■ 個人情報の取り扱い',
      '送信者は「お名前・ご連絡先・内容を、この団体の運営者と本サイトの運営者にのみ通知する」ことに同意しています。',
      '',
      '――――――',
      'このメールは、おのみち部活さがし のページから自動で送られています。',
      'お返事は、上のご連絡先に直接お願いします。',
    ].join('\n');

    const options = { name: 'おのみち部活さがし' };
    if (isEmail_(contact)) options.replyTo = contact; // 連絡先がメールならそのまま返信できるように
    if (CONTACT.ccOperator) {
      const operator = getNotifyAddresses_().to;
      if (operator.length) options.cc = operator.join(',');
    }

    try {
      MailApp.sendEmail(to, '【おのみち部活さがし】' + label + '：' + clubName, body, options);
      bump_(club._row);
    } catch (err) {
      const reason = String((err && err.message) || err);
      console.error('送信に失敗しました：' + clubName + ' / ' + reason);
      logSend_(stamp, label, clubName, '失敗：' + reason);
      return {
        ok: false,
        message: '送信できませんでした。お手数ですが、もう一度お問い合わせください。'
          + '何度も失敗する場合は、カードに書かれた連絡先に直接ご連絡ください。',
      };
    }

    logSend_(stamp, label, clubName, '送信');
    return {
      ok: true,
      message: (type === 'apply' ? 'お申し込みを送信しました。' : 'お問い合わせを送信しました。')
        + '団体から直接ご連絡があります。',
    };
  } finally {
    lock.releaseLock();
  }
}

/** 前後の空白を落とし、制御文字を外し、長すぎる場合は切る */
/**
 * 送信記録を1行足す。
 * 入れてよいのは日時・種別・団体名・結果だけ。
 * お名前・ご連絡先・本文は絶対に渡さないこと。
 */
function logSend_(stamp, label, clubName, result) {
  try {
    setupSendLog_().appendRow([stamp, label, clubName, result]);
  } catch (err) {
    // 記録に失敗しても、送信そのものは止めない
    console.error('送信記録に書けませんでした: ' + err);
  }
}

/** 「送信記録」シートを用意する。すでにあればそれを返す */
function setupSendLog_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const found = ss.getSheetByName(LOG_SHEET);
  if (found) return found;

  const sheet = ss.insertSheet(LOG_SHEET);
  sheet.getRange(1, 1, 1, LOG_HEADERS.length).setValues([LOG_HEADERS])
    .setFontWeight('bold').setBackground('#DFECF2');
  sheet.setFrozenRows(1);
  [140, 100, 260, 260].forEach((w, i) => sheet.setColumnWidth(i + 1, w));

  // 将来この記録に個人情報が足されないよう、見出しに注意書きを残す
  sheet.getRange(1, 1).setNote(LOG_WARNING);
  sheet.getRange(1, LOG_HEADERS.length + 1).setValue('← ' + LOG_WARNING)
    .setFontColor('#B5551F').setFontWeight('bold');
  sheet.setColumnWidth(LOG_HEADERS.length + 1, 420);
  return sheet;
}

/** 手動で実行：「送信記録」シートを用意する */
function setupSendLog() {
  setupSendLog_();
  SpreadsheetApp.getActiveSpreadsheet().toast('「' + LOG_SHEET + '」シートを用意しました。', 'おのみち部活さがし', 8);
}

function clean_(v, max) {
  return String(v == null ? '' : v)
    .replace(/[\u0000-\u0008\u000B\u000C\u000E-\u001F\u007F]/g, '')
    .trim()
    .slice(0, max);
}

/** 上限を超えていればその理由を返す。問題なければ空文字 */
function overLimit_(row) {
  const cache = CacheService.getScriptCache();
  const perClub = Number(cache.get('contact.row.' + row) || 0);
  const total = Number(cache.get('contact.all') || 0);

  if (perClub >= CONTACT.maxPerClubPerHour) {
    return 'この団体への送信が続いています。しばらく時間をおいてお試しください。';
  }
  if (total >= CONTACT.maxTotalPerHour) {
    return '現在混み合っています。しばらく時間をおいてお試しください。';
  }
  return '';
}

/** 送信回数を1つ増やす（1時間で消える） */
function bump_(row) {
  const cache = CacheService.getScriptCache();
  const a = 'contact.row.' + row;
  cache.put(a, String(Number(cache.get(a) || 0) + 1), 3600);
  cache.put('contact.all', String(Number(cache.get('contact.all') || 0) + 1), 3600);
}

