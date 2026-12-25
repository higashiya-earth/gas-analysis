/**
 * 年賀メール 予約送信 GAS（毎年使える汎用版）
 *
 * 【毎年の準備】共有ドライブ「80_同報（年賀）メール」フォルダに、次の3つを置く（○は年）
 *   ・令和○年_年賀メール送信先一覧（スプレッドシート）
 *   ・令和○年_年賀メール_テキスト（.txt または Googleドキュメント）
 *   ・令和○年_年賀メール_画像（.png / .jpg）
 *   年は「次の1月1日」から自動で決まるので、スクリプトの書き換えは不要。
 *
 * 【使い方】soumu@nlg.co.jp でログインし、上のメニューから関数を選んで順に実行する
 *   手順0_送信欄を作成     … 「R○送信」のチェックボックス列がまだ無い年だけ実行
 *   手順1_送信内容を確認   … 件数・対象外の行を表示（メールは送らない）
 *   手順2_テスト送信       … TEST_TO だけに1通送る
 *   手順3_予約する         … 1月1日 9時の送信を予約する
 *   予約を取り消す / 予約状況を確認
 *
 * 【送信のしくみ】
 *   ・1件ずつ個別に送る（他の宛先は見えない）。送れた行の「R○送信」にチェックを付ける。
 *   ・チェック済みの行には送らないので、途中で止まっても二重送信にならない。
 *   ・同じアドレスが複数行にあるときは1通だけ送り、全部の行にチェックを付ける。
 *   ・実行時間の上限（6分）に近づいたら、残りを約1分後に自動で続ける。
 *   ・終わったら結果を REPORT_TO にメールする。
 */


// ===== 設定 =====

const CONFIG = {
  FOLDER_ID: '1eb58a_QvaUdYo0f2h8Pa6u8ezYm-YIJa',  // 80_同報（年賀）メール
  SENDER: 'soumu@nlg.co.jp',
  SENDER_NAME: 'アース・クリエイト有限会社',
  SUBJECT: '新年のご挨拶',
  SEND_TIME: '09:00',                 // 1月1日の送信開始時刻（日本時間）
  TEST_TO: 'soumu@nlg.co.jp',         // テスト送信先（カンマ区切りで複数可）
  REPORT_TO: 'soumu@nlg.co.jp',       // 結果報告の送り先（カンマ区切りで複数可）
  ONLY_CONFIRMED: true,               // true：「確認済」にチェックのない行には送らない
  IMAGE_WIDTH: 800                    // 本文に表示する画像の幅（ピクセル）
};

const TRIGGER_HANDLER = 'sendReservedNengaMail';
const TIME_LIMIT_MS = 4.5 * 60 * 1000;  // 6分制限の手前で区切る
const MAX_CONSECUTIVE_ERRORS = 5;       // 連続でこれだけ失敗したら中止


// ===== 手動で実行する関数 =====

function 手順0_送信欄を作成() {
  const year = targetYear_(new Date());
  const ss = SpreadsheetApp.openById(findFiles_(year).listId);
  const header = sendHeader_(year);
  const made = [];
  ss.getSheets().forEach(sheet => {
    const values = sheet.getDataRange().getValues();
    const heads = values[0].map(v => String(v).trim());
    // A1が「担当者」の一覧シートだけが対象（作業用の「シート1」などは除く）
    if (heads[0] !== '担当者' || !heads.includes('E-mail') || heads.includes(header)) return;
    const col = heads.length + 1;
    if (sheet.getMaxColumns() < col) sheet.insertColumnAfter(sheet.getMaxColumns());
    sheet.getRange(1, col).setValue(header);
    values.forEach((row, i) => {
      if (i > 0 && row.some(v => v !== '' && v !== false)) sheet.getRange(i + 1, col).insertCheckboxes();
    });
    made.push(sheet.getName());
  });
  console.log(made.length ? `「${header}」列を作成：${made.join('、')}` : `「${header}」列は作成済みです。`);
}

function 手順1_送信内容を確認() {
  const year = targetYear_(new Date());
  const files = findFiles_(year);
  const mail = loadMail_(files);
  const plan = buildPlan_(SpreadsheetApp.openById(files.listId), year);
  console.log([
    `【令和${year}年 年賀メール】送信予定：${formatDate_(sendDate_(year))}`,
    `件名：${CONFIG.SUBJECT}`,
    `画像：${mail.image.getName()}（${Math.round(mail.image.getBytes().length / 1024)}KB）`,
    `本文：\n${mail.text}`,
    '',
    planSummary_(plan),
    `本日の残り送信可能数：${MailApp.getRemainingDailyQuota()}件`
  ].join('\n'));
}

function 手順2_テスト送信() {
  const options = senderOptions_();
  const year = targetYear_(new Date());
  const mail = loadMail_(findFiles_(year));
  sendOne_(CONFIG.TEST_TO, `【テスト】${CONFIG.SUBJECT}`, mail, options);
  console.log(`テスト送信しました：${CONFIG.TEST_TO}`);
}

function 手順3_予約する() {
  senderOptions_();  // 送信元として使えるアカウントかを先に確認
  const now = new Date();
  const year = targetYear_(now);
  const at = sendDate_(year);
  const files = findFiles_(year);
  loadMail_(files);
  const plan = buildPlan_(SpreadsheetApp.openById(files.listId), year);
  if (plan.targets.length === 0) throw new Error('送信対象が0件のため、予約しませんでした。\n' + planSummary_(plan));

  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('別の処理が動いています。少し待ってからやり直してください。');
  try {
    deleteTriggers_();
    const props = PropertiesService.getScriptProperties();
    props.deleteAllProperties();
    props.setProperty('RESERVATION', JSON.stringify({ year: year, at: at.getTime(), files: files }));
    ScriptApp.newTrigger(TRIGGER_HANDLER).timeBased().at(at).create();
  } finally {
    lock.releaseLock();
  }
  console.log(`予約しました：${formatDate_(at)}\n${planSummary_(plan)}`);
}

function 予約を取り消す() {
  deleteTriggers_();
  PropertiesService.getScriptProperties().deleteAllProperties();
  console.log('予約を取り消しました。');
}

function 予約状況を確認() {
  const r = reservation_();
  const count = nengaTriggers_().length;
  console.log(r && count
    ? `予約あり：令和${r.year}年分　${formatDate_(new Date(r.at))}`
    : '待機中の予約はありません。');
}


// ===== 予約時刻に自動で動く処理 =====
// 予約時刻の前に手動で実行しても送信しない。
// 予約時刻のあとに手動で実行すると、未送信の行だけに送る。

function sendReservedNengaMail() {
  const started = Date.now();
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) throw new Error('別の送信処理が動いています。');
  try {
    const r = reservation_();
    if (!r) throw new Error('予約がありません。先に「手順3_予約する」を実行してください。');
    if (started < r.at - 60 * 1000) throw new Error(`まだ予約時刻（${formatDate_(new Date(r.at))}）の前なので、送信しません。`);
    deleteTriggers_();
    try {
      runSending_(r, started);
    } catch (e) {
      report_(r.year, `送信処理が途中で止まりました。\n理由：${e.message}\n\n原因を直してから「${TRIGGER_HANDLER}」を実行すると、未送信の行だけに送ります。`, true);
      throw e;
    }
  } finally {
    lock.releaseLock();
  }
}

function runSending_(r, started) {
  const props = PropertiesService.getScriptProperties();
  const options = senderOptions_();
  const mail = loadMail_(r.files);
  const ss = SpreadsheetApp.openById(r.files.listId);

  // 前回、送信した直後に強制終了した可能性のある宛先は、自動では再送しない
  const held = JSON.parse(props.getProperty('HELD') || '[]');
  const inflight = props.getProperty('INFLIGHT');
  if (inflight) {
    held.push(inflight);
    props.setProperty('HELD', JSON.stringify(held));
    props.deleteProperty('INFLIGHT');
  }

  const plan = buildPlan_(ss, r.year);
  plan.duplicates.forEach(row => check_(row));  // 送信済みアドレスの重複行
  const targets = plan.targets.filter(t => !held.includes(t.key));
  const uncertain = plan.targets.filter(t => held.includes(t.key));
  const failed = [];
  let sent = 0;
  let consecutive = 0;

  for (const t of targets) {
    if (Date.now() - started > TIME_LIMIT_MS) {
      addSentCount_(props, sent);
      ScriptApp.newTrigger(TRIGGER_HANDLER).timeBased().after(60 * 1000).create();
      return;
    }
    if (MailApp.getRemainingDailyQuota() < 1) {
      addSentCount_(props, sent);
      throw new Error('1日に送信できる件数の上限に達しました。24時間ほどあけて再実行してください。');
    }
    props.setProperty('INFLIGHT', t.key);
    try {
      sendOne_(t.address, CONFIG.SUBJECT, mail, options);
    } catch (e) {
      props.deleteProperty('INFLIGHT');
      failed.push(`${t.rows.map(rowLabel_).join('、')} ${t.address}：${e.message}`);
      if (++consecutive >= MAX_CONSECUTIVE_ERRORS) {
        addSentCount_(props, sent);
        throw new Error(`${consecutive}件続けて送信に失敗しました。\n${failed.join('\n')}`);
      }
      continue;
    }
    consecutive = 0;
    sent++;
    t.rows.forEach(row => check_(row));
    SpreadsheetApp.flush();
    props.deleteProperty('INFLIGHT');
  }

  const total = addSentCount_(props, sent);
  const lines = [`送信できた件数：${total}件`];
  if (failed.length) lines.push('', `■ 送信に失敗（${failed.length}件・チェックなし）`, ...failed);
  if (uncertain.length) {
    lines.push('', `■ 送れたか不明（${uncertain.length}件・チェックなし）`,
      'soumu@ の「送信済み」を確認し、送れていればチェックを付け、送れていなければ手動で送ってください。',
      ...uncertain.map(t => `${t.rows.map(rowLabel_).join('、')} ${t.address}`));
  }
  lines.push(...skippedLines_(plan));
  lines.push('', '※ 宛先不明などで戻ってきたメールは soumu@ の受信トレイに届きます。');
  report_(r.year, lines.join('\n'), failed.length > 0 || uncertain.length > 0);
}


// ===== 送信先の読み取り =====

/** 各シートを読み、送信対象・重複・対象外に分ける */
function buildPlan_(ss, year) {
  const header = sendHeader_(year);
  const byAddress = new Map();
  const plan = { sheets: [], targets: [], duplicates: [], alreadySent: 0,
                 unconfirmed: [], invalid: [], skippedSheets: [] };

  ss.getSheets().forEach(sheet => {
    const values = sheet.getDataRange().getValues();
    const heads = values[0].map(v => String(v).trim());
    const mailCol = heads.indexOf('E-mail');
    const sendCol = heads.indexOf(header);
    const okCol = heads.indexOf('確認済');
    if (mailCol < 0 || sendCol < 0) {
      plan.skippedSheets.push(sheet.getName());
      return;
    }
    plan.sheets.push(sheet.getName());
    for (let i = 1; i < values.length; i++) {
      const v = values[i];
      if (!v.some(x => x !== '' && x !== false)) continue;
      const address = String(v[mailCol]).trim();
      const row = { sheet: sheet, name: sheet.getName(), row: i + 1, mailCol: mailCol + 1,
                    sendCol: sendCol + 1, address: address, done: v[sendCol] === true };
      const key = address.toLowerCase();
      if (!row.done) {
        if (!isValidAddress_(address)) { plan.invalid.push(row); continue; }
        if (CONFIG.ONLY_CONFIRMED && okCol >= 0 && v[okCol] !== true) { plan.unconfirmed.push(row); continue; }
      }
      if (!byAddress.has(key)) byAddress.set(key, []);
      byAddress.get(key).push(row);
    }
  });
  if (plan.sheets.length === 0) throw new Error(`「E-mail」と「${header}」の見出しがあるシートが見つかりません。`);

  byAddress.forEach((rows, key) => {
    const rest = rows.filter(r => !r.done);
    if (rest.length < rows.length) {
      plan.alreadySent++;
      plan.duplicates.push(...rest);
    } else {
      plan.targets.push({ key: key, address: rows[0].address, rows: rows });
    }
  });
  return plan;
}

function isValidAddress_(s) {
  return /^[A-Za-z0-9.!#$%&'*+\/=?^_`{|}~-]+@[A-Za-z0-9-]+(\.[A-Za-z0-9-]+)*\.[A-Za-z]{2,}$/.test(s);
}

/** 送信中に行が動いていないかを確かめてからチェックを付ける */
function check_(row) {
  const now = String(row.sheet.getRange(row.row, row.mailCol).getValue()).trim();
  if (now !== row.address) {
    throw new Error(`${rowLabel_(row)} の内容が送信中に変わったため、チェックを付けられませんでした（${row.address}）。`);
  }
  row.sheet.getRange(row.row, row.sendCol).setValue(true);
}

function rowLabel_(row) { return `${row.name} ${row.row}行目`; }

function planSummary_(plan) {
  const rows = plan.targets.reduce((n, t) => n + t.rows.length, 0);
  const dup = plan.targets.filter(t => t.rows.length > 1);
  const lines = [`送信先：${plan.targets.length}件（${rows}行）／送信済み：${plan.alreadySent}件`,
                 `対象シート：${plan.sheets.join('、')}`];
  if (dup.length) {
    lines.push('', `■ 同じアドレスのため1通にまとめる（${dup.length}件）`,
      ...dup.map(t => `${t.address}：${t.rows.map(rowLabel_).join('、')}`));
  }
  return lines.concat(skippedLines_(plan)).join('\n');
}

function skippedLines_(plan) {
  const lines = [];
  const add = (title, rows) => {
    if (rows.length) lines.push('', `■ ${title}（${rows.length}行）`, ...rows.map(r => `${rowLabel_(r)} ${r.address || '（空欄）'}`));
  };
  add('「確認済」にチェックがないため送らない', plan.unconfirmed);
  add('アドレスの形式がおかしいため送らない', plan.invalid);
  if (plan.skippedSheets.length) lines.push('', `■ 送信欄がないため対象外のシート：${plan.skippedSheets.join('、')}`);
  return lines;
}


// ===== ファイル・メール =====

function findFiles_(year) {
  const base = `令和${year}年_年賀メール`;
  return {
    listId: findOne_(`${base}送信先一覧`, m => m === 'application/vnd.google-apps.spreadsheet'),
    textId: findOne_(`${base}_テキスト`, m => m === 'text/plain' || m === 'application/vnd.google-apps.document'),
    imageId: findOne_(`${base}_画像`, m => /^image\/(png|jpeg|gif)$/.test(m))
  };
}

function findOne_(name, acceptsMime) {
  const it = DriveApp.getFolderById(CONFIG.FOLDER_ID).getFiles();
  const hits = [];
  while (it.hasNext()) {
    const f = it.next();
    const title = f.getName().normalize('NFC').replace(/\.[A-Za-z]+$/, '');
    if (title === name && acceptsMime(f.getMimeType())) hits.push(f);
  }
  if (hits.length === 0) throw new Error(`フォルダに「${name}」が見つかりません。`);
  if (hits.length > 1) throw new Error(`「${name}」が${hits.length}個あります。使うもの1つだけにしてください。`);
  return hits[0].getId();
}

function loadMail_(files) {
  const file = DriveApp.getFileById(files.textId);
  let text;
  if (file.getMimeType() === 'application/vnd.google-apps.document') {
    text = DocumentApp.openById(files.textId).getBody().getText();
  } else {
    text = file.getBlob().getDataAsString('UTF-8');
    if (text.includes('\uFFFD')) text = file.getBlob().getDataAsString('Shift_JIS');
  }
  text = text.replace(/^\uFEFF/, '').replace(/\r\n?/g, '\n').trim();
  if (!text) throw new Error('メール本文が空です。');
  return { text: text, image: DriveApp.getFileById(files.imageId).getBlob() };
}

function sendOne_(to, subject, mail, options) {
  const html = '<div style="font-size:14px;line-height:1.7">'
    + mail.text.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>')
    + `<br><br><img src="cid:nenga" alt="年賀状" width="${CONFIG.IMAGE_WIDTH}" style="max-width:100%;height:auto"></div>`;
  GmailApp.sendEmail(to, subject, mail.text,
    Object.assign({ htmlBody: html, inlineImages: { nenga: mail.image }, name: CONFIG.SENDER_NAME }, options));
}

/** soumu@ 本人、または soumu@ を送信元に登録済みのアカウントだけ許可する */
function senderOptions_() {
  const me = Session.getEffectiveUser().getEmail().toLowerCase();
  if (me === CONFIG.SENDER) return {};
  if (GmailApp.getAliases().map(a => a.toLowerCase()).includes(CONFIG.SENDER)) return { from: CONFIG.SENDER };
  throw new Error(`${me} では ${CONFIG.SENDER} から送信できません。${CONFIG.SENDER} でログインして実行してください。`);
}

function report_(year, body, needsAction) {
  const subject = `【${needsAction ? '要確認' : '完了'}】令和${year}年 年賀メール送信結果`;
  console.log(`${subject}\n${body}`);
  try {
    MailApp.sendEmail(CONFIG.REPORT_TO, subject, body);
  } catch (e) {
    console.error(`結果報告メールを送れませんでした：${e.message}`);
  }
}


// ===== 日付・予約 =====

/** 送信日時がまだ来ていない、いちばん近い1月1日の令和年 */
function targetYear_(now) {
  const y = Number(Utilities.formatDate(now, 'Asia/Tokyo', 'yyyy')) - 2018;
  return now < sendDate_(y) ? y : y + 1;
}

function sendDate_(reiwa) { return new Date(`${reiwa + 2018}-01-01T${CONFIG.SEND_TIME}:00+09:00`); }
function sendHeader_(reiwa) { return `R${reiwa}送信`; }
function formatDate_(d) { return Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'); }

function reservation_() {
  const s = PropertiesService.getScriptProperties().getProperty('RESERVATION');
  return s ? JSON.parse(s) : null;
}

function nengaTriggers_() {
  return ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === TRIGGER_HANDLER);
}

function deleteTriggers_() { nengaTriggers_().forEach(t => ScriptApp.deleteTrigger(t)); }

function addSentCount_(props, n) {
  const total = Number(props.getProperty('SENT') || 0) + n;
  props.setProperty('SENT', String(total));
  return total;
}
