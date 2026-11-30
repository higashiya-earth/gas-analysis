/**
 * 工事インデックス_v08 用：シート「サイト表示」を工事Index と同じ見た目で作る GAS
 *
 * 工事インデックス_v08 の「拡張機能 ＞ Apps Script」にだけ貼ります（転記用の GAS とは別）。
 * 工事Index の A列に ★ がある行から下を、書式・セル色・文字色・リンク・列の幅・行の高さ・
 * 条件付き書式・固定行・枠線の非表示ごと「サイト表示」へ写します。A列が × の行は写しません。
 * 見出し（1〜3行目）はいつも写します。★ の印はサイト表示には出しません。
 *
 * 更新されるとき
 *  ・A列の ★・× を入力・削除したとき（すぐ）
 *  ・1時間ごと（転記用 GAS が書き足した行を反映）※「自動更新を設定」を1回実行しておく
 *  ・メニュー「サイト表示 ＞ 今すぐ更新」
 *
 * シートは作り直さず中身だけ入れ替えるので、「ウェブに公開」の埋め込みはそのまま使えます。
 *
 * 「サイト表示」には、S列（フラグ）・V列（請求金額）・W列（今期累計）を出さない（中身を消して列を隠す）。
 *
 * 【フラグ】工事Index の S列（フラグ）をプルダウンで選ぶと、その行の B〜P列の書式を変えます（S列のセルの色も同じにする）。
 *  未施工・継続-請無・継続-請有・完工繰越：文字をピンク（セルはもとの色）
 *  空欄（フラグを消す）：元に戻す（文字は黒、セルはもとの色）
 *  完工：セルをグレー　／　中止・重複：セルを濃いグレー
 */

const SOURCE_SHEET = '工事Index';   // 元のシート
const SITE_SHEET = 'サイト表示';     // 表示用のシート（無ければ作る）
const HEADER_ROWS = 3;              // いつも写す見出しの行数（1〜3行目）
const MARK_COL = 1;                 // 目印を入れる列（A列）
const START_MARK = '★';             // この行から下を表示
const HIDE_MARK = '×';              // この行は表示しない
const SPARE_ROWS = 10;              // サイト表示の下に残す空行
const REFRESH_HOURS = 1;            // 自動更新の間隔（時間）
const DEFAULT_ROW_HEIGHT = 21;

// フラグ（S列）と行の書式
const FLAG_COL = 19;                 // S列
const SITE_HIDDEN_COLS = [FLAG_COL, 22, 23];   // サイト表示に出さない列：S（フラグ）・V（請求金額）・W（今期累計）
const FLAG_FIRST_ROW = 4;            // データは4行目から
const FORMAT_FIRST_COL = 2;          // B列
const FORMAT_LAST_COL = 16;          // P列
const TEXT_BLACK = '#000000';
const TEXT_PINK = '#FF4FA3';
const RESET_STYLE = { font: TEXT_BLACK, background: null };   // フラグを消したとき：元に戻す
const FLAG_STYLES = {
  '未施工':   { font: TEXT_PINK, background: null },
  '継続-請無': { font: TEXT_PINK, background: null },
  '継続-請有': { font: TEXT_PINK, background: null },
  '完工繰越': { font: TEXT_PINK, background: null },
  '完工':     { font: TEXT_BLACK, background: '#D9D9D9' },   // グレーアウト
  '中止':     { font: TEXT_BLACK, background: '#808080' },   // ダークアウト
  '重複':     { font: TEXT_BLACK, background: '#808080' }
};


// ===== メニュー・きっかけ =====

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('サブメニュー')
    .addItem('ポータル即時更新', 'menuUpdateSite')
    .addItem('ポータル自動更新設定', 'setupSiteTrigger')
    .addSeparator()
    .addItem('フラグの書式をすべて付け直す', 'menuApplyAllFlags')
    .addSeparator()
    .addItem('請求金額更新', 'menuBillingUpdate')
    .addToUi();
}

/**
 * A列の ★・× を入力・削除したら、すぐ更新する
 */
function onEdit(e) {
  const range = e && e.range;
  if (!range || range.getSheet().getName() !== SOURCE_SHEET) return;
  // S列（フラグ）を選んだら、その行の書式を変える
  if (range.getColumn() <= FLAG_COL && range.getLastColumn() >= FLAG_COL) applyFlagRows_(range.getSheet(), range.getRow(), range.getLastRow(), true);
  // A列の ★・× を変えたら、サイト表示を更新
  if (range.getColumn() <= MARK_COL) updateSiteWithLock_();
}

/**
 * メニュー「フラグの書式をすべて付け直す」：コピー・貼り付けや並べ替えのあとに使う
 */
function menuApplyAllFlags() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SOURCE_SHEET);
  const n = applyFlagRows_(sheet, FLAG_FIRST_ROW, sheet.getLastRow(), false);
  SpreadsheetApp.getUi().alert(`フラグの書式を付け直しました（${n}行）。`);
}

/**
 * first〜last 行の S列を読み、B〜P列の文字色・セルの色を付ける（S列のセルの色も同じにする）
 *  ・完工・中止・重複：セルをグレーにする。グレーにする直前の色を、S列のセルのメモに「元の色」として残す
 *  ・それ以外（未施工・継続・完工繰越・空欄）：
 *      グレーになっている行は、メモの「元の色」に戻す（塗りつぶし無しなら無しに戻す）。
 *      メモが無い（この版より前にグレーにした）行だけ、近くのグレーでない行の色を使う。
 *      グレーでない行は、セルの色はそのまま（文字色だけ変える）
 *  一覧に無い値の行は触らない
 * @param {boolean} blankResets true：空欄は元に戻す（文字は黒・セルはもとの色。フラグを消したとき）
 *                              false：空欄の行は触らない（まとめて付け直すとき。手で付けた色を消さない）
 * @return {number} 書式を付けた行数
 */
function applyFlagRows_(sheet, first, last, blankResets) {
  const from = Math.max(first, FLAG_FIRST_ROW);
  const end = sheet.getLastRow();
  if (Math.min(last, end) < from) return 0;

  // データ全体のフラグと B列の色を一度に読む（近くの行の色を探すため）
  const n = end - FLAG_FIRST_ROW + 1;
  const flags = sheet.getRange(FLAG_FIRST_ROW, FLAG_COL, n, 1).getDisplayValues().map(r => String(r[0]).trim());
  const colors = sheet.getRange(FLAG_FIRST_ROW, FORMAT_FIRST_COL, n, 1).getBackgrounds().map(r => normalizeColor_(r[0]));
  const notes = sheet.getRange(FLAG_FIRST_ROW, FLAG_COL, n, 1).getNotes().map(r => String(r[0] || ''));

  const width = FORMAT_LAST_COL - FORMAT_FIRST_COL + 1;
  let count = 0;
  for (let row = from; row <= Math.min(last, end); row++) {
    const i = row - FLAG_FIRST_ROW;
    const flag = flags[i];
    const style = flag === '' ? (blankResets ? RESET_STYLE : null) : FLAG_STYLES[flag];
    if (!style) continue;

    const current = colors[i];
    const isGray = GRAY_COLORS.indexOf(current || '') >= 0;
    const saved = savedColor_(notes[i]);   // undefined：メモ無し、null：塗りつぶし無し、'#…'：その色
    const flagCell = sheet.getRange(row, FLAG_COL);
    let background;
    if (style.background) {
      background = style.background;
      if (!isGray && saved === undefined) flagCell.setNote(colorNote_(current));   // グレーにする前の色を覚える
    } else {
      background = isGray ? (saved !== undefined ? saved : baseColor_(flags, colors, i)) : current;
      if (saved !== undefined) flagCell.setNote('');
    }

    const target = sheet.getRange(row, FORMAT_FIRST_COL, 1, width).setFontColor(style.font);
    if (style.background || isGray) target.setBackground(background);
    flagCell.setBackground(background);   // フラグのセルも同じ行の色に（文字色は変えない）
    colors[i] = normalizeColor_(background);
    count++;
  }
  return count;
}

const GRAY_COLORS = Object.keys(FLAG_STYLES).map(k => FLAG_STYLES[k].background).filter(Boolean).map(c => c.toLowerCase());
const COLOR_NOTE_HEAD = '元の色：';
const NO_FILL = 'なし';

function colorNote_(color) { return COLOR_NOTE_HEAD + (color || NO_FILL); }

/** メモから元の色を読む。メモ無し＝undefined、「なし」＝null */
function savedColor_(note) {
  const t = String(note || '').trim();
  if (t.indexOf(COLOR_NOTE_HEAD) !== 0) return undefined;
  const v = t.slice(COLOR_NOTE_HEAD.length).trim();
  return v === NO_FILL ? null : normalizeColor_(v);
}

/**
 * i 行目（0始まり）の近くの色：上の行から順に、下の行から順に、グレーにしていない行の色を探す。無ければ null
 * （メモが無い、この版より前にグレーにした行のためだけに使う）
 */
function baseColor_(flags, colors, i) {
  const usable = j => !(FLAG_STYLES[flags[j]] && FLAG_STYLES[flags[j]].background) && GRAY_COLORS.indexOf(colors[j] || '') < 0;
  for (let j = i - 1; j >= 0; j--) if (usable(j)) return colors[j];
  for (let j = i + 1; j < colors.length; j++) if (usable(j)) return colors[j];
  return null;
}

/** 色を小文字の #rrggbb に。白・未設定は null（色なし） */
function normalizeColor_(c) {
  const v = String(c || '').toLowerCase();
  return v === '' || v === '#ffffff' || v === 'white' ? null : v;
}

function menuUpdateSite() {
  const ui = SpreadsheetApp.getUi();
  try {
    const r = updateSiteWithLock_();
    ui.alert(r ? `サイト表示を更新しました。\n${r.from}行目から ${r.rows}行を表示` + (r.hidden ? `（× の ${r.hidden}行は除外）` : '')
      : '別の更新が動いていたので、少し待ってからもう一度押してください。');
  } catch (err) {
    ui.alert(`サイト表示を更新できませんでした。\n${err.message}`);
  }
}

/**
 * 1時間ごとの自動更新を作る（何回実行しても1つだけ）
 */
function setupSiteTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'refreshSite')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('refreshSite').timeBased().everyHours(REFRESH_HOURS).create();
  updateSiteWithLock_();
  try {
    SpreadsheetApp.getUi().alert(`${REFRESH_HOURS}時間ごとにサイト表示を更新するように設定しました。`);
  } catch (e) { /* エディタから実行したとき */ }
}

/**
 * 自動更新を止める
 */
function removeSiteTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'refreshSite')
    .forEach(t => ScriptApp.deleteTrigger(t));
}

function refreshSite() {
  updateSiteWithLock_();
}

function updateSiteWithLock_() {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(20000)) return null;
  try {
    return updateSite_();
  } finally {
    lock.releaseLock();
  }
}


// ===== 本体 =====

/**
 * 工事Index を見た目ごと「サイト表示」へ写す
 * @return {{from: number, rows: number, hidden: number}} 表示を始めた行・表示した行数・除いた行数
 */
function updateSite_() {

  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const src = ss.getSheetByName(SOURCE_SHEET);
  if (!src) throw new Error(`シート「${SOURCE_SHEET}」がありません`);
  const dst = ss.getSheetByName(SITE_SHEET) || ss.insertSheet(SITE_SHEET, ss.getSheets().length);

  const cols = src.getMaxColumns();
  const last = Math.max(src.getLastRow(), HEADER_ROWS);

  // 写す行を決める
  const body = last > HEADER_ROWS ? src.getRange(HEADER_ROWS + 1, 1, last - HEADER_ROWS, cols).getDisplayValues() : [];
  const marks = body.map(r => String(r[MARK_COL - 1]).trim());
  const star = marks.indexOf(START_MARK);
  const fromIdx = Math.max(star, 0);
  const rows = [];
  for (let r = 1; r <= HEADER_ROWS; r++) rows.push(r);
  let hidden = 0;
  for (let i = fromIdx; i < body.length; i++) {
    if (marks[i] === HIDE_MARK) { hidden++; continue; }
    rows.push(HEADER_ROWS + 1 + i);
  }

  // サイト表示を空にして、行数・列数を合わせる
  const all = dst.getRange(1, 1, dst.getMaxRows(), dst.getMaxColumns());
  all.breakApart();
  all.clearDataValidations();
  dst.clear();
  dst.clearConditionalFormatRules();
  dst.setFrozenRows(0);
  dst.setFrozenColumns(0);
  const need = rows.length + SPARE_ROWS;
  if (dst.getMaxRows() > need) dst.deleteRows(need + 1, dst.getMaxRows() - need);
  else if (dst.getMaxRows() < need) dst.insertRowsAfter(dst.getMaxRows(), need - dst.getMaxRows());
  if (dst.getMaxColumns() < cols) dst.insertColumnsAfter(dst.getMaxColumns(), cols - dst.getMaxColumns());

  // 続いている行はまとめて写す（値・書式・セル色・文字色・リンク・結合・条件付き書式）
  let destRow = 1;
  rowRuns_(rows).forEach(run => {
    src.getRange(run.start, 1, run.length, cols).copyTo(dst.getRange(destRow, 1));
    destRow += run.length;
  });

  // 列の幅・行の高さ・固定・枠線・隠した列
  src.getRange(1, 1, 1, cols).copyTo(dst.getRange(1, 1), SpreadsheetApp.CopyPasteType.PASTE_COLUMN_WIDTHS, false);
  sameRuns_(rows.map(r => src.getRowHeight(r))).forEach(run => dst.setRowHeights(run.index + 1, run.length, run.value));
  dst.setRowHeights(rows.length + 1, SPARE_ROWS, DEFAULT_ROW_HEIGHT);
  for (let c = 1; c <= cols; c++) {
    if (src.isColumnHiddenByUser(c)) dst.hideColumns(c); else dst.showColumns(c);
  }
  dst.setFrozenRows(Math.min(src.getFrozenRows(), HEADER_ROWS));
  dst.setFrozenColumns(src.getFrozenColumns());
  dst.setHiddenGridlines(src.hasHiddenGridlines());

  // ★ の印は見せない
  if (star >= 0) dst.getRange(HEADER_ROWS + 1, MARK_COL).clearContent();

  // サイトに出さない列（S列フラグ・V列請求金額・W列今期累計）：中身・メモ・プルダウンを消して、列を隠す
  SITE_HIDDEN_COLS.filter(c => c <= cols).forEach(c => {
    dst.getRange(1, c, dst.getMaxRows(), 1).clearContent().clearNote().clearDataValidations();
    dst.hideColumns(c);
  });

  return { from: HEADER_ROWS + 1 + fromIdx, rows: rows.length - HEADER_ROWS, hidden };
}

/**
 * 行番号の並びを、続いている区間に分ける → [{start, length}]
 */
function rowRuns_(rows) {
  const runs = [];
  rows.forEach(r => {
    const prev = runs[runs.length - 1];
    if (prev && r === prev.start + prev.length) prev.length++;
    else runs.push({ start: r, length: 1 });
  });
  return runs;
}

/**
 * 値の並びを、同じ値が続く区間に分ける → [{value, index, length}]
 */
function sameRuns_(values) {
  const runs = [];
  values.forEach((v, i) => {
    const prev = runs[runs.length - 1];
    if (prev && v === prev.value) prev.length++;
    else runs.push({ value: v, index: i, length: 1 });
  });
  return runs;
}


// ===== 請求金額更新：V列（請求金額）・W列（今期累計） =====
//
// メニュー「サブメニュー ＞ 請求金額更新」→ 画面で集計月（今作業している月）を選ぶ →「計算する」
//  V列：その行の O列（請求金額）に数値があれば写す
//  W列：C列（指示書No）＋D列（連番）が同じ行の請求金額を、期首（7月）〜先月の月ファイルと、今月分の O列で合計する
//  期は7月〜翌年6月（27期＝2026年7月〜2027年6月）
//  月ファイルは「工事インデックス リンク一覧」の URL一覧から年・月で探す（Excel は一時的にスプレッドシートに変換して読む）
//  ※ Apps Script の「サービス」に Drive API を追加しておくこと

const LINKS_SPREADSHEET_ID = '1g-5goUi7qf7z4THuJ1zBrpaj8OCjtgd5FdGavXqmCck';   // 工事インデックス リンク一覧
const LINKS_LIST_SHEET = 'URL一覧';
const BILL_NO_COL = 3;          // C列：指示書No
const BILL_SEQ_COL = 4;         // D列：連番
const BILL_AMOUNT_COL = 15;     // O列：請求金額
const BILL_OUT_COL = 22;        // V列：請求金額（ここから2列：V・W）
const TERM_START_MONTH = 7;     // 期首の月
const BILL_LAST_KEY = 'BILLING_LAST_MONTH';
const BILL_CACHE_HEAD = 'BILLING_CACHE_';

function menuBillingUpdate() {
  const html = HtmlService.createHtmlOutput(BILLING_DIALOG_HTML).setWidth(460).setHeight(400);
  SpreadsheetApp.getUi().showModalDialog(html, '請求金額更新');
}

/** 画面を開いたとき：プルダウンの中身と、最初に選んでおく月 */
function billingDialogData() {
  const options = billingOptions_(new Date());
  const last = PropertiesService.getDocumentProperties().getProperty(BILL_LAST_KEY);
  const now = new Date();
  const today = ymKey_(now.getFullYear(), now.getMonth() + 1);
  const selected = options.some(o => o.value === last) ? last : today;
  return { options, selected };
}

/** 月を選んだとき：期と、足す月ファイルの一覧 */
function billingPlan(ym) {
  const { y, m } = parseYm_(ym);
  const index = monthFileIndex_();
  const months = previousMonthsInTerm_(y, m).map(p => {
    const f = index[ymKey_(p.y, p.m)];
    return { label: `${p.y}年${p.m}月`, found: !!f, name: f ? f.name : '' };
  });
  const ts = termStartYear_(y, m);
  return { ki: termNumber_(y, m), term: `${ts}年7月〜${ts + 1}年6月`, current: `${y}年${m}月`, months };
}

/** 「計算する」：V列・W列を書く */
function billingRun(ym) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('別の処理が動いています。少し待ってからもう一度押してください。');
  try {
    const r = billingUpdate_(ym);
    PropertiesService.getDocumentProperties().setProperty(BILL_LAST_KEY, ym);
    const lines = [`${r.current}（${r.ki}期）で計算しました。`, `V列・W列を書いた行：${r.rows}行`, `足した月ファイル：${r.used.length ? r.used.join('・') : 'なし（今月分だけ）'}`];
    if (r.missing.length) lines.push(`見つからなかった月：${r.missing.join('・')}（0円として計算）`);
    return lines.join('\n');
  } finally {
    lock.releaseLock();
  }
}

/** 計算の本体 */
function billingUpdate_(ym) {
  const { y, m } = parseYm_(ym);
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SOURCE_SHEET);
  if (!sheet) throw new Error(`シート「${SOURCE_SHEET}」がありません`);

  // 期首〜先月の月ファイルを読み、工事ごとの請求金額を足す
  const index = monthFileIndex_();
  const prev = {}, used = [], missing = [];
  previousMonthsInTerm_(y, m).forEach(p => {
    const f = index[ymKey_(p.y, p.m)];
    if (!f) { missing.push(`${p.y}年${p.m}月`); return; }
    const sums = monthFileSums_(f.id);
    Object.keys(sums).forEach(k => { prev[k] = (prev[k] || 0) + sums[k]; });
    used.push(`${p.y}年${p.m}月`);
  });

  // main の各行：V＝今月の請求金額、W＝前の月まで＋今月
  const last = sheet.getLastRow();
  let rows = 0;
  if (last >= FLAG_FIRST_ROW) {
    const n = last - FLAG_FIRST_ROW + 1;
    const ids = sheet.getRange(FLAG_FIRST_ROW, BILL_NO_COL, n, 2).getDisplayValues();
    const amounts = sheet.getRange(FLAG_FIRST_ROW, BILL_AMOUNT_COL, n, 1).getValues();
    const out = ids.map((r, i) => {
      const now = amountOf_(amounts[i][0]);
      const key = billKey_(r[0], r[1]);
      const before = key ? (prev[key] || 0) : 0;
      if (now !== null || before) rows++;
      return [now === null ? '' : now, key && (now !== null || before) ? before + (now || 0) : ''];
    });
    sheet.getRange(FLAG_FIRST_ROW, BILL_OUT_COL, n, 2).setValues(out);
  }
  return { current: `${y}年${m}月`, ki: termNumber_(y, m), rows, used, missing };
}

/** 月ファイル1つを読み、工事（指示書No＋連番）ごとの請求金額の合計を返す。更新されていなければ前回の結果を使う */
function monthFileSums_(fileId) {
  const file = DriveApp.getFileById(fileId);
  const updated = file.getLastUpdated().getTime();
  const props = PropertiesService.getDocumentProperties();
  const cacheKey = BILL_CACHE_HEAD + fileId;
  try {
    const cached = JSON.parse(props.getProperty(cacheKey) || 'null');
    if (cached && cached.updated === updated) return cached.sums;
  } catch (e) { /* 読めなければ読み直す */ }

  let ss, tempId = null;
  if (file.getMimeType() === MimeType.GOOGLE_SHEETS) {
    ss = SpreadsheetApp.openById(fileId);
  } else {
    tempId = convertToSheet_(fileId);
    ss = SpreadsheetApp.openById(tempId);
  }
  try {
    const sheet = ss.getSheetByName(SOURCE_SHEET) || ss.getSheets()[0];
    const values = sheet.getDataRange().getDisplayValues();
    let head = values.findIndex(r => String(r[BILL_NO_COL - 1]).indexOf('指示書') >= 0);
    if (head < 0) head = 0;
    const sums = {};
    values.slice(head + 1).forEach(r => {
      const key = billKey_(r[BILL_NO_COL - 1], r[BILL_SEQ_COL - 1]);
      const a = amountOf_(r[BILL_AMOUNT_COL - 1]);
      if (key && a !== null) sums[key] = (sums[key] || 0) + a;
    });
    try { props.setProperty(cacheKey, JSON.stringify({ updated, sums })); } catch (e) { /* 覚えられなくても計算は続ける */ }
    return sums;
  } finally {
    if (tempId) DriveApp.getFileById(tempId).setTrashed(true);   // 変換した一時ファイルは消す
  }
}

/** Excel をスプレッドシートに変換した一時ファイルをマイドライブに作り、その ID を返す（Drive API が必要） */
function convertToSheet_(fileId) {
  if (typeof Drive === 'undefined') {
    throw new Error('月ファイル（Excel）を読むには、Apps Script の「サービス」に Drive API を追加してください。');
  }
  const name = '一時_請求金額集計';
  const isV3 = typeof Drive.Files.create === 'function';
  const meta = isV3 ? { name, mimeType: MimeType.GOOGLE_SHEETS, parents: ['root'] }
    : { title: name, mimeType: MimeType.GOOGLE_SHEETS, parents: [{ id: 'root' }] };
  return Drive.Files.copy(meta, fileId, { supportsAllDrives: true }).id;
}

/** リンク一覧の URL一覧から「年-月 → 月ファイル」を作る。同じ年月が2行あれば下の行（R の版）を使う */
function monthFileIndex_() {
  const sheet = SpreadsheetApp.openById(LINKS_SPREADSHEET_ID).getSheetByName(LINKS_LIST_SHEET);
  if (!sheet) throw new Error(`工事インデックス リンク一覧に「${LINKS_LIST_SHEET}」シートがありません`);
  const last = sheet.getLastRow();
  const index = {};
  if (last < 2) return index;
  sheet.getRange(2, 2, last - 1, 5).getDisplayValues().forEach(r => {   // B 年・C 月・D ファイル名・E 区分・F URL
    const y = Number(r[0]), m = Number(r[1]);
    const id = (String(r[4]).match(/\/d\/([-\w]{10,})/) || [])[1];
    if (y && m && id) index[ymKey_(y, m)] = { id, name: r[2] };
  });
  return index;
}

/** プルダウン：前の期の7月〜今の期の6月（24か月）。年が進むと自動で進む */
function billingOptions_(today) {
  const start = termStartYear_(today.getFullYear(), today.getMonth() + 1) - 1;
  const list = [];
  for (let i = 0; i < 24; i++) {
    const y = start + Math.floor((TERM_START_MONTH - 1 + i) / 12);
    const m = (TERM_START_MONTH - 1 + i) % 12 + 1;
    list.push({ value: ymKey_(y, m), label: `${y}年${m}月（${termNumber_(y, m)}期）` });
  }
  return list;
}

/** 集計月の期首〜先月 */
function previousMonthsInTerm_(y, m) {
  const out = [];
  let yy = termStartYear_(y, m), mm = TERM_START_MONTH;
  while (!(yy === y && mm === m)) {
    out.push({ y: yy, m: mm });
    mm++;
    if (mm > 12) { mm = 1; yy++; }
  }
  return out;
}

function termStartYear_(y, m) { return m >= TERM_START_MONTH ? y : y - 1; }
function termNumber_(y, m) { return termStartYear_(y, m) + 1 - 2000; }   // 2026年7月〜2027年6月＝27期
function ymKey_(y, m) { return `${y}-${m}`; }
function parseYm_(ym) {
  const mt = String(ym).match(/^(\d{4})-(\d{1,2})$/);
  if (!mt) throw new Error(`集計月「${ym}」が読めません`);
  return { y: Number(mt[1]), m: Number(mt[2]) };
}

/** 工事の見分け：指示書No（空白を除く）＋連番（数字として。056 と 56 は同じ） */
function billKey_(no, seq) {
  const n = String(no || '').replace(/[\s　]/g, '');
  if (!/^\d+$/.test(n)) return '';
  const d = String(seq || '').replace(/[^\d]/g, '');
  return `${n}-${d === '' ? '' : Number(d)}`;
}

/** 金額：数値か「1,234」「¥1,234」を数値に。それ以外（空欄・文字）は null */
function amountOf_(v) {
  if (typeof v === 'number') return v;
  const t = String(v || '').replace(/[,，¥￥円\s]/g, '');
  return /^-?\d+(\.\d+)?$/.test(t) ? Number(t) : null;
}

const BILLING_DIALOG_HTML = `<!DOCTYPE html><html><head><base target="_top"><style>
body{font-family:"Hiragino Sans","Yu Gothic","Meiryo",sans-serif;font-size:13px;color:#1c2230;margin:12px}
label{font-weight:bold}select{font-size:14px;padding:4px;margin-left:6px}
.box{border:1px solid #d0d6e0;padding:8px 10px;margin-top:10px;min-height:120px;line-height:1.6}
.ok{color:#2c7a4b}.ng{color:#b3261e;font-weight:bold}.sub{color:#5a6375}
.btns{margin-top:12px;text-align:right}button{font-size:13px;padding:5px 14px;margin-left:6px}
#run{background:#1a66d9;color:#fff;border:0;border-radius:3px}#run:disabled{background:#9db8e8}
pre{white-space:pre-wrap;font-family:inherit;margin:0}
.mo{white-space:nowrap;display:inline-block;margin-right:8px}
</style></head><body>
<label for="ym">集計月（今作業している月）</label><select id="ym"></select>
<div class="box" id="plan">読み込み中…</div>
<div class="btns"><button id="cancel" onclick="google.script.host.close()">キャンセル</button><button id="run" disabled>計算する</button></div>
<script>
var sel=document.getElementById('ym'),plan=document.getElementById('plan'),run=document.getElementById('run');
function fail(e){plan.innerHTML='<span class="ng">'+String(e&&e.message||e)+'</span>';}
function showPlan(p){
  var h='<div>期：<b>'+p.ki+'期</b>（'+p.term+'）</div><div>足す月ファイル：';
  if(!p.months.length){h+='なし';}
  p.months.forEach(function(x){h+=(x.found?'<span class="ok mo">'+x.label+' ✓</span>':'<span class="ng mo">'+x.label+' ✗</span>')+' ';});
  h+='</div><div>今月分：工事インデックス_main の O列（'+p.current+'）</div>';
  if(p.months.some(function(x){return !x.found;}))h+='<div class="ng">✗ の月はファイルが見つかりません（0円として計算します）</div>';
  plan.innerHTML=h;run.disabled=false;
}
function load(){run.disabled=true;plan.textContent='読み込み中…';google.script.run.withSuccessHandler(showPlan).withFailureHandler(fail).billingPlan(sel.value);}
sel.onchange=load;
run.onclick=function(){run.disabled=true;sel.disabled=true;plan.textContent='計算中…（月ファイルの数によって1分ほどかかります）';
  google.script.run.withSuccessHandler(function(t){plan.innerHTML='<pre>'+t+'</pre>';document.getElementById('cancel').textContent='閉じる';})
  .withFailureHandler(function(e){fail(e);sel.disabled=false;}).billingRun(sel.value);};
google.script.run.withSuccessHandler(function(d){
  d.options.forEach(function(o){var op=document.createElement('option');op.value=o.value;op.textContent=o.label;if(o.value===d.selected)op.selected=true;sel.appendChild(op);});
  load();}).withFailureHandler(fail).billingDialogData();
</script></body></html>`;
