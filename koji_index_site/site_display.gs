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
 *  ・毎日 深夜1時台（転記用 GAS が書き足した行を反映）※「ポータル自動更新設定」を1回実行しておく
 *  ・メニュー「サブメニュー ＞ ポータル即時更新」
 *  更新の前に、日付が新しい月に変わる行の上（先月末の行）の下罫線を赤にする（B列の日付を見る）
 *
 * シートは作り直さず中身だけ入れ替えるので、「ウェブに公開」の埋め込みはそのまま使えます。
 *
 * 「サイト表示」には、S列（フラグ）・V列（請求金額）・W列（今期累計）を出さない（中身を消して列を隠す）。
 * 工事Index の「1行おきの色」（条件付き書式）は、main と同じ行に同じ色をセルの色として塗る（完工などのグレーも main と同じ）。
 *
 * 【フラグ】工事Index の S列（フラグ）をプルダウンで選ぶと、その行の B〜P列の書式を変えます（S列と V〜X列のセルの色も同じにする）。
 *  継続：文字をピンク（セルはもとの色）
 *  空欄（フラグを消す）：元に戻す（文字は黒、セルはもとの色）。I列（作業指示書）の文字は青
 *  完工：セルをグレー　／　中止・重複：セルを濃いグレー
 */

const SOURCE_SHEET = '工事Index';   // 元のシート
const SITE_SHEET = 'サイト表示';     // 表示用のシート（無ければ作る）
const HEADER_ROWS = 3;              // いつも写す見出しの行数（1〜3行目）
const MARK_COL = 1;                 // 目印を入れる列（A列）
const START_MARK = '★';             // この行から下を表示
const HIDE_MARK = '×';              // この行は表示しない
const SPARE_ROWS = 10;              // サイト表示の下に残す空行
const SITE_REFRESH_HOUR = 1;        // 自動更新：毎日この時台（深夜1時台）
const SITE_TIMEZONE = 'Asia/Tokyo';
const DATE_COL = 2;                 // B列：日付（月の区切りの赤線に使う）
const DEFAULT_ROW_HEIGHT = 21;

// フラグ（S列）と行の書式
const FLAG_COL = 19;                 // S列
const SITE_HIDDEN_COLS = [FLAG_COL, 22, 23, 24];   // サイト表示に出さない列：S（フラグ）・V（請求金額）・W（今期累計）・X（保存済み）
const FLAG_FIRST_ROW = 4;            // データは4行目から
const FORMAT_FIRST_COL = 2;          // B列
const FORMAT_LAST_COL = 16;          // P列
const TEXT_BLACK = '#000000';
const TEXT_PINK = '#FF4FA3';
const RESET_STYLE = { font: TEXT_BLACK, background: null };   // フラグを消したとき：元に戻す
const LINK_COL = 9;                  // I列：作業指示書（リンク）
const TEXT_LINK_BLUE = '#1155cc';    // フラグが空欄の行の I列の文字色
const FLAG_STYLES = {
  '継続':     { font: TEXT_PINK, background: null },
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
    .addItem('フラグ書式-再設定', 'menuApplyAllFlags')
    .addSeparator()
    .addItem('請求金額更新', 'menuBillingUpdate')
    .addItem('過去インデックス保存', 'menuArchive')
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
  // B列（日付）を変えたら、月の区切りの赤線を引き直す
  if (range.getColumn() <= DATE_COL && range.getLastColumn() >= DATE_COL) markMonthBordersSafe_(range.getSheet());
  // A列の ★・× を変えたら、サイト表示を更新
  if (range.getColumn() <= MARK_COL) updateSiteWithLock_();
}

/**
 * 日付（B列）が新しい月に変わる行の上（先月末の行）の下罫線を赤にする
 *  日付の順が前後している行（例：11月の中に10月の日付）は、それまでの一番新しい月より後の月になったときだけ区切る
 *  罫線は B列から、1行目（見出し）の最後の列まで
 */
function markMonthBorders_(sheet) {
  const last = sheet.getLastRow();
  if (last < FLAG_FIRST_ROW + 1) return 0;
  const header = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getDisplayValues()[0];
  let lastCol = header.length;
  while (lastCol > DATE_COL && String(header[lastCol - 1]).trim() === '') lastCol--;
  const dates = sheet.getRange(FLAG_FIRST_ROW, DATE_COL, last - FLAG_FIRST_ROW + 1, 1).getDisplayValues();
  let maxKey = 0, marked = 0;
  dates.forEach((r, i) => {
    const mt = String(r[0]).match(/(\d{4})\D(\d{1,2})\D\d{1,2}/);
    if (!mt) return;
    const key = Number(mt[1]) * 12 + Number(mt[2]);
    if (maxKey && key > maxKey) {
      const row = FLAG_FIRST_ROW + i - 1;   // 新しい月の最初の行の1つ上
      sheet.getRange(row, DATE_COL, 1, lastCol - DATE_COL + 1)
        .setBorder(null, null, true, null, null, null, '#ff0000', SpreadsheetApp.BorderStyle.SOLID_MEDIUM);
      marked++;
    }
    if (key > maxKey) maxKey = key;
  });
  return marked;
}

/** 罫線は見た目だけなので、失敗しても他の処理は止めない */
function markMonthBordersSafe_(sheet) {
  try { return markMonthBorders_(sheet); } catch (e) { console.log(`月の区切りの赤線を引けませんでした：${e.message}`); return 0; }
}

/**
 * メニュー「フラグ書式-再設定」：コピー・貼り付けや並べ替えのあとに使う
 */
function menuApplyAllFlags() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SOURCE_SHEET);
  const n = applyFlagRows_(sheet, FLAG_FIRST_ROW, sheet.getLastRow(), false);
  SpreadsheetApp.getUi().alert(`フラグの書式を付け直しました（${n}行）。`);
}

/**
 * first〜last 行の S列を読み、B〜P列の文字色・セルの色を付ける（S列と V〜X列のセルの色も同じにする）
 *  ・完工・中止・重複：セルをグレーにする。グレーにする直前の色を、S列のセルのメモに「元の色」として残す
 *  ・それ以外（継続・空欄）：
 *      グレーになっている行は、メモの「元の色」に戻す（塗りつぶし無しなら無しに戻す）。
 *      メモが無い（この版より前にグレーにした）行だけ、近くのグレーでない行の色を使う。
 *      グレーでない行は、セルの色はそのまま（文字色だけ変える）
 *  ・空欄の行は、I列（作業指示書）の文字を青にする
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
    if (flag === '') sheet.getRange(row, LINK_COL).setFontColor(TEXT_LINK_BLUE);
    if (style.background || isGray) {
      target.setBackground(background);
      sheet.getRange(row, BILL_OUT_COL, 1, SAVED_COL - BILL_OUT_COL + 1).setBackground(background);   // V・W・X も同じ色に（文字色は変えない）
    }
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
 * 毎日 深夜1時台の自動更新を作る（何回実行しても1つだけ。前の「1時間ごと」の設定も消える）
 */
function setupSiteTrigger() {
  ScriptApp.getProjectTriggers()
    .filter(t => t.getHandlerFunction() === 'refreshSite')
    .forEach(t => ScriptApp.deleteTrigger(t));
  ScriptApp.newTrigger('refreshSite').timeBased().atHour(SITE_REFRESH_HOUR).everyDays(1).inTimezone(SITE_TIMEZONE).create();
  updateSiteWithLock_();
  try {
    SpreadsheetApp.getUi().alert(`毎日 深夜${SITE_REFRESH_HOUR}時台にポータル（サイト表示）を更新するように設定しました。`);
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
  markMonthBordersSafe_(src);   // 月の区切りの赤線を引いてから写す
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

  // 1行おきの色（条件付き書式）は、main と同じ色をセルに塗って固定する（S列を消す・行が詰まると色が変わるため）
  bakeBanding_(src, dst, rows, last);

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
 * 工事Index の「1行おきの色」の条件付き書式（例：=AND(ROW()<>1,MOD(ROW(),2)=0,$S3<>"完工",$S3<>"中止",$S3<>"重複")）を、
 * サイト表示では条件付き書式でなく、セルの色として塗る。
 *  ・サイト表示は S列（フラグ）を消すので、そのままだと完工・中止・重複の行にも色が付き、グレーが見えなくなる
 *  ・× の行を除いたり ★ より上を写さないと行番号がずれ、1行おきの色の位置が main と変わる
 * そこで、main の行番号とフラグで「色が付くか」を決めて塗り、サイト表示からはその条件付き書式を外す。
 * 決まった形（ROW()<>1・MOD(ROW(),2)=0か1・$S列<>"文字"）だけでできた式のときだけ行い、ほかの条件付き書式はそのまま。
 * @param {number[]} rows サイト表示の1行目から順に、写した工事Index の行番号
 * @return {number} 塗った条件付き書式の数
 */
function bakeBanding_(src, dst, rows, last) {
  const flagCol = 'S';   // FLAG_COL の列名
  const flags = src.getMaxColumns() >= FLAG_COL
    ? src.getRange(1, FLAG_COL, last, 1).getDisplayValues().map(r => String(r[0]).trim()) : [];
  const bands = [];
  src.getConditionalFormatRules().forEach(rule => {
    const cond = rule.getBooleanCondition();
    if (!cond || cond.getCriteriaType() !== SpreadsheetApp.BooleanCriteria.CUSTOM_FORMULA) return;
    const formula = String(cond.getCriteriaValues()[0] || '');
    const f = formula.replace(/\s/g, '');
    const parity = f.match(/MOD\(ROW\(\),2\)=([01])/i);
    const color = cond.getBackground();
    if (!parity || !color) return;
    const skipRe = new RegExp('\\$' + flagCol + '\\d+<>"([^"]*)"', 'gi');
    const skip = [];
    let m;
    while ((m = skipRe.exec(f))) skip.push(m[1]);
    // 決まった形の部品だけでできているか（ほかの条件が入っていたら塗らない）
    const rest = f.replace(skipRe, '').replace(/MOD\(ROW\(\),2\)=[01]/i, '').replace(/ROW\(\)<>1/i, '');
    if (!/^=AND\(,*\)$/i.test(rest) && rest !== '=') return;
    bands.push({ formula, parity: Number(parity[1]), notRow1: /ROW\(\)<>1/i.test(f), skip, color,
      ranges: rule.getRanges().map(r => ({ row: r.getRow(), last: r.getLastRow(), col: r.getColumn(), width: r.getNumColumns() })) });
  });
  if (!bands.length) return 0;

  // サイト表示から、その条件付き書式を外す
  const formulas = bands.map(b => b.formula);
  dst.setConditionalFormatRules(dst.getConditionalFormatRules().filter(rule => {
    const cond = rule.getBooleanCondition();
    return !(cond && formulas.indexOf(String(cond.getCriteriaValues()[0] || '')) >= 0);
  }));

  // main で色が付く行（main の行番号の偶数・奇数、フラグ）だけ、同じ色を塗る
  bands.forEach(b => b.ranges.forEach(rg => {
    const range = dst.getRange(1, rg.col, rows.length, rg.width);
    const bgs = range.getBackgrounds();
    let changed = false;
    rows.forEach((srcRow, i) => {
      if (srcRow < rg.row || srcRow > rg.last) return;
      if (b.notRow1 && srcRow === 1) return;
      if (srcRow % 2 !== b.parity) return;
      if (b.skip.indexOf(flags[srcRow - 1] || '') >= 0) return;
      bgs[i] = bgs[i].map(() => b.color);
      changed = true;
    });
    if (changed) range.setBackgrounds(bgs);
  }));
  return bands.length;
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
    const f = monthFile_(index, p.y, p.m);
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
    const f = monthFile_(index, p.y, p.m);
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

/**
 * その年月の月ファイル：URL一覧にあればそれ、無ければ年のフォルダーから名前で探す
 * （過去インデックス保存の直後で、リンク一覧がまだ更新されていないときのため）
 */
function monthFile_(index, y, m) {
  const f = index[ymKey_(y, m)];
  if (f) return f;
  try {
    const year = findYearFolder_(y, false);
    if (!year.folder) return null;
    const name = archiveName_(y, m);
    for (const n of [name, name + '.xlsx']) {
      const it = year.folder.getFilesByName(n);
      if (it.hasNext()) { const file = it.next(); return { id: file.getId(), name: file.getName() }; }
    }
  } catch (e) { /* 見つからなければ null */ }
  return null;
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


// ===== 過去インデックス保存：当月分を月ファイルとして年のフォルダーに保管 =====
//
// メニュー「サブメニュー ＞ 過去インデックス保存」→ 画面で何月分かを選ぶ（最初は今日の先月）→「保存する」
//  保存する行（新しいファイルへ）：
//    継続             … 保存し、main の M・N・O 列（完了日・請求日・請求金額）を空にする（翌月用）
//                        さらに、保存した月とそれより前の月の行は、フラグを空欄にして行を水色（#c9daf8）にする（保存した月より後の行はそのまま）
//    完工・中止・重複 … 保存し、main の X列（保存済み）にチェック
//  行の月：B列の日付。日付の順が前後している行は、それまでの一番新しい月（月の区切りの赤線と同じ）
//  保存しない行：X列にチェック済みの行、フラグが空欄の行、一覧に無いフラグの行
//  新しいファイル：「工事インデックス　YYYY年M月」（Google スプレッドシート、A〜P列）
//  保存先：工事インデックス リンク一覧の「設定」シートの年のフォルダー。無ければ
//          「YYYY年・YYYY+1年工事インデックス ＞ YYYY年 工事インデックス」を作り、設定シートにも足す
//  安全策：保存前に main の控えを年のフォルダーの「900_Old_version」に作る。同じ名前のファイルがあれば、そこへ移す

const ARCHIVE_NAME_HEAD = '工事インデックス　';   // 全角スペース
const ARCHIVE_LAST_COL = 16;                       // P列まで保存
const SAVED_COL = 24;                              // X列：保存済み（チェック）
const SAVED_TITLE = '保存済み';
const OLD_FOLDER_NAME = '900_Old_version';
const LINKS_SETTINGS_SHEET = '設定';
const CARRY_FLAGS = ['継続'];
const DONE_FLAGS = ['完工', '中止', '重複'];
const CLEAR_COLS = [13, 14, 15];                   // M 完了日・N 請求日・O 請求金額
const STRIPE_COLOR = '#c9daf8';

function menuArchive() {
  const html = HtmlService.createHtmlOutput(ARCHIVE_DIALOG_HTML).setWidth(480).setHeight(430);
  SpreadsheetApp.getUi().showModalDialog(html, '過去インデックス保存');
}

/** 画面を開いたとき：プルダウンと、最初に選ぶ月（今日の先月） */
function archiveDialogData() {
  const now = new Date();
  let y = now.getFullYear(), m = now.getMonth();   // getMonth() は 0始まりなので、そのまま「先月」
  if (m === 0) { m = 12; y--; }
  return { options: billingOptions_(now), selected: ymKey_(y, m) };
}

/** 月を選んだとき：保存先・名前・行数 */
function archivePlan(ym) {
  const { y, m } = parseYm_(ym);
  const rows = classifyRows_(mainSheet_());
  const year = findYearFolder_(y, false);
  const name = archiveName_(y, m);
  let exists = false;
  if (year.folder) {
    const it = year.folder.getFilesByName(name);
    exists = it.hasNext();
  }
  return {
    name, folder: year.folder ? year.folder.getName() : `${y}年 工事インデックス（新しく作ります）`,
    reset: olderRows_(mainSheet_(), rows.carry, y, m).length,
    carry: rows.carry.length, done: rows.done.length, checked: rows.checked.length, blank: rows.blank.length, other: rows.other.length, exists
  };
}

/** 「保存する」 */
function archiveRun(ym) {
  const lock = LockService.getDocumentLock();
  if (!lock.tryLock(30000)) throw new Error('別の処理が動いています。少し待ってからもう一度押してください。');
  try {
    const r = archive_(ym);
    const lines = [`「${r.name}」を保存しました。`, `保存先：${r.folder}`,
      `保存した行：${r.saved}行（継続 ${r.carry}行・完工など ${r.done}行）`,
      `main：M・N・O列を空にした行 ${r.carry}行／X列にチェックした行 ${r.done}行`,
      `main：${r.y}年${r.m}月までの継続の行 ${r.reset}行を、フラグ空欄・水色にしました`,
      `main の控え：${OLD_FOLDER_NAME} に「${r.backup}」`];
    if (r.movedOld) lines.push(`同じ名前の古いファイルは ${OLD_FOLDER_NAME} へ移しました`);
    if (r.createdFolder) lines.push(`フォルダーを新しく作り、リンク一覧の設定シートに追加しました`);
    lines.push('', 'リンク一覧にも追加したので、ポータルにも数分で表示されます。', '必要なら続けて「請求金額更新」で翌月を計算してください。');
    return lines.join('\n');
  } finally {
    lock.releaseLock();
  }
}

/** 保存の本体 */
function archive_(ym) {
  const { y, m } = parseYm_(ym);
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  const sheet = mainSheet_();
  const rows = classifyRows_(sheet);
  const keep = rows.carry.concat(rows.done).sort((a, b) => a - b);
  if (!keep.length) throw new Error('保存する行がありません（フラグが入っていて、X列にチェックの無い行が対象です）');
  ensureSavedColumn_(sheet);   // X列「保存済み」が無ければ作る（列を右に足すだけなので、行の位置は変わらない）

  // 1. 保存先（無ければ作る）と、古い版の置き場
  const year = findYearFolder_(y, true);
  const oldFolder = childFolder_(year.folder, OLD_FOLDER_NAME, true);
  const name = archiveName_(y, m);

  // 2. main の控え（やり直し用）
  const stamp = Utilities.formatDate(new Date(), 'Asia/Tokyo', 'yyyyMMdd-HHmm');
  const backup = `${ss.getName()}　控え（${y}年${m}月保存前 ${stamp}）`;
  DriveApp.getFileById(ss.getId()).makeCopy(backup, oldFolder);

  // 3. 同じ名前のファイルがあれば古い版の置き場へ
  let movedOld = false;
  const same = year.folder.getFilesByName(name);
  while (same.hasNext()) {
    const f = same.next();
    f.setName(`${name}（旧 ${stamp}）`);
    f.moveTo(oldFolder);
    movedOld = true;
  }

  // 4. 新しいファイル：工事Index を書式・リンクごと写し、保存する行と A〜P 列だけにする
  const book = SpreadsheetApp.create(name);
  const copy = sheet.copyTo(book).setName(SOURCE_SHEET);
  book.getSheets().filter(s => s.getSheetId() !== copy.getSheetId()).forEach(s => book.deleteSheet(s));
  trimArchiveSheet_(copy, keep);
  DriveApp.getFileById(book.getId()).moveTo(year.folder);
  addToLinkList_(y, m, name, book.getUrl ? book.getUrl() : `https://docs.google.com/spreadsheets/d/${book.getId()}/edit`, year.folder.getName());

  // 5. main を翌月用に（新しいファイルができてから変える）
  rows.carry.forEach(r => CLEAR_COLS.forEach(c => sheet.getRange(r, c).clearContent()));
  rows.done.forEach(r => sheet.getRange(r, SAVED_COL).setValue(true).setHorizontalAlignment('center'));
  //    保存した月までの継続の行：フラグを空欄にし、行を水色に（保存した月より後の行はそのまま）
  const older = olderRows_(sheet, rows.carry, y, m);
  older.forEach(r => resetToBlue_(sheet, r));

  return { name, folder: year.folder.getName(), saved: keep.length, carry: rows.carry.length, done: rows.done.length, reset: older.length, y, m,
    backup, movedOld, createdFolder: year.created };
}

/**
 * rows のうち、行の月が y年m月まで（その月を含む）の行（B列の日付。順が前後している行は、それまでの一番新しい月）
 * 日付がまだ一度も出てこない行は対象にしない
 */
function olderRows_(sheet, rows, y, m) {
  if (!rows.length) return [];
  const last = sheet.getLastRow();
  const dates = sheet.getRange(FLAG_FIRST_ROW, DATE_COL, last - FLAG_FIRST_ROW + 1, 1).getDisplayValues();
  const keys = [];
  let maxKey = 0;
  dates.forEach(r => {
    const mt = String(r[0]).match(/(\d{4})\D(\d{1,2})\D\d{1,2}/);
    if (mt) maxKey = Math.max(maxKey, Number(mt[1]) * 12 + Number(mt[2]));
    keys.push(maxKey);
  });
  const limit = y * 12 + m;
  return rows.filter(r => { const k = keys[r - FLAG_FIRST_ROW]; return k > 0 && k <= limit; });
}

/** フラグを空欄にし、B〜P列・S列・V〜X列を水色、文字は黒（I列は青）、S列のメモ（元の色）を消す */
function resetToBlue_(sheet, row) {
  const flagCell = sheet.getRange(row, FLAG_COL);
  flagCell.clearContent().setNote('').setBackground(STRIPE_COLOR);
  sheet.getRange(row, FORMAT_FIRST_COL, 1, FORMAT_LAST_COL - FORMAT_FIRST_COL + 1).setBackground(STRIPE_COLOR).setFontColor(TEXT_BLACK);
  sheet.getRange(row, LINK_COL).setFontColor(TEXT_LINK_BLUE);
  sheet.getRange(row, BILL_OUT_COL, 1, SAVED_COL - BILL_OUT_COL + 1).setBackground(STRIPE_COLOR);   // V 請求金額・W 今期累計・X 保存済み
}

/** 写したシートを、保存する行と A〜P 列だけにする。しま模様は条件付き書式をセルの色に置き換えてから消す */
function trimArchiveSheet_(copy, keepRows) {
  const last = copy.getLastRow();
  // A列の ★・× とプルダウンは消す
  if (last >= FLAG_FIRST_ROW) copy.getRange(FLAG_FIRST_ROW, MARK_COL, last - FLAG_FIRST_ROW + 1, 1).clearContent().clearDataValidations();
  // 保存しない行を下から消す
  for (let r = last; r >= FLAG_FIRST_ROW; r--) {
    if (keepRows.indexOf(r) >= 0) continue;
    let top = r;
    while (top - 1 >= FLAG_FIRST_ROW && keepRows.indexOf(top - 1) < 0) top--;
    copy.deleteRows(top, r - top + 1);
    r = top;
  }
  // 残った行で、しま模様（偶数行の水色）をセルの色として残す。色の付いた行（水色のブロック・グレー）はそのまま
  const end = FLAG_FIRST_ROW + keepRows.length - 1;
  const width = ARCHIVE_LAST_COL - FORMAT_FIRST_COL + 1;
  for (let r = FLAG_FIRST_ROW; r <= end; r++) {
    if (r % 2 !== 0) continue;
    if (!normalizeColor_(copy.getRange(r, FORMAT_FIRST_COL).getBackground())) copy.getRange(r, FORMAT_FIRST_COL, 1, width).setBackground(STRIPE_COLOR);
  }
  copy.clearConditionalFormatRules();
  // Q列から右を消す（S フラグ・V・W・X など）
  const filter = copy.getFilter && copy.getFilter();
  if (filter) filter.remove();
  const maxCols = copy.getMaxColumns();
  if (maxCols > ARCHIVE_LAST_COL) copy.deleteColumns(ARCHIVE_LAST_COL + 1, maxCols - ARCHIVE_LAST_COL);
}

/** main の行を振り分ける（行番号のリスト） */
function classifyRows_(sheet) {
  const out = { carry: [], done: [], checked: [], blank: [], other: [] };
  const last = sheet.getLastRow();
  if (last < FLAG_FIRST_ROW) return out;
  const n = last - FLAG_FIRST_ROW + 1;
  const flags = sheet.getRange(FLAG_FIRST_ROW, FLAG_COL, n, 1).getDisplayValues();
  const saved = sheet.getMaxColumns() >= SAVED_COL ? sheet.getRange(FLAG_FIRST_ROW, SAVED_COL, n, 1).getValues() : [];
  const data = sheet.getRange(FLAG_FIRST_ROW, FORMAT_FIRST_COL, n, width_()).getDisplayValues();
  for (let i = 0; i < n; i++) {
    const row = FLAG_FIRST_ROW + i;
    if (data[i].every(v => String(v).trim() === '')) continue;   // 空行
    const flag = String(flags[i][0]).trim();
    const isSaved = saved[i] && (saved[i][0] === true || String(saved[i][0]).toUpperCase() === 'TRUE');
    if (isSaved) out.checked.push(row);
    else if (flag === '') out.blank.push(row);
    else if (CARRY_FLAGS.indexOf(flag) >= 0) out.carry.push(row);
    else if (DONE_FLAGS.indexOf(flag) >= 0) out.done.push(row);
    else out.other.push(row);
  }
  return out;
}
function width_() { return ARCHIVE_LAST_COL - FORMAT_FIRST_COL + 1; }

/** X列「保存済み」が無ければ作る（見出し・チェックボックス・中央寄せ・フィルターの範囲） */
function ensureSavedColumn_(sheet) {
  if (sheet.getMaxColumns() < SAVED_COL) sheet.insertColumnsAfter(sheet.getMaxColumns(), SAVED_COL - sheet.getMaxColumns());
  // チェックボックスはいつも中央に（列を足したとき W列の寄せ方を受け継ぐため、そろえ直す）
  sheet.getRange(FLAG_FIRST_ROW, SAVED_COL, sheet.getMaxRows() - FLAG_FIRST_ROW + 1, 1).setHorizontalAlignment('center');
  const head = sheet.getRange(1, SAVED_COL);
  if (String(head.getDisplayValue()).trim() === SAVED_TITLE) return;
  sheet.getRange(1, SAVED_COL - 1, 3, 1).copyTo(sheet.getRange(1, SAVED_COL, 3, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
  head.setValue(SAVED_TITLE);
  const rule = SpreadsheetApp.newDataValidation().requireCheckbox().build();
  sheet.getRange(FLAG_FIRST_ROW, SAVED_COL, sheet.getMaxRows() - FLAG_FIRST_ROW + 1, 1).setDataValidation(rule);
  const filter = sheet.getFilter();
  if (filter && filter.getRange().getLastColumn() < SAVED_COL) {
    const r = filter.getRange();
    filter.remove();
    sheet.getRange(r.getRow(), 1, r.getNumRows(), SAVED_COL).createFilter();
  }
}

/** 年のフォルダー：リンク一覧の設定シートから探す。create なら無いときに作って設定シートに足す */
function findYearFolder_(y, create) {
  const settings = SpreadsheetApp.openById(LINKS_SPREADSHEET_ID).getSheetByName(LINKS_SETTINGS_SHEET);
  if (!settings) throw new Error(`工事インデックス リンク一覧に「${LINKS_SETTINGS_SHEET}」シートがありません`);
  const rows = settings.getLastRow() >= 2 ? settings.getRange(2, 1, settings.getLastRow() - 1, 3).getDisplayValues() : [];
  let known = null;
  for (const r of rows) {
    const yy = Number(String(r[0]).replace(/[^\d]/g, ''));
    if (!yy) break;
    const id = folderIdOfUrl_(r[2]);
    if (!id || String(r[1]).trim() !== '') continue;   // 区分 R などは使わない
    if (yy === y) return { folder: DriveApp.getFolderById(id), created: false };
    known = known || id;
  }
  if (!create) return { folder: null, created: false };
  if (!known) throw new Error(`設定シートに年のフォルダーが1つも無いため、${y}年のフォルダーの場所が決められません`);

  // 既にある年のフォルダー → その親（2年ごとのフォルダー）→ その親（共有ドライブ）の下に作る
  const root = DriveApp.getFolderById(known).getParents().next().getParents().next();
  const g = y % 2 === 0 ? y : y - 1;
  const group = childFolder_(root, `${g}年・${g + 1}年工事インデックス`, true);
  const folder = childFolder_(group, `${y}年　工事インデックス`, false) || childFolder_(group, `${y}年 工事インデックス`, true);   // 全角・半角のどちらの空白でも
  settings.appendRow([y, '', folder.getUrl(), `${ARCHIVE_NAME_HEAD}${y}年（過去インデックス保存で作成）`]);
  return { folder, created: true };
}

/** リンク一覧の URL一覧に1行足す（次の自動更新でも同じ内容に書き直される） */
function addToLinkList_(y, m, name, url, folderName) {
  try {
    const list = SpreadsheetApp.openById(LINKS_SPREADSHEET_ID).getSheetByName(LINKS_LIST_SHEET);
    if (list) list.getRange(list.getLastRow() + 1, 2, 1, 7).setValues([[y, m, name, '', url, folderName, new Date()]]);
  } catch (e) { /* 足せなくても保存は済んでいる。リンク一覧の次の更新で載る */ }
}

function childFolder_(parent, name, create) {
  const it = parent.getFoldersByName(name);
  if (it.hasNext()) return it.next();
  return create ? parent.createFolder(name) : null;
}
function folderIdOfUrl_(url) {
  const t = String(url || '').trim();
  const mt = t.match(/folders\/([-\w]{10,})/) || t.match(/[?&]id=([-\w]{10,})/) || t.match(/^([-\w]{10,})$/);
  return mt ? mt[1] : '';
}
function archiveName_(y, m) { return `${ARCHIVE_NAME_HEAD}${y}年${m}月`; }
function mainSheet_() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SOURCE_SHEET);
  if (!sheet) throw new Error(`シート「${SOURCE_SHEET}」がありません`);
  return sheet;
}

const ARCHIVE_DIALOG_HTML = `<!DOCTYPE html><html><head><base target="_top"><style>
body{font-family:"Hiragino Sans","Yu Gothic","Meiryo",sans-serif;font-size:13px;color:#1c2230;margin:12px}
label{font-weight:bold}select{font-size:14px;padding:4px;margin-left:6px}
.box{border:1px solid #d0d6e0;padding:8px 10px;margin-top:10px;min-height:170px;line-height:1.7}
.ng{color:#b3261e;font-weight:bold}.warn{color:#b5531d}.sub{color:#5a6375}
.btns{margin-top:12px;text-align:right}button{font-size:13px;padding:5px 14px;margin-left:6px}
#run{background:#1a66d9;color:#fff;border:0;border-radius:3px}#run:disabled{background:#9db8e8}
pre{white-space:pre-wrap;font-family:inherit;margin:0}
</style></head><body>
<label for="ym">何月分</label><select id="ym"></select>
<div class="box" id="plan">読み込み中…</div>
<div class="btns"><button id="cancel" onclick="google.script.host.close()">キャンセル</button><button id="run" disabled>保存する</button></div>
<script>
var sel=document.getElementById('ym'),plan=document.getElementById('plan'),run=document.getElementById('run');
function fail(e){plan.innerHTML='<span class="ng">'+String(e&&e.message||e)+'</span>';}
function showPlan(p){
  var h='<div>保存先：<b>'+p.folder+'</b></div><div>名前：<b>'+p.name+'</b></div>'
   +'<div>保存する行：継続 <b>'+p.carry+'行</b>（main の M・N・O を空に）／完工・中止・重複 <b>'+p.done+'行</b>（main の X列にチェック）</div>'
   +'<div>保存後：この月までの継続 <b>'+p.reset+'行</b>は、main でフラグを空欄にして水色にします（翌月からの行はそのまま）</div>'
   +'<div class="sub">保存しない行：X列チェック済み '+p.checked+'行／フラグ空欄 '+p.blank+'行'+(p.other?'／一覧に無いフラグ '+p.other+'行':'')+'</div>';
  if(p.exists)h+='<div class="warn">⚠ 同じ名前のファイルがあります。古い方は 900_Old_version へ移します</div>';
  if(p.blank)h+='<div class="warn">フラグが空欄の行は保存されません。保存したい行はフラグを入れてから押してください</div>';
  h+='<div class="sub">保存の前に、main の控えを 900_Old_version に作ります</div>';
  plan.innerHTML=h;run.disabled=(p.carry+p.done)===0;
}
function load(){run.disabled=true;plan.textContent='読み込み中…';google.script.run.withSuccessHandler(showPlan).withFailureHandler(fail).archivePlan(sel.value);}
sel.onchange=load;
run.onclick=function(){run.disabled=true;sel.disabled=true;plan.textContent='保存中…（1分ほどかかることがあります）';
  google.script.run.withSuccessHandler(function(t){plan.innerHTML='<pre>'+t+'</pre>';document.getElementById('cancel').textContent='閉じる';})
  .withFailureHandler(function(e){fail(e);sel.disabled=false;}).archiveRun(sel.value);};
google.script.run.withSuccessHandler(function(d){
  d.options.forEach(function(o){var op=document.createElement('option');op.value=o.value;op.textContent=o.label;if(o.value===d.selected)op.selected=true;sel.appendChild(op);});
  load();}).withFailureHandler(fail).archiveDialogData();
</script></body></html>`;
