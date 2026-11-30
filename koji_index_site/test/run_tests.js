/**
 * site_display.gs の動作確認（node koji_index_site/test/run_tests.js）
 * SpreadsheetApp を簡易的な模擬オブジェクトに置き換えて動かす
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');
const same = (a, e, m) => assert.deepStrictEqual(JSON.parse(JSON.stringify(a)), e, m);

class Sheet {
  constructor(name, rows) {
    this.name = name; this.cells = rows.map(r => r.slice()); this.maxRows = Math.max(rows.length, 30); this.maxCols = 24;
    this.formats = {}; this.heights = {}; this.widths = {}; this.hiddenCols = {}; this.frozen = [0, 0]; this.gridHidden = false; this.cf = 0; this.fonts = {}; this.bgs = {}; this.notes = {};
  }
  getName() { return this.name; }
  get(r, c) { return (this.cells[r - 1] || [])[c - 1] ?? ''; }
  set(r, c, v) { while (this.cells.length < r) this.cells.push([]); this.cells[r - 1][c - 1] = v; }
  getLastRow() { let l = 0; this.cells.forEach((r, i) => { if (r.some(v => v !== '' && v !== undefined)) l = i + 1; }); return l; }
  getMaxRows() { return this.maxRows; }
  getMaxColumns() { return this.maxCols; }
  insertRowsAfter(a, n) { this.maxRows += n; }
  insertColumnsAfter(a, n) { this.maxCols += n; }
  deleteRows(s, n) {
    this.cells.splice(s - 1, n); this.maxRows -= n;
    const h = {}; Object.keys(this.heights).map(Number).forEach(k => { if (k < s) h[k] = this.heights[k]; else if (k >= s + n) h[k - n] = this.heights[k]; }); this.heights = h;
  }
  clear() { this.cells = []; this.formats = {}; }
  clearConditionalFormatRules() { this.cf = 0; }
  setFrozenRows(n) { this.frozen[0] = n; } setFrozenColumns(n) { this.frozen[1] = n; }
  getFrozenRows() { return this.frozen[0]; } getFrozenColumns() { return this.frozen[1]; }
  hasHiddenGridlines() { return this.gridHidden; } setHiddenGridlines(b) { this.gridHidden = b; }
  getRowHeight(r) { return this.heights[r] || 21; }
  setRowHeights(s, n, h) { if (s + n - 1 > this.maxRows) throw new Error('行の高さが範囲外'); for (let i = 0; i < n; i++) this.heights[s + i] = h; }
  isColumnHiddenByUser(c) { return !!this.hiddenCols[c]; }
  hideColumns(c) { this.hiddenCols[c] = true; } showColumns(c) { delete this.hiddenCols[c]; }
  getRange(r, c, nr = 1, nc = 1) {
    const s = this;
    if (r + nr - 1 > s.maxRows) throw new Error(`範囲外 ${s.name} ${r + nr - 1}行`);
    return {
      getNotes: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => s.notes[`${r + i},${c + j}`] || '')),
      setNote(v) { if (v) s.notes[`${r},${c}`] = v; else delete s.notes[`${r},${c}`]; return this; },
      getValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => s.get(r + i, c + j))),
      setValues(v) { v.forEach((row, i) => row.forEach((x, j) => s.set(r + i, c + j, x))); return this; },
      getBackgrounds: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => s.bgs[`${r + i},${c + j}`] || '#ffffff')),
      getDisplayValues: () => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => String(s.get(r + i, c + j)))),
      breakApart() { return this; }, clearDataValidations() { return this; },
      clearContent() { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) if (s.get(r + i, c + j) !== '') s.set(r + i, c + j, ''); return this; },
      clearNote() { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) delete s.notes[`${r + i},${c + j}`]; return this; },
      copyTo(dest, type) {
        const d = dest.getSheet(), dr = dest.getRow(), dc = dest.getColumn();
        if (type === 'PASTE_COLUMN_WIDTHS') { for (let j = 0; j < nc; j++) d.widths[dc + j] = s.widths[c + j] || 100; return; }
        if (dr + nr - 1 > d.maxRows) throw new Error('貼り付けが範囲外');
        for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) {
          d.set(dr + i, dc + j, s.get(r + i, c + j));
          const f = s.formats[`${r + i},${c + j}`]; if (f) d.formats[`${dr + i},${dc + j}`] = f;
        }
        d.cf += s.cf;
      },
      getSheet: () => s, getRow: () => r, getColumn: () => c, getLastRow: () => r + nr - 1, getLastColumn: () => c + nc - 1,
      setFontColor(v) { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) s.fonts[`${r + i},${c + j}`] = v; return this; },
      setBackground(v) { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) { if (v === null) delete s.bgs[`${r + i},${c + j}`]; else s.bgs[`${r + i},${c + j}`] = v; } return this; }
    };
  }
}

function world() {
  const row = (no, seq, name) => ['', '2026/11/02', no, seq, '加藤', 'メイラ', '林', '随時', '作業指示書', '', name, '', '', '', '', '', '', ''];
  const head = ['w', '日付', '指示書No', '', '担当者', '元請業者', '担当者', '締日', 'リンク先', '工事個所', '工事名'];
  const src = new Sheet('工事Index', [head, [], [], row('2612510', '001', '10月の工事1'), row('2663410', '002', '10月の工事2'),
    row('2661511', '001', '11月の工事1'), row('', '', 'テスト'), row('2600011', '002', '11月の工事2')]);
  src.formats['1,2'] = '青地・白太字'; src.formats['6,9'] = 'リンク'; src.formats['6,11'] = '赤文字';
  src.widths = { 1: 20, 2: 90, 11: 300 }; src.heights = { 1: 40, 6: 30 }; src.frozen = [1, 0]; src.gridHidden = true; src.hiddenCols = { 13: true }; src.cf = 1;
  const sheets = [src];
  const ss = { getSheetByName: n => sheets.find(s => s.name === n) || null, getSheets: () => sheets,
    insertSheet: (n, i) => { const s = new Sheet(n, []); sheets.splice(i, 0, s); return s; } };
  return { src, ss, sheets };
}

function load(w) {
  const alerts = [], triggers = [], menus = [], dialogs = [], copies = [], trashed = [], props = w.props || (w.props = {});
  const ctx = {
    SpreadsheetApp: { getActiveSpreadsheet: () => w.ss, CopyPasteType: { PASTE_COLUMN_WIDTHS: 'PASTE_COLUMN_WIDTHS' },
      getUi: () => ({ alert: m => alerts.push(m), showModalDialog: (h, t) => dialogs.push(t),
        createMenu: name => { const mn = { addItem(l, f) { menus.push([name, l, f]); return mn; }, addSeparator() { return mn; }, addToUi() {} }; return mn; } }),
      openById: id => { const f = (w.remote || {})[id]; if (!f) throw new Error('no file ' + id); return f; } },
    HtmlService: { createHtmlOutput: h => ({ setWidth() { return this; }, setHeight() { return this; }, html: h }) },
    PropertiesService: { getDocumentProperties: () => ({ getProperty: k => (k in props ? props[k] : null), setProperty: (k, v) => { props[k] = v; } }) },
    MimeType: { GOOGLE_SHEETS: 'application/vnd.google-apps.spreadsheet' },
    DriveApp: { getFileById: id => { const f = (w.driveFiles || {})[id]; if (!f) throw new Error('no drive file ' + id);
      return { getLastUpdated: () => new Date(f.updated), getMimeType: () => f.mime, setTrashed: t => { f.trashed = t; trashed.push(id); } }; } },
    Drive: w.noDriveApi ? undefined : { Files: { create() {}, copy: (meta, id) => { copies.push([id, meta]); const tid = 'tmp-' + id;
      w.remote[tid] = w.remote[id]; w.driveFiles[tid] = { updated: 0, mime: meta.mimeType }; return { id: tid }; } } },
    LockService: { getDocumentLock: () => ({ tryLock: () => true, releaseLock() {} }) },
    ScriptApp: { getProjectTriggers: () => triggers.slice(), deleteTrigger: t => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: fn => { const b = { timeBased: () => b, everyHours: () => b, create: () => triggers.push({ getHandlerFunction: () => fn }) }; return b; } }
  };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'site_display.gs'), 'utf8'), ctx);
  return { gas: ctx, alerts, triggers, menus, dialogs, copies, trashed, props };
}

const tests = [];
const test = (n, f) => tests.push([n, f]);
const col = (s, c) => s.cells.map(r => r[c - 1] || '');

test('★の行から下を、見出し・書式・色・幅・高さごと写し、×の行は除く', () => {
  const w = world(); w.src.set(6, 1, '★'); w.src.set(7, 1, '×');
  const { gas, alerts } = load(w);
  gas.menuUpdateSite();
  const d = w.ss.getSheetByName('サイト表示');
  assert.strictEqual(w.sheets[1], d, '工事Index の右に作る');
  same(col(d, 11), ['工事名', '', '', '11月の工事1', '11月の工事2']);
  same([d.get(1, 1), d.get(4, 1), w.src.get(6, 1)], ['w', '', '★']);
  same([d.formats['1,2'], d.formats['4,9'], d.formats['4,11']], ['青地・白太字', 'リンク', '赤文字']);
  same([d.widths[1], d.widths[11], d.heights[1], d.heights[4], d.heights[5]], [20, 300, 40, 30, 21]);
  same([d.frozen[0], d.gridHidden, d.isColumnHiddenByUser(13), d.cf > 0, d.getMaxRows()], [1, true, true, true, 15]);
  assert.match(alerts[0], /6行目から 2行を表示（× の 1行は除外）/);
});

test('★が無ければ4行目から。行が減っても前の内容・高さが残らない', () => {
  const w = world(); const { gas } = load(w);
  gas.refreshSite();
  const d = w.ss.getSheetByName('サイト表示');
  same(col(d, 11), ['工事名', '', '', '10月の工事1', '10月の工事2', '11月の工事1', 'テスト', '11月の工事2']);
  w.src.set(8, 1, '★');
  gas.refreshSite();
  same(col(d, 11), ['工事名', '', '', '11月の工事2']);
  same([d.heights[4], d.heights[6], d.getMaxRows()], [21, 21, 14]);
  assert.strictEqual(d.formats['6,11'], undefined, '前の書式が残っている');
});

test('A列を編集したときだけすぐ更新し、自動更新のトリガーは1つだけ', () => {
  const w = world(); const { gas, triggers } = load(w);
  gas.onEdit({ range: w.src.getRange(5, 11) });
  assert.strictEqual(w.ss.getSheetByName('サイト表示'), null, 'A列以外では更新しない');
  w.src.set(6, 1, '★');
  gas.onEdit({ range: w.src.getRange(6, 1) });
  same(col(w.ss.getSheetByName('サイト表示'), 11).slice(3), ['11月の工事1', 'テスト', '11月の工事2']);
  gas.setupSiteTrigger(); gas.setupSiteTrigger();
  same(triggers.map(t => t.getHandlerFunction()), ['refreshSite']);
});

// ===== フラグ（S列） =====
const setFlag = (w, row, v) => w.src.set(row, 19, v);
const rowStyle = (sh, row) => ({ font: [2, 9, 16].map(c => sh.fonts[`${row},${c}`] || null), bg: [2, 9, 16].map(c => sh.bgs[`${row},${c}`] || null), out: [sh.fonts[`${row},1`] || null, sh.fonts[`${row},17`] || null, sh.bgs[`${row},19`] || null] });

test('フラグを選ぶと B〜P列だけ書式が変わる（ピンク・グレー・濃いグレー）', () => {
  const w = world(); const { gas } = load(w);
  [['継続-請無', 4], ['継続-請有', 5], ['完工繰越', 6], ['完工', 7], ['中止', 8]].forEach(([f, row]) => { setFlag(w, row, f); gas.onEdit({ range: w.src.getRange(row, 19) }); });
  const P = '#FF4FA3';
  assert.deepStrictEqual(rowStyle(w.src, 4), { font: [P, P, P], bg: [null, null, null], out: [null, null, null] });
  assert.deepStrictEqual(rowStyle(w.src, 6).font, [P, P, P]);
  assert.deepStrictEqual(rowStyle(w.src, 7), { font: ['#000000', '#000000', '#000000'], bg: ['#D9D9D9', '#D9D9D9', '#D9D9D9'], out: [null, null, '#D9D9D9'] });
  assert.strictEqual(w.src.fonts['7,19'], undefined, 'フラグの文字色を変えた');
  assert.deepStrictEqual(rowStyle(w.src, 8).bg, ['#808080', '#808080', '#808080']);
  assert.strictEqual(w.ss.getSheetByName('サイト表示'), null, 'フラグの変更ではサイト表示を更新しない');
});

test('「未施工」は文字ピンク（グレーはもとの色に戻す）、空欄にすると元に戻す（文字は黒）。一覧に無い値・旧名「工事完了」は触らない', () => {
  const w = world(); const { gas } = load(w);
  setFlag(w, 5, '完工'); gas.onEdit({ range: w.src.getRange(5, 19) });
  setFlag(w, 5, '未施工'); gas.onEdit({ range: w.src.getRange(5, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 5), { font: ['#FF4FA3', '#FF4FA3', '#FF4FA3'], bg: [null, null, null], out: [null, null, null] });
  setFlag(w, 5, ''); gas.onEdit({ range: w.src.getRange(5, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 5).font, ['#000000', '#000000', '#000000']);
  setFlag(w, 8, '工事完了'); gas.onEdit({ range: w.src.getRange(8, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 8).font, [null, null, null], '旧名で書式が変わった');
  setFlag(w, 6, '完工繰越'); gas.onEdit({ range: w.src.getRange(6, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 6).font, ['#FF4FA3', '#FF4FA3', '#FF4FA3']);
  setFlag(w, 6, ''); gas.onEdit({ range: w.src.getRange(6, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 6).font, ['#000000', '#000000', '#000000']);
  setFlag(w, 7, 'その他'); gas.onEdit({ range: w.src.getRange(7, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 7).font, [null, null, null]);
});

test('複数行の貼り付け・メニューの付け直しでもまとめて書式を付ける。見出し行は触らない', () => {
  const w = world(); const { gas, alerts } = load(w);
  setFlag(w, 4, '重複'); setFlag(w, 5, '継続-請有');
  gas.onEdit({ range: w.src.getRange(1, 17, 5, 3) });   // Q〜S列の1〜5行目に貼り付け
  assert.deepStrictEqual(rowStyle(w.src, 4).bg, ['#808080', '#808080', '#808080']);
  assert.deepStrictEqual(rowStyle(w.src, 5).font, ['#FF4FA3', '#FF4FA3', '#FF4FA3']);
  assert.deepStrictEqual(rowStyle(w.src, 1).font, [null, null, null], '見出しを変えた');
  setFlag(w, 8, '中止');
  gas.menuApplyAllFlags();
  assert.deepStrictEqual(rowStyle(w.src, 8).bg, ['#808080', '#808080', '#808080']);
  assert.match(alerts[0], /3行/);   // フラグのある 4・5・8行目だけ
  assert.deepStrictEqual(rowStyle(w.src, 6).font, [null, null, null], 'フラグの無い行を触った');
});

test('もとの色に戻す：4〜80行目のように行ごと色が付いている所は、その色に戻す（S列も同じ色）', () => {
  const w = world(); const { gas } = load(w);
  const BLUE = '#c9daf8';
  for (let r = 4; r <= 8; r++) for (let c = 2; c <= 16; c++) w.src.bgs[`${r},${c}`] = BLUE;   // 行ごと水色のブロック
  setFlag(w, 6, '完工'); gas.onEdit({ range: w.src.getRange(6, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 6).bg, ['#D9D9D9', '#D9D9D9', '#D9D9D9']);
  setFlag(w, 5, '中止'); gas.onEdit({ range: w.src.getRange(5, 19) });   // 上の行もグレーにする
  setFlag(w, 6, '未施工'); gas.onEdit({ range: w.src.getRange(6, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 6).bg, [BLUE, BLUE, BLUE], 'グレーの行を飛ばして、近くの水色に戻す');
  assert.strictEqual(w.src.bgs['6,19'], BLUE, 'S列も同じ色');
  setFlag(w, 7, '継続-請有'); gas.onEdit({ range: w.src.getRange(7, 19) });
  assert.strictEqual(w.src.bgs['7,19'], BLUE);
  assert.deepStrictEqual(rowStyle(w.src, 7).font, ['#FF4FA3', '#FF4FA3', '#FF4FA3']);
});

test('塗りつぶし無しの行は、完工 → 空欄・未施工で塗りつぶし無しに戻る（上が水色のブロックでも）', () => {
  const w = world(); const { gas } = load(w);
  const BLUE = '#c9daf8';
  for (let c = 2; c <= 16; c++) w.src.bgs[`4,${c}`] = BLUE;   // 4行目だけ水色（ブロックの最後の行）、5行目から塗りつぶし無し
  w.src.bgs['4,19'] = BLUE;
  setFlag(w, 5, '完工'); gas.onEdit({ range: w.src.getRange(5, 19) });
  assert.strictEqual(w.src.notes['5,19'], '元の色：なし');
  setFlag(w, 5, ''); gas.onEdit({ range: w.src.getRange(5, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 5).bg, [null, null, null], '水色になった');
  assert.strictEqual(w.src.bgs['5,19'], undefined);
  assert.strictEqual(w.src.notes['5,19'], undefined, 'メモが残った');
  // 水色の行は、完工 → 中止 → 未施工 でも水色に戻る（グレー同士の切り替えでメモを上書きしない）
  setFlag(w, 4, '完工'); gas.onEdit({ range: w.src.getRange(4, 19) });
  setFlag(w, 4, '中止'); gas.onEdit({ range: w.src.getRange(4, 19) });
  assert.strictEqual(w.src.notes['4,19'], '元の色：#c9daf8');
  setFlag(w, 4, '未施工'); gas.onEdit({ range: w.src.getRange(4, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 4).bg, [BLUE, BLUE, BLUE]);
  // グレーでない行のピンクへの切り替えは、セルの色を変えない
  setFlag(w, 4, '継続-請無'); gas.onEdit({ range: w.src.getRange(4, 19) });
  assert.deepStrictEqual(rowStyle(w.src, 4).bg, [BLUE, BLUE, BLUE]);
});

test('サイト表示にはフラグ列（S列）を出さない（中身・メモを消して列を隠す）。工事Index のフラグは残す', () => {
  const w = world(); const { gas } = load(w);
  w.src.set(1, 19, 'フラグ'); setFlag(w, 6, '完工'); gas.onEdit({ range: w.src.getRange(6, 19) });
  w.src.set(1, 22, '請求金額'); w.src.set(1, 23, '今期累計'); w.src.set(6, 22, 150000); w.src.set(6, 23, 300000); w.src.maxCols = 23;
  gas.refreshSite();
  const d = w.ss.getSheetByName('サイト表示');
  assert.deepStrictEqual(col(d, 19).filter(v => v !== ''), [], 'フラグの文字が出ている');
  assert.deepStrictEqual(Object.keys(d.notes), [], 'メモが写っている');
  assert.strictEqual(d.isColumnHiddenByUser(19), true, 'S列が隠れていない');
  assert.strictEqual(d.isColumnHiddenByUser(18), false);
  assert.deepStrictEqual([22, 23].map(c => d.isColumnHiddenByUser(c)), [true, true], 'V・W列が隠れていない');
  assert.deepStrictEqual([...col(d, 22), ...col(d, 23)].filter(v => v !== ''), [], 'V・W列の中身が出ている');
  assert.strictEqual(d.isColumnHiddenByUser(21), false, 'U列を隠した');
  assert.strictEqual(w.src.get(6, 22), 150000, '元の請求金額を消した');
  assert.strictEqual(w.src.get(6, 19), '完工');
  assert.strictEqual(w.src.isColumnHiddenByUser(19), false);
});

// ===== 請求金額更新（V列・W列） =====

// 月ファイル（Excel を変換して読む想定）：C 指示書No・D 連番・O 請求金額
function monthBook(rows) {
  const head = ['F', '日付', '指示書No', '', '担当者', '', '', '', '', '', '工事名', '', '', '', '請求金額'];
  const sh = new Sheet('工事Index', [head].concat(rows.map(([no, seq, amt]) => ['', '2026/07/01', no, seq, '', '', '', '', '', '', '工事', '', '', '', amt])));
  sh.getDataRange = () => sh.getRange(1, 1, sh.cells.length, 16);
  return { getSheetByName: n => (n === '工事Index' ? sh : null), getSheets: () => [sh] };
}
function billingWorld() {
  const w = world();
  const XLSX = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
  // main：4行目〜（C・D・O）
  const set = (r, no, seq, amt) => { w.src.set(r, 3, no); w.src.set(r, 4, seq); w.src.set(r, 15, amt); };
  set(4, '2512508', '056', '');           // 7月・8月に請求、今月はなし
  set(5, '2600009', '071', 200000);       // 今月だけ請求
  set(6, '2603603', '016', '30,000');     // 7月・8月・今月
  set(7, '', '', '');                     // 番号なし（テスト行）
  set(8, '2612505', '4', '');             // 7月に「004」で請求（056/56 と同じ扱いの確認）
  w.src.maxCols = 23;
  const links = new Sheet('URL一覧', [['キー', '年', '月', 'ファイル名', '区分', 'URL'],
    ['', 2026, 7, '工事インデックス　2026年7月', '', 'https://docs.google.com/spreadsheets/d/F07aaaaaaaaaa/edit'],
    ['', 2026, 8, '工事インデックス　2026年8月', '', 'https://docs.google.com/spreadsheets/d/F08aaaaaaaaaa/edit'],
    ['', 2026, 9, '工事インデックス　2026年9月', '', 'https://docs.google.com/spreadsheets/d/F09aaaaaaaaaa/edit'],
    ['', 2026, 11, '工事インデックス　2026年11月', '', 'https://docs.google.com/spreadsheets/d/F11aaaaaaaaaa/edit']]);
  w.remote = {
    '1g-5goUi7qf7z4THuJ1zBrpaj8OCjtgd5FdGavXqmCck': { getSheetByName: n => (n === 'URL一覧' ? links : null) },
    F07aaaaaaaaaa: monthBook([['2512508', '056', '1,304,494'], ['2603603', '016', '47,000'], ['2612505', '004', '200,000'], ['2620507', '004', '']]),
    F08aaaaaaaaaa: monthBook([['2512508', '056', '557,910'], ['2603603', '016', '30,000'], ['2612505', '004', '']]),
    F09aaaaaaaaaa: monthBook([['2512508', '056', '']]),
    F11aaaaaaaaaa: monthBook([['2600009', '071', '999,999']])   // 11月ファイルは使わない（今月分は main の O列）
  };
  w.driveFiles = { F07aaaaaaaaaa: { updated: 1, mime: XLSX }, F08aaaaaaaaaa: { updated: 1, mime: XLSX }, F09aaaaaaaaaa: { updated: 1, mime: XLSX }, F11aaaaaaaaaa: { updated: 1, mime: XLSX } };
  return w;
}

test('メニュー名：サブメニュー ＞ ポータル即時更新・ポータル自動更新設定・フラグの書式…・請求金額更新', () => {
  const { gas, menus } = load(world());
  gas.onOpen();
  assert.deepStrictEqual(menus.map(m => m[0] + '>' + m[1]), ['サブメニュー>ポータル即時更新', 'サブメニュー>ポータル自動更新設定', 'サブメニュー>フラグの書式をすべて付け直す', 'サブメニュー>請求金額更新']);
  assert.deepStrictEqual(menus.map(m => m[2]), ['menuUpdateSite', 'setupSiteTrigger', 'menuApplyAllFlags', 'menuBillingUpdate']);
});

test('プルダウン：前の期の7月〜今の期の6月。7月1日で1期分進む', () => {
  const { gas } = load(world());
  const r = d => { const o = gas.billingOptions_(new Date(d)); return [o.length, o[0].label, o[o.length - 1].label]; };
  assert.deepStrictEqual(r('2026-11-30T09:00:00'), [24, '2025年7月（26期）', '2027年6月（27期）']);
  assert.deepStrictEqual(r('2027-06-30T09:00:00'), [24, '2025年7月（26期）', '2027年6月（27期）']);
  assert.deepStrictEqual(r('2027-07-01T09:00:00'), [24, '2026年7月（27期）', '2028年6月（28期）']);
});

test('画面の内容：集計月11月 → 27期、7〜10月を足す（10月は無いので ✗）、11月ファイルは使わない', () => {
  const w = billingWorld(); const { gas } = load(w);
  const p = gas.billingPlan('2026-11');
  assert.strictEqual(p.ki, 27);
  assert.strictEqual(p.term, '2026年7月〜2027年6月');
  assert.deepStrictEqual(JSON.parse(JSON.stringify(p.months.map(x => [x.label, x.found]))), [['2026年7月', true], ['2026年8月', true], ['2026年9月', true], ['2026年10月', false]]);
  assert.deepStrictEqual(gas.billingPlan('2027-1').months.length, 6, '年をまたいで 2026/7〜12');
  assert.strictEqual(gas.billingPlan('2026-7').months.length, 0, '期の最初の月は月ファイルなし');
});

test('計算：V＝今月の O列、W＝7〜9月の月ファイル＋今月。11月ファイルは足さない。連番 004 と 4 は同じ', () => {
  const w = billingWorld(); const { gas, copies, trashed, props } = load(w);
  const msg = gas.billingRun('2026-11');
  const VW = r => [w.src.get(r, 22), w.src.get(r, 23)];
  assert.deepStrictEqual(VW(4), ['', 1304494 + 557910], '今月なし：V空、W＝7月＋8月');
  assert.deepStrictEqual(VW(5), [200000, 200000], '今月だけ（11月ファイルの 999,999 は足さない）');
  assert.deepStrictEqual(VW(6), [30000, 47000 + 30000 + 30000], '文字の「30,000」も数値に');
  assert.deepStrictEqual(VW(7), ['', ''], '番号なしの行');
  assert.deepStrictEqual(VW(8), ['', 200000], '連番 004 と 4');
  assert.match(msg, /2026年11月（27期）/);
  assert.match(msg, /見つからなかった月：2026年10月/);
  assert.strictEqual(copies.length, 3, '7・8・9月を変換');
  assert.strictEqual(trashed.length, 3, '一時ファイルを消す');
  assert.strictEqual(props.BILLING_LAST_MONTH, '2026-11', '選んだ月を覚える');
  // 2回目：ファイルが更新されていなければ変換しない
  gas.billingRun('2026-11');
  assert.strictEqual(copies.length, 3, '変更の無いファイルを読み直した');
  w.driveFiles.F08aaaaaaaaaa.updated = 2;
  gas.billingRun('2026-11');
  assert.strictEqual(copies.length, 4, '更新されたファイルだけ読み直す');
  assert.strictEqual(gas.billingDialogData().selected, '2026-11', '次に開いたときは前回の月');
});

test('Drive API が無いときは、追加の手順が分かるエラー', () => {
  const w = billingWorld(); w.noDriveApi = true; const { gas } = load(w);
  assert.throws(() => gas.billingRun('2026-11'), /サービス」に Drive API を追加/);
});

let failed = 0;
tests.forEach(([n, f]) => { try { f(); console.log(`ok   ${n}`); } catch (e) { failed++; console.log(`FAIL ${n}\n     ${e.message}`); } });
console.log(`\n${tests.length - failed}/${tests.length} passed`);
process.exit(failed ? 1 : 0);
