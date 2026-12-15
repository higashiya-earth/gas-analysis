/**
 * juchu_transfer_v08.gs の動作確認（Node で実行：node juchu_transfer_v08/test/run_tests.js）
 *
 * SpreadsheetApp などを簡易的な模擬オブジェクトに置き換え、
 * 実際の設定ファイル_v08 と同じ内容で GAS_Pri・GAS_Sec を通しで動かす。
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const isDate = v => Object.prototype.toString.call(v) === '[object Date]';
// Copyflag は日本時間の文字列（例：2026/11/13 18:18:25）
const isStamp = v => /^\d{4}\/\d{2}\/\d{2} \d{2}:\d{2}:\d{2}$/.test(String(v));
const same = (actual, expected, msg) => assert.deepStrictEqual(JSON.parse(JSON.stringify(actual)), expected, msg);

// ===== 模擬シート =====

class Sheet {
  constructor(name, rows, formulas) {
    this.name = name;
    this.cells = rows.map(r => r.slice());
    this.formulas = formulas || {};
    this.maxRows = Math.max(this.cells.length, 30);
    this.formats = {};
    this.wraps = {};
    this.resized = [];
    this.links = {};
  }
  autoResizeRows(start, n) { this.resized.push([start, n]); }
  getName() { return this.name; }
  getParent() { return this.parent || { getSpreadsheetTimeZone: () => 'Asia/Tokyo' }; }
  getLastRow() {
    let last = 0;
    this.cells.forEach((r, i) => { if (r.some(v => v !== '' && v !== undefined)) last = i + 1; });
    Object.keys(this.formulas).forEach(k => { last = Math.max(last, Number(k.split(',')[0])); });
    return last;
  }
  getMaxRows() { return this.maxRows; }
  getLastColumn() { return Math.max(1, ...this.cells.map(r => r.length)); }
  getDataRange() {
    const nc = Math.max(1, ...this.cells.map(r => r.length));
    return this.getRange(1, 1, Math.max(1, this.getLastRow()), nc);
  }
  insertRowsAfter(after, n) { this.maxRows += n; }
  get(r, c) { return (this.cells[r - 1] || [])[c - 1] ?? ''; }
  set(r, c, v) {
    while (this.cells.length < r) this.cells.push([]);
    this.cells[r - 1][c - 1] = v;
  }
  getRange(r, c, nr = 1, nc = 1) {
    const sheet = this;
    if (r + nr - 1 > sheet.maxRows) throw new Error(`範囲外：${sheet.name} ${r + nr - 1}行`);
    const grid = fn => Array.from({ length: nr }, (_, i) => Array.from({ length: nc }, (_, j) => fn(r + i, c + j)));
    return {
      getValues: () => grid((y, x) => sheet.get(y, x)),
      getDisplayValues: () => grid((y, x) => String(sheet.get(y, x))),
      getFormulas: () => grid((y, x) => sheet.formulas[`${y},${x}`] || ''),
      setValues(vals) {
        assert.strictEqual(vals.length, nr); assert.strictEqual(vals[0].length, nc);
        vals.forEach((row, i) => row.forEach((v, j) => sheet.set(r + i, c + j, v)));
        return this;
      },
      setValue(v) { sheet.set(r, c, v); return this; },
      setNumberFormat(f) { sheet.formats[`${r},${c}`] = f; return this; },
      setWrap(w) { sheet.wraps[`${r},${c}`] = w; return this; },
      setBorder(t, l, b, rt, v, h, color, style) { (sheet.borders = sheet.borders || []).push({ row: r, col: c, width: nc, bottom: b, color, style }); return this; },
      getRichTextValues: () => grid((y, x) => {
        const v = sheet.get(y, x);
        if (typeof v !== 'string') return null;   // 実物も文字以外は null
        const url = sheet.links[`${y},${x}`] || null;
        return { getText: () => v, getLinkUrl: () => url, getRuns: () => [{ getLinkUrl: () => url }] };
      }),
      setRichTextValue(rv) { sheet.set(r, c, rv.text); if (rv.url) sheet.links[`${r},${c}`] = rv.url; else delete sheet.links[`${r},${c}`]; return this; },
      setVerticalAlignment() { return this; },
      setFontWeight(wt) { for (let j = 0; j < nc; j++) (sheet.weights = sheet.weights || {})[`${r},${c + j}`] = wt; return this; },
      setFontColor(col) { for (let j = 0; j < nc; j++) (sheet.colors = sheet.colors || {})[`${r},${c + j}`] = col; return this; },
      setHorizontalAlignment(a) { (sheet.aligns = sheet.aligns || {})[`${r},${c}`] = a; return this; },
      insertCheckboxes() { for (let i = 0; i < nr; i++) for (let j = 0; j < nc; j++) { sheet.set(r + i, c + j, false); (sheet.checkboxes = sheet.checkboxes || {})[`${r + i},${c + j}`] = true; } return this; },
      getSheet: () => sheet,
      getRow: () => r
    };
  }
}

class Spreadsheet {
  constructor(id, name, sheets, tz) { this.id = id; this.name = name; this.sheets = sheets; this.tz = tz || 'Asia/Tokyo'; }
  getSpreadsheetTimeZone() { return this.tz; }
  getId() { return this.id; }
  getName() { return this.name; }
  getUrl() { return `https://docs.google.com/spreadsheets/d/${this.id}`; }
  getSheets() { this.sheets.forEach(s => { s.parent = this; }); return this.sheets; }
  getSheetByName(n) { const s = this.getSheets().find(x => x.name === n); return s || null; }
}

// ===== 実際の設定ファイル_v08 の内容（2026-11-13 時点、File1〜File7） =====

const settingsRows = JSON.parse(fs.readFileSync(path.join(__dirname, 'settings_v08.json'), 'utf8'));
const width = Math.max(...settingsRows.map(r => r.length));
const settingsGrid = settingsRows.map(r => Array.from({ length: width }, (_, i) => r[i] ?? ''));

// ===== 模擬ファイル一式（実ファイルの見出し・先頭データを再現） =====

// File1：A〜S列（S＝Copyflag1）。File4：T＝現場詳細、U＝Copyflag4
const FORM_HEADER = ['タイムスタンプ', 'メールアドレス', '担当', '元請業者', '元請担当者', '受注区分 [元請]', '受注区分 [民間]', '受注区分 [ゼネコン]', '受注区分 [同業者]', '種別', '契約工事名', '工事場所', '受注金額', '工事時期', '締日', '現場詳細', '外注先', '入力確認', 'Copyflag1'];
const INDEX_HEADER = ['', '日付', '指示書No', '', '担当者', '元請業者', '担当者', '締日', 'リンク先', '工事個所', '工事名', '工事予定日', '完了日', '請求日', '請求金額', '外注先', '同一工事', '撮影', '当初受注金額', '現場詳細', 'Copyflag4'];
const C1 = { mail: 1, tanto: 2, kubun1: 5, kubun2: 6, amount: 12, detail: 15, check: 17, flag: 18 };   // File1 の列（0始まり）

function formRow(over) {
  const r = [new Date(2026, 10, 8, 10, 49, 27), 'hhiro17@gmail.com', '', '岐阜市', '岐阜 花子', '', '', '', '元請', 'とび', '美江寺交差点歩道', '市役所前町', '100000', '2026/12/12', '随時', '横断歩道\n歩道路側帯', '無し',
    'A) 重複した工事受注入力ではありません, B) 入力内容を確認しました, C)「過去1年以内・同一客先・同一工事場所」の場合 → チェック, D) 現場撮影が可能な場合 → チェック', ''];
  Object.keys(over || {}).forEach(k => { r[k] = over[k]; });
  return r;
}

function buildWorld() {
  const file1 = new Sheet('フォームの回答 1', [FORM_HEADER, formRow()]);
  const file2 = new Sheet('確認_受注一覧', [[], ['工事受注日'],
    ['月', '日', '元請業者', '元下', '受注先', '種別', '場所', '担当', '当初受注金額', '年', 'Copyflag2'],
    [10, 27, '岐阜市役所契約課', '元請', '官公庁', 'とび', '市役所敷地内', '東谷', 150000, 2026, '2026/10/27 21:33:46']]);
  const old4 = n => ['', '2026/11/02', '2661511', String(n).padStart(3, '0'), '加藤', 'メイラ', '林', '随時', '作業指示書', '', `既存工事${n}`, '', '', '', '', '', '', '', '', '', '2026/11/02'];
  const file4 = new Sheet('工事Index', [INDEX_HEADER, [], [], old4(1), old4(2)]);

  // File3：3行目が見出し。空き行にも K・L 列の数式がある
  const f3Rows = [['※必ず記入　'], ['工事受注日'], ['月', '日', '元請業者', '元下', '受注先', '種別', '場所', '担当', '当初受注金額', '変更受注差額金額', '受注金額合計'],
    [11, 2, 'メイラ', '下請', '同業者', '塗装', '関', '加藤', 300000]];
  const f3Formulas = {};
  for (let r = 4; r <= 20; r++) f3Formulas[`${r},11`] = `=I${r}+J${r}`;
  const file3Nov = new Sheet('27期11月', f3Rows, f3Formulas);
  const file3Dec = new Sheet('27期12月', f3Rows.slice(0, 3));

  const file5 = new Sheet('工事Index', [INDEX_HEADER.slice(0, 18), [], [], old4(1).slice(0, 18)]);

  // File6：7行目が見出し、8行目からデータ。空き行にも G〜K 列に「作成」「経理保管」が入っている
  const f6Rows = [['《27期　注文書・注文請書　作成及び保管チェックリスト》'], [], ['※…'], ['※…'], ['※…'], ['前期から繰越し'],
    ['指示書No.', '', '担当者', '取引先名', '工事名', '金額', '注文書（官公庁は契約書）', '', '', '', '注文請書'],
    ['2500509', '076', '小島', '青葉工業', '平尾２号ため池地区', 3800000, '作成', '〇', '経理保管', '〇', '経理保管'],
    ['\t2616610', '037', '幅', '小林建設工業', '川崎重工南工場正門前', 2170000, '作成', '', '経理保管', '', '経理保管']];
  for (let i = 0; i < 6; i++) f6Rows.push(['', '', '', '', '', '', '作成', '', '経理保管', '', '経理保管']);
  const file6 = new Sheet('27期', f6Rows);

  // File7：1行目がタイトル、2行目が見出し、3行目から見本データ（A〜E列）
  const file7 = new Sheet('現場詳細', [['工事現場詳細_v08'], ['指示書No.', '', '担当者', '元請業者', '工事名', '工事予定日', '現場詳細'],
    ['2500509', '076', '小島', '青葉工業', '平尾２号ため池地区'], ['2612507', '011', '加藤', 'キクテック愛知', '伊勢湾岸自動車道']]);

  const files = [
    new Spreadsheet('SET', '設定ファイル_v08', [new Sheet('設定ファイル', settingsGrid)]),
    new Spreadsheet('F1', '工事受注入力_v08（回答）', [file1]),
    new Spreadsheet('F2', '確認_受注一覧_v08', [file2]),
    new Spreadsheet('F3', '受注一覧_v08', [new Sheet('雛形', []), file3Nov, file3Dec]),
    new Spreadsheet('F4', '確認_工事インデックス_v08', [file4]),
    new Spreadsheet('F5', '工事インデックス_v08', [file5]),
    new Spreadsheet('F6', '注文書・注文請書チェックリスト', [file6, new Sheet('キクテック愛知', [])]),
    new Spreadsheet('F7', '工事現場詳細_v08', [file7])
  ];
  return { files, file1, file2, file3Nov, file4, file5, file6, file7 };
}

// テスト用の日時は Node の現地時刻で作り、日本時間（+9）として扱う。ロサンゼルスは -17時間ずらして表す
const TZ_SHIFT = { 'Asia/Tokyo': 0, 'Asia/Dili': 0, 'America/Los_Angeles': -17 };
function formatDate(d, tz, fmt) {
  const x = new Date(d.getTime() + (TZ_SHIFT[tz] || 0) * 3600 * 1000);
  const p = n => ('0' + n).slice(-2);
  return fmt.replace('yyyy', x.getFullYear()).replace('MM', p(x.getMonth() + 1)).replace('dd', p(x.getDate()))
    .replace('HH', p(x.getHours())).replace('mm', p(x.getMinutes())).replace('ss', p(x.getSeconds()))
    .replace('Z', TZ_SHIFT[tz] ? '-0800' : '+0900');
}

function loadGas(world, activeId, props = {}) {
  const alerts = [], mails = [], triggers = [];
  const REAL_SETTINGS_ID = '1NJEMrTL5u0Zs29uAnvP-1I7R_Z3Qn8MTWxIFHonu-Jc';
  const byId = id => {
    const f = world.files.find(x => x.id === (id === REAL_SETTINGS_ID ? 'SET' : id));
    if (!f) throw new Error(`no file ${id}`);
    return f;
  };
  const ctx = {
    console: { log: () => {}, error: () => {} },
    SpreadsheetApp: {
      openById: byId,
      flush: () => {},
      BorderStyle: { SOLID_MEDIUM: 'SOLID_MEDIUM' },
      newRichTextValue: () => { const v = {}; const b = { setText: t => { v.text = t; return b; }, setLinkUrl: u => { v.url = u; return b; }, build: () => v }; return b; },
      getActiveSpreadsheet: () => (activeId ? byId(activeId) : null),
      getUi: () => ({ alert: m => alerts.push(m), createMenu: () => ({ addItem() { return this; }, addToUi() {} }) })
    },
    DriveApp: {
      searchFiles(q) {
        const name = q.match(/title = '(.+?)'/)[1];
        const list = world.files.filter(f => f.name === name).map(f => ({ getId: () => f.id, getParents: () => ({ hasNext: () => false }) }));
        let i = 0;
        return { hasNext: () => i < list.length, next: () => list[i++] };
      }
    },
    MimeType: { GOOGLE_SHEETS: 'application/vnd.google-apps.spreadsheet' },
    Utilities: { formatDate: (d, tz, fmt) => formatDate(d, tz, fmt) },
    LockService: { getScriptLock: () => ({ waitLock() {}, releaseLock() {} }) },
    MailApp: { sendEmail: (to, s, b) => mails.push(s + '\n' + b) },
    Session: { getEffectiveUser: () => ({ getEmail: () => 'test@example.com' }) },
    PropertiesService: { getScriptProperties: () => ({ getProperty: k => props[k] || null, setProperty: (k, v) => { props[k] = v; } }) },
    ScriptApp: {
      getProjectTriggers: () => triggers.slice(),
      deleteTrigger: t => triggers.splice(triggers.indexOf(t), 1),
      newTrigger: fn => {
        const b = { forSpreadsheet: () => b, onFormSubmit: () => b, timeBased: () => b, atHour: () => b, everyDays: () => b, inTimezone: () => b,
          create: () => triggers.push({ getHandlerFunction: () => fn }) };
        return b;
      }
    }
  };
  vm.createContext(ctx);
  vm.runInContext(fs.readFileSync(path.join(__dirname, '..', 'juchu_transfer_v08.gs'), 'utf8'), ctx);
  return { gas: ctx, alerts, mails, props, triggers };
}

// ===== テスト =====

const tests = [];
const test = (name, fn) => tests.push({ name, fn });

test('設定ファイル_v08 を読み分けられる', () => {
  const { gas } = loadGas(buildWorld(), 'SET');
  const cfg = gas.parseSettings_(settingsGrid);
  const f = cfg.files;
  same([f[1].flagCol, f[2].flagCol, f[4].flagCol], [19, 11, 21]);
  same([f[1].sheet, f[2].sheet, f[3].sheet, f[4].sheet, f[5].sheet, f[6].sheet, f[7].sheet], ['フォームの回答 1', '確認_受注一覧', '', '工事Index', '', '27期', '現場詳細']);
  same(f[2].fields.map(x => x.name), ['月', '日', '元請業者', '元下', '受注先', '種別', '場所', '担当', '当初受注金額', '年']);
  same(f[2].fields.find(x => x.name === '担当').sources, [3, 2]);
  same(f[4].fields.map(x => gas.columnLetter_(x.dest)).join(''), 'BEFGHJKLPQRST');
  same(f[2].fields.find(x => x.name === '当初受注金額').sources, [13]);
  same(f[5].fields.map(x => gas.columnLetter_(x.dest)).join(''), 'BCDEFGHIJKLMNOPQR');
  same(f[6].fields.map(x => [gas.columnLetter_(x.dest), gas.columnLetter_(x.sources[0])]), [['A', 'C'], ['B', 'D'], ['C', 'E'], ['D', 'F'], ['E', 'K'], ['F', 'S']]);
  same(f[7].fields.map(x => [gas.columnLetter_(x.dest), gas.columnLetter_(x.sources[0])]), [['A', 'C'], ['B', 'D'], ['C', 'E'], ['D', 'F'], ['E', 'K'], ['F', 'L'], ['G', 'T']]);
  assert.strictEqual(Object.keys(cfg.staff).length, 14);
  assert.strictEqual(cfg.staff['hhiro17@gmail.com'], '東谷');
});

test('期と月のシート名', () => {
  const { gas } = loadGas(buildWorld(), 'SET');
  assert.strictEqual(gas.periodSheetName_(2026, 11), '27期11月');
  assert.strictEqual(gas.periodSheetName_(2027, 6), '27期6月');
  assert.strictEqual(gas.periodSheetName_('2027', '7'), '28期7月');
  assert.throws(() => gas.periodSheetName_('', 'R7.10'));
});

test('入力確認の選択肢記号', () => {
  const { gas } = loadGas(buildWorld(), 'SET');
  const t = 'A) 重複…, B) 入力内容…, D) 現場撮影は可能です → チェック';
  assert.ok(!gas.hasChoice_(t, 'C'));
  assert.ok(gas.hasChoice_(t, 'D'));
  assert.ok(gas.hasChoice_('C)「過去1年以内」', 'C'));
});

test('GAS_Pri：File2・File4 に書き、Copyflag1 に日時', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'SET');
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });

  // File2：既存1行（4行目）の下の5行目
  same(w.file2.cells[4].slice(0, 10), [11, 8, '岐阜市', '元請', '同業者', 'とび', '市役所前町', '東谷', 100000, 2026]);
  assert.ok(isStamp(w.file2.get(5, 11)), 'File3 へ書いたので Copyflag2 に日時');

  // File4：既存2行（4〜5行目）の下の6行目
  const r = w.file4.cells[5];
  assert.strictEqual(r[1], '2026/11/08');
  same([r[4], r[5], r[6], r[7], r[9], r[10], r[11], r[15], r[16], r[17], r[18], r[19]],
    ['東谷', '岐阜市', '岐阜 花子', '随時', '市役所前町', '美江寺交差点歩道', '2026/12/12', '無し', '○', '○', 100000, '横断歩道\n歩道路側帯']);
  assert.ok(r[2] === undefined && r[3] === undefined && r[8] === undefined && r[20] === undefined, '指示書No・リンク先・Copyflag4 は書かない');

  assert.ok(isStamp(w.file1.get(2, 19)));
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  assert.strictEqual(w.file2.getLastRow(), 5, '同じ行は二重に書かない');
});

test('GAS_Pri：担当はC列を優先、受注区分が複数なら空、Dだけなら撮影のみ〇', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'SET');
  w.file1.cells[1] = formRow({ [C1.tanto]: '山田', [C1.kubun1]: '元請', [C1.kubun2]: '下請', [C1.check]: 'A) 重複…, D) 現場撮影は可能です → チェック' });
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  same([w.file2.get(5, 4), w.file2.get(5, 5), w.file2.get(5, 8)], ['', '', '山田']);
  same([w.file4.get(6, 5), w.file4.get(6, 17), w.file4.get(6, 18)], ['山田', '', '○']);
});

test('GAS_Pri：担当が空で未登録アドレスなら「無し」、金額のカンマも数値に', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'SET');
  w.file1.cells[1] = formRow({ [C1.mail]: 'nobody@example.com', [C1.amount]: '1,500,000' });
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  same([w.file2.get(5, 8), w.file2.get(5, 9), w.file4.get(6, 5), w.file4.get(6, 19)], ['無し', 1500000, '無し', 1500000]);
});

test('GAS_Pri：フォーム送信で File2→File3 もすぐ書く（期・月のシート、数式の列は触らない）。コピー実行で二重にならない', () => {
  const w = buildWorld();
  const { gas, alerts, mails } = loadGas(w, 'SET');
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  same(w.file3Nov.cells[4].slice(0, 9), [11, 8, '岐阜市', '元請', '同業者', 'とび', '市役所前町', '東谷', 100000]);
  assert.strictEqual(w.file3Nov.formulas['5,11'], '=I5+J5');
  assert.ok(isStamp(w.file2.get(5, 11)));
  assert.strictEqual(w.file2.get(4, 11), '2026/10/27 21:33:46', '既存のコピー済み行はそのまま');
  assert.strictEqual(mails.length, 0);
  const filled = () => w.file3Nov.cells.filter(r => r && r[0] !== undefined && r[0] !== '').length;
  const rows3 = filled();
  gas.menuCopyV08();
  assert.match(alerts[0], /File2 → File3：0 件/);
  assert.strictEqual(filled(), rows3, 'File3 に二重に書いた');
});

test('GAS_Pri：File3 へ書くのはフォームの行だけ（File2 のほかの未コピーの行はコピー実行・深夜に任せる）', () => {
  const w = buildWorld();
  w.file2.set(4, 1, 11); w.file2.set(4, 11, '');   // 前からある未コピーの行（11月。File3 に書ける行）
  const { gas, mails } = loadGas(w, 'SET');
  const filled = () => w.file3Nov.cells.filter(r => r && r[0] !== undefined && r[0] !== '').length;
  const rows3 = filled();
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  assert.strictEqual(filled(), rows3 + 1, 'File3 に書いたのは1行だけ');
  assert.strictEqual(w.file3Nov.get(6, 1) || '', '', 'File2 の4行目まで File3 に書いた');
  assert.strictEqual(w.file2.get(4, 11), '', 'ほかの行の Copyflag2 を付けた');
  assert.ok(isStamp(w.file2.get(5, 11)));
  assert.strictEqual(mails.length, 0);
});

test('GAS_Pri：手動の「取り込み」（processPendingFormRows）でも File3 へ書く', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'SET');
  gas.processPendingFormRows();
  assert.ok(isStamp(w.file1.get(2, 19)));
  assert.ok(isStamp(w.file2.get(5, 11)));
  same(w.file3Nov.cells[4].slice(0, 2), [11, 8]);
});

test('GAS_Sec：100万円未満は File5 だけ、Copyflag4 を付ける', () => {
  const w = buildWorld();
  const { gas, alerts } = loadGas(w, 'SET');
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  w.file4.set(6, 3, '2616311'); w.file4.set(6, 4, '015');   // 確認時に指示書No を手入力
  gas.menuCopyV08();
  assert.match(alerts[0], /File4 → File5・File6・File7：1 件/);
  assert.strictEqual(w.file5.getLastRow(), 5);
  same([w.file5.get(5, 3), w.file5.get(5, 4), w.file5.get(5, 11), w.file5.get(5, 17), w.file5.get(5, 18)], ['2616311', '015', '美江寺交差点歩道', '○', '○']);
  assert.strictEqual(w.file5.get(5, 19), '', 'File5 は R列まで');
  assert.strictEqual(w.file6.getLastRow(), 15, 'File6 には書かない');
  assert.ok(isStamp(w.file4.get(6, 21)));
});

test('GAS_Sec：100万円以上は File6 の A〜F 列にも書く（G列以降は触らない）', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'SET');
  w.file1.cells[1] = formRow({ [C1.amount]: '2500000' });
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  w.file4.set(6, 3, '2616311'); w.file4.set(6, 4, '015');
  gas.nightlyCopyV08();
  // File6：データ2行（8〜9行目）の下の10行目
  same(w.file6.cells[9].slice(0, 11), ['2616311', '015', '東谷', '岐阜市', '美江寺交差点歩道', 2500000, '作成', '', '経理保管', '', '経理保管']);
  assert.ok(isStamp(w.file4.get(6, 21)));
});

test('GAS_Sec：File6 に同じ指示書No・連番があれば二重に書かない', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'SET');
  w.file1.cells[1] = formRow({ [C1.amount]: '2170000' });
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  w.file4.set(6, 3, '2616610'); w.file4.set(6, 4, '037');   // File6 9行目と同じ（A列にタブ入り）
  gas.menuCopyV08();
  assert.strictEqual(w.file6.get(10, 1), '');
  assert.strictEqual(w.file5.getLastRow(), 5, 'File5 には書く');
});

test('GAS_Sec：期・月のシートが無ければ行を残してメール通知', () => {
  const w = buildWorld();
  const { gas, mails } = loadGas(w, 'SET');
  w.file1.cells[1] = formRow({ 0: new Date(2027, 7, 1, 9, 0) });   // 28期8月（未作成）
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  assert.strictEqual(mails.length, 1, 'フォーム送信のときに知らせる');
  assert.match(mails[0], /File2 → File3[\s\S]*28期8月[\s\S]*File2・File4 には書き込み済み/);
  assert.ok(isStamp(w.file1.get(2, 19)), 'File2・File4 への書き込みは済む');
  assert.strictEqual(w.file4.get(6, 2), '2027/08/01');
  assert.strictEqual(w.file2.get(5, 11), '');
  w.file4.set(6, 3, '2600008'); w.file4.set(6, 4, '001');   // 指示書No を入れてから深夜へ
  gas.nightlyCopyV08();
  assert.strictEqual(mails.length, 2);
  assert.match(mails[1], /28期8月/);
  assert.strictEqual(w.file2.get(5, 11), '');
});

test('setupTriggers：設定ファイルを覚え、トリガーは1組だけ', () => {
  const w = buildWorld();
  const props = {};
  const first = loadGas(w, 'SET', props);
  first.gas.setupTriggers();
  first.gas.setupTriggers();
  same(first.triggers.map(t => t.getHandlerFunction()), ['onFormSubmitV08', 'nightlyCopyV08']);
  assert.strictEqual(props.SETTINGS_FILE_ID_V08, 'SET');   // コードのIDで開いた設定ファイル
  const { gas } = loadGas(w, null, props);
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  assert.strictEqual(w.file2.getLastRow(), 5);
});

test('スクリプトが設定ファイル以外（File1 など）に入っていても、コードのIDで設定を読める', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'F1');
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  assert.strictEqual(w.file2.getLastRow(), 5);
  gas.setupTriggers();
});

test('GAS_Sec：File7 の見出し（2行目）より下に書き、現場詳細を折り返して行の高さを合わせる', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'SET');
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  w.file4.set(6, 3, '2616311'); w.file4.set(6, 4, '015');
  gas.menuCopyV08();
  // 見本2行（3〜4行目）の下の5行目
  same(w.file7.cells[4].slice(0, 7), ['2616311', '015', '東谷', '岐阜市', '美江寺交差点歩道', '2026/12/12', '横断歩道\n歩道路側帯']);
  assert.strictEqual(w.file7.wraps['5,7'], true);
  same(w.file7.resized, [[5, 1]]);
  // H列にチェックボックス（未チェック・中央）
  assert.strictEqual(w.file7.checkboxes['5,8'], true);
  assert.strictEqual(w.file7.get(5, 8), false);
  assert.strictEqual(w.file7.aligns['5,8'], 'center');
  // 空き行に残った赤字・太字を引き継がない：A〜H を黒・標準に
  for (let col = 1; col <= 8; col++) {
    assert.strictEqual(w.file7.weights[`5,${col}`], 'normal');
    assert.strictEqual(w.file7.colors[`5,${col}`], '#000000');
  }
  assert.ok(isStamp(w.file4.get(6, 21)));
});

test('GAS_Sec：File7 のシートが無ければ Copyflag4 を付けず、File5 にも書かない', () => {
  const w = buildWorld();
  const { gas, alerts } = loadGas(w, 'SET');
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  w.files.find(f => f.id === 'F7').sheets[0].name = '別名';
  gas.menuCopyV08();
  assert.match(alerts[0], /現場詳細/);
  assert.strictEqual(w.file4.get(6, 21), '');
  assert.strictEqual(w.file5.getLastRow(), 4);
});

test('GAS_Sec：途中で止まった行をやり直しても File6・File7 は二重にならない（指示書No が空でも）', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'SET');
  w.file1.cells[1] = formRow({ [C1.amount]: '1200000' });
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  // 1回目：File5 への書込みだけを失敗させる（File6・File7 は書けた状態で止まる）
  const orig = w.file5.getRange.bind(w.file5);
  w.file5.getRange = (...a) => { const r = orig(...a); r.setValues = () => { throw new Error('書込み失敗'); }; return r; };
  gas.menuCopyV08();
  assert.strictEqual(w.file4.get(6, 21), '');
  const rows6 = w.file6.getLastRow(), rows7 = w.file7.getLastRow();
  // 2回目：File5 を戻してやり直す
  assert.ok(w.file6.getLastRow() > 9 && w.file7.getLastRow() > 4, '1回目で File6・File7 には書けている');
  delete w.file5.getRange;
  gas.menuCopyV08();
  assert.strictEqual(w.file6.getLastRow(), rows6, 'File6 が二重');
  assert.strictEqual(w.file7.getLastRow(), rows7, 'File7 が二重');
  assert.strictEqual(w.file5.getLastRow(), 5);
  assert.ok(isStamp(w.file4.get(6, 21)));
});

test('書込み行は見出し行より下だけを探す（上に空行がある新しいシート）', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'SET');
  w.file6.cells = [[], [], [], [], [], [], ['指示書No.', '', '担当者', '取引先名', '工事名', '金額']];
  w.file1.cells[1] = formRow({ [C1.amount]: '2500000' });
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  gas.menuCopyV08();
  assert.strictEqual(w.file6.get(8, 3), '東谷', '見出し（7行目）の次の8行目');
  assert.strictEqual(w.file6.get(2, 3), '');
});

test('タイムゾーンが米国のファイルでも、日付・Copyflag は日本時間どおりに書く（11/13 18:12 送信）', () => {
  const w = buildWorld();
  ['F4', 'F5', 'F6', 'F7'].forEach(id => { w.files.find(f => f.id === id).tz = 'America/Los_Angeles'; });
  w.files.find(f => f.id === 'F1').tz = 'Asia/Dili';
  const { gas, alerts } = loadGas(w, 'SET');
  w.file1.cells[1] = formRow({ 0: new Date(2026, 10, 13, 18, 12, 46), [C1.amount]: '1300000' });
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  same([w.file2.get(5, 1), w.file2.get(5, 2), w.file2.get(5, 10)], [11, 13, 2026]);
  assert.strictEqual(w.file4.get(6, 2), '2026/11/13', 'File4 の日付が11/12にずれた');
  assert.ok(isStamp(w.file1.get(2, 19)));
  gas.menuCopyV08();
  assert.match(alerts[0], /v08-File7 チェック欄・文字色/);
  assert.strictEqual(w.file5.get(5, 2), '2026/11/13');
  same(w.file7.cells[4].slice(0, 7), ['', '', '東谷', '岐阜市', '美江寺交差点歩道', '2026/12/12', '横断歩道\n歩道路側帯']);
  assert.ok(isStamp(w.file4.get(6, 21)));
});

test('取り戻し：File7 だけ抜けた行は Copyflag4 を消して「コピー実行」すれば File7 だけに書かれる', () => {
  const w = buildWorld();
  ['F4', 'F5', 'F6', 'F7'].forEach(id => { w.files.find(f => f.id === id).tz = 'America/Los_Angeles'; });
  // 古い版で File5・File6 にだけ書かれ、Copyflag4 が付いた状態を作る（日付は実物と同じく日付型）
  const d = new Date(2026, 10, 13);
  const row4 = ['', d, '', '', '東谷', '岐阜県警契約課', '岐阜太郎', '25日', '', '岐阜県薮田1-1-1', '岐阜薮田交差点', '2026/12/30', '', '', '', '各務原市役所工事部', '○', '○', 1300000, '１．45cm幅\n２．横断歩道 30m', ''];
  w.file4.cells.push(row4.slice());
  w.file5.cells.push(row4.slice(0, 18));
  w.file6.cells[9] = ['', '', '東谷', '岐阜県警契約課', '岐阜薮田交差点', 1300000, '作成', '', '経理保管', '', '経理保管'];
  const rows5 = w.file5.getLastRow(), rows6 = w.file6.getLastRow();
  const { gas } = loadGas(w, 'SET');
  gas.menuCopyV08();
  assert.strictEqual(w.file5.getLastRow(), rows5, 'File5 が二重');
  assert.strictEqual(w.file6.getLastRow(), rows6, 'File6 が二重');
  same(w.file7.cells[4].slice(2, 7), ['東谷', '岐阜県警契約課', '岐阜薮田交差点', '2026/12/30', '１．45cm幅\n２．横断歩道 30m']);
  assert.ok(isStamp(w.file4.get(6, 21)));
});

// ===== 自動転記フラグ =====

// 設定ファイル1行目の T列「自動転記」・U列の値を差し替えた模擬ファイル一式
function worldWithAuto(value) {
  const w = buildWorld();
  const set = w.files.find(f => f.id === 'SET').sheets[0];
  if (value === undefined) { set.cells[0][19] = ''; set.cells[0][20] = ''; }
  else set.cells[0][20] = value;
  return w;
}
const pendingWorld = value => {
  const w = worldWithAuto(value);
  const { gas } = loadGas(w, 'SET');
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });   // GAS_Pri は自動転記に関係なく動く
  assert.ok(isStamp(w.file1.get(2, 19)), 'フォーム送信の転記が動いていない');
  assert.ok(isStamp(w.file2.get(5, 11)), 'フォーム送信で File3 へ書いていない');
  w.file2.set(5, 11, ''); w.file3Nov.cells.splice(4);   // File3 へまだ書いていない行として深夜・コピー実行を試す
  w.file4.set(6, 3, '2600011'); w.file4.set(6, 4, '099');   // 指示書No を入力済み（深夜コピーの条件）
  return w;
};

test('自動転記「無」：深夜のコピー実行は何もしない（メールも出さない）', () => {
  const w = pendingWorld('無');
  const { gas, mails } = loadGas(w, 'SET');
  const rows5 = w.file5.getLastRow();
  gas.nightlyCopyV08();
  assert.strictEqual(w.file5.getLastRow(), rows5, 'File5 に書かれた');
  assert.strictEqual(w.file4.get(6, 21), '', 'Copyflag4 が付いた');
  assert.strictEqual(w.file2.get(5, 11), '', 'Copyflag2 が付いた');
  assert.strictEqual(mails.length, 0);
});

test('自動転記「無」でも、メニューの「コピー実行」は動く', () => {
  const w = pendingWorld('無');
  const { gas, alerts } = loadGas(w, 'SET');
  gas.menuCopyV08();
  assert.ok(isStamp(w.file4.get(6, 21)), 'Copyflag4 が付かない');
  assert.ok(isStamp(w.file2.get(5, 11)), 'Copyflag2 が付かない');
  assert.match(alerts[0], /v08-File7 チェック欄・文字色/);
});

test('自動転記「有」：深夜のコピー実行は今までどおり動く', () => {
  const w = pendingWorld('有');
  const { gas } = loadGas(w, 'SET');
  gas.nightlyCopyV08();
  assert.ok(isStamp(w.file4.get(6, 21)));
  assert.ok(isStamp(w.file2.get(5, 11)));
});

test('自動転記のセルが無い・空欄・読めない値なら「有」として動き、設定の確認で注意を出す', () => {
  [undefined, '', 'する'].forEach(v => {
    const w = pendingWorld(v);
    const { gas, alerts } = loadGas(w, 'SET');
    gas.nightlyCopyV08();
    assert.ok(isStamp(w.file4.get(6, 21)), `値 ${v} で深夜のコピーが止まった`);
    gas.menuCheckSettingsV08();
    assert.match(alerts[0], /自動転記（深夜1時台のコピー実行）：有\n   ※/);
  });
});

test('「無し」「なし」「OFF」も「無」、設定の確認に表示する。説明文の中の「自動転記」は読まない', () => {
  ['無し', 'なし', 'OFF', ' 無 '].forEach(v => {
    const { gas } = loadGas(worldWithAuto(v), 'SET');
    const cfg = gas.parseSettings_(worldWithAuto(v).files.find(f => f.id === 'SET').sheets[0].cells);
    assert.strictEqual(cfg.autoCopy.on, false, v);
  });
  const w = worldWithAuto('無');
  const set = w.files.find(f => f.id === 'SET').sheets[0];
  set.cells.push(['', '', '　　更に「自動転記」のフラグ「有・無」を確認し「有」であれば、深夜1時に自動起動する']);
  set.maxRows = set.cells.length;
  const { gas, alerts } = loadGas(w, 'SET');
  gas.menuCheckSettingsV08();
  assert.match(alerts[0], /自動転記（深夜1時台のコピー実行）：無/);
  assert.ok(!/※/.test(alerts[0].split('\n').slice(0, 4).join('\n')), '注意が出た');
});

// ===== リンクのコピー =====

test('コピー実行：「作業指示書」に付いたリンクも File5 にコピーする（文字・ほかの列は今までどおり）', () => {
  const w = buildWorld();
  const row4 = ['', '2026/11/17', '2603611', '016', '横井', '市川工務店', '柴田', '末', '作業指示書', '', 'リンクのテスト工事', '2026/12/01', '', '', '', '', '', '', 300000, '', ''];
  w.file4.cells.push(row4.slice());
  const url = 'https://docs.google.com/spreadsheets/d/1D9dtFOKnwa1ov-1HscSb-IGVXD3z_9OW/edit?gid=1322362326#gid=1322362326';
  w.file4.links['6,9'] = url;
  const { gas } = loadGas(w, 'SET');
  gas.menuCopyV08();
  assert.strictEqual(w.file5.get(5, 9), '作業指示書');
  assert.strictEqual(w.file5.links['5,9'], url, 'リンクがコピーされていない');
  assert.strictEqual(w.file5.get(5, 11), 'リンクのテスト工事');
  assert.ok(!w.file5.links['5,11'], 'リンクの無い列にリンクが付いた');
  assert.ok(isStamp(w.file4.get(6, 21)));
  // File7（リンク先の列は転記しない）にはリンクを付けない
  assert.deepStrictEqual(Object.keys(w.file7.links), []);
});

test('リンクが無い行・リンクを読めないときも、文字は今までどおりコピーする', () => {
  const w = buildWorld();
  w.file4.cells.push(['', '2026/11/17', '2603611', '017', '横井', '市川工務店', '柴田', '末', '作業指示書', '', 'リンク無し工事', '', '', '', '', '', '', '', 300000, '', '']);
  const { gas } = loadGas(w, 'SET');
  const orig = w.file4.getRange.bind(w.file4);
  w.file4.getRange = (...a) => { const r = orig(...a); r.getRichTextValues = () => { throw new Error('読めない'); }; return r; };
  gas.menuCopyV08();
  assert.strictEqual(w.file5.get(5, 9), '作業指示書');
  assert.deepStrictEqual(Object.keys(w.file5.links), []);
  assert.ok(isStamp(w.file4.get(6, 21)));
});

// ===== 深夜コピーの条件（指示書No）・月の区切りの赤線 =====

test('深夜：日付はあるのに指示書No が空の未コピー行が1つでもあれば、深夜のコピーは何もしない（メールで知らせる）', () => {
  const w = pendingWorld('有');
  w.file4.set(6, 3, ''); w.file4.set(6, 4, '');   // 指示書No を消す
  const { gas, mails, alerts } = loadGas(w, 'SET');
  const rows5 = w.file5.getLastRow();
  gas.nightlyCopyV08();
  assert.strictEqual(w.file5.getLastRow(), rows5, 'File5 に書かれた');
  assert.strictEqual(w.file4.get(6, 21), '', 'Copyflag4 が付いた');
  assert.strictEqual(w.file2.get(5, 11), '', 'File2→File3 も行わない');
  assert.strictEqual(mails.length, 1);
  assert.match(mails[0], /見送りました[\s\S]*6行目/);
  gas.menuCheckSettingsV08();
  assert.match(alerts[0], /今夜の深夜コピーは行いません（6行目）/);
  // 手動のコピー実行はできる
  gas.menuCopyV08();
  assert.ok(isStamp(w.file4.get(6, 21)), '手動のコピー実行ができない');
});

test('深夜：コピー済みの行や、日付の無い行は条件に入れない', () => {
  const w = pendingWorld('有');
  w.file4.cells.push(['', '', '', '', 'メモだけの行']);          // 日付なし
  w.file4.cells[3][2] = '';                                      // コピー済み（4行目）の指示書No が空でも関係ない
  const { gas } = loadGas(w, 'SET');
  gas.nightlyCopyV08();
  assert.ok(isStamp(w.file4.get(6, 21)), '深夜のコピーが止まった');
});

test('月の区切り：新しい月の最初の行の上（先月末の行）の下罫線を赤に。日付が前後した行では区切らない', () => {
  const w = buildWorld();
  const { gas } = loadGas(w, 'SET');
  const sh = w.file5;
  sh.cells = [sh.cells[0], [], [], ['', '2026/10/30'], ['', '2026/10/31'], ['', '2026/11/02'], ['', '2026/10/06'], ['', '2026/11/05'], ['', '2026/12/01']];
  sh.borders = [];
  const n = gas.markMonthBorders_(sh, 1, 2);
  assert.strictEqual(n, 2);
  assert.deepStrictEqual(sh.borders.map(b => [b.row, b.col, b.width, b.color]), [[5, 2, 17, '#ff0000'], [8, 2, 17, '#ff0000']], '10/31 の下と 11/05 の下だけ');
});

test('月の区切り：フォーム送信で File4 に書いたとき・コピー実行で File5 に書いたときに赤線を引く', () => {
  const w = buildWorld();
  w.file4.borders = []; w.file5.borders = [];
  const { gas } = loadGas(w, 'SET');
  w.file1.cells[1] = formRow({ 0: new Date(2026, 11, 1, 9, 0) });   // 12月の受注（既存は11月）
  gas.onFormSubmitV08({ range: w.file1.getRange(2, 1) });
  assert.deepStrictEqual(w.file4.borders.map(b => b.row), [5], 'File4：11月の最後の行（5行目）の下');
  w.file4.set(6, 3, '2600012'); w.file4.set(6, 4, '001');
  gas.menuCopyV08();
  assert.deepStrictEqual(w.file5.borders.map(b => b.row), [4], 'File5：11月の最後の行（4行目）の下');
});

let failed = 0;
tests.forEach(t => {
  try { t.fn(); console.log(`ok   ${t.name}`); }
  catch (e) { failed++; console.log(`FAIL ${t.name}\n     ${e.stack.split('\n').slice(0, 3).join('\n     ')}`); }
});
console.log(`\n${tests.length - failed}/${tests.length} passed`);
process.exit(failed ? 1 : 0);
