/**
 * 材料使用量入力（GAS Webアプリ）
 *
 * このスクリプトは「材料入力一覧」（本番）または「材料入力一覧_test」（テスト）に結びつけて使う。
 * 本番とテストでコードは同じ。読む先・メールの宛先などは、そのファイルの「設定」シートで切り替える。
 * （ファイルのIDやメールアドレスはコードに書かない）
 *
 * 入口は2つ
 *   入口①（フォームの続き）… URLの最後に ?from=form。フォームで送った受注を選ぶ。指示書Noは聞かない。
 *                             受付ID（送信日時＋メール）で保存し、紐づけは「No待ち」。
 *   入口②（Webだけ）     … URLそのまま。指示書Noを必ず選ぶ（工事インデックス_main から。完工・中止・重複は除く）。
 *
 * 紐づけ（1時間ごと）：確認_工事インデックスの Copyflag4 に日付が入った行と
 *   「日付＋工事個所＋当初受注金額」で照らし合わせ、1件だけ一致したら指示書Noを書き込む。
 *   7日たってもつながらない受付は、メールで知らせる（テストは管理者だけ、本運用は入力者＋管理者）。
 *
 * シート
 *   材料入力         … マスター。1行 = 工事 × 材料 × 使用時期
 *   リスト           … 発注方法・材料メーカー・使用時期・材料・登録できる人とグループ（K列）
 *   設定             … ENV・読む先のID・メールの宛先など
 *   材料カレンダー   … 閲覧用（材料 × 旬）。数式で作る
 *   材料タイムライン … 閲覧用（工事 × 材料 × 旬）。数式で作る
 *   月別集計         … 材料 × 年月の合計（kg）
 */

// ===== シート名・列 =====
const SHEET_ENTRY = '材料入力';
const SHEET_LIST = 'リスト';
const SHEET_SUM = '月別集計';
const SHEET_CONF = '設定';
const SHEET_CAL = '材料カレンダー';
const SHEET_TL = '材料タイムライン';
const ACCESS_COL = 11;            // リストのK列：登録できる人・グループ
const MAX_ROWS_PER_MATERIAL = 10; // ①〜⑩
const MONTHS_AHEAD = 12;          // 年月の候補（当月から12か月）
const EXCLUDE_FLAGS = ['完工', '中止', '重複'];

const ENTRY_HEADERS = [
  '登録ID', '登録日時', '入力者', '指示書No', '工事名', '担当',                 // A-F
  '材料名', '区分', '発注方法', '材料メーカー', '年月', '日', '数量', '単位', '1単位kg', '数量kg', // G-P
  '備考', '状態',                                                               // Q-R
  '受付ID', '受付日', '工事場所', '受注金額', '紐づけ', '紐づけ日時', '通知日'   // S-Y
];
// 紐づけ列（W）の値
const LINK = { DIRECT: '指示書Noで登録', WAIT: 'No待ち', DONE: '紐づけ済', CHECK: '要確認', DUP: '重複の疑い' };

// 設定シートの項目（値は空で作り、ファイルごとに入れる）
const CONF_ITEMS = [
  ['ENV', 'test', 'test＝テスト、prod＝本運用。テストのあいだ、メールは管理者だけに送る'],
  ['INDEX_ID', '', '工事インデックス_main のID（入口②の候補。読むだけ）'],
  ['INDEX_SHEET', '工事Index', ''],
  ['INDEX_FIRST_ROW', '3', ''],
  ['RESP_ID', '', '工事受注入力の回答のID（テスト：工事受注入力_test（回答）／本運用：工事受注入力_v08（回答））。空のあいだは入口①を使えない'],
  ['RESP_SHEET', 'フォームの回答 1', ''],
  ['KAKUNIN_ID', '', '確認_工事インデックスのID（テスト：_test／本運用：_v08）。紐づけで読むだけ。空のあいだは紐づけしない'],
  ['KAKUNIN_SHEET', '工事Index', ''],
  ['KAKUNIN_FIRST_ROW', '4', ''],
  ['MAIL_TO', '', '管理者のメールアドレス（7日メールの受取人）'],
  ['RECEIPT_DAYS', '30', '入口①で選べる受付（何日前までに送ったものか）'],
  ['NOTIFY_DAYS', '7', 'この日数たっても指示書Noにつながらない受付をメールで知らせる']
];

// 工事インデックス_main の列：B=日付, C=指示書No, D=枝番, E=担当者, J=工事個所, K=工事名, L=工事予定日, S=フラグ
const IDX_COL = { date: 2, no: 3, eda: 4, tanto: 5, place: 10, name: 11, yotei: 12, flag: 19 };
// 確認_工事インデックスの列：B=日付, C=指示書No, D=枝番, E=担当者, J=工事個所, S=当初受注金額, U=Copyflag4
const KK_COL = { date: 2, no: 3, eda: 4, tanto: 5, place: 10, amount: 19, flag4: 21 };

// 原型エクセルの材料（品名・単位・1単位あたりkg）
const DEFAULT_MATERIALS = [
  ['溶融_白', '袋', 20], ['溶融_黄', '袋', 20], ['ガラスビーズ', '缶', 25], ['Asプライマー', '缶', 15],
  ['Coプライマー', '缶', 15], ['ミストグリップ', 'セット', 20], ['ホワイトシリカ', '袋', 25], ['EM速乾', '缶', 16]
];

// ===== 設定の読み込み =====
let CONF_CACHE = null;
function conf_() {
  if (CONF_CACHE) return CONF_CACHE;
  const o = {};
  CONF_ITEMS.forEach(r => o[r[0]] = r[1]);
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_CONF);
  if (sh && sh.getLastRow() >= 2) {
    sh.getRange(2, 1, sh.getLastRow() - 1, 2).getDisplayValues().forEach(r => {
      const k = r[0].trim();
      if (k) o[k] = r[1].trim();
    });
  }
  o.ENV = o.ENV === 'prod' ? 'prod' : 'test';
  CONF_CACHE = o;
  return o;
}
function confNum_(k, def) { const n = Number(conf_()[k]); return n > 0 ? n : def; }

// ===== Web =====
function doGet(e) {
  const t = HtmlService.createTemplateFromFile('Index');
  t.mode = (e && e.parameter && e.parameter.from === 'form') ? 'form' : 'no';
  return t.evaluate()
    .setTitle('材料使用量入力')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // 社内ポータル（Googleサイト等）に埋め込めるようにする
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 画面の初期データ。mode：'form'＝入口①、'no'＝入口② */
function getInitData(mode) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_(ss);
  const list = ss.getSheetByName(SHEET_LIST);
  const user = Session.getActiveUser().getEmail();
  const access = accessFor_(list);
  const c = conf_();
  const out = {
    user: user, env: c.ENV, mode: mode === 'form' ? 'form' : 'no',
    webUrl: webUrl_(),
    allowed: access.ok, denyReason: access.reason,
    hachuHoho: readListColumn_(list, 1), makers: readListColumn_(list, 2), days: readListColumn_(list, 3),
    months: nextMonths_(MONTHS_AHEAD), materials: readMaterials_(list),
    jobs: [], jobsError: '', receipts: [], receiptsError: ''
  };
  if (out.mode === 'form') {
    const r = readReceipts_(user, confNum_('RECEIPT_DAYS', 30));
    out.receipts = r.receipts; out.receiptsError = r.error;
  } else {
    const idx = readJobs_();
    out.jobs = idx.jobs; out.jobsError = idx.error;
  }
  return out;
}

function webUrl_() {
  try { return ScriptApp.getService().getUrl() || ''; } catch (e) { return ''; }
}

/**
 * 登録済みの内容を読む（直すとき用）
 *   文字列 … 指示書No（入口②。入口①で入れて紐づいた行も出る）
 *   { receiptId } … 受付ID（入口①）。すでに指示書Noにつながっていたら linkedNo を返す
 */
function getEntries(arg) {
  assertAllowed_();
  const byReceipt = arg && typeof arg === 'object';
  const key = String(byReceipt ? arg.receiptId : arg || '').trim();
  if (!key) return byReceipt ? { rows: [], linkedNo: '' } : [];
  const c = colIndex_();
  const hit = entryValues_().filter(r => r[c['状態']] !== '取消' && (byReceipt ? r[c['受付ID']] === key : r[c['指示書No']] === key));
  const rows = hit.map(r => ({
    material: r[c['材料名']], kubun: r[c['区分']], hoho: r[c['発注方法']], maker: r[c['材料メーカー']],
    month: r[c['年月']], day: r[c['日']], qty: Number(r[c['数量']]) || 0, unit: r[c['単位']],
    kgPerUnit: Number(r[c['1単位kg']]) || 0, note: r[c['備考']]
  }));
  if (!byReceipt) return rows;
  const linked = hit.filter(r => r[c['指示書No']]).map(r => r[c['指示書No']])[0] || '';
  return { rows: rows, linkedNo: linked };
}

/**
 * 保存。payload = { mode:'form'|'no', shijiNo, receiptId, lines }
 * 同じ工事（指示書No、または受付ID）の「未発注」の行は取消にしてから、新しい行を書き込む。
 * 発注済の行は残す（発注後に数を変えたときは備考に書いてもらう）。
 */
function saveEntries(payload) {
  assertAllowed_();
  payload = payload || {};
  const mode = payload.mode === 'form' ? 'form' : 'no';
  const user = Session.getActiveUser().getEmail();
  let head; // 工事の情報（A〜F・S〜Wに入れるもの）
  if (mode === 'form') {
    const rid = String(payload.receiptId || '').trim();
    if (!rid) throw new Error('受注を選んでください。');
    const rec = findReceipt_(rid, user);
    if (!rec) throw new Error('この受付（' + rid + '）は、あなたがフォームで送ったものの中に見つかりません。');
    head = { no: '', name: rec.name, tanto: rec.tanto, rid: rid, date: rec.date, place: rec.place, amount: rec.amount, link: LINK.WAIT };
  } else {
    const shijiNo = String(payload.shijiNo || '').trim();
    if (!shijiNo) throw new Error('指示書Noを選んでください。');
    const idx = readJobs_();
    if (idx.error) throw new Error(idx.error);
    const job = idx.jobs.filter(j => j.no === shijiNo)[0];
    if (!job) throw new Error('指示書No ' + shijiNo + ' は、工事インデックスにないか、フラグが「' + EXCLUDE_FLAGS.join('」「') + '」です。');
    head = { no: shijiNo, name: job.name, tanto: job.tanto, rid: '', date: '', place: '', amount: '', link: LINK.DIRECT };
  }
  const lines = (payload.lines || []).filter(l => Number(l.qty) > 0);
  if (!lines.length) throw new Error('数量が入っている行がありません。');
  lines.forEach(l => {
    if (!l.material) throw new Error('品名が空の行があります。');
    if (!l.unit) throw new Error(l.material + '：単位を入れてください。');
    if (!l.month) throw new Error(l.material + '：年月を選んでください。');
    if (!(Number(l.qty) >= 0)) throw new Error(l.material + '：数量は0以上の数で入れてください。');
  });

  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    ensureSheets_(ss);
    const sh = ss.getSheetByName(SHEET_ENTRY);
    const c = colIndex_();
    const vals = entryValues_();
    if (mode === 'form') {
      const linked = vals.filter(r => r[c['受付ID']] === head.rid && r[c['状態']] !== '取消' && r[c['指示書No']])[0];
      if (linked) throw new Error('この受注は、すでに指示書No ' + linked[c['指示書No']] + ' につながっています。直すときは、入口②で指示書Noを選んでください。');
    }
    // 同じ工事の未発注行を取消
    let cancelled = 0;
    vals.forEach((r, i) => {
      const same = mode === 'form' ? r[c['受付ID']] === head.rid : r[c['指示書No']] === head.no;
      if (same && r[c['状態']] === '未発注') {
        sh.getRange(i + 2, c['状態'] + 1).setValue('取消');
        cancelled++;
      }
    });
    const now = new Date();
    const id = Utilities.formatDate(now, 'Asia/Tokyo', 'yyMMddHHmmss');
    const rows = lines.map(l => {
      const kg = Number(l.kgPerUnit) || 0;
      const qty = Number(l.qty);
      return [
        id, now, user, head.no ? "'" + head.no : '', head.name, head.tanto,
        l.material, l.kubun || '', l.hoho || '', l.maker || '', "'" + l.month, l.day || '', qty, l.unit || '', kg || '',
        kg ? Math.round(qty * kg * 10) / 10 : '',
        l.note || '', '未発注',
        head.rid, head.date ? "'" + head.date : '', head.place, head.amount, head.link, '', ''
      ];
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, ENTRY_HEADERS.length).setValues(rows);
    return { id: id, saved: rows.length, cancelled: cancelled };
  } finally {
    lock.releaseLock();
  }
}

// ===== 入口①：フォームの受付 =====
/** 受付ID：R＋送信日時（yyMMdd-HHmmss）＋メールの@の前。例：R261224-211619-goto */
function receiptId_(ts, email) {
  return 'R' + Utilities.formatDate(ts, 'Asia/Tokyo', 'yyMMdd-HHmmss') + '-' + normEmail_(email).split('@')[0];
}

/** 見出しの名前で列を探す（完全一致、なければ前方一致）。0始まり、なければ -1 */
function findCol_(headers, name) {
  const h = headers.map(x => String(x || '').trim());
  let i = h.indexOf(name);
  if (i < 0) i = h.findIndex(x => x.indexOf(name) === 0);
  return i;
}

/**
 * 回答から、この人が送った受付を集める（新しい順）。days を入れると、その日数より前のものは除く。
 * 返り値：{ receipts: [{id, ts, date, name, place, amount, moto, jiki, tanto, entered, linkedNo}], error }
 */
function readReceipts_(email, days) {
  const c = conf_();
  if (!c.RESP_ID) return { receipts: [], error: '入口①（フォームの続き）はまだ準備中です。設定シートの RESP_ID に、工事受注入力の回答のIDを入れてください。' };
  let sh;
  try {
    sh = SpreadsheetApp.openById(c.RESP_ID).getSheetByName(c.RESP_SHEET);
  } catch (e) {
    console.warn('回答を読めませんでした: ' + e);
    return { receipts: [], error: '工事受注入力の回答を読めませんでした。デプロイした人がそのファイルを見られるか確認してください。' };
  }
  if (!sh) return { receipts: [], error: '回答に「' + c.RESP_SHEET + '」シートがありません。' };
  const last = sh.getLastRow(), width = sh.getLastColumn();
  if (last < 2) return { receipts: [], error: '' };
  const headers = sh.getRange(1, 1, 1, width).getDisplayValues()[0];
  const col = {
    ts: findCol_(headers, 'タイムスタンプ'), mail: findCol_(headers, 'メールアドレス'), tanto: findCol_(headers, '担当'),
    moto: findCol_(headers, '元請業者'), name: findCol_(headers, '契約工事名'), place: findCol_(headers, '工事場所'),
    amount: findCol_(headers, '受注金額'), jiki: findCol_(headers, '工事時期')
  };
  if (col.ts < 0 || col.mail < 0) return { receipts: [], error: '回答の見出しに「タイムスタンプ」「メールアドレス」が見つかりません。' };
  const rng = sh.getRange(2, 1, last - 1, width);
  const raw = rng.getValues(), disp = rng.getDisplayValues();
  const me = normEmail_(email);
  const since = days ? new Date(Date.now() - days * 86400000) : null;
  // 材料入力にある受付（取消以外）
  const ec = colIndex_(), entered = {};
  entryValues_().forEach(r => {
    const rid = r[ec['受付ID']];
    if (rid && r[ec['状態']] !== '取消') entered[rid] = entered[rid] || r[ec['指示書No']] || '';
  });
  const out = [];
  raw.forEach((r, i) => {
    const ts = r[col.ts];
    if (!(ts instanceof Date)) return;
    if (normEmail_(r[col.mail]) !== me) return;
    if (since && ts < since) return;
    const d = disp[i], get = k => col[k] >= 0 ? d[col[k]].trim() : '';
    const id = receiptId_(ts, r[col.mail]);
    out.push({
      id: id, ts: Utilities.formatDate(ts, 'Asia/Tokyo', 'yyyy/MM/dd HH:mm'), date: Utilities.formatDate(ts, 'Asia/Tokyo', 'yyyy/MM/dd'),
      name: get('name'), place: get('place'), amount: normAmount_(get('amount')), moto: get('moto'), jiki: get('jiki'), tanto: get('tanto'),
      entered: Object.prototype.hasOwnProperty.call(entered, id), linkedNo: entered[id] || ''
    });
  });
  out.sort((a, b) => b.ts.localeCompare(a.ts));
  return { receipts: out, error: '' };
}

function findReceipt_(rid, email) {
  return readReceipts_(email, 0).receipts.filter(r => r.id === rid)[0] || null;
}

// ===== 紐づけ（1時間ごと） =====
function normDate_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, 'Asia/Tokyo', 'yyyy/MM/dd');
  const m = String(v || '').match(/(\d{4})\D(\d{1,2})\D(\d{1,2})/);
  return m ? m[1] + '/' + ('0' + m[2]).slice(-2) + '/' + ('0' + m[3]).slice(-2) : '';
}
function normPlace_(v) { return String(v || '').normalize('NFKC').replace(/\s+/g, ''); }
function normAmount_(v) { return String(v == null ? '' : v).normalize('NFKC').replace(/[,\s円¥]/g, '').replace(/\.0+$/, ''); }
function linkKey_(date, place, amount) { return normDate_(date) + '|' + normPlace_(place) + '|' + normAmount_(amount); }

/**
 * 入口①の受付（No待ち・要確認）を、確認_工事インデックスの指示書Noにつなぐ。
 * Copyflag4 に日付が入っている行だけを見る。照合は 日付＋工事個所＋当初受注金額。
 *   1件だけ一致 → 指示書Noを書き込み「紐づけ済」（同じ指示書Noを入口②でも入れていたら「重複の疑い」）
 *   2件以上一致 → 「要確認」
 *   NOTIFY_DAYS たってもつながらない受付と「重複の疑い」は、メールで1回だけ知らせる
 */
function linkReceipts() {
  const c = conf_();
  if (!c.KAKUNIN_ID) { console.log('設定シートの KAKUNIN_ID が空なので、紐づけはしません。'); return { skipped: true }; }
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    // 確認_工事インデックス：Copyflag4 に日付がある行
    const kk = SpreadsheetApp.openById(c.KAKUNIN_ID).getSheetByName(c.KAKUNIN_SHEET);
    if (!kk) throw new Error('確認_工事インデックスに「' + c.KAKUNIN_SHEET + '」シートがありません。');
    const first = confNum_('KAKUNIN_FIRST_ROW', 4), kLast = kk.getLastRow();
    const index = {};
    if (kLast >= first) {
      const rng = kk.getRange(first, 1, kLast - first + 1, KK_COL.flag4);
      const raw = rng.getValues(), disp = rng.getDisplayValues();
      disp.forEach((r, i) => {
        const base = r[KK_COL.no - 1].trim();
        if (!base || !r[KK_COL.flag4 - 1].trim()) return;
        let eda = r[KK_COL.eda - 1].trim();
        if (/^\d{1,2}$/.test(eda)) eda = ('00' + eda).slice(-3);
        const key = linkKey_(raw[i][KK_COL.date - 1] || r[KK_COL.date - 1], r[KK_COL.place - 1], r[KK_COL.amount - 1]);
        (index[key] = index[key] || {})[base + eda] = r[KK_COL.tanto - 1].trim();
      });
    }
    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRY);
    const n = sh.getLastRow() - 1;
    if (n < 1) return { linked: 0, dup: 0, check: 0, mailed: 0 };
    const ec = colIndex_();
    const rng = sh.getRange(2, 1, n, ENTRY_HEADERS.length);
    const vals = rng.getValues(), disp = rng.getDisplayValues();
    // 入口②で入れた指示書No（取消以外）
    const direct = {};
    disp.forEach(r => { if (r[ec['紐づけ']] === LINK.DIRECT && r[ec['状態']] !== '取消') direct[r[ec['指示書No']]] = true; });
    // 受付IDごとにまとめる
    const groups = {};
    disp.forEach((r, i) => {
      const w = r[ec['紐づけ']];
      if (r[ec['状態']] === '取消' || !r[ec['受付ID']]) return;
      if (w !== LINK.WAIT && w !== LINK.CHECK && !(w === LINK.DUP && !r[ec['通知日']])) return;
      (groups[r[ec['受付ID']]] = groups[r[ec['受付ID']]] || []).push(i);
    });
    const now = new Date(), notifyDays = confNum_('NOTIFY_DAYS', 7);
    const res = { linked: 0, dup: 0, check: 0, mailed: 0 };
    const toMail = {}; // 入力者 → [{rid, ...}]
    const touched = {};
    Object.keys(groups).forEach(rid => {
      const rows = groups[rid], r0 = disp[rows[0]];
      let state = r0[ec['紐づけ']];
      if (state !== LINK.DUP) {
        const hit = index[linkKey_(r0[ec['受付日']], r0[ec['工事場所']], r0[ec['受注金額']])] || {};
        const nos = Object.keys(hit);
        if (nos.length === 1) {
          const no = nos[0];
          state = direct[no] ? LINK.DUP : LINK.DONE;
          rows.forEach(i => {
            vals[i][ec['指示書No']] = "'" + no;
            if (!vals[i][ec['担当']] && hit[no]) vals[i][ec['担当']] = hit[no];
            vals[i][ec['紐づけ']] = state;
            vals[i][ec['紐づけ日時']] = now;
            touched[i] = true;
          });
          if (state === LINK.DUP) res.dup++; else res.linked++;
        } else if (nos.length > 1 && state !== LINK.CHECK) {
          state = LINK.CHECK;
          rows.forEach(i => { vals[i][ec['紐づけ']] = state; touched[i] = true; });
          res.check++;
        }
      }
      // 知らせる：重複の疑い、または NOTIFY_DAYS たってもつながらない受付（通知は1回だけ）
      const age = (now - new Date(normDate_(r0[ec['受付日']]) || now)) / 86400000;
      const late = (state === LINK.WAIT || state === LINK.CHECK) && age >= notifyDays;
      if ((state === LINK.DUP || late) && !r0[ec['通知日']]) {
        if (late && state === LINK.WAIT) rows.forEach(i => { vals[i][ec['紐づけ']] = LINK.CHECK; });
        const who = r0[ec['入力者']];
        (toMail[who] = toMail[who] || []).push({
          rid: rid, date: r0[ec['受付日']], name: r0[ec['工事名']], place: r0[ec['工事場所']],
          reason: state === LINK.DUP ? '重複の疑い（同じ指示書Noが入口②でも登録されています）' : notifyDays + '日たっても指示書Noにつながりません'
        });
        rows.forEach(i => { vals[i][ec['通知日']] = now; touched[i] = true; });
      }
    });
    Object.keys(toMail).forEach(who => { sendNotice_(who, toMail[who]); res.mailed++; });
    if (Object.keys(touched).length) {
      // 指示書No・担当（D〜F）と 紐づけ〜通知日（W〜Y）だけ書き戻す
      sh.getRange(2, ec['指示書No'] + 1, n, 3).setValues(vals.map(r => r.slice(ec['指示書No'], ec['指示書No'] + 3)));
      sh.getRange(2, ec['紐づけ'] + 1, n, 3).setValues(vals.map(r => r.slice(ec['紐づけ'], ec['紐づけ'] + 3)));
    }
    console.log('紐づけ：' + JSON.stringify(res));
    return res;
  } finally {
    lock.releaseLock();
  }
}

function sendNotice_(who, items) {
  const c = conf_();
  const admin = c.MAIL_TO;
  // テストのあいだは管理者だけ。本運用は入力者（宛先）＋管理者（CC）
  const to = c.ENV === 'prod' ? (who || admin) : admin;
  if (!to) { console.warn('メールの宛先がありません（設定シートの MAIL_TO）。'); return; }
  const cc = c.ENV === 'prod' && who && admin && normEmail_(who) !== normEmail_(admin) ? admin : '';
  const body = [
    (c.ENV === 'prod' ? '' : '【テスト】') + '材料使用量入力で、確認が必要な受付があります。', '',
    items.map(x => '・' + x.date + '　' + x.name + '（' + x.place + '）\n　受付ID：' + x.rid + '\n　理由：' + x.reason).join('\n'), '',
    '入力者：' + (who || '不明'),
    '・つながらない受付：指示書Noが決まっていれば、材料使用量入力（入口②）で指示書Noを選んで入れ直してください。',
    '・重複の疑い：同じ工事を入口①と入口②の両方で入れていないか確かめ、いらないほうを直してください。',
    'このメールは1つの受付につき1回だけ届きます。'
  ].join('\n');
  const opt = { to: to, subject: (c.ENV === 'prod' ? '' : '【テスト】') + '材料使用量入力：確認が必要な受付（' + items.length + '件）', body: body };
  if (cc) opt.cc = cc;
  MailApp.sendEmail(opt);
}

// ===== メニュー・トリガー =====
function onOpen() {
  SpreadsheetApp.getUi().createMenu('材料の仕組み')
    .addItem('紐づけを今すぐ実行', 'linkReceiptsMenu')
    .addItem('1時間ごとの紐づけを始める', 'startHourly')
    .addItem('1時間ごとの紐づけを止める', 'stopHourly')
    .addSeparator()
    .addItem('シートを整える（足りないシート・列を作る）', 'setup')
    .addItem('閲覧シートの見た目を整える', 'restyleViews')
    .addToUi();
}
function linkReceiptsMenu() {
  const r = linkReceipts();
  SpreadsheetApp.getUi().alert(r.skipped ? '設定シートの KAKUNIN_ID が空なので、紐づけはしませんでした。'
    : '紐づけ済 ' + r.linked + '件／重複の疑い ' + r.dup + '件／要確認 ' + r.check + '件／メール ' + r.mailed + '通');
}
function startHourly() {
  stopHourly();
  ScriptApp.newTrigger('linkReceipts').timeBased().everyHours(1).create();
  try { SpreadsheetApp.getUi().alert('1時間ごとの紐づけを始めました。'); } catch (e) { /* エディタから実行したとき */ }
}
function stopHourly() {
  ScriptApp.getProjectTriggers().filter(t => t.getHandlerFunction() === 'linkReceipts').forEach(t => ScriptApp.deleteTrigger(t));
}

// ===== 初期設定（最初に1回、エディタかメニューから実行） =====
function setup() {
  ensureSheets_(SpreadsheetApp.getActiveSpreadsheet());
}

function ensureSheets_(ss) {
  let sh = ss.getSheetByName(SHEET_ENTRY);
  if (!sh) {
    sh = ss.insertSheet(SHEET_ENTRY);
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('yyyy/mm/dd hh:mm');
  }
  // 見出しが足りなければ足す（前の版の18列 → 25列）
  const head = sh.getRange(1, 1, 1, ENTRY_HEADERS.length);
  if (head.getDisplayValues()[0].join('|') !== ENTRY_HEADERS.join('|')) {
    head.setValues([ENTRY_HEADERS]).setFontWeight('bold').setBackground('#00463C').setFontColor('#FFFFFF');
  }
  let list = ss.getSheetByName(SHEET_LIST);
  if (!list) {
    list = ss.insertSheet(SHEET_LIST);
    list.getRange(1, 1, 1, 7).setValues([['発注方法', '材料メーカー', '使用時期', '', '材料名', '単位', '1単位kg']])
      .setFontWeight('bold');
    list.getRange(2, 1, 2, 1).setValues([['一括発注'], ['担当発注']]);
    list.getRange(2, 2, 4, 1).setValues([['キクテック'], ['アトミック'], ['信号機材'], ['指定なし']]);
    list.getRange(2, 3, 3, 1).setValues([['10日'], ['20日'], ['月末']]);
    list.getRange(2, 5, DEFAULT_MATERIALS.length, 3).setValues(DEFAULT_MATERIALS);
    list.getRange('I1').setValue('候補を増やすときは各列の一番下に続けて入力（途中に空白を入れない）。材料はE〜G列。');
    list.getRange(1, ACCESS_COL, 1, 2).setValues([['登録できる人・グループ（メール）', 'メモ']]).setFontWeight('bold');
    list.getRange(2, ACCESS_COL + 2).setValue(ACCESS_NOTE);
  }
  if (!ss.getSheetByName(SHEET_CONF)) {
    const cs = ss.insertSheet(SHEET_CONF);
    cs.getRange(1, 1, 1, 3).setValues([['項目', '値', '説明']]).setFontWeight('bold');
    cs.getRange(2, 1, CONF_ITEMS.length, 3).setValues(CONF_ITEMS);
    cs.getRange('B:B').setNumberFormat('@');
  }
  const v = viewFormulas_();
  [[SHEET_CAL, v.cal], [SHEET_TL, v.tl], [SHEET_SUM, v.sum]].forEach(([name, f]) => {
    if (ss.getSheetByName(name)) return;
    const s = ss.insertSheet(name);
    s.getRange('A3').setFormula(f);
    styleView_(s, name);
  });
}

/**
 * 閲覧用の数式。材料入力の列：D=指示書No, E=工事名, G=材料名, K=年月, L=日, M=数量, N=単位, P=数量kg, R=状態, T=受付日
 * 列の見出し：「26/12（改行）①上旬」。旬：10日＝①上旬、20日＝②中旬、月末＝③下旬、日の指定なし＝④月内（番号は並び順のため）
 */
function viewFormulas_() {
  const E = "'" + SHEET_ENTRY + "'!";
  const r = c => E + c + '2:' + c;
  const ym = 'LEFT(' + r('K') + ',2)&"/"&RIGHT(' + r('K') + ',2)';
  const jun = 'ARRAYFORMULA(IF(' + r('G') + '="",,' + ym + '&CHAR(10)&IFS(' + r('L') + '="10日","①上旬",' + r('L') + '="20日","②中旬",' + r('L') + '="月末","③下旬",TRUE,"④月内")))';
  const mat = r('G') + '&"（"&' + r('N') + '&"）"';
  const q = (label, col2, val, title, extra) => '=IFERROR(QUERY({' + label + ',' + col2 + ',' + val + ',' + r('R') + '},' +
    '"select Col1, sum(Col3) where Col4 <> \'取消\' and Col1 is not null' + (extra || '') + ' group by Col1 pivot Col2 label Col1 \'' + title + '\'",0),"まだ登録がありません")';
  return {
    cal: q('ARRAYFORMULA(IF(' + r('G') + '="",,' + mat + '))', jun, r('M'), '材料（単位）'),
    tl: q('ARRAYFORMULA(IF(' + r('G') + '="",,IF(' + r('D') + '<>"",' + r('D') + '&" "&' + r('E') + ',"No待ち "&' + r('T') + '&" "&' + r('E') + ')&"｜"&' + mat + '))', jun, r('M'), '工事｜材料（単位）'),
    sum: q(r('G'), 'ARRAYFORMULA(IF(' + r('G') + '="",,' + ym + '))', r('P'), '材料', ' and Col3 is not null')
  };
}

// 閲覧シートの見出しと説明（A1・A2）
const VIEW_TEXT = {};
VIEW_TEXT[SHEET_CAL] = ['材料カレンダー', 'いつ・どの材料を・どれだけ使うか（材料 × 旬の数量の合計）。上旬＝10日、中旬＝20日、下旬＝月末、月内＝日の指定なし。取消は除く。数式で作るので書き込まない。', 200];
VIEW_TEXT[SHEET_TL] = ['材料タイムライン', 'どの工事が・いつ・何を使うか（工事 × 材料 × 旬の数量）。指示書Noがまだの受注は「No待ち」で赤く出る。取消は除く。数式で作るので書き込まない。', 380];
VIEW_TEXT[SHEET_SUM] = ['月別集計（kg）', '材料 × 年月の重さの合計（kg）。kgがない材料（その他）は出ない。取消は除く。数式で作るので書き込まない。', 200];

/**
 * 閲覧シートの見た目（メニュー「閲覧シートの見た目を整える」でも使う）
 * 1行目：見出し、2行目：説明、3行目：表の見出し（緑）、4行目から：表（1行おきに薄い色、数は多いほど濃い緑）
 */
function styleView_(s, name) {
  const t = VIEW_TEXT[name];
  if (!t) return;
  const G = '#00463C', MUT = '#6F817B';
  const rows = Math.max(s.getMaxRows(), 200), cols = Math.max(s.getMaxColumns(), 60);
  if (s.getMaxRows() < rows) s.insertRowsAfter(s.getMaxRows(), rows - s.getMaxRows());
  if (s.getMaxColumns() < cols) s.insertColumnsAfter(s.getMaxColumns(), cols - s.getMaxColumns());
  s.setHiddenGridlines(true);
  s.getRange(1, 1, rows, cols).setFontSize(10).setVerticalAlignment('middle').setFontColor('#10201C');
  s.getRange('A1').setValue(t[0]).setFontSize(16).setFontWeight('bold').setFontColor(G);
  s.getRange('A2').setValue(t[1]).setFontSize(9).setFontColor(MUT);
  s.setRowHeight(1, 34); s.setRowHeight(2, 22); s.setRowHeight(3, 42);
  s.setRowHeights(4, rows - 3, 24);
  s.setColumnWidth(1, t[2]);
  s.setColumnWidths(2, cols - 1, 64);
  s.getRange(3, 1, 1, cols).setWrap(true).setFontWeight('bold').setHorizontalAlignment('center');
  s.getRange('A3').setHorizontalAlignment('left');
  s.getRange(4, 2, rows - 3, cols - 1).setHorizontalAlignment('center').setNumberFormat(name === SHEET_SUM ? '#,##0;-#,##0;;@' : 'General;-General;;@');
  s.getRange(4, 1, rows - 3, 1).setFontWeight(name === SHEET_TL ? 'normal' : 'bold').setFontColor(name === SHEET_TL ? '#10201C' : G);
  s.setFrozenRows(3);
  s.setFrozenColumns(1);
  const table = s.getRange(4, 1, rows - 3, cols), nums = s.getRange(4, 2, rows - 3, cols - 1);
  const rules = [];
  if (name === SHEET_TL) rules.push(SpreadsheetApp.newConditionalFormatRule().whenTextStartsWith('No待ち')
    .setFontColor('#D6452F').setBackground('#FFE7E1').setRanges([s.getRange(4, 1, rows - 3, 1)]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().setGradientMinpoint('#EEF7E2').setGradientMaxpoint('#7DBE9C').setRanges([nums]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND($A4<>"",ISEVEN(ROW()))').setBackground('#F2F6F4').setRanges([table]).build());
  rules.push(SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(A$3<>"",A$3<>"まだ登録がありません")').setBackground(G).setFontColor('#FFFFFF').setRanges([s.getRange(3, 1, 1, cols)]).build());
  s.setConditionalFormatRules(rules);
}

/** メニューから：3つの閲覧シートの数式と見た目を整え直す（中身は材料入力から作り直されるので消えない） */
function restyleViews() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_(ss);
  const v = viewFormulas_();
  [[SHEET_CAL, v.cal], [SHEET_TL, v.tl], [SHEET_SUM, v.sum]].forEach(([name, f]) => {
    const s = ss.getSheetByName(name);
    s.getRange('A3').setFormula(f);
    styleView_(s, name);
  });
}

// ===== 読み込み =====
function entryValues_() {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRY);
  if (!sh || sh.getLastRow() < 2) return [];
  return sh.getRange(2, 1, sh.getLastRow() - 1, ENTRY_HEADERS.length).getDisplayValues();
}

function readListColumn_(sh, col) {
  const last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, col, last - 1, 1).getDisplayValues()
    .map(r => r[0].trim()).filter(Boolean);
}

function readMaterials_(sh) {
  const last = sh.getLastRow();
  if (last < 2) return DEFAULT_MATERIALS.map(m => ({ name: m[0], unit: m[1], kg: m[2] }));
  return sh.getRange(2, 5, last - 1, 3).getDisplayValues()
    .filter(r => r[0].trim())
    .map(r => ({ name: r[0].trim(), unit: r[1].trim(), kg: Number(r[2]) || 0 }));
}

function nextMonths_(n) {
  const out = [];
  const d = new Date();
  for (let i = 0; i < n; i++) {
    const m = new Date(d.getFullYear(), d.getMonth() + i, 1);
    out.push(Utilities.formatDate(m, 'Asia/Tokyo', 'yyMM'));
  }
  return out;
}

/**
 * 工事インデックス_main の「工事Index」から、選べる工事を集める（入口②）。
 * 指示書No＝C列＋D列（枝番）。フラグ（S列）が「完工」「中止」「重複」の行は除く。日付（B列）の新しい順。
 */
function readJobs_() {
  const c = conf_();
  if (!c.INDEX_ID) return { jobs: [], error: '設定シートの INDEX_ID（工事インデックス_main）が空です。' };
  try {
    const sh = SpreadsheetApp.openById(c.INDEX_ID).getSheetByName(c.INDEX_SHEET);
    if (!sh) return { jobs: [], error: '工事インデックスに「' + c.INDEX_SHEET + '」シートがありません。' };
    const C = IDX_COL, first = confNum_('INDEX_FIRST_ROW', 3), last = sh.getLastRow();
    if (last < first) return { jobs: [], error: '' };
    const width = Math.max.apply(null, Object.keys(C).map(k => C[k]));
    const rng = sh.getRange(first, 1, last - first + 1, width);
    const disp = rng.getDisplayValues(), raw = rng.getValues();
    const map = {};
    disp.forEach((r, i) => {
      const base = r[C.no - 1].trim();
      if (!base) return;
      const flag = r[C.flag - 1].trim();
      if (EXCLUDE_FLAGS.indexOf(flag) >= 0) return;
      let eda = r[C.eda - 1].trim();
      if (/^\d{1,2}$/.test(eda)) eda = ('00' + eda).slice(-3); // 枝番が数値になっていたとき（56 → 056）
      const no = base + eda;
      const d = raw[i][C.date - 1];
      map[no] = {
        no: no, name: r[C.name - 1].trim(), place: r[C.place - 1].trim(), tanto: r[C.tanto - 1].trim(),
        date: d instanceof Date ? Utilities.formatDate(d, 'Asia/Tokyo', 'yyyy/MM/dd') : r[C.date - 1].trim(),
        yotei: r[C.yotei - 1].trim(), flag: flag
      };
    });
    const jobs = Object.keys(map).map(k => map[k]);
    jobs.sort((a, b) => (b.date || '').localeCompare(a.date || '') || b.no.localeCompare(a.no));
    return { jobs: jobs, error: '' };
  } catch (e) {
    console.warn('工事インデックスを読めませんでした: ' + e);
    return { jobs: [], error: '工事インデックスを読めませんでした。デプロイした人が「工事インデックス_main」を見られるか確認してください。' };
  }
}

// ===== 登録できる人（個人アドレスとGoogleグループ） =====
// リストシートK列に、個人のメールアドレスかGoogleグループのアドレスを入れる（混ぜてよい、何件でも）。
// どれか1つに当てはまれば登録できる。K列が空なら、社内の全員が登録できる。
const ACCESS_NOTE = 'K列が空のあいだは、社内の全員が登録できる。個人のメールアドレスかGoogleグループのアドレスを入れると、本人またはそのグループのメンバーだけが登録できる（混ぜてよい）。';

function readAccessList_(list) {
  return readListColumn_(list, ACCESS_COL).map(normEmail_).filter(e => e.indexOf('@') > 0);
}

function normEmail_(e) {
  return String(e || '').trim().toLowerCase();
}

/** { ok: true/false, reason: 止めた理由 } */
function checkAccess_(email, entries) {
  if (!entries.length) return { ok: true, reason: '' };
  const me = normEmail_(email);
  if (!me) return { ok: false, reason: 'ログイン中のアカウントを確認できません。' };
  // 1) 個人のアドレスとして一致するか
  if (entries.indexOf(me) >= 0) return { ok: true, reason: '' };
  // 2) グループとして、そのメンバーか（hasUser は直接のメンバーだけを見る）
  for (const g of entries) {
    try {
      if (GroupsApp.getGroupByEmail(g).hasUser(me)) return { ok: true, reason: '' };
    } catch (e) {
      // 個人のアドレス、またはメンバーを見られないグループ
      console.log('グループとして確認できません: ' + g);
    }
  }
  return { ok: false, reason: 'このアカウント（' + me + '）は、登録できる人・グループに入っていません。管理する人に、リストシートK列への追加か、グループへの追加を頼んでください。' };
}

function accessFor_(list) {
  return checkAccess_(Session.getActiveUser().getEmail(), list ? readAccessList_(list) : []);
}

function assertAllowed_() {
  const a = accessFor_(SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_LIST));
  if (!a.ok) throw new Error(a.reason);
}

function colIndex_() {
  const o = {};
  ENTRY_HEADERS.forEach((h, i) => o[h] = i);
  return o;
}
