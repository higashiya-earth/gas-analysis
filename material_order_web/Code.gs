/**
 * 材料入力Web（GAS Webアプリ）
 *
 * 原型：材料入力一覧_261229_プルダウン_数量.xlsx
 *   - 材料ごとに「発注方法・材料メーカー・使用時期（年月＋日）・数量」を最大10行
 *   - 単位と1単位あたりの重さ（例：溶融_白 = 袋/20Kg）
 *
 * 保存先：このスクリプトを入れたスプレッドシート
 *   - 「材料入力」  … 1行 = 指示書No × 材料 × 使用時期（縦持ち）
 *   - 「リスト」    … 発注方法・材料メーカー・使用時期・材料マスタ・登録できる人とグループ（K列）
 *
 * 指示書Noの候補：工事インデックス_main の「工事Index」（フラグが「完工」「中止」「重複」の工事は除く）
 *   - 「月別集計」  … 材料 × 年月の合計（kg）
 *
 * 公開範囲：appsscript.json で access = DOMAIN（社内のGoogleアカウントだけが開ける）
 */

// ===== 設定 =====
const CONFIG = {
  // 工事インデックス_main（指示書Noの候補）。「工事Index」シートの3行目から読む
  INDEX_ID: '1lBONB6JbPo8LRql0W3XHS2uIFJgjWQtxnTzsP1IliG0',
  INDEX_SHEET: '工事Index',
  INDEX_FIRST_ROW: 3,
  // 列：B=日付, C=指示書No, D=枝番（指示書No＝C＋D）, E=担当者, J=工事個所, K=工事名, L=工事予定日, S=フラグ
  IDX_COL: { date: 2, no: 3, eda: 4, tanto: 5, place: 10, name: 11, yotei: 12, flag: 19 },
  EXCLUDE_FLAGS: ['完工', '中止', '重複'],     // このフラグの工事は選べない
  MAX_ROWS_PER_MATERIAL: 10,   // ①〜⑩
  MONTHS_AHEAD: 12             // 年月の候補（当月から12か月）
};

const SHEET_ENTRY = '材料入力';
const SHEET_LIST = 'リスト';
const SHEET_SUM = '月別集計';
// 登録できる人：リストシートのK列＝個人のメールアドレス、またはGoogleグループのアドレス
const ACCESS_COL = 11;

const ENTRY_HEADERS = [
  '登録ID', '登録日時', '入力者', '指示書No', '工事名', '担当',
  '材料名', '区分', '発注方法', '材料メーカー', '年月', '日', '数量', '単位', '1単位kg', '数量kg',
  '備考', '状態'
];

// 原型エクセルの材料（品名・単位・1単位あたりkg）
const DEFAULT_MATERIALS = [
  ['溶融_白', '袋', 20],
  ['溶融_黄', '袋', 20],
  ['ガラスビーズ', '缶', 25],
  ['Asプライマー', '缶', 15],
  ['Coプライマー', '缶', 15],
  ['ミストグリップ', 'セット', 20],
  ['ホワイトシリカ', '袋', 25],
  ['EM速乾', '缶', 16]
];

// ===== Web =====
function doGet() {
  return HtmlService.createTemplateFromFile('Index')
    .evaluate()
    .setTitle('材料使用量入力')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1')
    // 社内ポータル（Googleサイト等）に埋め込めるようにする
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

/** 画面の初期データ */
function getInitData() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  ensureSheets_(ss);
  const list = ss.getSheetByName(SHEET_LIST);
  const user = Session.getActiveUser().getEmail();
  const access = accessFor_(list);
  const idx = readJobs_();
  return {
    user: user,
    allowed: access.ok,
    denyReason: access.reason,
    hachuHoho: readListColumn_(list, 1),
    makers: readListColumn_(list, 2),
    days: readListColumn_(list, 3),
    months: nextMonths_(CONFIG.MONTHS_AHEAD),
    materials: readMaterials_(list),
    jobs: idx.jobs,
    jobsError: idx.error
  };
}

/** 指示書Noで登録済みの内容を読む（編集用） */
function getEntries(shijiNo) {
  assertAllowed_();
  shijiNo = String(shijiNo || '').trim();
  if (!shijiNo) return [];
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_ENTRY);
  if (!sh || sh.getLastRow() < 2) return [];
  const values = sh.getRange(2, 1, sh.getLastRow() - 1, ENTRY_HEADERS.length).getDisplayValues();
  const c = colIndex_();
  return values
    .filter(r => r[c['指示書No']] === shijiNo && r[c['状態']] !== '取消')
    .map(r => ({
      material: r[c['材料名']], kubun: r[c['区分']], hoho: r[c['発注方法']], maker: r[c['材料メーカー']],
      month: r[c['年月']], day: r[c['日']], qty: Number(r[c['数量']]) || 0, unit: r[c['単位']],
      kgPerUnit: Number(r[c['1単位kg']]) || 0, note: r[c['備考']]
    }));
}

/**
 * 保存。同じ指示書Noの「未発注」の行は取消にしてから、新しい行を書き込む。
 * 発注済の行は残す（発注後に数を変えたときは備考に書いてもらう）。
 */
function saveEntries(payload) {
  assertAllowed_();
  const shijiNo = String(payload && payload.shijiNo || '').trim();
  if (!shijiNo) throw new Error('指示書Noを選んでください。');
  const idx = readJobs_();
  if (idx.error) throw new Error(idx.error);
  const job = idx.jobs.filter(j => j.no === shijiNo)[0];
  if (!job) throw new Error('指示書No ' + shijiNo + ' は、工事インデックスにないか、フラグが「' + CONFIG.EXCLUDE_FLAGS.join('」「') + '」です。');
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
    // 既存の未発注行を取消
    let cancelled = 0;
    if (sh.getLastRow() >= 2) {
      const rng = sh.getRange(2, 1, sh.getLastRow() - 1, ENTRY_HEADERS.length);
      const vals = rng.getDisplayValues();
      vals.forEach((r, i) => {
        if (r[c['指示書No']] === shijiNo && r[c['状態']] === '未発注') {
          sh.getRange(i + 2, c['状態'] + 1).setValue('取消');
          cancelled++;
        }
      });
    }
    const now = new Date();
    const user = Session.getActiveUser().getEmail();
    const id = Utilities.formatDate(now, 'Asia/Tokyo', 'yyMMddHHmmss');
    const rows = lines.map(l => {
      const kg = Number(l.kgPerUnit) || 0;
      const qty = Number(l.qty);
      return [
        id, now, user, shijiNo, job.name, job.tanto,
        l.material, l.kubun || '', l.hoho || '', l.maker || '', "'" + l.month, l.day || '', qty, l.unit || '', kg || '',
        kg ? Math.round(qty * kg * 10) / 10 : '',
        l.note || '', '未発注'
      ];
    });
    sh.getRange(sh.getLastRow() + 1, 1, rows.length, ENTRY_HEADERS.length).setValues(rows);
    return { id: id, saved: rows.length, cancelled: cancelled };
  } finally {
    lock.releaseLock();
  }
}

// ===== 初期設定（最初に1回、エディタから実行） =====
function setup() {
  ensureSheets_(SpreadsheetApp.getActiveSpreadsheet());
}

function ensureSheets_(ss) {
  let sh = ss.getSheetByName(SHEET_ENTRY);
  if (!sh) {
    sh = ss.insertSheet(SHEET_ENTRY);
    sh.getRange(1, 1, 1, ENTRY_HEADERS.length).setValues([ENTRY_HEADERS])
      .setFontWeight('bold').setBackground('#00463C').setFontColor('#FFFFFF');
    sh.setFrozenRows(1);
    sh.getRange('B:B').setNumberFormat('yyyy/mm/dd hh:mm');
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
  if (!ss.getSheetByName(SHEET_SUM)) {
    const sum = ss.insertSheet(SHEET_SUM);
    sum.getRange('A1').setValue('材料×年月の合計（kg）。状態が「取消」の行は除く。');
    // 材料入力：G=材料名, K=年月, P=数量kg, R=状態
    sum.getRange('A3').setFormula(
      "=IFERROR(QUERY('" + SHEET_ENTRY + "'!A:R,\"select G, sum(P) where R <> '取消' and G is not null group by G pivot K label sum(P) ''\",1),\"まだ登録がありません\")");
  }
}

// ===== 読み込み =====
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
 * 工事インデックス_main の「工事Index」から、選べる工事を集める。
 * 指示書No＝C列＋D列（枝番）。フラグ（S列）が「完工」「中止」「重複」の行は除く。日付（B列）の新しい順。
 * 返り値：{ jobs: [{no, name, place, tanto, date, yotei, flag}], error: 読めなかったときの理由 }
 */
function readJobs_() {
  try {
    const sh = SpreadsheetApp.openById(CONFIG.INDEX_ID).getSheetByName(CONFIG.INDEX_SHEET);
    if (!sh) return { jobs: [], error: '工事インデックスに「' + CONFIG.INDEX_SHEET + '」シートがありません。' };
    const C = CONFIG.IDX_COL, first = CONFIG.INDEX_FIRST_ROW, last = sh.getLastRow();
    if (last < first) return { jobs: [], error: '' };
    const width = Math.max.apply(null, Object.keys(C).map(k => C[k]));
    const rng = sh.getRange(first, 1, last - first + 1, width);
    const disp = rng.getDisplayValues(), raw = rng.getValues();
    const map = {};
    disp.forEach((r, i) => {
      const base = r[C.no - 1].trim();
      if (!base) return;
      const flag = r[C.flag - 1].trim();
      if (CONFIG.EXCLUDE_FLAGS.indexOf(flag) >= 0) return;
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
