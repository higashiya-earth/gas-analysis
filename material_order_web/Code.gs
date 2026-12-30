/**
 * 材料入力Web（GAS Webアプリ）
 *
 * 原型：材料入力一覧_261229_プルダウン_数量.xlsx
 *   - 材料ごとに「発注方法・材料メーカー・使用時期（年月＋日）・数量」を最大10行
 *   - 単位と1単位あたりの重さ（例：溶融_白 = 袋/20Kg）
 *
 * 保存先：このスクリプトを入れたスプレッドシート
 *   - 「材料入力」  … 1行 = 指示書No × 材料 × 使用時期（縦持ち）
 *   - 「リスト」    … 発注方法・材料メーカー・使用時期・材料マスタ・登録できるGoogleグループ（K列）
 *   - 「月別集計」  … 材料 × 年月の合計（kg）
 *
 * 公開範囲：appsscript.json で access = DOMAIN（社内のGoogleアカウントだけが開ける）
 */

// ===== 設定 =====
const CONFIG = {
  // 受注一覧のスプレッドシートID。空なら指示書Noは手入力のみ
  JUCHU_ID: '1ZHURGcsQo39k7AtFq44mxbnnqIlkxJ1fbO_OQ0wcS2w',
  // 受注一覧の月シートで、指示書No（C列）・場所/工事名（H列）・担当（I列）を読む
  JUCHU_FIRST_ROW: 4,
  JUCHU_COL_NO: 3,
  JUCHU_COL_NAME: 8,
  JUCHU_COL_TANTO: 9,
  MAX_ROWS_PER_MATERIAL: 10,   // ①〜⑩
  MONTHS_AHEAD: 12             // 年月の候補（当月から12か月）
};

const SHEET_ENTRY = '材料入力';
const SHEET_LIST = 'リスト';
const SHEET_SUM = '月別集計';
// 登録できる人：リストシートのK列＝Googleグループのアドレス
const GROUP_COL = 11;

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
    .setTitle('材料入力')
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
  return {
    user: user,
    allowed: access.ok,
    denyReason: access.reason,
    hachuHoho: readListColumn_(list, 1),
    makers: readListColumn_(list, 2),
    days: readListColumn_(list, 3),
    months: nextMonths_(CONFIG.MONTHS_AHEAD),
    materials: readMaterials_(list),
    jobs: readJobs_()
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
  if (!shijiNo) throw new Error('指示書Noを入れてください。');
  const lines = (payload.lines || []).filter(l => Number(l.qty) > 0);
  if (!lines.length) throw new Error('数量が入っている行がありません。');
  lines.forEach(l => {
    if (!l.material) throw new Error('材料名が空の行があります。');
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
        id, now, user, shijiNo, payload.jobName || '', payload.tanto || '',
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
    list.getRange(1, GROUP_COL, 1, 2).setValues([['登録できるグループ（メール）', 'メモ']]).setFontWeight('bold');
    list.getRange(2, GROUP_COL + 2).setValue('K列が空のあいだは、社内の全員が登録できる。グループのアドレスを入れると、そのグループのメンバーだけが登録できる（複数可）。');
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

/** 受注一覧の月シート（「26期6月」形式）すべてから 指示書No・工事名・担当 を集める（同じNoは新しい月を優先） */
function readJobs_() {
  if (!CONFIG.JUCHU_ID) return [];
  try {
    const ss = SpreadsheetApp.openById(CONFIG.JUCHU_ID);
    const monthly = ss.getSheets().filter(s => /^\d+期\d+月$/.test(s.getName()));
    const map = {};
    monthly.forEach(s => {
      const last = s.getLastRow();
      if (last < CONFIG.JUCHU_FIRST_ROW) return;
      const width = Math.max(CONFIG.JUCHU_COL_NO, CONFIG.JUCHU_COL_NAME, CONFIG.JUCHU_COL_TANTO);
      const vals = s.getRange(CONFIG.JUCHU_FIRST_ROW, 1, last - CONFIG.JUCHU_FIRST_ROW + 1, width).getDisplayValues();
      vals.forEach(r => {
        const no = r[CONFIG.JUCHU_COL_NO - 1].trim();
        if (!no) return;
        map[no] = { no: no, name: r[CONFIG.JUCHU_COL_NAME - 1].trim(), tanto: r[CONFIG.JUCHU_COL_TANTO - 1].trim() };
      });
    });
    return Object.keys(map).map(k => map[k]);
  } catch (e) {
    console.warn('受注一覧を読めませんでした: ' + e);
    return [];
  }
}

// ===== 登録できる人（Googleグループ） =====
// リストシートK列にGoogleグループのアドレス（例：hachu@nlg.co.jp）を入れる。複数可（どれかに入っていればよい）。
// K列が空なら、社内の全員が登録できる。
function readGroups_(list) {
  return readListColumn_(list, GROUP_COL).map(normEmail_).filter(e => e.indexOf('@') > 0);
}

function normEmail_(e) {
  return String(e || '').trim().toLowerCase();
}

/** { ok: true/false, reason: 止めた理由 } */
function checkAccess_(email, groups) {
  if (!groups.length) return { ok: true, reason: '' };
  if (!email) return { ok: false, reason: 'ログイン中のアカウントを確認できません。' };
  const errors = [];
  for (const g of groups) {
    try {
      // hasUser は、そのグループの直接のメンバーかどうかを見る
      if (GroupsApp.getGroupByEmail(g).hasUser(email)) return { ok: true, reason: '' };
    } catch (e) {
      errors.push(g);
      console.warn('グループを確認できません: ' + g + ' / ' + e);
    }
  }
  if (errors.length === groups.length) {
    return { ok: false, reason: 'グループ（' + errors.join('、') + '）のメンバーを確認できません。デプロイした人がメンバーを見られる設定か、管理する人に確認してください。' };
  }
  return { ok: false, reason: 'このアカウント（' + email + '）は、登録できるグループ（' + groups.join('、') + '）に入っていません。管理する人に、グループへの追加を頼んでください。' };
}

function accessFor_(list) {
  return checkAccess_(Session.getActiveUser().getEmail(), list ? readGroups_(list) : []);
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
