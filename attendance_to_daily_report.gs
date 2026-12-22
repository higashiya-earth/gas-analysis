/**
 * 勤務表 → 総務部業務日報 転記 GAS
 *
 * 「勤務表_v088（東谷）」のスクリプトエディタに貼り付けて使う。
 * メニュー「日報転記」→「月を指定して転記」で実行し、最初に対象月（例：2611）を入力する。
 *
 * 【転記ルール】
 *  - 対象の勤怠区分：テレワーク／出勤／休日出勤（その他の区分は転記せず、確認画面に表示）
 *  - 計画・実行：テレワークは固定文言、出勤・休日出勤は備考。先頭行に文言、以降は「〃」
 *  - 進捗：「続」（休憩の行は空欄）
 *  - 出勤時間：最初の始業 ～ 最後の終業（1日2回勤務でも1組で書く）
 *  - 休憩がある日：12:00 から休憩時間分を「休憩」とする
 *  - 日報に1か所でも入力がある日は、その日を丸ごと飛ばす（上書きしない）
 *
 * 日付・時刻は表示文字列で読む（両ファイルのタイムゾーンが日本ではなく、
 * Date 型で読むと日付がずれるおそれがあるため）。
 */

const NIPPO_CONFIG = {
  ATTENDANCE_ID: '1R6jvDE8Cq3eHya8zw5PJlVjmgdQKvmWG59ahHcygLpc', // 勤務表_v088（東谷）
  REPORT_ID: '17KKT-Ulz62C58CbCM_3WyuVBF1gIOMoOC7hPcwFmqcI',     // 総務部業務日報_v080_2025
  PERSON_NAME: '東谷浩明',

  TELEWORK_TEXT: 'IT化,OneUpLab', // テレワークの日の計画・実行
  REPEAT_TEXT: '〃',              // 2行目以降
  PROGRESS_TEXT: '続',            // 進捗
  BREAK_TEXT: '休憩',
  BREAK_START: 12 * 60,           // 休憩の開始（分）＝12:00
  STATUS_TEXT: '出勤',

  TELEWORK_KIND: 'テレワーク',
  OFFICE_KINDS: ['出勤', '休日出勤'] // 備考を転記する勤怠区分
};

// 勤務表の位置（0始まり）
const NIPPO_ATT = {
  RANGE: 'A1:AO42',
  FIRST_ROW: 11,             // 12行目＝1日
  YEAR: [3, 9],              // J4（令和の年）
  MONTH: [3, 12],            // M4
  COL_MONTH: 7, COL_DAY: 8, COL_KIND: 10,           // H, I, K
  BANDS: [[12, 14], [22, 24]],                      // 始業/終業 ①M,O ②W,Y
  BREAKS: [16, 18, 26, 28],                         // 休憩･移動 Q,S,AA,AC
  COL_NOTE: 40                                      // AO（備考）
};

const NIPPO_SLOT = 30; // 日報1行＝30分


function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('日報転記')
    .addItem('月を指定して転記', 'transferToDailyReport')
    .addToUi();
}


/** メイン処理：月を入力 → 内容を確認 → 書込み */
function transferToDailyReport() {
  const ui = SpreadsheetApp.getUi();
  const title = '勤務表 → 業務日報 転記';

  const res = ui.prompt(title,
    '対象の年月を、日報のシート名と同じ4桁で入力してください。\n例：2026年11月 → 2611',
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;

  try {
    const target = nippoParseMonth_(res.getResponseText());
    const plan = nippoBuildPlan_(target);
    const summary = nippoSummary_(plan);

    if (plan.days.length === 0) {
      ui.alert(title, summary + '\n\n書き込む日はありません。', ui.ButtonSet.OK);
      return;
    }
    const answer = ui.alert(title, summary + '\n\nこの内容で書き込みますか？', ui.ButtonSet.YES_NO);
    if (answer !== ui.Button.YES) return;

    // 確認中に変更されていないか、読み直して確かめる
    const latest = nippoBuildPlan_(target);
    if (JSON.stringify(latest) !== JSON.stringify(plan)) {
      throw new Error('確認中に勤務表または日報が変更されました。何も書き込んでいません。もう一度実行してください。');
    }
    nippoWrite_(latest);
    ui.alert(title, `シート「${plan.reportSheet}」に ${plan.days.length} 日分を書き込みました。`, ui.ButtonSet.OK);
  } catch (e) {
    ui.alert(title, 'エラー：' + e.message, ui.ButtonSet.OK);
  }
}


/** 「2611」「202611」「2026/11」（全角も可）→ {year, month, days} */
function nippoParseMonth_(text) {
  const m = String(text).normalize('NFKC').replace(/[\s\/\-年月]/g, '').match(/^(?:20)?(\d{2})(\d{2})$/);
  const month = m ? Number(m[2]) : 0;
  if (month < 1 || month > 12) {
    throw new Error(`「${text}」は年月として読めません。2611 のように4桁で入力してください。`);
  }
  const year = 2000 + Number(m[1]);
  return { year: year, month: month, days: new Date(Date.UTC(year, month, 0)).getUTCDate() };
}


/** 両ファイルを読み、書込み内容を組み立てる（ここでは何も書き込まない） */
function nippoBuildPlan_(target) {
  const att = nippoReadAttendance_(target);
  const report = nippoReadReport_(target);
  const plan = {
    attendanceSheet: att.sheetName, reportSheet: report.sheetName,
    days: [], skipped: [], warnings: []
  };

  att.rows.forEach(row => {
    if (!row.kind) return;
    const label = `${target.month}/${row.day}`;
    const isTelework = row.kind === NIPPO_CONFIG.TELEWORK_KIND;
    if (!isTelework && NIPPO_CONFIG.OFFICE_KINDS.indexOf(row.kind) < 0) {
      plan.skipped.push(`${label} ${row.kind}（転記の対象外）`);
      return;
    }
    try {
      const block = nippoFindDay_(report, target, row.day);
      if (nippoHasInput_(report, block)) {
        plan.skipped.push(`${label} 日報に入力済み`);
        return;
      }
      const text = isTelework ? NIPPO_CONFIG.TELEWORK_TEXT : row.note;
      if (!text) plan.warnings.push(`${label} 備考が空のため、出勤と時間だけ書きます`);

      const day = nippoBuildDay_(row, block, text);
      if (day.breakUnplaced) plan.warnings.push(`${label} 休憩の時間帯が分からないため、休憩は書きません`);
      day.label = `${label} ${row.kind} ${nippoTime_(day.start)}～${nippoTime_(day.end)} ${text}`;
      plan.days.push(day);
    } catch (e) {
      plan.skipped.push(`${label} ${e.message}`);
    }
  });
  return plan;
}


/** 勤務表を読む。シート名の年は暦年度・会計年度の両方を候補にし、J4・M4 の年月で確かめる */
function nippoReadAttendance_(target) {
  const ss = SpreadsheetApp.openById(NIPPO_CONFIG.ATTENDANCE_ID);
  const reiwa = target.year - 2018;
  const names = [`勤務表R${reiwa}（${target.month}月）`];
  if (target.month <= 3) names.push(`勤務表R${reiwa - 1}（${target.month}月）`);

  for (const name of names) {
    const sheet = ss.getSheetByName(name);
    if (!sheet) continue;
    const v = sheet.getRange(NIPPO_ATT.RANGE).getDisplayValues();
    const y = Number(v[NIPPO_ATT.YEAR[0]][NIPPO_ATT.YEAR[1]]);
    const m = Number(v[NIPPO_ATT.MONTH[0]][NIPPO_ATT.MONTH[1]]);
    if (y !== reiwa || m !== target.month) continue;

    const rows = [];
    for (let d = 1; d <= target.days; d++) {
      const r = v[NIPPO_ATT.FIRST_ROW + d - 1];
      if (Number(r[NIPPO_ATT.COL_MONTH]) !== target.month || Number(r[NIPPO_ATT.COL_DAY]) !== d) {
        throw new Error(`勤務表「${name}」の ${target.month}/${d} の行が想定の位置にありません。`);
      }
      rows.push({
        day: d,
        kind: r[NIPPO_ATT.COL_KIND].trim(),
        bands: NIPPO_ATT.BANDS.map(b => [r[b[0]].trim(), r[b[1]].trim()]),
        breaks: NIPPO_ATT.BREAKS.map(c => r[c].trim()),
        note: r[NIPPO_ATT.COL_NOTE].trim().replace(/\s*\n\s*/g, ' ')
      });
    }
    return { sheetName: name, rows: rows };
  }
  throw new Error(`勤務表に ${target.year}年${target.month}月 のシートがありません（探した名前：${names.join('、')}。J4・M4 の年月も確認してください）。`);
}


/** 日報を読み、本人の欄の行を探す */
function nippoReadReport_(target) {
  const name = String(target.year % 100).padStart(2, '0') + String(target.month).padStart(2, '0');
  const sheet = SpreadsheetApp.openById(NIPPO_CONFIG.REPORT_ID).getSheetByName(name);
  if (!sheet) throw new Error(`日報にシート「${name}」がありません。`);

  const values = sheet.getDataRange().getDisplayValues();
  const found = [];
  values.forEach((r, i) => {
    if (nippoName_(r[2]) === NIPPO_CONFIG.PERSON_NAME) found.push(i); // C列＝1日の氏名
  });
  if (found.length !== 1) {
    throw new Error(`日報「${name}」の「${NIPPO_CONFIG.PERSON_NAME}」の欄が ${found.length} か所あります（1か所のはずです）。`);
  }
  return { sheetName: name, values: values, nameRow: found[0] };
}


/** 指定日の欄の位置を探し、見出しが想定どおりか確かめる */
function nippoFindDay_(report, target, day) {
  const v = report.values;
  const top = report.nameRow;
  const col = v[top].indexOf(`${target.month}月${day}日`);
  const ok = col >= 0 &&
    nippoName_(v[top][col + 1]) === NIPPO_CONFIG.PERSON_NAME &&
    v[top][col + 4] === '出勤／休み' &&
    v[top + 1][col + 4] === '出勤時間→' &&
    v[top + 2].slice(col + 1, col + 4).join() === '計画,実行,進捗';
  if (!ok) throw new Error('日報の欄が見つからないか、見出しが想定と違います');

  const slots = {}; // 時刻（分）→ 行
  for (let r = top + 3; r < v.length; r++) {
    const t = nippoMinutes_(v[r][col]);
    if (t === null) break;
    slots[t] = r;
  }
  return { top: top, col: col, slots: slots };
}


/** その日の書込み先に、すでに入力があるか */
function nippoHasInput_(report, block) {
  const v = report.values;
  const c = block.col;
  const cells = [v[block.top][c + 5], v[block.top + 1][c + 5], v[block.top + 1][c + 6]];
  Object.keys(block.slots).forEach(t => cells.push(...v[block.slots[t]].slice(c + 1, c + 4)));
  return cells.some(x => x !== '');
}


/** 1日分の書込み内容を作る */
function nippoBuildDay_(row, block, text) {
  const bands = [];
  row.bands.forEach(b => {
    if (!b[0] && !b[1]) return;
    const s = nippoMinutes_(b[0]);
    const e = nippoMinutes_(b[1]);
    if (s === null || e === null || s >= e || s % NIPPO_SLOT || e % NIPPO_SLOT) {
      throw new Error(`始業・終業時刻を確認してください（${b[0]}～${b[1]}）`);
    }
    bands.push([s, e]);
  });
  if (bands.length === 0) throw new Error('始業・終業時刻が空です');

  const breakLen = row.breaks.reduce((sum, x) => sum + (nippoMinutes_(x) || 0), 0);
  const bs = NIPPO_CONFIG.BREAK_START;
  const be = bs + breakLen;
  const hasBreak = breakLen > 0 && bands.some(b => b[0] <= bs && be <= b[1]);

  const entries = [];
  bands.forEach(b => {
    let first = true; // 勤務の開始時と休憩明けは「〃」ではなく文言を書く
    for (let t = b[0]; t < b[1]; t += NIPPO_SLOT) {
      if (block.slots[t] === undefined) throw new Error(`${nippoTime_(t)} の行が日報にありません`);
      let cells;
      if (hasBreak && t >= bs && t < be) {
        cells = [NIPPO_CONFIG.BREAK_TEXT, NIPPO_CONFIG.BREAK_TEXT, ''];
        first = true;
      } else {
        const s = first ? text : NIPPO_CONFIG.REPEAT_TEXT;
        cells = [s, s, NIPPO_CONFIG.PROGRESS_TEXT];
        first = false;
      }
      if (text) entries.push({ row: block.slots[t], cells: cells });
    }
  });

  return {
    top: block.top, col: block.col,
    start: bands[0][0], end: bands[bands.length - 1][1],
    entries: entries, breakUnplaced: breakLen > 0 && !hasBreak
  };
}


/** 書込み（行・列は0始まりで持っているため +1 する） */
function nippoWrite_(plan) {
  const sheet = SpreadsheetApp.openById(NIPPO_CONFIG.REPORT_ID).getSheetByName(plan.reportSheet);
  plan.days.forEach(d => {
    sheet.getRange(d.top + 1, d.col + 6).setValue(NIPPO_CONFIG.STATUS_TEXT);
    // 時刻はシリアル値で書く（元の表示形式「h:mm ～」がそのまま使われる）
    sheet.getRange(d.top + 2, d.col + 6, 1, 2).setValues([[d.start / 1440, d.end / 1440]]);

    // 連続する行をまとめて書く
    let i = 0;
    while (i < d.entries.length) {
      let j = i + 1;
      while (j < d.entries.length && d.entries[j].row === d.entries[j - 1].row + 1) j++;
      sheet.getRange(d.entries[i].row + 1, d.col + 2, j - i, 3)
        .setValues(d.entries.slice(i, j).map(e => e.cells));
      i = j;
    }
  });
  SpreadsheetApp.flush();
}


function nippoSummary_(plan) {
  const lines = [`${plan.attendanceSheet} → 日報「${plan.reportSheet}」`, '', `【書き込む日】${plan.days.length} 日`];
  plan.days.forEach(d => lines.push('・' + d.label));
  if (plan.warnings.length) lines.push('', '【注意】', ...plan.warnings.map(x => '・' + x));
  if (plan.skipped.length) lines.push('', '【書き込まない日】', ...plan.skipped.map(x => '・' + x));
  return lines.join('\n');
}

/** 「9:00」→ 540。時刻でなければ null */
function nippoMinutes_(s) {
  const m = String(s).match(/^(\d{1,2}):(\d{2})$/);
  return m ? Number(m[1]) * 60 + Number(m[2]) : null;
}

function nippoTime_(min) {
  return `${Math.floor(min / 60)}:${String(min % 60).padStart(2, '0')}`;
}

/** 氏名の比較用に、全角・半角の空白を除く */
function nippoName_(s) {
  return String(s === undefined ? '' : s).replace(/[\s　]/g, '');
}
