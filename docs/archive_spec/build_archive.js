// 過去インデックス保存　早わかり — A4縦1枚・すべて編集できる図形
const pptxgen = require('pptxgenjs');
const FONT = 'Meiryo UI';
const C = { ink: '1B2130', mut: '5B6476', line: 'CFD6E0', soft: 'F3F5F8',
  a: '1F4FA3', as: 'E6EDFA', b: '2C7A4B', bs: 'E3F3E9', w: 'B5531D', ws: 'FCEFE5', pink: 'FF4FA3', g1: 'D9D9D9', white: 'FFFFFF', bl: 'C9DAF8' };
const pres = new pptxgen();
pres.defineLayout({ name: 'A4P', width: 8.27, height: 11.69 });
pres.layout = 'A4P';
pres.title = '過去インデックス保存　早わかり';
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
const s = pres.addSlide();
s.background = { color: 'FFFFFF' };
const T = o => Object.assign({ fontFace: FONT, lang: 'ja-JP', isTextBox: true, margin: 0 }, o);
const R = (text, o) => ({ text, options: Object.assign({}, o) });
const L0 = 0.35, W0 = 7.57;
let id = 0; const nm = p => `${p}_${++id}`;

// ---- タイトル ----
s.addText('過去インデックス保存　早わかり', T({ objectName: 'タイトル', x: L0, y: 0.3, w: 5.6, h: 0.42, fontSize: 21, bold: true, color: C.ink, valign: 'middle' }));
s.addText('今の GAS の動き（2026/12/12）', T({ objectName: '日付', x: 4.9, y: 0.4, w: 3.02, h: 0.3, fontSize: 8.5, color: C.mut, align: 'right', valign: 'bottom' }));
s.addText([R('工事インデックス_main で「サブメニュー ＞ 過去インデックス保存」を押したとき、', {}), R('行と列がどうなるか', { bold: true }), R('の一覧', {})],
  T({ objectName: 'サブタイトル', x: L0, y: 0.74, w: W0, h: 0.24, fontSize: 9.5, color: C.ink, valign: 'middle' }));
s.addShape(pres.shapes.LINE, { objectName: 'タイトル下線', x: L0, y: 1.02, w: W0, h: 0, line: { color: C.ink, width: 1.75 } });

function heading(no, text, y) {
  s.addShape(pres.shapes.OVAL, { objectName: `見出し${no}_丸`, x: L0, y, w: 0.26, h: 0.26, fill: { color: C.ink }, line: { color: C.ink } });
  s.addText(String(no), T({ objectName: `見出し${no}_番号`, x: L0, y, w: 0.26, h: 0.26, fontSize: 10.5, bold: true, color: C.white, align: 'center', valign: 'middle' }));
  s.addText(text, T({ objectName: `見出し${no}`, x: L0 + 0.34, y, w: 6, h: 0.26, fontSize: 12, bold: true, color: C.ink, valign: 'middle' }));
}

// ---- 1. 順番 ----
heading(1, '押した後の順番', 1.14);
const LY = 1.48, LH = 1.36;
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: '帯①', x: L0, y: LY, w: 5.5, h: LH, rectRadius: 0.06, fill: { color: C.as }, line: { color: C.as } });
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: '帯②', x: 5.95, y: LY, w: 1.97, h: LH, rectRadius: 0.06, fill: { color: C.bs }, line: { color: C.bs } });
s.addText('① 月ファイルを作る（この間、main は変わらない）', T({ objectName: '帯①_見出し', x: L0 + 0.1, y: LY + 0.06, w: 5.3, h: 0.22, fontSize: 9.5, bold: true, color: C.a, valign: 'middle' }));
s.addText('② main を翌月用に変える', T({ objectName: '帯②_見出し', x: 6.05, y: LY + 0.06, w: 1.8, h: 0.22, fontSize: 9.5, bold: true, color: C.b, valign: 'middle' }));
function step(no, text, x, y, w, color, h = 0.28) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: `手順${no}_枠`, x, y, w, h, rectRadius: 0.04, fill: { color: C.white }, line: { color: C.white } });
  s.addText([R(no + ' ', { bold: true, color, fontSize: 7.2 }), R(text, { color: C.ink, fontSize: 7.2 })],
    T({ objectName: `手順${no}`, x: x + 0.06, y, w: w - 0.1, h, valign: 'middle' }));
}
const s1 = [['①-1', '月を選ぶ（最初は先月）'], ['①-2', '行を振り分ける'], ['①-3', 'X列を用意'],
  ['①-4', '年フォルダーを決める'], ['①-5', 'main の控えを 900_Old_version へ'], ['①-6', '同じ名前の古いファイルをどける'],
  ['①-7', '「工事インデックス　YYYY年M月」を作る'], ['①-8', '保存する行と A〜P 列だけにする'], ['①-9', '年フォルダーへ。ポータルにリンク']];
const sw = [1.45, 1.9, 1.85];
s1.forEach((t, i) => { const r = Math.floor(i / 3), c = i % 3; let x = L0 + 0.1; for (let k = 0; k < c; k++) x += sw[k] + 0.05; step(t[0], t[1], x, LY + 0.34 + r * 0.31, sw[c], C.a); });
[['②-1', '継続：M・N・O を空に'], ['②-2', '完工など：X に ✓'], ['②-4', '月までの継続：水色に'], ['②-3', '結果を画面に出す']]
  .forEach((t, i) => step(t[0], t[1], 6.05, LY + 0.32 + i * 0.255, 1.77, C.b, 0.23));

// ---- 2. 行の行き先 ----
heading(2, '行の行き先（S列フラグと X列で決まる）', 2.96);
s.addText('セルの並び：B〜L 工事の情報｜M 完了日｜N 請求日｜O 請求金額｜P 外注先｜S フラグ｜X 保存済み',
  T({ objectName: 'セルの並び', x: L0, y: 3.24, w: W0, h: 0.2, fontSize: 7.8, color: C.mut, valign: 'middle' }));
const X1 = L0, W1 = 2.8, XA = 3.2, X3 = 3.55, W3 = 1.85, X4 = 5.5, W4 = 2.42;
const colHead = (t, x, w, fill, color) => {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: `列見出し_${t}`, x, y: 3.48, w, h: 0.26, rectRadius: 0.04, fill: { color: fill }, line: { color: fill } });
  s.addText(t, T({ objectName: `列見出し_${t}_文字`, x, y: 3.48, w, h: 0.26, fontSize: 8.5, bold: true, color, align: 'center', valign: 'middle' }));
};
colHead('保存前の main', X1, W1, C.soft, C.ink);
colHead('月ファイル（File8）', X3, W3, C.as, C.a);
colHead('保存後の main', X4, W4, C.bs, C.b);

function cells(prefix, x, y, w, weights, list) {
  const gap = 0.025, tot = weights.reduce((a, b) => a + b, 0), unit = (w - gap * (weights.length - 1)) / tot;
  let cx = x;
  list.forEach((c, i) => {
    const cw = weights[i] * unit;
    const st = c.st || '';
    const fill = st === 'gr1' ? C.g1 : st === 'clr' ? C.bs : st === 'chk' ? C.b : st === 'bl' ? C.bl : st === 'blc' ? C.bl : C.white;
    const line = (st === 'clr' || st === 'blc') ? { color: C.b, width: 1, dashType: 'dash' } : st === 'chk' ? { color: C.b, width: 0.75 } : { color: C.line, width: 0.75 };
    const color = st === 'chk' ? C.white : (st === 'clr' || st === 'blc') ? C.b : c.pk ? C.pink : C.ink;
    s.addShape(pres.shapes.RECTANGLE, { objectName: nm(prefix + '_セル'), x: cx, y, w: cw, h: 0.24, fill: { color: fill }, line });
    if (c.t) s.addText(c.t, T({ objectName: nm(prefix + '_セル文字'), x: cx, y, w: cw, h: 0.24, fontSize: 6.8, bold: !!(c.b || c.pk || st === 'clr' || st === 'blc' || st === 'chk'), color, align: 'center', valign: 'middle' }));
    cx += cw + gap;
  });
}
const FW = [1.25, 1, 1, 1, 1, 1.7, 0.6], AW = [1.25, 1, 1, 1, 1];
const row = k => [{ t: 'B〜L', st: k.cls, pk: k.pk }, { t: k.m }, { t: k.n }, { t: k.o }, { t: 'P', st: k.cls, pk: k.pk },
  { t: k.f, st: k.cls, pk: k.pk, b: true }, { t: k.x, st: k.xst }];
const kinds = [
  { lab: '継続（保存した月まで）', sub: '行の月が保存した月か、それより前', f: '継続', pk: true, m: '11/20', n: '11/30', o: '20万', x: '',
    save: true, after: { m: '空', n: '空', o: '空', f: '空', pk: false, cls: 'bl', xst: 'bl', reset: true }, ra: '保存する', rb: '空に（②-1）＋空欄・水色（②-4）' },
  { lab: '継続（保存した月より後）', sub: '例：11月を保存したときの12月の行', f: '継続', pk: true, m: '12/5', n: '12/10', o: '20万', x: '',
    save: true, after: { m: '空', n: '空', o: '空', clr: true }, ra: '保存する', rb: 'M・N・O を空に（②-1）。継続のまま' },
  { lab: '完工など', sub: '完工・中止・重複', f: '完工', cls: 'gr1', m: '11/25', n: '11/30', o: '35万', x: '',
    save: true, after: { x: '✓', xst: 'chk' }, ra: '保存する', rb: 'X に ✓ を中央に（②-2）' },
  { lab: 'フラグが空欄', sub: 'まだ選んでいない・前の保存で空欄になった', f: '', m: '', n: '', o: '', x: '', ra: '保存しない', rb: '何もしない' },
  { lab: 'X に ✓ 済み', sub: '前の月に保存した完工など', f: '完工', cls: 'gr1', m: '10/15', n: '10/31', o: '15万', x: '✓', xst: 'chk', ra: '保存しない', rb: '何もしない' },
  { lab: '一覧に無い文字', sub: '打ち間違い・前の名前「未施工」など', f: '未施工', m: '', n: '', o: '', x: '', ra: '保存しない（画面に数が出る）', rb: '何もしない' }];
const BY = 3.82, BH = 0.57;
kinds.forEach((k, i) => {
  const y = BY + i * BH, p = `行${i + 1}_${k.lab}`;
  if (i) s.addShape(pres.shapes.LINE, { objectName: nm(p + '_区切り'), x: L0, y: y - 0.06, w: W0, h: 0, line: { color: C.line, width: 0.75, dashType: 'sysDot' } });
  s.addText([R(k.lab + '  ', { bold: true, fontSize: 8.5, color: C.ink }), R(k.sub, { fontSize: 7, color: C.mut })],
    T({ objectName: p + '_名前', x: X1, y, w: W1 + 0.4, h: 0.2, valign: 'middle' }));
  const cy = y + 0.23;
  cells(p + '_前', X1, cy, W1, FW, row(k));
  s.addText('→', T({ objectName: p + '_矢印', x: XA, y: cy - 0.03, w: 0.3, h: 0.3, fontSize: 14, color: C.mut, align: 'center', valign: 'middle' }));
  if (k.save) cells(p + '_月ファイル', X3, cy, W3, AW, row(k).slice(0, 5).map((c, j) => j >= 1 && j <= 3 ? { t: c.t } : c));
  else {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: p + '_入らない', x: X3, y: cy, w: W3, h: 0.24, rectRadius: 0.04, fill: { color: C.white }, line: { color: C.line, width: 1, dashType: 'dash' } });
    s.addText('入らない', T({ objectName: p + '_入らない文字', x: X3, y: cy, w: W3, h: 0.24, fontSize: 7.5, color: C.mut, align: 'center', valign: 'middle' }));
  }
  s.addText(k.ra, T({ objectName: p + '_月ファイル結果', x: X3, y: cy + 0.26, w: W3, h: 0.16, fontSize: 7, color: k.save ? C.a : C.mut, valign: 'middle' }));
  if (k.after) {
    const a = Object.assign({}, k, k.after), r = row(a);
    if (k.after.clr) [1, 2, 3].forEach(j => { r[j].st = 'clr'; });
    if (k.after.reset) [1, 2, 3, 5].forEach(j => { r[j].st = 'blc'; });
    cells(p + '_後', X4, cy, W4, FW, r);
  } else {
    s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: p + '_変わらない', x: X4, y: cy, w: W4, h: 0.24, rectRadius: 0.04, fill: { color: C.white }, line: { color: C.line, width: 0.75 } });
    s.addText('変わらない', T({ objectName: p + '_変わらない文字', x: X4, y: cy, w: W4, h: 0.24, fontSize: 7.5, color: C.mut, align: 'center', valign: 'middle' }));
  }
  s.addText(k.rb, T({ objectName: p + '_main結果', x: X4, y: cy + 0.26, w: W4, h: 0.16, fontSize: 7, color: k.after ? C.b : C.mut, valign: 'middle' }));
});

// ---- 3. 列の地図 ----
const MY = BY + kinds.length * BH + 0.02;   // 7.22
heading(3, '列の地図（A〜X 列）', MY);
const GX = 1.6, GW = W0 - (GX - L0), CW = GW / 24, letters = 'ABCDEFGHIJKLMNOPQRSTUVWX'.split('');
const names = { A: '目印★×', B: '日付', C: '指示書No', D: '連番', E: '担当者', F: '元請業者', G: '担当者', H: '締日', I: 'リンク先', J: '工事個所', K: '工事名', L: '予定日',
  M: '完了日', N: '請求日', O: '請求金額', P: '外注先', S: 'フラグ', V: '請求金額', W: '今期累計', X: '保存済み' };
const ly = MY + 0.32;
letters.forEach((c, i) => {
  const x = GX + i * CW;
  s.addText(c, T({ objectName: `列_${c}`, x, y: ly, w: CW, h: 0.16, fontSize: 7.5, bold: true, color: C.ink, align: 'center', valign: 'middle' }));
  s.addText((names[c] || '―').replace('No', 'Ｎｏ').split('').join('\n'), T({ objectName: `列名_${c}`, x, y: ly + 0.18, w: CW, h: 0.62, fontSize: 5.8, color: C.mut, align: 'center', valign: 'top', lineSpacingMultiple: 0.95 }));
});
const mapRows = [
  ['月ファイル', c => c === 'A' ? ['del', '空'] : c <= 'P' ? ['cp', ''] : ['del', '']],
  ['main 継続（月より後）', c => 'MNO'.includes(c) ? ['clr', '空'] : ['blank', '']],
  ['main 継続（月まで）', c => 'MNOS'.includes(c) ? ['clr', '空'] : ((c >= 'B' && c <= 'P') || 'VWX'.includes(c)) ? ['bl', ''] : ['blank', '']],
  ['main 完工など', c => c === 'X' ? ['clr', '✓'] : ['blank', '']]];
mapRows.forEach((m, r) => {
  const y = ly + 0.82 + r * 0.22;
  s.addText(m[0], T({ objectName: `地図_${m[0]}`, x: L0, y, w: GX - L0 - 0.08, h: 0.19, fontSize: 7.5, bold: true, color: C.ink, align: 'right', valign: 'middle' }));
  letters.forEach((c, i) => {
    const [k, t] = m[1](c), x = GX + i * CW + 0.012, w = CW - 0.024;
    const fill = k === 'cp' ? C.a : k === 'del' ? C.g1 : k === 'clr' ? C.b : k === 'bl' ? C.bl : C.white;
    const line = k === 'blank' ? { color: C.line, width: 0.5, dashType: 'dash' } : { color: fill, width: 0.5 };
    s.addShape(pres.shapes.RECTANGLE, { objectName: `地図_${m[0]}_${c}`, x, y, w, h: 0.19, fill: { color: fill }, line });
    if (t) s.addText(t, T({ objectName: `地図_${m[0]}_${c}_文字`, x, y, w, h: 0.19, fontSize: 6.5, bold: true, color: k === 'del' ? C.ink : C.white, align: 'center', valign: 'middle' }));
  });
});
const gy = ly + 0.82 + 4 * 0.22 + 0.04;
[['月ファイルへ写す（書式・リンクも）', C.a, null], ['入れない', C.g1, null], ['main で空に／✓', C.b, null], ['main で水色（②-4）', C.bl, null], ['そのまま', C.white, 'dash']]
  .reduce((x, g, i) => {
    s.addShape(pres.shapes.RECTANGLE, { objectName: `凡例${i + 1}_色`, x, y: gy + 0.03, w: 0.2, h: 0.13, fill: { color: g[1] }, line: g[2] ? { color: C.line, width: 0.5, dashType: 'dash' } : { color: g[1], width: 0.5 } });
    const w = g[0].length * 0.11 + 0.1;
    s.addText(g[0], T({ objectName: `凡例${i + 1}`, x: x + 0.26, y: gy, w, h: 0.19, fontSize: 7.5, color: C.ink, valign: 'middle' }));
    return x + 0.26 + w + 0.1;
  }, L0);

// ---- 4. 下の2つの箱 ----
const QY = gy + 0.32, QH = 11.08 - QY, QW = (W0 - 0.15) / 2;
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: '安心_枠', x: L0, y: QY, w: QW, h: QH, rectRadius: 0.05, fill: { color: C.white }, line: { color: C.line, width: 1 } });
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: '決める_枠', x: L0 + QW + 0.15, y: QY, w: QW, h: QH, rectRadius: 0.05, fill: { color: C.ws }, line: { color: C.w, width: 1 } });
const bullets = (items, opt) => items.map((t, i) => R(t, Object.assign({ breakLine: i < items.length - 1 }, opt)));
s.addText([R('安心のための仕組み', { bold: true, fontSize: 10, color: C.ink, breakLine: true }),
  ...bullets(['保存の前に、main 全体の控えを 900_Old_version に作る（やり直し用）',
    '同じ月をもう一度保存すると、前のファイルは「（旧 日時）」として 900_Old_version へ',
    'main を変えるのは、月ファイルができた後だけ',
    'X に ✓ がある行は、次の月から保存されない（二重に保存しない）'], { fontSize: 7.3, color: C.ink, bullet: { indent: 10 } })],
  T({ objectName: '安心', x: L0 + 0.12, y: QY + 0.08, w: QW - 0.24, h: QH - 0.14, valign: 'top', paraSpaceAfter: 3 }));
s.addText([R('決めておきたいこと', { bold: true, fontSize: 10, color: C.w, breakLine: true }),
  R('？-1 ', { bold: true, fontSize: 7.3, color: C.w }), R('完工などの行は main に残り、ポータルにも出続ける（✓ が付くだけ）', { fontSize: 7.3, color: C.ink, breakLine: true }),
  R('？-2 ', { bold: true, fontSize: 7.3, color: C.w }), R('空欄になった行は次の保存に入らない。続ける工事は保存の前に「継続」を選び直す。保存した月より後の行の継続は、翌月の保存にも入る', { fontSize: 7.3, color: C.ink, breakLine: true }),
  R('？-3 ', { bold: true, fontSize: 7.3, color: C.w }), R('V 請求金額・W 今期累計は前の月の数字のまま。月ファイルにも入らない', { fontSize: 7.3, color: C.ink })],
  T({ objectName: '決める', x: L0 + QW + 0.27, y: QY + 0.08, w: QW - 0.24, h: QH - 0.14, valign: 'top', paraSpaceAfter: 3 }));
s.addText('番号は「過去インデックス保存の処理仕様」と同じ（②-4 は ②-3 の前に動く）。フラグは継続・完工・中止・重複と空欄。数字は例。',
  T({ objectName: '注記', x: L0, y: 11.16, w: W0, h: 0.2, fontSize: 7.3, color: C.mut, valign: 'middle' }));

pres.writeFile({ fileName: '過去インデックス保存_早わかり.pptx' }).then(f => console.log('wrote', f));
