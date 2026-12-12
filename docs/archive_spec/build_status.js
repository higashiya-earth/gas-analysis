// 工事インデックス_main　現状の動き（3段階）と変更の書き込み欄 — A4縦1枚・すべて編集できる図形
const pptxgen = require('pptxgenjs');
const FONT = 'Meiryo UI';
const C = { ink: '1B2130', mut: '5B6476', line: 'CFD6E0', soft: 'F3F5F8', white: 'FFFFFF',
  s1: 'A3326E', s1b: 'F8E6EF', s2: '1F4FA3', s2b: 'E6EDFA', s3: '2C7A4B', s3b: 'E3F3E9', w: 'B5531D', wb: 'FFF8F2',
  pink: 'FF4FA3', g1: 'D9D9D9', g2: '808080', blue: 'C9DAF8' };
const pres = new pptxgen();
pres.defineLayout({ name: 'A4P', width: 8.27, height: 11.69 });
pres.layout = 'A4P';
pres.title = '工事インデックス_main　現状の動き';
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
const s = pres.addSlide();
s.background = { color: 'FFFFFF' };
const T = o => Object.assign({ fontFace: FONT, lang: 'ja-JP', isTextBox: true, margin: 0 }, o);
const R = (text, o) => ({ text, options: Object.assign({}, o) });
const L0 = 0.35, LW = 5.5, CX = 5.97, CWD = 1.95, W0 = 7.57;
let id = 0; const nm = p => `${p}_${++id}`;
const txt = (name, t, x, y, w, h, o) => s.addText(t, T(Object.assign({ objectName: name, x, y, w, h, fontSize: 7.5, color: C.ink, valign: 'middle' }, o)));
const rect = (name, x, y, w, h, fill, line, o) => s.addShape(pres.shapes.RECTANGLE, Object.assign({ objectName: name, x, y, w, h, fill: { color: fill }, line }, o));
const rrect = (name, x, y, w, h, fill, line) => s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: name, x, y, w, h, rectRadius: 0.05, fill: { color: fill }, line });
const ln = (color, width, dash) => Object.assign({ color, width: width || 0.75 }, dash ? { dashType: dash } : {});

// ---- タイトル ----
txt('タイトル', '工事インデックス_main　現状の動き', L0, 0.28, 5.6, 0.42, { fontSize: 20, bold: true });
txt('日付', '2026/12/12 時点の GAS', 5.9, 0.38, 2.02, 0.3, { fontSize: 8.5, color: C.mut, align: 'right', valign: 'bottom' });
txt('サブタイトル', [R('毎月の流れを3つの段階に分けて、今の動きを図にしました。', {}), R('右の「変更内容」欄に、変えたいことを書き込んでください。', { bold: true, color: C.w })],
  L0, 0.72, W0, 0.24, { fontSize: 9 });
s.addShape(pres.shapes.LINE, { objectName: 'タイトル下線', x: L0, y: 1.0, w: W0, h: 0, line: ln(C.ink, 1.75) });

// ---- 3段階の流れ ----
const stages = [['1', 'フラグを変える', '担当者が毎日', C.s1, C.s1b], ['2', '過去インデックスへ保存', '月に1回、メニューから', C.s2, C.s2b], ['3', '保存直後に main を変える', 'GAS が自動で', C.s3, C.s3b]];
stages.forEach((st, i) => {
  const x = L0 + i * 2.55, w = 2.47;
  s.addShape(pres.shapes.CHEVRON, { objectName: `流れ${st[0]}`, x, y: 1.1, w, h: 0.42, fill: { color: st[4] }, line: ln(st[3], 1) });
  txt(`流れ${st[0]}_文字`, [R(st[0] + '．' + st[1], { bold: true, fontSize: 9, color: st[3], breakLine: true }), R(st[2], { fontSize: 7, color: C.mut })],
    x + 0.25, 1.1, w - 0.45, 0.42, { align: 'center' });
});

// ---- 段階の枠と変更欄 ----
function stageFrame(i, y, h) {
  const st = stages[i];
  rect(`段階${st[0]}_帯`, L0, y, W0, 0.3, st[3], ln(st[3]));
  txt(`段階${st[0]}_見出し`, [R(st[0] + '．', { bold: true, fontSize: 12 }), R(st[1], { bold: true, fontSize: 12 }), R('　' + st[2], { fontSize: 8 })],
    L0 + 0.1, y, LW, 0.3, { color: C.white });
  rect(`段階${st[0]}_枠`, L0, y + 0.3, W0, h - 0.3, C.white, ln(st[3], 1));
  // 変更内容の書き込み欄
  const by = y + 0.38, bh = h - 0.46;
  rrect(`段階${st[0]}_変更欄`, CX, by, CWD, bh, C.wb, ln(C.w, 1, 'dash'));
  txt(`段階${st[0]}_変更欄_見出し`, '変更内容（ここに書く）', CX + 0.08, by + 0.04, CWD - 0.16, 0.2, { fontSize: 8.5, bold: true, color: C.w });
  txt(`段階${st[0]}_変更欄_例`, `例）${st[0]}-a：○○を△△にする`, CX + 0.08, by + 0.24, CWD - 0.16, 0.16, { fontSize: 6.5, color: C.mut });
  for (let ly = by + 0.68; ly < by + bh - 0.05; ly += 0.27)
    s.addShape(pres.shapes.LINE, { objectName: nm(`段階${st[0]}_変更欄_罫線`), x: CX + 0.08, y: ly, w: CWD - 0.16, h: 0, line: ln('E8C9B2', 0.5) });
}
const S1Y = 1.62, S1H = 2.97, S2Y = S1Y + S1H + 0.1, S2H = 3.17, S3Y = S2Y + S2H + 0.1, S3H = 11.08 - S3Y;
stageFrame(0, S1Y, S1H); stageFrame(1, S2Y, S2H); stageFrame(2, S3Y, S3H);

// セル（小さな表の絵）
function cells(prefix, x, y, w, h, weights, list) {
  const gap = 0.022, tot = weights.reduce((a, b) => a + b, 0), unit = (w - gap * (weights.length - 1)) / tot;
  let cx = x;
  list.forEach((c, i) => {
    const cw = weights[i] * unit;
    rect(nm(prefix + '_セル'), cx, y, cw, h, c.fill || C.white, c.dash ? ln(c.dash, 1, 'dash') : ln(c.line || C.line));
    if (c.t) txt(nm(prefix + '_セル文字'), c.t, cx, y, cw, h, { fontSize: c.fs || 6.6, bold: !!c.b, color: c.color || C.ink, align: 'center' });
    cx += cw + gap;
  });
}

// ===== 1．フラグを変える =====
let y = S1Y + 0.38;
txt('1_表題', 'S列（4種類）を選ぶと、その行の B〜P・S 列の見た目が変わる（グレーは V〜X 列も）', L0 + 0.08, y, LW - 0.1, 0.18, { fontSize: 7.8, bold: true, color: C.s1 });
y += 0.22;
const c1 = [1.45, 1.55, 0.5, 1.85], hx = [L0 + 0.08];
c1.forEach((w, i) => hx.push(hx[i] + w + 0.03));
['フラグ', '行の見た目（B〜P）', 'S列', '動き'].forEach((t, i) => {
  rect(`1_見出し${i}`, hx[i], y, c1[i], 0.2, C.s1b, ln(C.s1b));
  txt(`1_見出し${i}_文字`, t, hx[i], y, c1[i], 0.2, { fontSize: 7.3, bold: true, color: C.s1, align: 'center' });
});
y += 0.23;
const f1 = [
  { f: '継続', fc: C.pink, bar: { t: '工事の情報（文字がピンク）', color: C.pink, b: true }, sc: { t: '継続', color: C.pink },
    d: '文字をピンクに。セルの色はそのまま（グレーの行は元の色へ）' },
  { f: '完工', bar: { t: '工事の情報', fill: C.g1 }, sc: { t: '完工', fill: C.g1 }, d: '文字は黒、セルを薄いグレー #D9D9D9 に。前の色を S列のメモに残す' },
  { f: '中止・重複', bar: { t: '工事の情報', fill: C.g2, color: C.white }, sc: { t: '中止', fill: C.g2, color: C.white }, d: '文字は黒、セルを濃いグレー #808080 に（メモは完工と同じ）' },
  { f: '空欄にした（消した）', bar: { t: '工事の情報（I列は青）', fill: C.blue }, sc: { t: '', fill: C.blue }, d: '文字は黒、I列（作業指示書）は青 #1155cc。セルはメモの元の色へ' },
  { f: '一覧に無い文字', bar: { t: '変わらない', color: C.mut }, sc: { t: '未施工', fs: 6 }, d: '何もしない（前の名前「未施工」なども）' }];
f1.forEach((r, i) => {
  const ry = y + i * 0.31, h = 0.28;
  txt(`1_フラグ${i + 1}`, r.f, hx[0], ry, c1[0], h, { fontSize: 7, bold: true, color: r.fc || C.ink });
  cells(`1_見た目${i + 1}`, hx[1], ry + 0.03, c1[1], 0.22, [1], [Object.assign({ fs: 6.6 }, r.bar)]);
  cells(`1_S列${i + 1}`, hx[2], ry + 0.03, c1[2], 0.22, [1], [Object.assign({ b: true }, r.sc)]);
  txt(`1_動き${i + 1}`, r.d, hx[3], ry, c1[3], h, { fontSize: 6.3 });
  if (i) s.addShape(pres.shapes.LINE, { objectName: nm('1_区切り'), x: L0 + 0.08, y: ry - 0.02, w: LW - 0.12, h: 0, line: ln(C.line, 0.5, 'sysDot') });
});
y += 5 * 0.31 + 0.04;
const b1 = [
  [R('いつ動く：', { bold: true }), R('S列を選んだ・消したとき、その行だけすぐ（複数行の貼り付けも）。「サブメニュー ＞ フラグ書式-再設定」で全行を付け直す（このとき空欄の行は触らない）', {})],
  [R('変わらないもの：', { bold: true }), R('X 保存済み・V 請求金額・W 今期累計・A列の ★×。ポータルに S列は出ないが、行の色は次のポータル更新で出る', {})]];
b1.forEach((b, i) => txt(`1_説明${i + 1}`, b, L0 + 0.08, y + i * 0.3, LW - 0.12, 0.3, { fontSize: 6.8, valign: 'top' }));

// ===== 2．過去インデックスへ保存 =====
y = S2Y + 0.38;
txt('2_表題', '「サブメニュー ＞ 過去インデックス保存」→ 月を選んで「保存する」。この間、main は変わらない', L0 + 0.08, y, LW - 0.1, 0.18, { fontSize: 7.8, bold: true, color: C.s2 });
y += 0.22;
const steps = [['①-1', '月を選ぶ（最初は先月）'], ['①-2', '行を振り分ける'], ['①-3', 'X列を用意（無いとき）'],
  ['①-4', '年フォルダーを決める'], ['①-5', 'main の控えを 900_Old_version へ'], ['①-6', '同じ名前の古いファイルをどける'],
  ['①-7', '「工事インデックス　YYYY年M月」を作る'], ['①-8', '保存する行と A〜P 列だけにする'], ['①-9', '年フォルダーへ。ポータルにリンク']];
const sw = [1.55, 1.95, 1.88];
steps.forEach((t, i) => {
  const r = Math.floor(i / 3), c = i % 3; let x = L0 + 0.08; for (let k = 0; k < c; k++) x += sw[k] + 0.03;
  rrect(`手順${t[0]}_枠`, x, y + r * 0.265, sw[c], 0.24, C.s2b, ln(C.s2b));
  txt(`手順${t[0]}`, [R(t[0] + ' ', { bold: true, color: C.s2 }), R(t[1], {})], x + 0.05, y + r * 0.265, sw[c] - 0.07, 0.24, { fontSize: 6.8 });
});
y += 3 * 0.265 + 0.06;
// 判定表
const jx = L0 + 0.08, jw = [0.68, 1.25, 0.62];
txt('2_判定_表題', '保存する行（上から順に判定）', jx, y, 2.6, 0.18, { fontSize: 7.5, bold: true, color: C.s2 });
const jy = y + 0.2;
['X 保存済み', 'S フラグ', '月ファイル'].forEach((t, i) => {
  const x = jx + jw.slice(0, i).reduce((a, b) => a + b + 0.02, 0);
  rect(`2_判定見出し${i}`, x, jy, jw[i], 0.19, C.s2b, ln(C.s2b));
  txt(`2_判定見出し${i}_文字`, t, x, jy, jw[i], 0.19, { fontSize: 6.8, bold: true, color: C.s2, align: 'center' });
});
const jr = [['✓ あり', '（何でも）', '入れない', 0], ['なし', '空欄', '入れない', 0], ['なし', '継続', '入れる', 1], ['なし', '完工・中止・重複', '入れる', 1], ['なし', '一覧に無い文字', '入れない', 0]];
jr.forEach((r, i) => {
  const ry = jy + 0.21 + i * 0.232;
  let x = jx;
  r.slice(0, 3).forEach((t, k) => {
    const yes = k === 2 && r[3], no = k === 2 && !r[3];
    rect(nm('2_判定セル'), x, ry, jw[k], 0.225, yes ? C.s2 : C.white, ln(yes ? C.s2 : C.line));
    txt(nm('2_判定文字'), t, x, ry, jw[k], 0.225, { fontSize: k === 1 && t.includes('\n') ? 5.8 : 6.6, bold: k === 2, color: yes ? C.white : no ? C.mut : C.ink, align: 'center' });
    x += jw[k] + 0.02;
  });
});
txt('2_判定_注', 'B〜P 列が全部空の行は数えない。入れる行が0なら止まる', jx, jy + 0.2 + 5 * 0.232, 2.6, 0.16, { fontSize: 6.2, color: C.mut });
// 保存フラグ（X列）の仕様
const xx = L0 + 2.75, xw = LW - 2.8, xy = y;
rrect('2_X列仕様_枠', xx, xy, xw, S2Y + S2H - 0.08 - xy, C.soft, ln(C.line));
txt('2_X列仕様', [
  R('保存フラグ（X列「保存済み」チェック）の仕様', { bold: true, fontSize: 7.8, color: C.s2, breakLine: true }),
  R('付く：', { bold: true }), R('保存が終わった直後、完工・中止・重複の行だけ（段階3の②-2）。継続の行には付かない', { breakLine: true }),
  R('✓ の意味：', { bold: true }), R('フラグに関係なく、次の月から保存しない（二重に保存しない）', { breakLine: true }),
  R('外れる：', { bold: true }), R('GAS は外さない。人が手で外すと、次の保存でまた入る', { breakLine: true }),
  R('手で：', { bold: true }), R('だれでも付け外しできる（保護なし）', { breakLine: true }),
  R('転記 GAS：', { bold: true }), R('File4→File5 は B〜R 列だけ書くので X列は触らない', { breakLine: true }),
  R('見た目：', { bold: true }), R('保存のたびに X4 から下を中央そろえにする（✓ の位置がそろう）', {})],
  xx + 0.08, xy + 0.05, xw - 0.14, S2Y + S2H - 0.16 - xy, { fontSize: 6.8, valign: 'top', paraSpaceAfter: 2 });

// ===== 3．保存直後に main を変える =====
y = S3Y + 0.38;
txt('3_表題', '月ファイルができてから、main を翌月用に変える（②-1〜②-4）', L0 + 0.08, y, LW - 0.1, 0.18, { fontSize: 7.8, bold: true, color: C.s3 });
y += 0.24;
txt('3_セルの並び', 'セル：B〜L（I 作業指示書を含む）｜M 完了日｜N 請求日｜O 請求金額｜P｜S フラグ｜VW 請求金額・今期累計｜X 保存済み', L0 + 0.08, y, LW - 0.1, 0.15, { fontSize: 6.3, color: C.mut });
y += 0.18;
const FW = [1.0, 0.95, 0.95, 0.9, 0.45, 1.05, 0.75, 0.45];
const E = { t: '空', fill: C.s3b, dash: C.s3, color: C.s3, b: true }, EB = { t: '空', fill: C.blue, dash: C.s3, color: C.s3, b: true };
const ex = [
  { lab: '②-1 継続', sub: '保存した継続の行すべて',
    before: [{ t: 'B〜L', color: C.pink }, { t: '12/5' }, { t: '12/10' }, { t: '20万' }, { t: 'P', color: C.pink }, { t: '継続', color: C.pink, b: true }, { t: 'VW' }, { t: '' }],
    after: [{ t: 'B〜L', color: C.pink }, E, E, E, { t: 'P', color: C.pink }, { t: '継続', color: C.pink, b: true }, { t: 'VW' }, { t: '' }],
    note: 'M・N・O を空にする（フラグは継続のまま）' },
  { lab: '②-2 完工など', sub: '完工・中止・重複',
    before: [{ t: 'B〜L', fill: C.g1 }, { t: '11/25' }, { t: '11/30' }, { t: '35万' }, { t: 'P', fill: C.g1 }, { t: '完工', fill: C.g1, b: true }, { t: 'VW' }, { t: '' }],
    after: [{ t: 'B〜L', fill: C.g1 }, { t: '11/25' }, { t: '11/30' }, { t: '35万' }, { t: 'P', fill: C.g1 }, { t: '完工', fill: C.g1, b: true }, { t: 'VW' }, { t: '✓', fill: C.s3, line: C.s3, color: C.white, b: true }],
    note: 'X に ✓（中央そろえ）を付ける' },
  { lab: '②-4 保存月まで', sub: '継続で、行の月が保存した月まで',
    before: [{ t: 'B〜L', color: C.pink }, { t: '11/20' }, { t: '11/30' }, { t: '20万' }, { t: 'P', color: C.pink }, { t: '継続', color: C.pink, b: true }, { t: 'VW' }, { t: '' }],
    after: [{ t: 'B〜L', fill: C.blue, fs: 6 }, EB, EB, EB, { t: 'P', fill: C.blue }, EB, { t: 'VW', fill: C.blue }, { t: '', fill: C.blue }],
    note: 'フラグを空欄、B〜X を水色、文字は黒（I列は青）' }];
ex.forEach((e, i) => {
  const ry = y + i * 0.4;
  txt(`3_例${i + 1}_名前`, [R(e.lab, { bold: true, fontSize: 7.3, color: C.s3, breakLine: true }), R(e.sub, { fontSize: 5.8, color: C.mut })], L0 + 0.08, ry, 1.05, 0.36, { valign: 'top' });
  cells(`3_例${i + 1}_前`, L0 + 1.12, ry + 0.04, 2.05, 0.24, FW, e.before.map(c => Object.assign({ fs: 5.8 }, c)));
  txt(`3_例${i + 1}_矢印`, '→', L0 + 3.18, ry + 0.01, 0.22, 0.3, { fontSize: 12, color: C.mut, align: 'center' });
  cells(`3_例${i + 1}_後`, L0 + 3.41, ry + 0.04, 2.05, 0.24, FW, e.after.map(c => Object.assign({ fs: 5.8 }, c)));
  txt(`3_例${i + 1}_結果`, e.note, L0 + 2.6, ry + 0.29, 2.86, 0.12, { fontSize: 6.2, bold: true, color: C.s3 });
});
y += 3 * 0.4 + 0.04;
const kw = (LW - 0.2) / 2, kh = S3Y + S3H - 0.08 - y;
rrect('3_変えない_枠', L0 + 0.08, y, kw, kh, C.soft, ln(C.line));
txt('3_変えない', [R('変えないもの', { bold: true, fontSize: 7.6, color: C.ink, breakLine: true }),
  R('・保存した月より後の行（例：12月）の継続', { breakLine: true }), R('・完工・中止・重複のフラグと行の色、A列の ★×', { breakLine: true }),
  R('・V・W の数字（前の月のまま）。行は消さない', { breakLine: true }),
  R('②-3：保存・空にした・✓・水色にした行数と控えの名前を画面に出す', { color: C.mut })],
  L0 + 0.16, y + 0.05, kw - 0.14, kh - 0.08, { fontSize: 6.5, valign: 'top', paraSpaceAfter: 1 });
rrect('3_気づき_枠', L0 + 0.12 + kw, y, kw, kh, 'FCEFE5', ln(C.w));
txt('3_気づき', [R('今の動きで気になる点', { bold: true, fontSize: 7.6, color: C.w, breakLine: true }),
  R('？-1 ', { bold: true, color: C.w }), R('完工などは main とポータルに残る', { breakLine: true }),
  R('？-2 ', { bold: true, color: C.w }), R('空欄の行は次の保存に入らない。続ける工事は「継続」を選び直す', { breakLine: true }),
  R('？-3 ', { bold: true, color: C.w }), R('V・W は前の月のまま。月ファイルに入らない', { breakLine: true }),
  R('？-4 ', { bold: true, color: C.w }), R('保存月より後の行の継続は、翌月の保存にも入る', {})],
  L0 + 0.2 + kw, y + 0.05, kw - 0.14, kh - 0.08, { fontSize: 6.5, valign: 'top', paraSpaceAfter: 1 });

txt('注記', '番号（①-1〜①-9、②-1〜②-4）は「過去インデックス保存の処理仕様」と同じ（②-4 は ②-3 の前に動く）。2026/12/12 の新しいルールの版。セルの日付・金額は例。変更は「1-a」「2-a」のように段階の番号を付けて書くと、あとで GAS と突き合わせやすい。',
  L0, 11.14, W0, 0.28, { fontSize: 6.6, color: C.mut, valign: 'top' });

pres.writeFile({ fileName: '工事インデックス_main_現状の動き.pptx' }).then(f => console.log('wrote', f));
