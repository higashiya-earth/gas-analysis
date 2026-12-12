// 工事受注入力システム 全体と日常業務 — A4横1枚・すべて編集できる図形
const pptxgen = require('pptxgenjs');
const FONT = 'Meiryo UI';
const C = { fg: '1F2430', muted: '5A6375', line: 'C9D1DD', title: 'E3E7EE',
  green: '3E6B2F', greenBg: 'E3EFD9', yel: '8A6D10', yelBg: 'FDF3D6', yelLine: 'D9B94F',
  pink: '8A2F3A', pinkBg: 'FBE3E1', pinkLine: 'DF8F8B', blue: '1F4E8C', blueBg: 'E2ECF8', blueLine: '6E97CF',
  gray: '4E5866', grayBg: 'E4E7EC', grayLine: '9AA3AF', arrow: '3E8E70', accent: '1A66D9', red: 'B3261E' };

const pres = new pptxgen();
pres.defineLayout({ name: 'A4L', width: 11.69, height: 8.27 });
pres.layout = 'A4L';
pres.title = '工事受注入力システム 全体と日常業務';
pres.theme = { headFontFace: FONT, bodyFontFace: FONT };
const s = pres.addSlide();
s.background = { color: 'FFFFFF' };
const T = o => Object.assign({ fontFace: FONT, lang: 'ja-JP', isTextBox: true, margin: 0 }, o);
const R = (text, o) => ({ text, options: Object.assign({}, o) });

// ---- タイトル ----
s.addShape(pres.shapes.RECTANGLE, { objectName: 'タイトル帯', x: 0.25, y: 0.18, w: 11.19, h: 0.5, fill: { color: C.title }, line: { color: C.title } });
s.addText([R('工事受注入力システム　全体の流れと日常業務', { bold: true, fontSize: 19, color: C.fg }),
  R('　　フォーム入力 → 事前確認 → 運用版（v081）', { fontSize: 11, color: C.muted })],
  T({ objectName: 'タイトル', x: 0.4, y: 0.18, w: 11, h: 0.5, valign: 'middle' }));

// ---- 段階の見出し ----
function stage(no, text, x, color) {
  s.addShape(pres.shapes.OVAL, { objectName: `段階${no}_番号`, x, y: 0.82, w: 0.3, h: 0.3, fill: { color }, line: { color } });
  s.addText(String(no), T({ objectName: `段階${no}_番号文字`, x, y: 0.82, w: 0.3, h: 0.3, fontSize: 12, bold: true, color: 'FFFFFF', align: 'center', valign: 'middle' }));
  s.addText(text, T({ objectName: `段階${no}`, x: x + 0.36, y: 0.82, w: 2.2, h: 0.3, fontSize: 11.5, bold: true, color, valign: 'middle' }));
}
stage(1, '工事受注入力', 0.3, C.muted);
stage(2, '事前確認（人が確認）', 2.75, C.yel);
stage(3, '運用版', 5.3, C.pink);

// ---- ファイルの箱 ----
function box(name, x, y, w, h, line, bg, color, head, title, lines) {
  s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: name, x, y, w, h, rectRadius: 0.06, fill: { color: bg }, line: { color: line, width: 1.5 } });
  const runs = [R(head + ' ', { bold: true, fontSize: 8, color }), R(title, { bold: true, fontSize: 9.3, color, breakLine: true })];
  lines.forEach((l, i) => runs.push(R(l, { fontSize: 7.8, color: C.fg, breakLine: i < lines.length - 1 })));
  s.addText(runs, T({ objectName: name + '_文字', x: x + 0.08, y: y + 0.04, w: w - 0.14, h: h - 0.08, valign: 'top', paraSpaceAfter: 1 }));
}
box('File1', 0.3, 1.25, 2.15, 1.75, C.green, C.greenBg, C.green, 'File1', '工事受注入力_v08（回答）',
  ['Googleフォームの回答が入る', '・担当／元請業者／受注区分', '・契約工事名／受注金額／工事時期', '・締日／現場詳細／外注先／入力確認', '310_工事受注入力']);
box('File2', 2.75, 1.25, 2.2, 0.95, C.yelLine, C.yelBg, C.yel, 'File2', '確認_受注一覧_v08',
  ['受注一覧の確認用', 'K列 Copyflag2（コピー済みの印）', '310_工事受注入力']);
box('File4', 2.75, 2.3, 2.2, 1.78, C.pinkLine, C.pinkBg, C.pink, 'File4', '確認_工事インデックス_v08',
  ['工事インデックスの確認用', 'U列 Copyflag4（コピー済みの印）', '310_工事受注入力']);
s.addShape(pres.shapes.RECTANGLE, { objectName: 'File4_手作業', x: 2.85, y: 3.2, w: 2.0, h: 0.8, fill: { color: 'FFFFFF' }, line: { color: C.pinkLine, width: 1 } });
s.addText([R('人がやること', { bold: true, fontSize: 8.3, color: C.red, breakLine: true }), R('① 指示書No・連番を入力', { fontSize: 8.3, color: C.fg, breakLine: true }),
  R('② 「作業指示書」にリンク', { fontSize: 8.3, color: C.fg, breakLine: true }), R('③ カスタムメニュー「コピー実行」', { fontSize: 8.3, color: C.fg })],
  T({ objectName: 'File4_手作業_文字', x: 2.92, y: 3.23, w: 1.9, h: 0.75, valign: 'top' }));

box('File3', 5.3, 1.25, 2.2, 0.62, C.yelLine, C.yelBg, C.yel, 'File3', '受注一覧', ['期・月のシートへ（例：27期11月）', '※受注一覧のメニューは無関係']);
box('File5', 5.3, 1.95, 2.2, 0.9, C.pinkLine, C.pinkBg, C.pink, 'File5', '工事インデックス_main', ['1ファイルで管理（ポータルに表示）', 'S列 フラグ／V 請求金額／W 今期累計']);
box('File8', 5.3, 3.08, 2.2, 0.55, C.grayLine, C.grayBg, C.gray, 'File8', '過去インデックス（月別）', ['「工事インデックス　2026年11月」']);
box('File6', 5.3, 3.7, 2.2, 0.55, C.blueLine, C.blueBg, C.blue, 'File6', '注文書・注文請書チェックリスト', ['当初受注金額 100万円以上だけ']);
box('File7', 5.3, 4.32, 2.2, 0.55, C.blueLine, C.blueBg, C.blue, 'File7', '工事現場詳細', ['現場で共有する工事の詳細']);

// ---- 矢印 ----
const arrow = (name, x, y, w, h) => s.addShape(pres.shapes.LINE, { objectName: name, x, y, w, h, line: { color: C.arrow, width: 1.75, endArrowType: 'triangle' } });
arrow('矢印_1to2', 2.45, 1.72, 0.3, 0.0);
arrow('矢印_1to4', 2.45, 2.15, 0.3, 0.6);
arrow('矢印_2to3', 4.95, 1.55, 0.35, 0.0);
arrow('矢印_4to5', 4.95, 2.38, 0.35, 0.0);
arrow('矢印_4to6', 4.95, 3.3, 0.35, 0.6);
arrow('矢印_4to7', 4.95, 3.6, 0.35, 0.95);
s.addShape(pres.shapes.DOWN_ARROW, { objectName: '矢印_5to8', x: 5.6, y: 2.87, w: 0.28, h: 0.2, fill: { color: C.grayLine }, line: { color: C.grayLine } });
s.addText('過去インデックス保存（月に1回）', T({ objectName: '矢印_5to8_文字', x: 5.93, y: 2.85, w: 1.6, h: 0.24, fontSize: 7.2, color: C.gray, valign: 'middle' }));
// GAS ラベル
s.addText([R('GAS_Pri', { bold: true, fontSize: 8.5, color: C.arrow, breakLine: true }), R('フォーム送信で自動コピー（File2・File4、続けて File3）', { fontSize: 7.8, color: C.fg })],
  T({ objectName: 'ラベル_Pri', x: 0.35, y: 3.08, w: 2.1, h: 0.5 }));
s.addText([R('GAS_Sec', { bold: true, fontSize: 8.5, color: C.arrow, breakLine: true }), R('コピー実行／深夜1時台に自動（条件あり）', { fontSize: 7.8, color: C.fg })],
  T({ objectName: 'ラベル_Sec', x: 2.75, y: 4.15, w: 2.2, h: 0.36 }));
s.addText([R('ポータル（Googleサイト）', { bold: true, fontSize: 8.5, color: C.accent, breakLine: true }),
  R('File5 の一覧と、File8 の月別リンクを表示', { fontSize: 7.8, color: C.fg })],
  T({ objectName: 'ラベル_ポータル', x: 0.35, y: 3.6, w: 2.1, h: 0.5 }));

// ---- 下段：各ファイルのメニュー ----
s.addText('各ファイルのメニューと機能', T({ objectName: 'メニュー表_見出し', x: 0.3, y: 4.96, w: 7.2, h: 0.26, fontSize: 11, bold: true, color: C.fg, valign: 'middle' }));
const hd = t => ({ text: t, options: { bold: true, color: 'FFFFFF', fill: { color: '4E5866' }, fontSize: 8, align: 'center', valign: 'middle' } });
const cell = (t, o = {}) => ({ text: t, options: Object.assign({ fontSize: 7.2, color: C.fg, valign: 'middle' }, o) });
const items = list => cell(list.map((it, i) => [R(it[0], { bold: true, color: C.accent }), R('：' + it[1], { breakLine: i < list.length - 1 })]).flat());
const auto = list => cell(list.map((t, i) => R(t, { color: C.arrow, bold: true, breakLine: i < list.length - 1 })));
const rows = [
  [hd('ファイル'), hd('メニュー名'), hd('メニューの項目と機能'), hd('自動で動くもの')],
  [cell('File4 確認_工事インデックス_v08', { bold: true }), cell('カスタムメニュー', { bold: true }),
    items([['コピー実行', 'File4→File5・6・7（File2→File3 の残り）へコピー'], ['設定の確認', '7つのファイル・列の対応・GAS の版を表示']]),
    cell([R('フォーム送信で File2・File4 へ、続けて File3 へ', { color: C.arrow, bold: true, breakLine: true }),
      R('深夜1時台にコピー実行（条件あり）', { color: C.arrow, bold: true, breakLine: true }),
      R('条件① 設定ファイル_v08 の自動転記＝有', { fontSize: 6.4, color: C.fg, breakLine: true }),
      R('条件② File4 の未コピー行に、日付あり・指示書No 空の行が無い（あれば、その夜はコピーせず、メールで知らせる）', { fontSize: 6.4, color: C.fg, breakLine: true }),
      R('月の区切りに赤線', { color: C.arrow, bold: true })])],
  [cell('File5 工事インデックス_main', { bold: true }), cell('サブメニュー', { bold: true }),
    items([['ポータル即時更新', 'ポータル（サイト表示）を今すぐ更新'], ['ポータル自動更新設定', '深夜1時台の自動更新を作る（最初だけ）'],
      ['フラグ書式-再設定', 'S列のフラグに合わせて行の色を付け直す'], ['請求金額更新', '月を選び V 請求金額・W 今期累計を計算'],
      ['過去インデックス保存', '月を選び File8 へ保存（最初は先月）']]),
    auto(['ポータル：深夜1時台・★×変更時', 'フラグを選ぶと行の色が変わる', '月の区切りに赤線'])],
  [cell('工事インデックス リンク一覧', { bold: true }), cell('リンク一覧', { bold: true }),
    items([['今すぐ更新', 'ポータルの月別リンクを作り直す'], ['自動更新を設定', '深夜1時台の自動更新を作る（最初だけ）']]),
    auto(['深夜1時台に月別リンクを更新'])],
  [cell('File3 受注一覧', { bold: true }), cell('（既存のメニュー）', { color: C.muted }),
    cell('このシステムとは関係なし。コピーは GAS_Pri（フォーム送信時）が自動で書くので、受注一覧のメニューは使わなくてよい', { color: C.red }), cell('―', { align: 'center', color: C.muted })]
];
s.addTable(rows, { objectName: 'メニュー表', x: 0.3, y: 5.22, w: 7.2, colW: [1.2, 0.8, 3.2, 2.0], rowH: [0.22, 0.72, 0.76, 0.32, 0.34],
  fontFace: FONT, border: { type: 'solid', pt: 0.75, color: C.line }, margin: 0.035 });
s.addText('設定（ファイル名・列・自動転記の有無）は「設定ファイル_v08」、ポータルの年のフォルダーは「リンク一覧」の設定シートで変える', T({ objectName: '設定の注記', x: 0.3, y: 7.88, w: 7.2, h: 0.24, fontSize: 7.2, color: C.muted, valign: 'middle' }));

// ---- 右：通常業務 ----
const PX = 7.75, PW = 3.69;
s.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: '業務_枠', x: PX, y: 0.82, w: PW, h: 7.2, rectRadius: 0.06, fill: { color: 'F7F9FC' }, line: { color: C.accent, width: 1.5 } });
s.addText('通常の業務でやること', T({ objectName: '業務_見出し', x: PX + 0.15, y: 0.88, w: PW - 0.3, h: 0.32, fontSize: 13, bold: true, color: C.accent, valign: 'middle' }));
function block(name, y, h, head, color, items) {
  s.addShape(pres.shapes.RECTANGLE, { objectName: name + '_帯', x: PX + 0.15, y, w: 0.07, h, fill: { color }, line: { color } });
  const runs = [R(head, { bold: true, fontSize: 10, color, breakLine: true })];
  items.forEach((it, i) => {
    const last = i === items.length - 1;
    if (it[0]) runs.push(R(it[0], { bold: true, fontSize: 8.2, color: C.fg }));
    runs.push(R(it[1], { fontSize: 8.2, color: it[2] || C.fg, breakLine: !last }));
  });
  s.addText(runs, T({ objectName: name, x: PX + 0.3, y, w: PW - 0.42, h, valign: 'top', paraSpaceAfter: 2 }));
}
block('業務_毎日', 1.26, 2.05, '毎日（受注があるたび）', C.arrow, [
  ['1. ', 'Googleフォームで受注を入力（File2・File4・File3 へは自動）'],
  ['2. ', 'File4 で指示書No・連番を入力し、「作業指示書」にリンク'],
  ['3. ', 'File4「カスタムメニュー ＞ コピー実行」→ File5・6・7'],
  ['', '　押し忘れても深夜1時台に自動（自動転記＝有、指示書No が全部入っているとき）', C.muted],
  ['4. ', 'File5 の S列でフラグを選ぶ（行の色が自動で変わる）'],
  ['5. ', 'ポータルは深夜1時台に自動。急ぐときは「ポータル即時更新」']]);
block('業務_毎月', 3.38, 1.62, '毎月（月が替わったら）', C.pink, [
  ['1. ', 'File5 の行にフラグ（継続・完工・中止・重複）を入れる。空欄は保存されない'],
  ['2. ', '「サブメニュー ＞ 請求金額更新」→ 締める月を選ぶ'],
  ['3. ', '「サブメニュー ＞ 過去インデックス保存」→ 先月を確認して保存'],
  ['4. ', '新しい月の請求は「請求金額更新」で新しい月を選んで計算']]);

// 過去インデックス保存の条件
s.addText('過去インデックスへ保存する条件（File5 の S列）', T({ objectName: '保存条件_見出し', x: PX + 0.15, y: 5.06, w: PW - 0.3, h: 0.24, fontSize: 9.5, bold: true, color: C.gray, valign: 'middle' }));
const ch = t => ({ text: t, options: { bold: true, fontSize: 7.4, color: 'FFFFFF', fill: { color: C.gray }, align: 'center', valign: 'middle' } });
const cc = (t, o = {}) => ({ text: t, options: Object.assign({ fontSize: 7.3, color: C.fg, valign: 'middle' }, o) });
s.addTable([
  [ch('フラグ'), ch('File8'), ch('File5（翌月用）')],
  [cc('継続（保存月まで）', { color: 'D63384', bold: true }), cc('保存', { align: 'center', bold: true }), cc('M・N・O 空、空欄・水色')],
  [cc('継続（保存月より後）', { color: 'D63384', bold: true }), cc('保存', { align: 'center', bold: true }), cc('M・N・O を空に')],
  [cc('完工・中止・重複', { bold: true }), cc('保存', { align: 'center', bold: true }), cc('X列にチェック（中央）')],
  [cc('空欄・X列にチェック済み', { color: C.muted }), cc('保存しない', { align: 'center', color: C.red, bold: true }), cc('そのまま', { color: C.muted })]
], { objectName: '保存条件表', x: PX + 0.15, y: 5.32, w: PW - 0.3, colW: [1.38, 0.62, 1.39], rowH: [0.2, 0.22, 0.22, 0.22, 0.22], fontFace: FONT, border: { type: 'solid', pt: 0.75, color: C.line }, margin: 0.03 });
s.addText('続ける工事は、保存の前に「継続」を選び直す（控えは 900_Old_version）', T({ objectName: '保存条件_注記', x: PX + 0.15, y: 6.6, w: PW - 0.3, h: 0.32, fontSize: 7.2, color: C.muted, valign: 'top' }));

block('業務_ときどき', 6.92, 1.0, 'ときどき・困ったとき', C.gray, [
  ['・', 'ポータルの表示開始は File5 の A列の ★（1つだけ）'],
  ['・', 'エラーは「設定の確認」で7つのファイルが見えるか確認'],
  ['・', 'やり直しは 900_Old_version の控えから戻す']]);


// =================== 2ページ目：機能別 GAS 一覧 ===================
const s2 = pres.addSlide();
s2.background = { color: 'FFFFFF' };
s2.addShape(pres.shapes.RECTANGLE, { objectName: 'タイトル帯', x: 0.25, y: 0.18, w: 11.19, h: 0.5, fill: { color: C.title }, line: { color: C.title } });
s2.addText([R('機能別 GAS 一覧', { bold: true, fontSize: 19, color: C.fg }), R('　　8つの機能・3つの入れ物（2026/12/12 版）', { fontSize: 11, color: C.muted })],
  T({ objectName: 'タイトル', x: 0.4, y: 0.18, w: 11, h: 0.5, valign: 'middle' }));

const H = (t, fill) => ({ text: t, options: { bold: true, color: 'FFFFFF', fill: { color: fill || '4E5866' }, fontSize: 8.6, align: 'center', valign: 'middle' } });
const D = (t, o = {}) => ({ text: t, options: Object.assign({ fontSize: 8.2, color: C.fg, valign: 'middle' }, o) });
const how = list => D(list.map((x, i) => R(x[1], { color: x[0] === '自' ? C.arrow : C.accent, bold: true, breakLine: i < list.length - 1 })));
const box1 = { fill: { color: 'EEF5EA' } }, box2 = { fill: { color: 'FBEDEC' } }, box3 = { fill: { color: 'EAF0F9' } };
const no = (n, f) => D(String(n), Object.assign({ align: 'center', bold: true, fontSize: 10 }, f));
const g = [
  [H('No'), H('機能'), H('やること'), H('動かし方（青＝手動・緑＝自動）'), H('入れ物')],
  [no(1, box1), D('GAS_Pri\n受注の書き分け', { bold: true }), D('フォームの回答を File2（確認_受注一覧）・File4（確認_工事インデックス）へ書き、続けてその行を File3（受注一覧）へ。File4 に書いたら月の区切りに赤線'), how([['自', '自動：フォーム送信時']]), D('① 転記 GAS', Object.assign({ bold: true, color: C.green }, box1))],
  [no(2, box1), D('GAS_Sec\n本番へのコピー', { bold: true }), D('File2→File3（フォーム送信で書けなかった行）、File4→File5（工事インデックス_main）・File6（100万円以上）・File7（現場詳細）。File5 に書いたら月の区切りに赤線'),
    how([['手', '手動：カスタムメニュー「コピー実行」'], ['自', '自動：深夜1時台（自動転記＝有 かつ 指示書No 未入力の行なし）']]), D('① 転記 GAS', Object.assign({ bold: true, color: C.green }, box1))],
  [no(3, box1), D('設定の確認', { bold: true }), D('7つのファイル・列の対応・GAS の版・今夜の深夜コピーができるかを表示'), how([['手', '手動：カスタムメニュー「設定の確認」']]), D('① 転記 GAS', Object.assign({ bold: true, color: C.green }, box1))],
  [no(4, box2), D('ポータル表示更新', { bold: true }), D('工事Index を見た目ごと「サイト表示」へ写す（A列 ★ の行から下、× は除く。S・V・W・X列は出さない）。写す前に月の区切りに赤線'),
    how([['手', '手動：ポータル即時更新'], ['自', '自動：深夜1時台／A列の ★・× を変えたとき']]), D('② main の GAS', Object.assign({ bold: true, color: C.pink }, box2))],
  [no(5, box2), D('フラグ書式', { bold: true }), D('S列のフラグで B〜P列（グレーは S・V〜X列も）の色を変える（継続＝文字ピンク、完工＝グレー、中止・重複＝濃いグレー、空欄＝元に戻し I列の文字を青）'),
    how([['自', '自動：フラグを選んだとき'], ['手', '手動：フラグ書式-再設定']]), D('② main の GAS', Object.assign({ bold: true, color: C.pink }, box2))],
  [no(6, box2), D('請求金額更新', { bold: true }), D('集計月を選び、V＝今月の請求金額、W＝期首（7月）〜先月の月ファイル＋今月の今期累計を計算'), how([['手', '手動：請求金額更新（月を選ぶ画面）']]), D('② main の GAS', Object.assign({ bold: true, color: C.pink }, box2))],
  [no(7, box2), D('過去インデックス保存', { bold: true }), D('先月分を「工事インデックス　YYYY年M月」（File8）として年のフォルダーに保存。継続の行は M・N・O を空に、完工などは X列にチェック（中央）。保存した月までの継続はフラグ空欄・行を水色に。控えは 900_Old_version'),
    how([['手', '手動：過去インデックス保存（先月が選ばれた画面）']]), D('② main の GAS', Object.assign({ bold: true, color: C.pink }, box2))],
  [no(8, box3), D('ポータル月別リンク更新', { bold: true }), D('年のフォルダーの月ファイルを探し、ポータルの「2026.11月」などのリンクを作る'), how([['自', '自動：深夜1時台'], ['手', '手動：リンク一覧「今すぐ更新」']]), D('③ リンク一覧の GAS', Object.assign({ bold: true, color: C.blue }, box3))]
];
s2.addTable(g, { objectName: '機能別GAS表', x: 0.3, y: 0.85, w: 11.09, colW: [0.42, 1.45, 5.05, 2.62, 1.55], rowH: [0.28, 0.48, 0.6, 0.42, 0.56, 0.56, 0.48, 0.6, 0.48],
  fontFace: FONT, border: { type: 'solid', pt: 0.75, color: C.line }, margin: 0.05 });

// 入れ物（3つ）
s2.addText('入れ物（貼り付けるファイル）は3つ', T({ objectName: '入れ物_見出し', x: 0.3, y: 5.43, w: 5.5, h: 0.28, fontSize: 11, bold: true, color: C.fg, valign: 'middle' }));
const P = [
  [H('入れ物'), H('GAS のファイル'), H('貼る場所'), H('メニュー')],
  [D('① 転記 GAS', Object.assign({ bold: true, color: C.green }, box1)), D('juchu_transfer_v08.gs'), D('確認_工事インデックス_v08'), D('カスタムメニュー')],
  [D('② main の GAS', Object.assign({ bold: true, color: C.pink }, box2)), D('site_display.gs'), D('工事インデックス_main'), D('サブメニュー')],
  [D('③ リンク一覧の GAS', Object.assign({ bold: true, color: C.blue }, box3)), D('links_update.gs'), D('工事インデックス リンク一覧'), D('リンク一覧')]
];
s2.addTable(P, { objectName: '入れ物表', x: 0.3, y: 5.72, w: 5.6, colW: [1.35, 1.45, 1.75, 1.05], rowH: [0.26, 0.32, 0.32, 0.32], fontFace: FONT, border: { type: 'solid', pt: 0.75, color: C.line }, margin: 0.05 });
s2.addText('受注一覧（File3）のメニューは、このシステムとは関係なし（使わなくてよい）', T({ objectName: '受注一覧の注記', x: 0.3, y: 7.0, w: 5.6, h: 0.26, fontSize: 8.2, color: C.red, valign: 'middle' }));

// 深夜の流れ
s2.addText('深夜1時台に自動で動くもの', T({ objectName: '深夜_見出し', x: 6.15, y: 5.43, w: 5.25, h: 0.28, fontSize: 11, bold: true, color: C.fg, valign: 'middle' }));
s2.addShape(pres.shapes.ROUNDED_RECTANGLE, { objectName: '深夜_枠', x: 6.15, y: 5.72, w: 5.24, h: 1.55, rectRadius: 0.05, fill: { color: 'F7F9FC' }, line: { color: C.accent, width: 1.25 } });
s2.addText([
  R('② GAS_Sec 深夜コピー', { bold: true, fontSize: 8.6, color: C.arrow }), R('　自動転記＝有、かつ File4 の未コピー行に「日付あり・指示書No 空」が無いとき。あれば見送り、メールで行番号を知らせる', { fontSize: 8.2, color: C.fg, breakLine: true }),
  R('④ ポータル表示更新', { bold: true, fontSize: 8.6, color: C.arrow }), R('　月の区切りに赤線を引いてから「サイト表示」へ写す', { fontSize: 8.2, color: C.fg, breakLine: true }),
  R('⑧ ポータル月別リンク更新', { bold: true, fontSize: 8.6, color: C.arrow }), R('　年のフォルダーの月ファイルからリンクを作り直す', { fontSize: 8.2, color: C.fg, breakLine: true }),
  R('※ 同じ時間帯の中で動く順番は決まっていない。②より先に④が動くと、その夜の行は翌日の深夜にポータルへ出る', { fontSize: 7.6, color: C.muted })
], T({ objectName: '深夜_本文', x: 6.3, y: 5.78, w: 4.98, h: 1.45, valign: 'top', paraSpaceAfter: 3 }));

// 月の区切りの赤線
s2.addShape(pres.shapes.RECTANGLE, { objectName: '赤線_帯', x: 0.3, y: 7.4, w: 11.09, h: 0.58, fill: { color: 'FDF0F0' }, line: { color: 'E8B4B0', width: 1 } });
s2.addText([R('月の区切りの赤線：', { bold: true, fontSize: 8.6, color: C.red }),
  R('確認_工事インデックス・工事インデックス_main で、B列の日付が新しい月に変わったら、先月末の行の下罫線を赤（太線）にする。11月の中に10月の日付があるなど、日付が前後した行では区切らない。並べ替えで不要になった赤線は自動では消えないので、手で直す', { fontSize: 8.2, color: C.fg })],
  T({ objectName: '赤線_本文', x: 0.45, y: 7.43, w: 10.8, h: 0.52, valign: 'middle' }));

pres.writeFile({ fileName: '工事受注入力システム_全体と日常業務.pptx' }).then(f => console.log('wrote', f));
