// 広報紙「和」関連のお知らせ文書（Word）を作成: 原稿募集／書籍・DVD購入希望（申込書・取りまとめ表付き）／新任職員紹介 記入シート
// 使い方: node make-oshirase.js 出力フォルダ　（締め切りは黄色マーカーの空欄。Wordで後から入力）
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell, WidthType, AlignmentType,
  BorderStyle, ShadingType, VerticalAlign, HeightRule, PageBreak,
} = require('docx');

const OUT = process.argv[2] || '.';
const FONT = { ascii: '游ゴシック', eastAsia: '游ゴシック', hAnsi: '游ゴシック' };
const GREEN = '4B2E1A';
const W = 9638; // A4 本文幅（左右余白 1134）

const t = (text, o = {}) => new TextRun({ text, font: FONT, size: o.size || 22, bold: o.bold, color: o.color, highlight: o.hl, underline: o.u ? {} : undefined });
const p = (runs, o = {}) => new Paragraph({ children: Array.isArray(runs) ? runs : [runs], alignment: o.align, spacing: { before: o.before || 0, after: o.after ?? 80, line: o.line || 340 }, indent: o.indent });
const blank = (size = 6) => new Paragraph({ children: [], spacing: { before: 0, after: 0, line: size * 20 } });
const none = { style: BorderStyle.NONE, size: 0, color: 'FFFFFF' };
const noBorders = { top: none, bottom: none, left: none, right: none, insideHorizontal: none, insideVertical: none };
const line = (sz = 6, color = '000000', style = BorderStyle.SINGLE) => ({ style, size: sz, color });
const allBorders = (b) => ({ top: b, bottom: b, left: b, right: b });
// 締め切りの空欄（後で入力する部分）
const DEADLINE = (o = {}) => t('令和　　年　　月　　日（　）', { ...o, hl: 'yellow', bold: true });

// ── 題字（緑の箱に「和」） ──
function daiji(width = 1700) {
  return new TableCell({
    width: { size: width, type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill: GREEN, color: 'auto' },
    borders: allBorders(line(8)),
    verticalAlign: VerticalAlign.CENTER,
    margins: { top: 80, bottom: 80, left: 60, right: 60 },
    children: [
      p(t('職員組合', { size: 18, bold: true, color: 'F6ECD8' }), { align: AlignmentType.CENTER, after: 0, line: 260 }),
      p(t('広 報 紙', { size: 18, bold: true, color: 'F6ECD8' }), { align: AlignmentType.CENTER, after: 0, line: 260 }),
      p(t('和', { size: 96, bold: true, color: 'F6ECD8' }), { align: AlignmentType.CENTER, after: 0, line: 1100 }),
    ],
  });
}

// ── ヘッダー（題字＋タイトル） ──
function header(title, sub) {
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [1700, W - 1700], borders: noBorders,
    rows: [new TableRow({ children: [
      daiji(1700),
      new TableCell({ width: { size: W - 1700, type: WidthType.DXA }, borders: allBorders(none), verticalAlign: VerticalAlign.CENTER,
        margins: { left: 300 },
        children: [
          p(t(sub, { size: 20, color: '555555' }), { after: 60 }),
          new Paragraph({ children: [t(title, { size: 40, bold: true })], spacing: { after: 0, line: 560 },
            border: { bottom: { style: BorderStyle.THICK, size: 18, color: '4B2E1A', space: 4 } } }),
        ] }),
    ] })],
  });
}

// ── 項目表（見出し｜内容） ──
function koumoku(rows, labelW = 1900) {
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [labelW, W - labelW],
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: rows.map(([label, content]) => new TableRow({ children: [
      new TableCell({ width: { size: labelW, type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, fill: 'EFE6D2', color: 'auto' },
        verticalAlign: VerticalAlign.CENTER, margins: { top: 100, bottom: 100, left: 120, right: 120 },
        children: [p(t(label, { bold: true }), { align: AlignmentType.DISTRIBUTE, after: 0 })] }),
      new TableCell({ width: { size: W - labelW, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER,
        margins: { top: 100, bottom: 100, left: 200, right: 120 },
        children: content.map((c) => p(c, { after: 20 })) }),
    ] })),
  });
}

// ── 囲み（案内文） ──
function kakomi(paras, fill = 'FBF6EA') {
  return new Table({
    width: { size: W, type: WidthType.DXA }, columnWidths: [W],
    rows: [new TableRow({ children: [new TableCell({ width: { size: W, type: WidthType.DXA },
      borders: allBorders(line(12, '4B2E1A', BorderStyle.DOUBLE)), shading: { type: ShadingType.CLEAR, fill, color: 'auto' },
      margins: { top: 160, bottom: 160, left: 260, right: 260 }, children: paras })] })],
  });
}

const fukyu = (text) => p(t(text, { size: 18, color: '555555' }), { after: 0 });
const footer = (who) => p(t(who, { size: 22 }), { align: AlignmentType.RIGHT, before: 200, after: 0 });
const page = { size: { width: 11906, height: 16838 }, margin: { top: 1134, bottom: 1000, left: 1134, right: 1134 } };
const styles = { default: { document: { run: { font: FONT, size: 22 } } } };

// ════════ 1. 原稿募集 ════════
const genkou = new Document({ styles, sections: [{ properties: { page }, children: [
  header('機関誌「和」の原稿を募集します！', '組合員の皆さまへ'),
  blank(14),
  p([t('いつも機関誌「和」をご愛読いただき、ありがとうございます。'), ]),
  p([t('今号も、組合員の皆さまからの原稿を募集します。趣味のこと、最近うれしかったこと、おすすめのお店や本など、テーマは自由です。お気軽にご寄稿ください。')], { after: 200 }),
  koumoku([
    ['内容', [t('自由（趣味、雑記など好きなテーマ）')]],
    ['作成方法', [t('ワード、エクセルなどで作成してください。'), t('イラストや写真もOKです。'), t('ペンネーム・本名、どちらでも可です。')]],
    ['原稿枚数', [t('A4　4ページ以内'), t('※寄稿数により、発行が文集ではなく紙面となる場合があります。', { size: 19, color: '555555' })]],
    ['提出期限', [DEADLINE({ size: 24 })]],
    ['提出先', [t('　　　　　　　　　　まで（データ・紙どちらでも可）', { hl: 'yellow' })]],
  ].map(([a, b]) => [a, b.map((x) => [x])])),
  blank(16),
  kakomi([
    p(t('お願い', { bold: true, color: '4B2E1A', size: 24 }), { after: 100 }),
    p(t('例年、原稿数が少なく発行が難航しております。寄稿が少ない場合には、発行を休止する場合がございます。あらかじめご了承ください。'), { indent: { firstLine: 220 } }),
    p(t('なお、休止となった場合でも、寄稿いただいた方には記念品を配布いたします。'), { indent: { firstLine: 220 } }),
    p(t('皆さんのご応募を、心よりお待ちしております！', { bold: true }), { indent: { firstLine: 220 }, after: 0 }),
  ]),
  blank(16),
  p(t('こんな原稿も大歓迎です', { bold: true, size: 22 }), { after: 60 }),
  koumoku([
    ['趣味・特技', [[t('釣り、家庭菜園、料理、スポーツ観戦、手芸など')]]],
    ['おすすめ', [[t('地元のおいしいお店、最近読んだ本、旅行先の思い出')]]],
    ['ひとこと', [[t('近況報告、家族やペットの話、職場の「ちょっといい話」')]]],
  ], 1900),
  footer('職員組合　文化委員会'),
] }] });

// ════════ 2. 書籍・DVD 購入希望 ════════
function moushikomi(rowsCount = 1) {
  const cols = [['種別', 1300], ['タイトル', 3300], ['著者・出演者／発行元', 2700], ['おすすめの理由', W - 7300]];
  const head = new TableRow({ tableHeader: true, children: cols.map(([h, w]) => new TableCell({ width: { size: w, type: WidthType.DXA },
    shading: { type: ShadingType.CLEAR, fill: 'EFE6D2', color: 'auto' }, verticalAlign: VerticalAlign.CENTER,
    margins: { top: 60, bottom: 60, left: 80, right: 80 }, children: [p(t(h, { bold: true, size: 20 }), { align: AlignmentType.CENTER, after: 0 })] })) });
  const body = Array.from({ length: rowsCount }, () => new TableRow({ height: { value: 760, rule: HeightRule.ATLEAST }, children: cols.map(([h, w], i) => new TableCell({
    width: { size: w, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER, margins: { left: 80, right: 80 },
    children: [p(t(i === 0 ? '書籍・DVD' : '', { size: 20, color: i === 0 ? '444444' : undefined }), { align: i === 0 ? AlignmentType.CENTER : undefined, after: 0 })] })) }));
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: cols.map((c) => c[1]),
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') }, rows: [head, ...body] });
}
function kirikomi() {
  return new Paragraph({ children: [t('✂　－－－－－－－－－－　きりとり　－－－－－－－－－－', { size: 18, color: '777777' })], alignment: AlignmentType.CENTER, spacing: { before: 200, after: 160 } });
}
function shimei() {
  const c = (txt, w, fill) => new TableCell({ width: { size: w, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER,
    shading: fill ? { type: ShadingType.CLEAR, fill, color: 'auto' } : undefined, margins: { top: 80, bottom: 80, left: 100, right: 100 },
    children: [p(t(txt, { bold: !!fill, size: 20 }), { align: fill ? AlignmentType.CENTER : undefined, after: 0 })] });
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [1300, 3300, 1300, W - 5900],
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: [new TableRow({ height: { value: 600, rule: HeightRule.ATLEAST }, children: [c('所属', 1300, 'EFE6D2'), c('', 3300), c('氏名', 1300, 'EFE6D2'), c('', W - 5900)] })] });
}

// 取りまとめ一覧（文化委員用）
function ichiran(n = 20) {
  const cols = [['No.', 600], ['受付日', 1050], ['所属', 1350], ['氏名', 1350], ['種別', 900], ['タイトル', 2250], ['著者・発行元', 1338], ];
  const sum = cols.reduce((a, c) => a + c[1], 0);
  const extra = [['購入', W - sum]];
  const all = [...cols, ...extra];
  const cell = (txt, w, o = {}) => new TableCell({ width: { size: w, type: WidthType.DXA }, verticalAlign: VerticalAlign.CENTER,
    shading: o.fill ? { type: ShadingType.CLEAR, fill: o.fill, color: 'auto' } : undefined, margins: { left: 60, right: 60 },
    children: [p(t(txt, { size: o.size || 18, bold: o.bold, color: o.color }), { align: o.align ?? AlignmentType.CENTER, after: 0, line: 280 })] });
  return new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: all.map((c) => c[1]),
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: [
      new TableRow({ tableHeader: true, height: { value: 480, rule: HeightRule.ATLEAST }, children: all.map(([h, w]) => cell(h, w, { fill: 'EFE6D2', bold: true })) }),
      ...Array.from({ length: n }, (_, i) => new TableRow({ height: { value: 520, rule: HeightRule.ATLEAST }, children: all.map(([h, w], j) =>
        cell(j === 0 ? String(i + 1) : j === 4 ? '書・DVD' : j === all.length - 1 ? '可・否' : '', w, { color: '666666' })) })),
    ] });
}

const dvd = new Document({ styles, sections: [
  { properties: { page }, children: [
    header('書籍・DVDの購入について', '組合員の皆さまへ　文化委員会からのお知らせ'),
    blank(14),
    p(t('文化委員会では、組合員の皆さまが広く閲覧できるものとして、書籍・DVDを購入いたします。'), { indent: { firstLine: 220 } }),
    p(t('購入してほしい作品がございましたら、下の申込書にご記入のうえ、文化委員までご連絡ください。'), { indent: { firstLine: 220 }, after: 160 }),
    koumoku([
      ['対象', [[t('書籍（小説・実用書・漫画など）、DVD（映画・ドラマ・ドキュメンタリーなど）')]]],
      ['申込方法', [[t('下の申込書を文化委員へ提出（口頭・メールでも可）')]]],
      ['締め切り', [[DEADLINE({ size: 24 }), t('　まで')]]],
      ['提出先', [[t('文化委員　　　　　　　　　　まで', { hl: 'yellow' })]]],
    ]),
    blank(12),
    kakomi([
      p(t('ご注意', { bold: true, color: '4B2E1A', size: 22 }), { after: 60 }),
      p(t('・組合員が広く閲覧できるものとして購入させていただきます。購入後は貸し出しを予定しています。'), { after: 20 }),
      p(t('・予算や希望数により、ご希望に沿えない場合もございます。あらかじめご了承ください。'), { after: 0 }),
    ]),
    kirikomi(),
    p(t('書籍・DVD 購入希望申込書', { bold: true, size: 30 }), { align: AlignmentType.CENTER, after: 120 }),
    shimei(),
    blank(8),
    moushikomi(3),
    p(t('※種別は「書籍」「DVD」のどちらかに○をつけてください。1人何点でもお申し込みいただけます。', { size: 18, color: '555555' }), { before: 60, after: 0 }),
    p([t('提出先：文化委員　　　　　　　　締め切り：'), DEADLINE({ size: 20 })], { align: AlignmentType.RIGHT, before: 120, after: 0 }),
  ] },
  { properties: { page }, children: [
    header('書籍・DVD 購入希望 取りまとめ表', '文化委員会用（集計用）'),
    blank(14),
    p([t('締め切り：'), DEADLINE({ size: 20 }), t('　　　予算：　　　　　円　　　集計担当：　　　　　　　')], { after: 120 }),
    ichiran(20),
    p(t('※「購入」欄は委員会で検討後に可・否を記入。同じ作品の希望が重なった場合は件数をメモしておくと選定に便利です。', { size: 18, color: '555555' }), { before: 80, after: 0 }),
  ] },
] });


// ════════ 3. 新任職員紹介 記入シート ════════
function kinyu(label, content, h = 620, labelW = 2000, top = false) {
  return new TableRow({ height: { value: h, rule: HeightRule.ATLEAST }, children: [
    new TableCell({ width: { size: labelW, type: WidthType.DXA }, shading: { type: ShadingType.CLEAR, fill: 'EFE6D2', color: 'auto' },
      verticalAlign: VerticalAlign.CENTER, margins: { left: 120, right: 120 }, children: [p(t(label, { bold: true }), { align: AlignmentType.DISTRIBUTE, after: 0 })] }),
    new TableCell({ width: { size: W - labelW, type: WidthType.DXA }, verticalAlign: top ? VerticalAlign.TOP : VerticalAlign.CENTER, margins: { top: 60, bottom: 60, left: 160, right: 120 },
      children: content.map((c) => p(c, { after: 0 })) }),
  ] });
}
const box = '□';
const SHITSUMON = ['趣味', '学生時代の部活動', 'どんな性格', '長所と短所', '好きなアーティスト', '今までで一番自慢できるエピソード', '座右の銘', '休日の過ごし方'];
const MARU = ['①', '②', '③', '④', '⑤', '⑥', '⑦', '⑧'];
function qList() {
  const half = 4, cw = (W - 400) / 2;
  const cell = (i) => new TableCell({ width: { size: cw, type: WidthType.DXA }, borders: allBorders(none), margins: { top: 30, bottom: 30, left: 120 },
    children: [p(t(`${box} ${MARU[i]} ${SHITSUMON[i]}`, { size: 22 }), { after: 0 })] });
  return new Table({ width: { size: W - 400, type: WidthType.DXA }, columnWidths: [cw, cw], borders: noBorders,
    rows: Array.from({ length: half }, (_, r) => new TableRow({ children: [cell(r), cell(r + half)] })) });
}
function kaitou(n) {
  return kinyu(`回答 ${n}`, [[t('質問番号（　　　）', { bold: true }), t('　※20字程度', { size: 18, color: '666666' })], [t('')]], 900, 2000, true);
}
const shinninKids = [
  header('新任職員紹介　回答シート', '新任職員の皆さまへ　広報紙「和」掲載用'),
  blank(10),
  p([t('提出期限：'), DEADLINE({ size: 22 }), t('　　提出先：'), t('　　　　　　　　　　', { hl: 'yellow' })], { before: 0, after: 80 }),
  p(t('１．基本情報', { bold: true, size: 24, color: '4B2E1A' }), { after: 60 }),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2000, W - 2000],
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: [
      kinyu('ふりがな', [[t('')]], 440),
      kinyu('氏名', [[t('')]], 660),
      kinyu('配属先', [[t('')]], 520),
      kinyu('生年月日', [[t('昭和・平成・令和　　　年　　　月　　　日')],
        [t(`掲載の範囲：　${box} すべて載せてよい　　${box} 月日のみ　　${box} 載せない`, { size: 19, color: '444444' })]], 820),
    ] }),
  blank(10),
  p(t('２．質問に答えてください（3つ選んで□に✓）', { bold: true, size: 24, color: '4B2E1A' }), { after: 60 }),
  kakomi([qList()]),
  blank(6),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2000, W - 2000],
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: [kaitou(1), kaitou(2), kaitou(3),
      kinyu('自己紹介', [[t('（配属先での抱負、出身、人柄が伝わるエピソード、職場の皆さんへのメッセージなど　※100〜150字程度）', { size: 18, color: '666666' })]], 2300, 2000, true),
      kinyu('顔写真', [[t('編集担当が撮影します。撮影の日程は後日調整のうえご連絡します。', { size: 20 })]], 560),
    ] }),
  blank(6),
  p([t(`${box} 上記の内容と写真を広報紙「和」に掲載することに同意します。`, { bold: true }), t('　　署名：　　　　　　　　　　')], { after: 0 }),
];
const shinnin = new Document({ styles, sections: [{ properties: { page }, children: shinninKids }] });

// ════════ 4. 委員長用：委員長挨拶・要望書 記入シート ════════
const lines = (n) => Array.from({ length: n }, () => [t('')]);
const iinchou = new Document({ styles, sections: [{ properties: { page }, children: [
  header('委員長挨拶・要望書提出　記入シート', '執行委員長さまへ　広報紙「和」掲載用'),
  blank(10),
  p(t('広報紙「和」の表面に、委員長挨拶と町への要望書提出の記事を掲載します。下の欄にご記入いただくか、このファイルに直接入力して返信してください。箇条書きのメモだけでも、編集係で文章に整えます。'), { indent: { firstLine: 220 } }),
  p([t('提出期限：'), DEADLINE({ size: 22 })], { before: 60, after: 140 }),
  p(t('１．委員長挨拶（200〜250字）', { bold: true, size: 24, color: '4B2E1A' }), { after: 60 }),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2000, W - 2000],
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: [
      kinyu('お名前', [[t('執行委員長　')]], 560),
      kinyu('挨拶文', [[t('（例）職員旅行の感想、新しい仲間への歓迎、組合活動への思い、今後の抱負など', { size: 18, color: '666666' })]], 3300, 2000, true),
    ] }),
  blank(14),
  p(t('２．町への要望書の提出', { bold: true, size: 24, color: '4B2E1A' }), { after: 60 }),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2000, W - 2000],
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: [
      kinyu('提出日', [[t('令和　　年　　月　　日（　）')]], 560),
      kinyu('提出先', [[t('（例）○○町長')]], 560),
      kinyu('出席者', [[t('（例）委員長、副委員長、書記長')]], 560),
      kinyu('主な要望', [[t('（箇条書きでOK。要望書の写しを添付していただければ記入不要です）', { size: 18, color: '666666' })]], 1500, 2000, true),
      kinyu('町の回答', [[t('（町長からのひとことや回答の要点）', { size: 18, color: '666666' })]], 1200, 2000, true),
    ] }),
  footer('広報紙「和」編集係'),
] }] });

// ════════ 5. 各団体用：団体活動報告 記入シート ════════
const dantai = new Document({ styles, sections: [{ properties: { page }, children: [
  header('団体活動報告　記入シート', '青麦会・野球部・サッカー部の皆さまへ　広報紙「和」掲載用'),
  blank(10),
  p(t('広報紙「和」の裏面で、各団体の活動を紹介します。下の欄にご記入のうえ、活動写真を1〜3枚添えて返信してください。メモ程度でも、編集係で文章に整えます。'), { indent: { firstLine: 220 } }),
  p([t('提出期限：'), DEADLINE({ size: 22 })], { before: 60, after: 140 }),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2000, W - 2000],
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: [
      kinyu('団体名', [[t(`${box} 青麦会　　${box} 野球部　　${box} サッカー部`)]], 560),
      kinyu('記入者', [[t('')]], 560),
      kinyu('活動日', [[t('令和　　年　　月　　日（　）　〜　　月　　日')]], 560),
      kinyu('活動名・大会名', [[t('')]], 700),
      kinyu('活動内容・結果', [[t('（例）○○大会に出場し、2勝1敗で準優勝。○○さんが2得点の活躍', { size: 18, color: '666666' })]], 2600, 2000, true),
      kinyu('ひとこと', [[t('（メンバーからのひとこと、部員募集のお知らせなど）', { size: 18, color: '666666' })]], 1200, 2000, true),
      kinyu('写真', [[t(`${box} 写真を添付します（1〜3枚・横向きがおすすめ）　　${box} 写真なし`, { size: 20 })]], 640),
    ] }),
  blank(10),
  p(t('※記入内容は60〜90字程度にまとめて掲載します。写真に写っている方の掲載について、了承をお取りください。', { size: 18, color: '555555' }), { after: 0 }),
  footer('広報紙「和」編集係'),
] }] });

// ════════ 6. 裏面用：依頼文＋回答シート（新任職員／各団体） ════════
// 1ページ目＝依頼文（そのまま印刷・メール添付できる文書）、2ページ目＝回答シート
function irai(to, subject, body, kiRows) {
  return [
    p(t('令和　　年　　月　　日', { hl: 'yellow' }), { align: AlignmentType.RIGHT, after: 0 }),
    p(t(to, { size: 24 }), { before: 120, after: 0 }),
    p(t('東庄町職員組合　文化委員会', { size: 22 }), { align: AlignmentType.RIGHT, before: 120, after: 0 }),
    p(t('（広報紙「和」編集担当）', { size: 20 }), { align: AlignmentType.RIGHT, after: 240 }),
    new Paragraph({ children: [t(subject, { size: 30, bold: true })], alignment: AlignmentType.CENTER, spacing: { before: 120, after: 280 },
      border: { bottom: { style: BorderStyle.SINGLE, size: 8, color: '4B2E1A', space: 4 } } }),
    ...body.map((x) => p(t(x), { indent: { firstLine: 220 }, after: 120, line: 400 })),
    p(t('記', { size: 24, bold: true }), { align: AlignmentType.CENTER, before: 200, after: 160 }),
    koumoku(kiRows.map(([a, b]) => [a, b.map((x) => (Array.isArray(x) ? x : [t(x)]))])),
    p(t('以上', { size: 22 }), { align: AlignmentType.RIGHT, before: 200, after: 0 }),
  ];
}
const pb = () => new Paragraph({ children: [new PageBreak()] });
const sec = (children) => ({ properties: { page }, children });

// 新任職員用
const iraiShinnin = new Document({ styles, sections: [
  sec([
    header('広報紙「和」掲載のお願い', '新任職員の皆さまへ'),
    blank(10),
    ...irai('新任職員各位',
      '広報紙「和」新任職員紹介への原稿ご提供のお願い',
      [
        'このたびは東庄町役場へのご入庁、誠におめでとうございます。職員組合を代表して、心より歓迎申し上げます。',
        '職員組合では、組合員向けの広報紙「和」を発行しております。次号では、新しく仲間に加わった皆さまを紹介するコーナーを設けることとなりました。',
        'つきましては、お忙しいところ恐縮ですが、別紙の回答シートにご記入のうえ、ご提出くださいますようお願いいたします。メモ程度でも、編集担当で文章を整えますのでお気軽にご協力ください。',
      ],
      [
        ['ご記入内容', ['氏名（ふりがな）、配属先、生年月日', '8つの質問から3つ選んで回答、自己紹介（100〜150字）']],
        ['顔写真', ['編集担当が撮影します（撮影日程は後日調整のうえご連絡します）']],
        ['提出期限', [[DEADLINE({ size: 22 })]]],
        ['提出方法', ['回答シートを紙またはデータで提出', [t('提出先：　　　　　　　　　　　　', { hl: 'yellow' })]]],
        ['掲載について', ['生年月日は、掲載する範囲をお選びいただけます', '掲載前に内容のご確認も可能です']],
      ]),
  ]),
  { properties: { page }, children: shinninKids },
] });

function dantaiKids(name, hint) {
  return [
    header('団体活動報告　回答シート', `${name}の皆さまへ　広報紙「和」掲載用`),
    blank(10),
    p([t('提出期限：'), DEADLINE({ size: 22 }), t('　　提出先：'), t('　　　　　　　　　　', { hl: 'yellow' })], { after: 160 }),
    new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2000, W - 2000],
      borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
      rows: [
        kinyu('団体名', [[t(name, { bold: true, size: 24 })]], 600),
        kinyu('記入者', [[t('')]], 600),
        kinyu('活動日', [[t('令和　　年　　月　　日（　）　〜　　月　　日')]], 600),
        kinyu('活動名・大会名', [[t('')]], 760),
        kinyu('活動内容・結果', [[t(`（例）${hint}　※活動内容とひとことを合わせて60字程度`, { size: 18, color: '666666' })]], 3000, 2000, true),
        kinyu('ひとこと', [[t('（メンバーからのひとこと、新メンバー募集のお知らせなど）', { size: 18, color: '666666' })]], 1400, 2000, true),
        kinyu('写真', [[t(`${box} 活動写真を添付します（1〜3枚・横向きがおすすめ）　${box} 写真なし`, { size: 20 })]], 640),
      ] }),
    blank(10),
    kakomi([
      p(t('掲載について', { bold: true, color: '4B2E1A', size: 22 }), { after: 60 }),
      p(t('ご記入内容は、紙面に合わせて60字程度に整えて掲載します。写真に写っている方には、掲載のご了承をお取りください。'), { after: 0 }),
    ]),
    footer('職員組合　文化委員会'),
  ];
}
const DANTAI = [
  ['青麦会', '○月に○○を開催し、会員○名が参加。○○を楽しみました'],
  ['野球部', '○○大会に出場し、1回戦は○対○で勝利。○○さんのホームランで盛り上がりました'],
  ['サッカー部', '○○大会に出場し、○勝○敗。チーム一丸となって最後まで走り抜きました'],
];
const iraiDantai = DANTAI.map(([name, hint]) => [name, new Document({ styles, sections: [
  sec([
    header('広報紙「和」掲載のお願い', `${name}代表者さまへ`),
    blank(10),
    ...irai(`${name}　代表者　様`,
      '広報紙「和」団体活動報告への原稿ご提供のお願い',
      [
        '日頃より職員組合の活動にご理解とご協力をいただき、誠にありがとうございます。',
        `職員組合では、組合員向けの広報紙「和」を発行しております。次号の裏面では、各団体の活動を紹介する「団体活動報告」を掲載いたします。つきましては、${name}の最近の活動についてご紹介させていただきたく、原稿のご提供をお願い申し上げます。`,
        'お忙しいところ恐縮ですが、別紙の回答シートにご記入のうえ、活動写真とあわせてご提出くださいますようお願いいたします。箇条書きやメモ程度でも、編集担当で文章を整えます。',
      ],
      [
        ['ご記入内容', ['活動日、活動名・大会名、活動内容・結果、ひとこと']],
        ['写真', ['活動の様子がわかる写真1〜3枚（横向きがおすすめ）']],
        ['掲載の分量', ['60〜90字程度（紙面に合わせて編集担当が調整します）']],
        ['提出期限', [[DEADLINE({ size: 22 })]]],
        ['提出方法', ['回答シートを紙またはデータで提出、写真はデータで送付', [t('提出先：　　　　　　　　　　　　', { hl: 'yellow' })]]],
      ]),
  ]),
  sec(dantaiKids(name, hint)),
] })]);

// ════════ 7. 委員長用：委員長挨拶（500〜600字）＋要望書 回答シート ════════
const genkouYoushi = (rows) => new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [W],
  borders: { top: line(6), bottom: line(6), left: line(6), right: line(6), insideHorizontal: line(2, 'BBBBBB', BorderStyle.DOTTED), insideVertical: none },
  rows: Array.from({ length: rows }, () => new TableRow({ height: { value: 520, rule: HeightRule.EXACT }, children: [new TableCell({ width: { size: W, type: WidthType.DXA }, children: [p(t(''), { after: 0 })] })] })) });
const iinchouKids = [
  header('委員長挨拶　回答シート', '執行委員長さまへ　広報紙「和」掲載用'),
  blank(8),
  p([t('提出期限：'), DEADLINE({ size: 22 }), t('　　提出先：'), t('　　　　　　　　　　', { hl: 'yellow' })], { after: 100 }),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2000, W - 2000],
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: [kinyu('お名前', [[t('執行委員長　')]], 560)] }),
  blank(8),
  p([t('１．委員長挨拶', { bold: true, size: 24, color: '4B2E1A' }), t('　（500〜600字程度）', { size: 20, color: '555555' })], { after: 40 }),
  p(t('例：職員旅行の感想、新しく加わった五名の仲間への歓迎、組合活動への思い、今後の抱負など。データ（Word等）での提出も歓迎です。', { size: 18, color: '666666' }), { after: 80 }),
  genkouYoushi(18),
  footer('職員組合　文化委員会'),
];
const youbouKids = [
  header('町への要望書提出　回答シート', '執行委員長さまへ　広報紙「和」掲載用'),
  blank(8),
  p(t('委員長挨拶と同じ枠の中に、要望書提出の記事（150字程度）を掲載します。箇条書きで結構です。要望書の写しを添付いただければ「主な要望」の記入は不要です。', { size: 20 }), { after: 120 }),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2000, W - 2000],
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: [
      kinyu('提出日', [[t('令和　　年　　月　　日（　）')]], 560),
      kinyu('提出先', [[t('（例）○○町長')]], 560),
      kinyu('出席者', [[t('（例）委員長、副委員長、書記長')]], 560),
      kinyu('主な要望', [[t('（箇条書きでOK）', { size: 18, color: '666666' })]], 3200, 2000, true),
      kinyu('町の回答', [[t('（町長からのひとことや回答の要点）', { size: 18, color: '666666' })]], 2000, 2000, true),
    ] }),
  footer('職員組合　文化委員会'),
];

(async () => {
  fs.writeFileSync(path.join(OUT, '機関誌「和」原稿募集のお知らせ.docx'), await Packer.toBuffer(genkou));
  fs.writeFileSync(path.join(OUT, '書籍・DVD購入希望のお知らせ（申込書・取りまとめ表付き）.docx'), await Packer.toBuffer(dvd));
  fs.writeFileSync(path.join(OUT, '新任職員紹介　記入シート.docx'), await Packer.toBuffer(shinnin));
  fs.writeFileSync(path.join(OUT, '委員長挨拶・要望書提出　記入シート.docx'), await Packer.toBuffer(iinchou));
  fs.writeFileSync(path.join(OUT, '団体活動報告　記入シート.docx'), await Packer.toBuffer(dantai));
  fs.writeFileSync(path.join(OUT, '【依頼文＋回答シート】新任職員紹介.docx'), await Packer.toBuffer(iraiShinnin));
  for (const [name, doc] of iraiDantai) fs.writeFileSync(path.join(OUT, `【依頼文＋回答シート】団体活動報告_${name}.docx`), await Packer.toBuffer(doc));
  // 回答シートのみ（依頼文はチャットで送る運用）
  fs.writeFileSync(path.join(OUT, '【回答シート】委員長挨拶・要望書.docx'), await Packer.toBuffer(new Document({ styles, sections: [sec(iinchouKids), sec(youbouKids)] })));
  fs.writeFileSync(path.join(OUT, '【回答シート】新任職員紹介.docx'), await Packer.toBuffer(new Document({ styles, sections: [sec(shinninKids)] })));
  for (const [name, hint] of DANTAI) fs.writeFileSync(path.join(OUT, `【回答シート】団体活動報告_${name}.docx`), await Packer.toBuffer(new Document({ styles, sections: [sec(dantaiKids(name, hint))] })));
  console.log('done');
})();
