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
const shinnin = new Document({ styles, sections: [{ properties: { page }, children: [
  header('新任職員紹介　記入シート', '新任職員の皆さまへ　広報紙「和」掲載用'),
  blank(12),
  p(t('ようこそ！ 職員組合の広報紙「和」で、新しく加わった皆さんを紹介させてください。下の欄にご記入のうえ、顔写真と一緒にご提出をお願いします。'), { indent: { firstLine: 220 } }),
  p([t('提出期限：'), DEADLINE({ size: 22 }), t('　　提出先：'), t('　　　　　　　　　　', { hl: 'yellow' })], { before: 60, after: 160 }),
  new Table({ width: { size: W, type: WidthType.DXA }, columnWidths: [2000, W - 2000],
    borders: { ...allBorders(line(6)), insideHorizontal: line(4, '999999'), insideVertical: line(4, '999999') },
    rows: [
      kinyu('ふりがな', [[t('')]], 480),
      kinyu('氏名', [[t('')]], 760),
      kinyu('生年月日', [[t('昭和・平成・令和　　　年　　　月　　　日')],
        [t(`掲載の範囲：　${box} すべて載せてよい　　${box} 月日のみ　　${box} 載せない`, { size: 19, color: '444444' })]], 900),
      kinyu('趣味', [[t('')]], 760),
      kinyu('自己紹介文', [[t('（150〜250字程度。配属先、出身、学生時代のこと、休日の過ごし方、意気込みなど自由に）', { size: 18, color: '666666' })],
      ], 4300, 2000, true),
      kinyu('顔写真', [[t(`${box} データで送る（スマホ写真でOK・胸から上・縦向き）　${box} 撮影してほしい`, { size: 20 })]], 640),
    ] }),
  blank(10),
  kakomi([
    p(t('掲載について', { bold: true, color: '4B2E1A', size: 22 }), { after: 60 }),
    p(t('ご記入いただいた内容と写真は、広報紙「和」に掲載し、組合員に配布します。掲載前に内容を確認していただくこともできます。'), { after: 120 }),
    p([t(`${box} 上記の内容と写真を広報紙「和」に掲載することに同意します。`, { bold: true })], { after: 120 }),
    p(t('署名：　　　　　　　　　　　　　　'), { align: AlignmentType.RIGHT, after: 0 }),
  ]),
  footer('職員組合　文化委員会'),
] }] });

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

(async () => {
  fs.writeFileSync(path.join(OUT, '機関誌「和」原稿募集のお知らせ.docx'), await Packer.toBuffer(genkou));
  fs.writeFileSync(path.join(OUT, '書籍・DVD購入希望のお知らせ（申込書・取りまとめ表付き）.docx'), await Packer.toBuffer(dvd));
  fs.writeFileSync(path.join(OUT, '新任職員紹介　記入シート.docx'), await Packer.toBuffer(shinnin));
  fs.writeFileSync(path.join(OUT, '委員長挨拶・要望書提出　記入シート.docx'), await Packer.toBuffer(iinchou));
  fs.writeFileSync(path.join(OUT, '団体活動報告　記入シート.docx'), await Packer.toBuffer(dantai));
  console.log('done');
})();
