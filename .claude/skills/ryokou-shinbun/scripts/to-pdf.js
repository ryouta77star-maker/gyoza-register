#!/usr/bin/env node
// 新聞HTMLを印刷用PDFと確認用PNGに変換する
// 使い方: node to-pdf.js 紙面.html [出力.pdf]
// 用紙サイズはHTMLの @page { size: ... } に従う。PNGは同じ名前で出力（1ページ目）。
const path = require('path');
const fs = require('fs');

let chromium;
try { ({ chromium } = require('playwright')); }
catch { console.error('playwright が見つかりません。npm i playwright を実行してください。'); process.exit(1); }

(async () => {
  const src = process.argv[2];
  if (!src || !fs.existsSync(src)) { console.error('使い方: node to-pdf.js 紙面.html [出力.pdf]'); process.exit(1); }
  const pdf = process.argv[3] || src.replace(/\.html?$/i, '') + '.pdf';
  const png = pdf.replace(/\.pdf$/i, '') + '.png';

  const browser = await chromium.launch();
  const page = await browser.newPage({ deviceScaleFactor: 1 });
  await page.goto('file://' + path.resolve(src), { waitUntil: 'networkidle', timeout: 30000 }).catch(() => {});
  await page.evaluate(() => document.fonts && document.fonts.ready);

  // はみ出しチェック: 紙面(.page)の中身が高さを超えていないか
  const overflow = await page.evaluate(() => [...document.querySelectorAll('.page')].map((p, i) => {
    const boxes = [p, ...p.querySelectorAll('.grid, .shimen, .hon, .row, .cards, .ad, .tate, .minis')];
    const over = Math.max(...boxes.map(b => Math.max(b.scrollHeight - b.clientHeight, b.scrollWidth - b.clientWidth)));
    return over > 2 ? `${i + 1}ページ目が約${Math.round(over / 3.78)}mm はみ出しています` : null;
  }).filter(Boolean));

  await page.pdf({ path: pdf, preferCSSPageSize: true, printBackground: true });
  const el = await page.$('.page');
  if (el) await el.screenshot({ path: png });
  await browser.close();

  console.log('PDF:', pdf);
  console.log('PNG:', png);
  if (overflow.length) { console.log('⚠ ' + overflow.join('\n⚠ ')); process.exitCode = 2; }
  else console.log('✓ はみ出しなし');
})();
