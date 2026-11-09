#!/usr/bin/env node
// 写真枠（data-slot付きの div.ph）を画像に差し替える
// 使い方: node fill-photos.js 紙面.html 対応表.json 出力.html
// 対応表.json の例: { "top": "img/syugo.jpg", "enkai": "img/kanpai.jpg", "nc1": "img/tanaka.jpg" }
// 画像パスは出力HTMLから見た相対パス。対応表にない枠はそのまま（見本の枠）残る。
const fs = require('fs');
const [src, mapFile, out] = process.argv.slice(2);
if (!src || !mapFile || !out) { console.error('使い方: node fill-photos.js 紙面.html 対応表.json 出力.html'); process.exit(1); }
let html = fs.readFileSync(src, 'utf8');
const map = JSON.parse(fs.readFileSync(mapFile, 'utf8'));
const used = [];
html = html.replace(/<div class="ph"([^>]*?)data-slot="([^"]+)"([^>]*)><\/div>/g, (m, a, slot, b) => {
  if (!map[slot]) return m;
  used.push(slot);
  const attrs = (a + b).replace(/\s*data-label="[^"]*"/, '');
  return `<img class="ph"${attrs} data-slot="${slot}" src="${map[slot]}" alt="">`;
});
fs.writeFileSync(out, html);
const missing = Object.keys(map).filter((k) => !used.includes(k));
console.log(`差し替え: ${used.length}枠 (${used.join(', ')})`);
if (missing.length) console.log(`⚠ 紙面に見つからない枠名: ${missing.join(', ')}`);
const left = [...html.matchAll(/<div class="ph"[^>]*data-slot="([^"]+)"/g)].map((x) => x[1]);
if (left.length) console.log(`未差し替えの枠: ${left.join(', ')}`);
