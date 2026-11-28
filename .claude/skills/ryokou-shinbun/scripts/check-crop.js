// 写真の切れ具合を調べる: 各写真枠の大きさ・枠の縦横比・写真の縦横比・切れる割合を表示
// 使い方: NP=$(npm root -g) node check-crop.js 紙面.html   （紙面と同じフォルダで実行）
const {chromium}=require(process.env.NP+'/playwright');
(async()=>{const b=await chromium.launch();const p=await b.newPage();await p.goto('file://'+process.cwd()+'/'+(process.argv[2]||'kouhoushi-wa.html'),{waitUntil:'networkidle'});await p.evaluate(()=>document.fonts.ready);
const r=await p.evaluate(()=>[...document.querySelectorAll('img.ph,div.ph[data-slot]')].map(e=>{const b=e.getBoundingClientRect();const mm=x=>Math.round(x/3.78);
 const box=b.width/b.height; const img=e.naturalWidth?e.naturalWidth/e.naturalHeight:null;
 let lost=null; if(img){ lost = img>box ? 'yoko '+Math.round((1-box/img)*100)+'%' : 'tate '+Math.round((1-img/box)*100)+'%'; }
 return [e.dataset.slot, mm(b.width)+'x'+mm(b.height)+'mm', box.toFixed(2), img?img.toFixed(2):'-', lost||''];}));
r.forEach(x=>console.log(x.join('\t')));await b.close()})();
