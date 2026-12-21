const fs=require('fs');
let html=fs.readFileSync('index.html','utf8');
const esc=s=>s.replace(/<\/script/gi,'<\\/script');
const j1=fs.readFileSync('xlsx.full.min.js','utf8');
const j2=fs.readFileSync('core.js','utf8');
html=html.replace('<script src="./xlsx.full.min.js"></script>',()=>'<script>\n'+esc(j1)+'\n</script>');
html=html.replace('<script src="./core.js"></script>',()=>'<script>\n'+esc(j2)+'\n</script>');
fs.writeFileSync('商品上下架生成器.html',html);
console.log('single file bytes',Buffer.byteLength(html),'has src refs?',/src="\.\/(xlsx|core)/.test(html));
