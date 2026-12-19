// Собирает офлайн-копию приложения в www/: берёт сайт MASSA из ../massa-repo (или скачивает) и добавляет нативный мост.
const fs=require('fs'),path=require('path');
const src=process.env.MASSA_SITE||path.join(__dirname,'..','..','massa-repo');
const out=path.join(__dirname,'..','www');fs.mkdirSync(out,{recursive:true});
for(const f of ['index.html','manifest.json','icon-180.png','icon-192.png','icon-512.png','icon-maskable.png','promo.mp4','promo.jpg','privacy.html','terms.html','support.html']){
  const p=path.join(src,f);if(fs.existsSync(p))fs.copyFileSync(p,path.join(out,f))}
let html=fs.readFileSync(path.join(out,'index.html'),'utf8');
const bridge=fs.readFileSync(path.join(__dirname,'native-bridge.js'),'utf8');
if(!html.includes('/*MASSA_NATIVE*/'))html=html.replace('<head>','<head><script>/*MASSA_NATIVE*/'+bridge+'</script>');
fs.writeFileSync(path.join(out,'index.html'),html);
console.log('www ready from',src);
