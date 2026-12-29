// Builds dist/dslb-explorer-standalone.html: one file with everything inlined, so it also works offline
// or from a downloaded copy. Run from the Interactive folder: node tools/build-standalone.js
const fs=require('fs'),path=require('path'); const root=path.join(__dirname,'..'); const rd=(p)=>fs.readFileSync(path.join(root,p),'utf8');
let html=rd('index.html');
html=html.replace('<link rel="stylesheet" href="css/style.css">',()=>'<style>'+rd('css/style.css')+'</style>');
const b64=fs.readFileSync(path.join(root,'data/model.xlsx')).toString('base64');
const scripts=['vendor/hyperformula.full.min.js','vendor/xlsx.full.min.js','vendor/chart.umd.min.js','js/model.js','js/app.js'];
html=html.replace(/<script src="[^"]+"><\/script>\s*/g,'');
const inline='<script>window.EMBEDDED_MODEL_B64="'+b64+'";</script>\n'+scripts.map(s=>{const code=rd(s).replace(/<\/script>/g,'<\\/script>');return '<script>'+(s.startsWith('vendor/')?'(function(module,exports,define,require){'+code+'\n}).call(window);':code)+'</script>';}).join('\n');
html=html.replace('</body>',()=>inline+'\n</body>');
fs.writeFileSync(path.join(root,'dist/dslb-explorer-standalone.html'),html); console.log('written',(html.length/1e6).toFixed(2),'MB');
