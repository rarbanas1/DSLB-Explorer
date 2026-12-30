// Test: the revised grid (v9) in the workbook must reproduce (a) an independent build of the grid and (b) its own saved values.
const path=require('path'),fs=require('fs');
const XLSX=require('xlsx'); const {HyperFormula}=require('hyperformula'); const {Model}=require('../js/model.js');
const file=path.join(__dirname,'../data/model.xlsx');
const m=new Model(HyperFormula,XLSX).load(fs.readFileSync(file));
const ref=JSON.parse(fs.readFileSync(path.join(__dirname,'v9_reference.json'))).charged;
const codes=['GR','IE','IT','PT','ES','CY','DE','BE','FR','NL'];
// (a) independent build: grid 9, upper credit slope 2
m.setParams({grid:9,cSlopeOut:2}); let n=0,bad=0;
for(const c of codes){for(const r of m.country(c).rows){const k=c+'|'+r.year; if(!(k in ref))continue; n++; if(Math.abs(ref[k]-r.chargedBps)>1e-6){bad++; if(bad<8)console.log('mismatch',k,ref[k],r.chargedBps);}}}
console.log({independentChecks:n,mismatches:bad});
// (b) saved values of the workbook sheet 'DSLB v9' at default settings (slope 4), read from the file's cached results
const cached=XLSX.utils.sheet_to_json(XLSX.read(fs.readFileSync(file),{type:'buffer'}).Sheets['DSLB v9'],{header:1,range:3}); let n2=0,bad2=0;
m.resetParams(); m.setParams({grid:9});
const by={}; for(const c of codes) by[c]=m.country(c);
for(const row of cached.slice(1)){ if(typeof row[1]!=='number'||row[1]<1999||row[1]>2013) continue; const r=by[row[0]].rows.find(x=>x.year===row[1]); n2++; if(Math.abs(r.chargedBps-row[11])>1e-6){bad2++; if(bad2<8)console.log('saved mismatch',row[0],row[1],row[11],r.chargedBps);} }
console.log({savedChecks:n2,mismatches:bad2});
// v8 default must be unchanged after toggling back
m.resetParams(); const g=m.country('GR').rows.find(x=>x.year===2007); console.log('v8 GR 2007',g.chargedBps.toFixed(1)); 
m.setParams({grid:9}); const g9=m.country('GR').rows.find(x=>x.year===2007), i9=m.country('IE').rows.find(x=>x.year===2007), t9=m.country('IT').rows.find(x=>x.year===2007);
console.log('v9 2007 charged: GR',g9.chargedBps.toFixed(1),'IE',i9.chargedBps.toFixed(1),'IT',t9.chargedBps.toFixed(1));
