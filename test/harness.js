// Test: the engine must reproduce every saved run of the workbook (Cap Sweep Data) and the Window Check sheet.
const path=require('path'); const fs=require('fs');
const XLSX=require('xlsx'); const {HyperFormula}=require('hyperformula');
const {Model}=require('../js/model.js');
const file=path.join(__dirname,'../data/model.xlsx');
const m=new Model(HyperFormula,XLSX).load(fs.readFileSync(file));
const ref=XLSX.read(fs.readFileSync(file),{type:'buffer'}); // cached values
const sheet=XLSX.utils.sheet_to_json(ref.Sheets['Cap Sweep Data'],{header:1,range:2});
const hdr=sheet[0]; const rows=sheet.slice(1).filter(r=>r[0]);
const base=m.defaults; let n=0,bad=0,t0=Date.now(); const worst=[];
const groups={}; for(const r of rows){const k=[r[0],r[1],r[2],r[3]].join('|'); (groups[k]=groups[k]||[]).push(r);}
m.setView({window:4});
for(const k in groups){
  const [sweep,scale,cc,sc]=k.split('|'); const s=Number(scale);
  m.setParams({fLoBps:base.fLoBps*s,fHiBps:base.fHiBps*s,eLoBps:base.eLoBps*s,eHiBps:base.eHiBps*s,cLoBps:base.cLoBps*s,cHiBps:base.cHiBps*s,costCap:Number(cc),stepCap:Number(sc)});
  for(const r of groups[k]){
    const c=m.country(r[4]); const y=(yr)=>c.rows.find(x=>x.year===yr);
    const peak=(a,b)=>Math.max(...c.rows.filter(x=>x.year>=a&&x.year<=b&&x.windowShare!=null).map(x=>x.windowShare));
    const cum=(f)=>c.rows.filter(x=>x.year<=2007).reduce((t,x)=>t+(x[f]||0),0);
    const checks=[['charge2007',r[5],y(2007).chargedBps],['cost2007',r[6],y(2007).costPctRev],['share2007',r[7],y(2007).annualShare],['avg2004_07',r[8],y(2007).windowShare],['peak02_07',r[9],peak(2002,2007)],['peak02_13',r[10],peak(2002,2013)],['cum99_07',r[13],cum('costPctRev')],['cumNoRF',r[14],cum('costNoRewardFreezePctRev')]];
    for(const [nm,a,b] of checks){n++; if(Math.abs(a-b)>1e-7*Math.max(1,Math.abs(a))){bad++; if(worst.length<10)worst.push([k,r[4],nm,a,b]);}}
  }
}
console.log({checks:n,mismatches:bad,seconds:(Date.now()-t0)/1000}); if(bad) console.log(worst);
// Window Check sheet (2-year and 4-year, default and doubled grids)
const wc=XLSX.utils.sheet_to_json(ref.Sheets['Window Check'],{header:1,range:3}); const wrows=wc.slice(1).filter(r=>r[0]);
let wn=0,wbad=0; const scen={'Grid x1, cost cap 5%, step cap 300':[1,5],'Grid x2, cost cap 5%, step cap 300':[2,5],'Grid x2, cost cap 8%, step cap 300':[2,8]};
for(const name in scen){const [s,cc]=scen[name];
  m.setParams({fLoBps:base.fLoBps*s,fHiBps:base.fHiBps*s,eLoBps:base.eLoBps*s,eHiBps:base.eHiBps*s,cLoBps:base.cLoBps*s,cHiBps:base.cHiBps*s,costCap:cc,stepCap:300});
  for(const r of wrows.filter(r=>r[0]===name)){
    for(const [W,col] of [[2,2],[4,5]]){ m.setView({window:W}); const c=m.country(r[1]);
      const pre=Math.max(...c.rows.filter(x=>x.year<=2007&&x.windowShare!=null).map(x=>x.windowShare)); wn++; if(Math.abs(pre-r[col])>1e-7){wbad++; console.log('win',name,r[1],W,pre,r[col]);}
    }}}
console.log({windowChecks:wn,mismatches:wbad});
m.resetParams();
// defaults reproduce paper numbers
const gr=m.country('GR'); const g07=gr.rows.find(x=>x.year===2007); console.log('GR 2007 charged bps',g07.chargedBps.toFixed(1),'cost %rev',g07.costPctRev.toFixed(2),'share of pool',(g07.annualShare*100).toFixed(1)+'%');
