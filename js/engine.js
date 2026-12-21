/* Commission engine: parses the monthly workbook and applies the plan. Works in browser and Node. */
(function(g){
const DEF={plans:{'Plan 1':{acts:[110,85,70],acc:[5000,3750,2500]},'Plan 2':{acts:[90,70,50],acc:[4000,3000,2000]}},rate:[8,6,4],pct:[.2,.15,.1],base:3,air:3,stores:{},exempt:[],withhold:[],hidden:[]};
const N=s=>String(s==null?'':s).trim().replace(/\s+/g,' ').toUpperCase();
const nice=s=>String(s).trim().toLowerCase().replace(/\b\w/g,c=>c.toUpperCase());
const num=v=>typeof v=='number'?v:parseFloat(v)||0;
const rows=(X,ws)=>X.utils.sheet_to_json(ws,{header:1,raw:true,defval:null});
function parse(X,wb){
 const nm=wb.SheetNames.find(n=>/monthly plan/i.test(n))||wb.SheetNames[0];
 const a=rows(X,wb.Sheets[nm]), hi=a.findIndex(r=>r.includes('Store Code'));
 if(hi<0)throw new Error('No "Store Code" header row found');
 const h=a[hi].map(c=>String(c||'').toLowerCase()), ix=re=>h.findIndex(c=>re.test(c));
 const c={code:ix(/^store code/),store:ix(/^store name/),emp:ix(/^employee/),acts:ix(/^activations count as per/),sec:ix(/^activations \(2nd/),canc:ix(/^cancel/),qual:ix(/fee collected.*2nd/),acc:ix(/^accessory sales/),air:ix(/^airpods sales/),tot:ix(/^total commission/)};
 let label='';for(const r of a.slice(0,hi))for(const v of r)if(!label&&typeof v=='string'&&/^[A-Za-z]+-\d{4}$/.test(v.trim()))label=v.trim();
 const out=a.slice(hi+1).filter(r=>r[c.code]&&r[c.emp]).map(r=>({code:r[c.code],store:String(r[c.store]).trim(),emp:String(r[c.emp]).trim(),acts:num(r[c.acts]),sec:num(r[c.sec]),canc:num(r[c.canc]),qual:num(r[c.qual]),acc:num(r[c.acc]),air:num(r[c.air]),sheet:num(r[c.tot])}));
 const cfg={stores:{},exempt:[]}, pn=wb.SheetNames.find(n=>/exemption/i.test(n));
 if(pn){const b=rows(X,wb.Sheets[pn]),sh=b.findIndex(r=>r.includes('Store code'));
  if(sh>=0){const ec=b[sh].findIndex(v=>/employees list/i.test(v||''));
   b.slice(sh+1).forEach(r=>{if(typeof r[0]=='number')cfg.stores[String(r[1]).trim()]={plan:r[3],exempt:r[4]==='Yes'};if(ec>=0&&r[ec])cfg.exempt.push(String(r[ec]).trim())})}}
 return {label:label||'Month',rows:out,cfg}}
const tier=(v,t)=>t.findIndex(x=>v>=x);
const sum=(a,k)=>a.reduce((s,x)=>s+(x[k]||0),0);
const K=['acts','canc','sec','first','net','q','nq','acc','air','tierPay','basePay','accPay','airPay','gross','paid','sheet'];
function compute(data,cfg){
 const ex=new Set([...cfg.exempt,...(cfg.withhold||[])].map(N)),S={};
 data.forEach(r=>{const s=S[r.store]=S[r.store]||{store:r.store,code:r.code,acts:0,accS:0,lines:[]};s.acts+=r.acts;s.accS+=r.acc;s.lines.push(r)});
 const stores=Object.values(S).map(s=>{
  const c=cfg.stores[s.store]||{plan:'Plan 2',exempt:false},p=cfg.plans[c.plan]||cfg.plans['Plan 2'];
  const na=tier(s.acts,p.acts),nc=tier(s.accS,p.acc);let ta=na,tc=nc;
  if(c.exempt){ta=na<0?2:na;tc=nc<0?2:nc}   // exempt (new) stores are guaranteed at least Tier-3 rates
  Object.assign(s,{plan:c.plan,exempt:!!c.exempt,na,nc,ta,tc,goalA:p.acts,goalC:p.acc,
   nextA:na===0?null:p.acts[na<0?2:na-1]-s.acts,nextAT:na<0?2:na-1,nextC:nc===0?null:p.acc[nc<0?2:nc-1]-s.accS,nextCT:nc<0?2:nc-1});
  s.lines=s.lines.map(r=>{const net=r.acts-r.canc,nq=net-r.qual,
   tierPay=ta>=0?r.qual*cfg.rate[ta]:0,basePay=ta>=0?nq*cfg.base:0,accPay=tc>=0?r.acc*cfg.pct[tc]:0,airPay=r.air*cfg.air,
   isEx=ex.has(N(r.emp)),gross=tierPay+basePay+accPay+airPay;
   return {...r,net,first:net-r.sec,ta,tc,q:r.qual,nq,tierPay,basePay,accPay,airPay,gross,exEmp:isEx,paid:isEx?0:gross}});
  K.forEach(k=>{if(k!='acc')s[k]=sum(s.lines,k)});s.acc=s.accS;s.unpaid=s.gross-s.paid;return s});
 return {stores,emps:buildEmps(stores),lines:stores.flatMap(s=>s.lines.map(l=>({...l,storeName:s.store})))}}
function maskRes(res,hidden){const h=new Set((hidden||[]).map(N));if(!h.size||!res)return res;
 // hidden employees are removed from every list; store aggregates (s.paid, s.acc ...) were computed earlier and still include them
 (res.stores||[]).forEach(s=>{s.lines=s.lines.filter(l=>!h.has(N(l.emp)))});
 res.emps=(res.emps||[]).filter(e=>!h.has(N(e.name)));
 res.lines=(res.lines||[]).filter(l=>!h.has(N(l.emp)));return res}
function buildEmps(stores){const E={};
 stores.forEach(s=>s.lines.forEach(l=>{const k=N(l.emp),e=E[k]=E[k]||{name:nice(l.emp),stores:[],exEmp:l.exEmp,lines:[]};if(!e.stores.includes(s.store))e.stores.push(s.store);e.lines.push({...l,storeName:s.store})}));
 return Object.values(E).map(e=>{K.forEach(k=>e[k]=sum(e.lines,k));e.nStores=e.stores.length;e.unpaid=e.gross-e.paid;e.ta=[...new Set(e.lines.map(l=>l.ta))];e.tc=[...new Set(e.lines.map(l=>l.tc))];return e})}
const api={DEF,parse,compute,buildEmps,maskRes,N,K};
if(typeof module!='undefined')module.exports=api;else g.BW=api;
})(this);
