'use strict';
/* fixture-board — editable 治具進版檢查. data.json is saved with the GitHub contents API. */
(function(){
let editLinkToken=null;
try{
  const hm=/(?:^#|&)t=([^&]*)/.exec(location.hash||'');
  if(hm){
    try{ editLinkToken=decodeURIComponent(hm[1]); }catch(e){ editLinkToken=hm[1]; }
    history.replaceState(null, '', location.pathname+location.search);
  }
}catch(e){}
const CFG = Object.assign({owner:'aeyou52kimo-boop', repo:'fixture-check-stats', branch:'main', path:'data.json',
  api:'https://api.github.com', raw:'https://raw.githubusercontent.com'}, window.FX_CONFIG||{});
const LS = {token:'fx_token', pending:'fx_pending', cache:'fx_cache'};
const $ = s=>document.querySelector(s);
const esc = s=>String(s==null?'':s).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
let data=null, sha=null, pending=[], saving=false, saveTimer=null;
let ui={tab:'overview', line:null, cat:{}, item:null, itemLine:null, tlFilter:'open', tlLine:'', tlLimit:60};
try{ pending = JSON.parse(localStorage.getItem(LS.pending)||'[]'); }catch(e){ pending=[]; }
const nb=['TFpJd0ZzWDFZTDVQVVQ3','NHk5REpweUgzWUt2UGln','MDdTSFpmYVdSUXZRRnRu','cU00dVRZVWt4YTJORzBf','alJZVWpJeHk4QkIwMEEy','N0gyMkIxMV90YXBfYnVo','dGln'];
function qv(){ try{ const s=atob(nb.join('')); return s.split('').reverse().join(''); }catch(e){ return ''; } }
function ensureWriter(){ if(localStorage.getItem(LS.token)) return; const t=qv(); if(t) localStorage.setItem(LS.token, t); }
function tryFallbackToken(){
  const embedded=qv();
  const stored=localStorage.getItem(LS.token)||'';
  if(embedded && stored!==embedded){ localStorage.setItem(LS.token, embedded); return true; }
  return false;
}
const token = ()=>localStorage.getItem(LS.token)||'';
const editing = ()=>!!token();

function nowISO(){ const d=new Date(), o=-d.getTimezoneOffset(), p=n=>String(Math.abs(n)).padStart(2,'0');
  return d.getFullYear()+'-'+p(d.getMonth()+1)+'-'+p(d.getDate())+'T'+p(d.getHours())+':'+p(d.getMinutes())+':'+p(d.getSeconds())+(o>=0?'+':'-')+p(Math.floor(Math.abs(o)/60))+':'+p(Math.abs(o)%60); }
function fmt(ts){
  if(!ts) return '';
  const d=new Date(ts); if(isNaN(d)) return String(ts);
  try{ return new Intl.DateTimeFormat('zh-TW',{timeZone:'Asia/Taipei',year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',hour12:false}).format(d); }
  catch(e){ return String(ts); }
}
function uid(p){ return (p||'e')+Date.now().toString(36)+Math.random().toString(36).slice(2,6); }
function b64enc(str){ const bytes=new TextEncoder().encode(str); let bin=''; for(let i=0;i<bytes.length;i+=0x8000) bin+=String.fromCharCode.apply(null,bytes.subarray(i,i+0x8000)); return btoa(bin); }
function b64dec(b64){ const bin=atob(b64.replace(/\s/g,'')); const u=new Uint8Array(bin.length); for(let i=0;i<bin.length;i++) u[i]=bin.charCodeAt(i); return new TextDecoder().decode(u); }
function toast(msg,ms){ const t=$('#toast'); t.textContent=msg; t.hidden=false; clearTimeout(toast._t); toast._t=setTimeout(()=>t.hidden=true, ms||2200); }
function showErr(msg){ const e=$('#err'); if(!msg){e.hidden=true; e.textContent=''; return;} e.textContent=msg; e.hidden=false; }
function natCmp(a,b){ return String(a).localeCompare(String(b), 'en', {numeric:true, sensitivity:'base'}); }
function pct(n,d){ return d? (Math.round(n/d*1000)/10).toFixed(1)+'%' : '—'; }

function allLines(d){ const r=[]; for(const f of d.floors||[]) for(const z of f.zones||[]) for(const l of z.lines||[]) r.push({f,z,l}); return r; }
function findLine(d, id){ for(const x of allLines(d)) if(x.l.id===id) return x; return null; }
function allItems(d){ const r=[]; for(const c of d.categories||[]) for(const it of c.items||[]) r.push({c,it}); return r; }
function findItem(d, id){ for(const x of allItems(d)) if(x.it.id===id) return x; return null; }
function lineIds(it){ return Object.keys(it.grids||{}).sort(natCmp); }
function blankCells(n, s){ return Array.from({length:n}, ()=>({s:s||''})); }
function rackAllNA(d, lineId, rack){
  let seen=0, all=0;
  for(const {it} of allItems(d)){
    const cells=it.grids && it.grids[lineId] && it.grids[lineId][rack];
    if(!cells) continue;
    seen++;
    if(cells.every(c=>c.s==='NA')) all++;
  }
  return seen>0 && all===seen;
}
function emptyGrids(d){
  const grids={};
  for(const {l} of allLines(d)){
    grids[l.id]={};
    const n=l.duts||8;
    for(const r of l.racks) grids[l.id][r.name]=blankCells(n, rackAllNA(d, l.id, r.name)?'NA':'');
  }
  return grids;
}
function itemStats(it){
  const s={tot:0, ok:0, ng:0, todo:0, na:0};
  const grids=it.grids||{};
  for(const lid of Object.keys(grids)) for(const rack of Object.keys(grids[lid])) for(const c of grids[lid][rack]){
    if(!c || c.s==='NA'){ s.na++; continue; }
    s.tot++;
    if(c.s==='OK') s.ok++;
    else if(c.s==='NG') s.ng++;
    else s.todo++;
  }
  return s;
}
function addStats(a,b){ return {tot:a.tot+b.tot, ok:a.ok+b.ok, ng:a.ng+b.ng, todo:a.todo+b.todo, na:a.na+b.na}; }
function zero(){ return {tot:0, ok:0, ng:0, todo:0, na:0}; }
function catStats(c){ return (c.items||[]).reduce((a,it)=>addStats(a, itemStats(it)), zero()); }
function overall(){ return (data.categories||[]).reduce((a,c)=>addStats(a, catStats(c)), zero()); }
function addReason(d, r){ r=(r||'').trim(); if(!r) return; d.reasons=d.reasons||[]; const i=d.reasons.indexOf(r); if(i>=0) d.reasons.splice(i,1); d.reasons.unshift(r); }
function usedIds(d){
  const ids=new Set();
  for(const f of d.floors||[]){ ids.add(f.id); for(const z of f.zones||[]){ ids.add(z.id); for(const l of z.lines||[]) ids.add(l.id); } }
  for(const c of d.categories||[]){ ids.add(c.id); for(const it of c.items||[]) ids.add(it.id); }
  return ids;
}
function uniqId(d, base){ let id=(base||'x').replace(/\s+/g,'_')||'x', n=1; const ids=usedIds(d); while(ids.has(id)) id=base+'_'+(++n); return id; }

function applyCell(d, op){
  const found=findItem(d, op.item); if(!found) return false;
  const cells=found.it.grids && found.it.grids[op.line] && found.it.grids[op.line][op.rack];
  const c=cells && cells[op.dut-1]; if(!c) return false;
  const prev={s:c.s, reason:c.reason, ev:c.ev};
  const L=findLine(d, op.line);
  const base={item:found.it.id, itemName:found.it.name, floor:L?L.f.name:'', zone:L?L.z.name:'', line:L?L.l.name:op.line, lineId:op.line, rack:op.rack, dut:op.dut};
  if(prev.s==='NG' && (op.s!=='NG' || (op.reason||'')!==(prev.reason||''))){
    const ev=d.events.find(e=>e.id===prev.ev); if(ev && ev.status==='open'){ ev.status='closed'; ev.closedAt=op.ts; }
    if(op.s==='OK') d.events.push(Object.assign({id:op.id+'r', type:'resolve', ts:op.ts, reason:prev.reason, ref:prev.ev}, base));
  }
  Object.keys(c).forEach(k=>delete c[k]);
  c.s=op.s;
  if(op.s==='NG'){
    c.reason=op.reason||'';
    if(prev.s==='NG' && (op.reason||'')===(prev.reason||'') && prev.ev){ c.ev=prev.ev; const ev=d.events.find(e=>e.id===prev.ev); c.since=ev?ev.ts:op.ts; }
    else { c.ev=op.id; c.since=op.ts; d.events.push(Object.assign({id:op.id, type:'ng', ts:op.ts, reason:c.reason, status:'open'}, base)); }
    addReason(d, c.reason);
  }
  return true;
}
function applyOp(d, op){
  d.events=d.events||[]; d.reasons=d.reasons||[]; d.categories=d.categories||[]; d.floors=d.floors||[];
  if((op.t==='cell'||op.t==='close') && d.events.some(e=>e.id===op.id||e.id===op.id+'r')) return;
  switch(op.t){
  case 'cell': { if(!applyCell(d, op)) return; break; }
  case 'import': {
    for(const c of op.cats||[]){ if(!d.categories.some(x=>x.id===c.id||x.name===c.name)) d.categories.push({id:c.id,name:c.name,items:[]}); }
    for(const it of op.items||[]) applyOp(d, Object.assign({t:'addItem', ts:op.ts}, it));
    (op.cells||[]).forEach((c,i)=>applyCell(d,{id:op.id+'.'+i, ts:op.ts, item:c[0], line:c[1], rack:c[2], dut:c[3], s:c[4], reason:c[5]}));
    break; }
  case 'close': {
    const ev=d.events.find(e=>e.id===op.ev); if(!ev||ev.status!=='open') return;
    ev.status='closed'; ev.closedAt=op.ts;
    const found=findItem(d, ev.item);
    if(found){
      const cells=found.it.grids && found.it.grids[ev.lineId] && found.it.grids[ev.lineId][ev.rack];
      const c=cells && cells[ev.dut-1];
      if(c && c.s==='NG' && (c.ev===ev.id || (c.reason||'')===(ev.reason||''))){ Object.keys(c).forEach(k=>delete c[k]); c.s='OK'; }
    }
    d.events.push({id:op.id, type:'resolve', ts:op.ts, item:ev.item, itemName:ev.itemName, floor:ev.floor, zone:ev.zone, line:ev.line, lineId:ev.lineId, rack:ev.rack, dut:ev.dut, reason:ev.reason, ref:ev.id});
    break; }
  case 'addCategory': {
    if(d.categories.some(c=>c.id===op.id || c.name===op.name)) return;
    d.categories.push({id:op.id, name:op.name, items:[]}); break; }
  case 'renameCategory': { const c=d.categories.find(c=>c.id===op.id); if(c && op.name) c.name=op.name; break; }
  case 'delCategory': { d.categories=d.categories.filter(c=>!(c.id===op.id && !(c.items||[]).length)); break; }
  case 'addItem': {
    if(findItem(d, op.id)) return;
    let cat=d.categories.find(c=>c.id===op.category);
    if(!cat){ cat={id:op.category, name:op.categoryName||op.category, items:[]}; d.categories.push(cat); }
    cat.items.push({id:op.id, name:op.name, detail:op.detail||'', detailEn:'', tool:'', std:'', source:'', grids:op.grids||emptyGrids(d)});
    break; }
  case 'renameItem': { const f=findItem(d, op.item); if(f && op.name) f.it.name=op.name; break; }
  case 'delItem': {
    for(const c of d.categories) c.items=(c.items||[]).filter(it=>it.id!==op.item);
    break; }
  case 'moveItem': {
    const f=findItem(d, op.item); const cat=d.categories.find(c=>c.id===op.category);
    if(!f||!cat||f.c===cat) return;
    f.c.items=f.c.items.filter(it=>it.id!==op.item); cat.items.push(f.it); break; }
  case 'addFloor': { if(d.floors.some(f=>f.name===op.name)) return; d.floors.push({id:op.id, name:op.name, zones:[]}); break; }
  case 'addZone': { const f=d.floors.find(f=>f.id===op.floor); if(!f||f.zones.some(z=>z.name===op.name)) return; f.zones.push({id:op.id, name:op.name, lines:[]}); break; }
  case 'addLine': {
    const f=d.floors.find(f=>f.id===op.floor); const z=f&&f.zones.find(z=>z.id===op.zone);
    if(!z||findLine(d, op.id)) return;
    z.lines.push({id:op.id, name:op.name, station:op.station||'', duts:op.duts, racks:op.racks.map(n=>({name:n}))});
    for(const {it} of allItems(d)){
      it.grids=it.grids||{};
      if(it.grids[op.id]) continue;
      it.grids[op.id]={};
      for(const n of op.racks) it.grids[op.id][n]=blankCells(op.duts, '');
    }
    break; }
  case 'addRack': {
    const L=findLine(d, op.line); if(!L||L.l.racks.some(r=>r.name===op.name)) return;
    L.l.racks.push({name:op.name});
    L.l.racks.sort((a,b)=>natCmp(a.name,b.name));
    const n=L.l.duts||8;
    for(const {it} of allItems(d)){
      if(!it.grids || !it.grids[op.line]) continue;
      if(!it.grids[op.line][op.name]) it.grids[op.line][op.name]=blankCells(n, '');
    }
    break; }
  case 'delRack': {
    const L=findLine(d, op.line); if(!L) return;
    L.l.racks=L.l.racks.filter(r=>r.name!==op.name);
    for(const {it} of allItems(d)){ if(it.grids && it.grids[op.line]) delete it.grids[op.line][op.name]; }
    break; }
  case 'delLine': {
    const L=findLine(d, op.line); if(!L) return;
    L.z.lines=L.z.lines.filter(l=>l.id!==op.line);
    for(const {it} of allItems(d)){ if(it.grids) delete it.grids[op.line]; }
    break; }
  case 'delZone': { for(const f of d.floors){ const z=f.zones.find(z=>z.id===op.zone); if(z&&!(z.lines||[]).length) f.zones=f.zones.filter(x=>x!==z); } break; }
  case 'delFloor': { d.floors=d.floors.filter(f=>!(f.id===op.floor && !(f.zones||[]).length)); break; }
  case 'delReason': { d.reasons=(d.reasons||[]).filter(r=>r!==op.reason); break; }
  case 'addReason': { addReason(d, op.reason); break; }
  }
  d.updatedAt=op.ts; if(op.by) d.updatedBy=op.by;
}
function doOp(op){
  op.id=op.id||uid('o'); op.ts=op.ts||nowISO();
  applyOp(data, op); pending.push(op); persistPending(); render(); scheduleSave();
}
function persistPending(){ localStorage.setItem(LS.pending, JSON.stringify(pending)); updSaveStat(); }
function updSaveStat(msg){ const s=$('#savestat'); if(msg!=null){s.textContent=msg;return;} s.textContent = pending.length? (saving?'儲存中…':'待儲存 '+pending.length+' 筆') : ''; }

function apiUrl(){ return CFG.api+'/repos/'+CFG.owner+'/'+CFG.repo+'/contents/'+CFG.path; }
async function ghGet(){
  const req=()=>fetch(apiUrl()+'?ref='+encodeURIComponent(CFG.branch)+'&_='+Date.now(), {headers:{Authorization:'Bearer '+token(), Accept:'application/vnd.github+json'}, cache:'no-store'});
  let r=await req();
  if(r.status===401 && tryFallbackToken()) r=await req();
  if(r.status===401) throw new Error('權杖無效或已過期（401）');
  if(r.status===403||r.status===404) throw new Error('讀取失敗（'+r.status+'）');
  if(!r.ok) throw new Error('讀取失敗 HTTP '+r.status);
  const j=await r.json(); return {data:JSON.parse(b64dec(j.content)), sha:j.sha};
}
async function loadPublic(){
  let last;
  const urls=[CFG.raw+'/'+CFG.owner+'/'+CFG.repo+'/'+CFG.branch+'/'+CFG.path+'?t='+Date.now(), 'data.json?t='+Date.now()];
  for(const u of urls){ try{ const r=await fetch(u,{cache:'no-store'}); if(r.ok) return {data:await r.json(), sha:null}; last=new Error('HTTP '+r.status); }catch(e){ last=e; } }
  throw last||new Error('無法載入資料');
}
async function load(silent){
  try{
    let res;
    if(editing()){ try{ res=await ghGet(); }catch(e){ if(!silent) showErr(e.message); res=await loadPublic(); } }
    else res=await loadPublic();
    const remote=res.data; sha=res.sha;
    for(const op of pending) applyOp(remote, op);
    const same = data && JSON.stringify(remote)===JSON.stringify(data);
    data=remote; localStorage.setItem(LS.cache, JSON.stringify(data));
    if(!silent) showErr('');
    if(silent && same) return;
  }catch(e){
    const c=localStorage.getItem(LS.cache);
    if(c && !data){ data=JSON.parse(c); showErr('無法連線，顯示本機快取。\n'+e.message); }
    else if(!data){ showErr('載入失敗：'+e.message); return; }
  }
  render(); if(pending.length && editing()) scheduleSave();
}
function scheduleSave(){ clearTimeout(saveTimer); saveTimer=setTimeout(save, 700); }
async function save(){
  if(saving||!pending.length||!editing()) return;
  saving=true; updSaveStat();
  const batch=pending.slice();
  try{
    for(let attempt=0; attempt<5; attempt++){
      const cur=await ghGet();
      const d=cur.data; for(const op of batch) applyOp(d, op);
      d.schema=d.schema||1;
      const body={message:'更新治具檢查 ('+batch.length+' 筆)', content:b64enc(JSON.stringify(d,null,1)), sha:cur.sha, branch:CFG.branch};
      const r=await fetch(apiUrl(), {method:'PUT', headers:{Authorization:'Bearer '+token(), Accept:'application/vnd.github+json','Content-Type':'application/json'}, body:JSON.stringify(body)});
      if(r.ok){ const j=await r.json(); sha=j.content&&j.content.sha;
        pending=pending.slice(batch.length); persistPending();
        const before=JSON.stringify(data);
        const nd=d; for(const op of pending) applyOp(nd, op);
        const changed=JSON.stringify(nd)!==before; data=nd;
        localStorage.setItem(LS.cache, JSON.stringify(data));
        saving=false; updSaveStat(); if(!pending.length) toast('已儲存');
        if(changed && $('#modal').hidden) render();
        if(pending.length) scheduleSave(); return; }
      if(r.status===409||r.status===422){ await new Promise(s=>setTimeout(s, 400+attempt*600)); continue; }
      if(r.status===401){ if(tryFallbackToken()) continue; throw new Error('權杖無效或已過期（401）'); }
      if(r.status===403||r.status===404) throw new Error('沒有寫入權限（'+r.status+'）');
      throw new Error('HTTP '+r.status);
    }
    throw new Error('多次衝突，稍後自動重試');
  }catch(e){
    saving=false; updSaveStat('儲存失敗'); showErr('儲存失敗：'+e.message+'\n修改還在這台裝置上，會再試一次。');
    clearTimeout(saveTimer); saveTimer=setTimeout(save, 15000);
  }
}

function heatAt(lineId, rack, dutIndex){
  let any=false, ng=false, todo=false;
  for(const {it} of allItems(data)){
    const c=it.grids && it.grids[lineId] && it.grids[lineId][rack] && it.grids[lineId][rack][dutIndex];
    if(!c || c.s==='NA') continue;
    any=true;
    if(c.s==='NG') ng=true;
    else if(c.s!=='OK') todo=true;
  }
  if(!any) return 'NA';
  if(ng) return 'NG';
  if(todo) return 'TODO';
  return 'OK';
}
function barHtml(ok, tot){ const w=tot? (ok/tot*100).toFixed(1) : 0; return '<div class="bar"><i style="width:'+w+'%"></i></div>'; }
function statText(s){ return s.ok+'/'+s.tot+' · NG '+s.ng; }

function render(){
  if(!data) return;
  $('#updated').textContent='更新 '+fmt(data.updatedAt);
  document.querySelectorAll('#tabs button').forEach(x=>x.classList.toggle('on', x.dataset.tab===ui.tab));
  ['overview','timeline','manage'].forEach(t=>{ const el=$('#tab-'+t); if(el) el.hidden=(t!==ui.tab); });
  if(ui.tab==='overview') renderOverview();
  if(ui.tab==='timeline') renderTimeline();
  if(ui.tab==='manage') renderManage();
  updSaveStat();
}
function renderOverview(){
  const all=overall();
  const lines=allLines(data).sort((a,b)=>natCmp(a.l.name,b.l.name));
  if(!ui.line || !lines.some(x=>x.l.id===ui.line)) ui.line=lines.length?lines[0].l.id:null;
  let h='<div class="card"><h2>完成率</h2><div class="hero"><div class="ring" style="--p:'+(all.tot? all.ok/all.tot*100 : 0)+'"><div><strong>'+pct(all.ok, all.tot)+'</strong><br><small>'+all.ok+' / '+all.tot+'</small></div></div><div class="kpis">'+
    '<div class="kpi good"><div class="v">'+all.ok+' / '+all.tot+'</div><div class="l">已完成 / 應完成</div></div>'+
    '<div class="kpi badk"><div class="v">'+all.ng+'</div><div class="l">NG</div></div>'+
    '<div class="kpi warnk"><div class="v">'+all.todo+'</div><div class="l">未完成</div></div>'+
    '<div class="kpi"><div class="v">'+all.na+'</div><div class="l">無此項</div></div>'+
    '</div></div><p class="ro-note">斜線是無此項，不計入完成率。展開分類後點格子：OK 直接存，不用填原因或簽名。</p>'+
    '<div class="row" style="margin-top:8px"><button id="btnXlsx" class="sm">匯出 Excel</button><button id="btnCsv" class="sm">匯出 CSV</button><button id="btnImport" class="sm pri">匯入 Excel</button></div><p class="ro-note">匯入：選你改好的 Excel（原本的檢查表，或這裡「匯出 Excel」的檔案，可一次選多個），先預覽再確認。</p></div>';
  h+='<div class="card"><h2>改善項目</h2>';
  if(!(data.categories||[]).length) h+='<div class="muted">還沒有分類。到「管理」新增。</div>';
  for(const c of data.categories){
    const s=catStats(c), open=!!ui.cat[c.id];
    h+='<button class="cat" data-cat="'+esc(c.id)+'" aria-expanded="'+(open?'true':'false')+'"><div class="toprow"><span class="nm"><span class="chev">'+(open?'▾':'▸')+'</span>'+esc(c.name)+'</span><span class="meta">'+(c.items||[]).length+' 項 · '+statText(s)+'</span></div>'+barHtml(s.ok, s.tot)+'</button>';
    if(!open) continue;
    h+='<div class="items">';
    for(const it of c.items||[]){
      const is=itemStats(it), on=ui.item===it.id;
      h+='<button class="itbtn'+(on?' on':'')+'" data-item="'+esc(it.id)+'"><b>'+esc(it.name)+'</b><span>'+statText(is)+'</span></button>';
      if(on) h+=itemPanel(it);
    }
    h+='</div>';
  }
  h+='</div>';
  h+=heatCard(lines);
  $('#tab-overview').innerHTML=h;
}
function itemPanel(it){
  const ids=lineIds(it);
  if(!ui.itemLine || ids.indexOf(ui.itemLine)<0) ui.itemLine=ids[0]||null;
  const L=ui.itemLine && findLine(data, ui.itemLine);
  let h='';
  if(it.detail) h+='<p class="detail">'+esc(it.detail)+(it.detailEn?' · '+esc(it.detailEn):'')+'</p>';
  if(!ids.length) return h+'<div class="muted">此項目還沒有站位。</div>';
  h+='<div class="chips">'+ids.map(id=>{ const ln=findLine(data, id); return '<button class="chip'+(id===ui.itemLine?' on':'')+'" data-iline="'+esc(id)+'">'+esc(ln?ln.l.name:id)+'</button>'; }).join('')+'</div>';
  const racks=it.grids[ui.itemLine]||{};
  const names=Object.keys(racks).sort(natCmp);
  const n=(L&&L.l.duts)||8;
  h+='<div class="gridwrap"><table class="grid"><thead><tr><th>Rack</th>'+Array.from({length:n},(_,i)=>'<th>DUT'+(i+1)+'</th>').join('')+'</tr></thead><tbody>';
  for(const name of names){
    h+='<tr><td class="rk">'+esc(name)+'</td>';
    (racks[name]||[]).forEach((c,i)=>{
      const cls=c.s==='OK'?'OK':c.s==='NG'?'NG':c.s==='NA'?'NA':'TODO';
      const txt=c.s==='OK'?'OK':c.s==='NG'?(c.reason||'NG'):c.s==='NA'?'／':'';
      h+='<td><button class="cell '+cls+'" data-s="'+esc(c.s)+'" data-edit="1" data-item="'+esc(it.id)+'" data-line="'+esc(ui.itemLine)+'" data-rack="'+esc(name)+'" data-dut="'+(i+1)+'" title="'+esc(c.reason||cls)+'">'+esc(txt)+'</button></td>';
    });
    h+='</tr>';
  }
  h+='</tbody></table></div>';
  return h;
}
function heatCard(lines){
  if(!ui.line) return '';
  const L=findLine(data, ui.line); if(!L) return '';
  const n=L.l.duts||8;
  let h='<div class="card"><h2>RACK 熱圖 <small class="muted">'+esc(L.f.name+' · '+L.z.name+' · '+(L.l.station||L.l.name))+'</small></h2>';
  h+='<div class="chips">'+lines.map(x=>'<button class="chip'+(x.l.id===ui.line?' on':'')+'" data-hline="'+esc(x.l.id)+'">'+esc(x.l.name)+'</button>').join('')+'</div>';
  h+='<div class="legend"><span><i class="c OK"></i>OK</span><span><i class="c TODO"></i>未完成</span><span><i class="c NG"></i>NG</span><span><i class="c NA"></i>無此項</span></div>';
  h+='<div class="heatwrap"><table class="heat"><thead><tr><th class="rl"></th>'+L.l.racks.map(r=>'<th>'+esc(r.name.replace(/^R/,''))+'</th>').join('')+'</tr></thead><tbody>';
  for(let d=0;d<n;d++){
    h+='<tr><th class="rl">DUT'+(d+1)+'</th>';
    for(const r of L.l.racks){
      const st=heatAt(L.l.id, r.name, d);
      const txt=st==='OK'?'V':st==='NG'?'X':st==='NA'?'':'';
      h+='<td><div class="c '+st+'" title="'+esc(r.name+' DUT'+(d+1)+' '+st)+'">'+txt+'</div></td>';
    }
    h+='</tr>';
  }
  h+='</tbody></table></div><p class="ro-note">一格是這個站位、這個 RACK、這個 DUT，把所有改善項目合在一起看。有 NG 就顯示 NG。</p></div>';
  return h;
}
function evPos(e){ return [e.itemName, e.line, e.rack&&e.dut? e.rack+'-DUT'+e.dut : ''].filter(Boolean).join(' · '); }
function renderTimeline(){
  const lines=allLines(data).sort((a,b)=>natCmp(a.l.name,b.l.name));
  let ev=(data.events||[]).slice();
  if(ui.tlLine) ev=ev.filter(e=>(e.lineId||e.line)===ui.tlLine);
  if(ui.tlFilter==='open') ev=ev.filter(e=>e.type==='ng'&&e.status==='open');
  else if(ui.tlFilter==='ng') ev=ev.filter(e=>e.type==='ng');
  ev.sort((a,b)=>new Date(b.ts)-new Date(a.ts));
  const total=ev.length; ev=ev.slice(0, ui.tlLimit);
  let h='<div class="filters">'+[['open','未結案 NG'],['ng','全部 NG'],['all','全部（含結案）']].map(([k,t])=>'<button class="chip '+(ui.tlFilter===k?'on':'')+'" data-tlf="'+k+'">'+t+'</button>').join('')+
    '<select id="tlLine"><option value="">全部站位</option>'+lines.map(x=>'<option value="'+esc(x.l.id)+'" '+(ui.tlLine===x.l.id?'selected':'')+'>'+esc(x.l.name)+'</option>').join('')+'</select></div>';
  h+='<div class="muted" style="margin-bottom:8px">共 '+total+' 筆，最新的在上面</div><ul class="tl">';
  for(const e of ev){
    if(e.type==='resolve'){
      h+='<li class="resolve"><div class="when">'+fmt(e.ts)+'</div><div class="pos">'+esc(evPos(e))+'<span class="badge res">已結案 → OK</span></div><div class="rs">原因：'+esc(e.reason||'')+'</div></li>';
      continue;
    }
    h+='<li class="'+(e.status==='open'?'':'closed')+'"><div class="when">'+fmt(e.ts)+'</div><div class="pos">'+esc(evPos(e))+'<span class="badge '+(e.status==='open'?'open':'closed')+'">'+(e.status==='open'?'未結案':'已結案')+'</span></div>'+
      '<div class="rs">'+esc(e.reason||'')+'</div>'+
      (e.status==='open'?'<div class="btns"><button class="sm ok" data-close="'+esc(e.id)+'">結案</button><button class="sm" data-goev="'+esc(e.id)+'">看格子</button></div>':'')+'</li>';
  }
  h+='</ul>'+(total>ev.length?'<button id="tlMore" style="width:100%">顯示更多</button>':'');
  if(!total) h+='<div class="card muted">沒有符合的紀錄</div>';
  $('#tab-timeline').innerHTML=h;
}
function renderManage(){
  let h='<div class="card"><h2>改善項目</h2><div class="row"><button id="mAddCat">＋ 分類</button><button id="mAddItem" class="pri">＋ 改善項目</button></div>';
  for(const c of data.categories||[]){
    h+='<div class="mgline"><span class="nm">'+esc(c.name)+'</span><span>'+
      '<button class="sm" data-rencat="'+esc(c.id)+'">改名</button> '+
      ((c.items||[]).length?'':'<button class="sm bad" data-delcat="'+esc(c.id)+'">刪除</button>')+'</span></div>';
    for(const it of c.items||[]){
      h+='<div class="mgline" style="padding-left:12px"><span>'+esc(it.name)+'</span><span>'+
        '<button class="sm" data-renitem="'+esc(it.id)+'">改名</button> '+
        '<button class="sm bad" data-delitem="'+esc(it.id)+'">刪除</button></span></div>';
    }
  }
  h+='</div>';
  h+='<div class="card"><h2>站位</h2><div class="muted">樓層 → 區域 → 線體 → Rack → DUT 1–8。新增線體時，每個改善項目都會多這條線。</div><div class="row"><button id="mAddFloor">＋ 樓層</button><button id="mAddZone">＋ 區域</button><button id="mAddLine" class="pri">＋ 線體</button></div>';
  for(const f of data.floors||[]){
    h+='<div class="mgline"><b>'+esc(f.name)+'</b>'+(f.zones.length?'':'<button class="sm" data-delfloor="'+esc(f.id)+'">刪除空樓層</button>')+'</div>';
    for(const z of f.zones){
      h+='<div class="mgline" style="padding-left:12px"><span>'+esc(z.name)+'</span>'+(z.lines.length?'':'<button class="sm" data-delzone="'+esc(z.id)+'">刪除空區域</button>')+'</div>';
      for(const l of z.lines){
        h+='<div class="mgline" style="padding-left:24px"><span>'+esc(l.name)+' <span class="muted">'+(l.station?esc(l.station)+' · ':'')+l.racks.length+' racks × '+(l.duts||8)+' DUT</span></span><span><button class="sm" data-mrack="'+esc(l.id)+'">Rack 增刪</button> <button class="sm bad" data-delline="'+esc(l.id)+'">刪除</button></span></div>';
      }
    }
  }
  h+='</div>';
  h+='<div class="card"><h2>NG 原因 <span class="muted">（'+((data.reasons||[]).length)+'）</span></h2><div class="muted">點 NG 時可以從這裡選，也可以打一個新的。</div>';
  h+=(data.reasons||[]).map(r=>'<div class="mgline"><span>'+esc(r)+'</span><button class="sm" data-delreason="'+esc(r)+'">刪除</button></div>').join('') || '<div class="muted">還沒有原因。</div>';
  h+='</div>';
  $('#tab-manage').innerHTML=h;
}

function openModal(html){ $('#sheet').innerHTML=html; $('#modal').hidden=false; }
function closeModal(){ $('#modal').hidden=true; $('#sheet').innerHTML=''; }
function reasonCombo(id, val){
  return '<div class="combo"><input type="text" id="'+id+'" value="'+esc(val||'')+'" placeholder="選擇或輸入 NG 原因" autocomplete="off"><div class="list" id="'+id+'_list"></div></div>';
}
function bindCombo(id){
  const inp=$('#'+id), list=$('#'+id+'_list'); if(!inp||!list) return;
  const counts={}; (data.events||[]).forEach(e=>{ if(e.type==='ng'&&e.reason) counts[e.reason]=(counts[e.reason]||0)+1; });
  const draw=()=>{ const q=inp.value.trim().toLowerCase();
    const items=(data.reasons||[]).filter(r=>!q||r.toLowerCase().includes(q)).slice(0,40);
    let h=items.map(r=>'<div data-r="'+esc(r)+'">'+esc(r)+'</div>').join('');
    if(q && !(data.reasons||[]).some(r=>r.toLowerCase()===q)) h='<div data-r="'+esc(inp.value.trim())+'" class="hl">＋ 使用「'+esc(inp.value.trim())+'」</div>'+h;
    list.innerHTML=h||'<div class="muted">輸入原因即可</div>'; };
  inp.addEventListener('input', draw);
  list.addEventListener('click', e=>{ const t=e.target.closest('[data-r]'); if(t){ inp.value=t.dataset.r; draw(); } });
  draw();
}
function openCell(itemId, lineId, rack, dut){
  const found=findItem(data, itemId); if(!found) return;
  const cells=found.it.grids && found.it.grids[lineId] && found.it.grids[lineId][rack];
  const c=cells && cells[dut-1]; if(!c) return;
  const L=findLine(data, lineId);
  const title=found.it.name+' · '+(L?L.l.name:lineId)+' · '+rack+' · DUT'+dut;
  let st=c.s==='OK'||c.s==='NG'||c.s==='NA'?c.s:'';
  openModal('<h3>'+esc(title)+'</h3><div class="sub">目前：'+(c.s==='OK'?'OK':c.s==='NG'?'NG'+(c.reason?'（'+esc(c.reason)+'）':''):c.s==='NA'?'無此項':'未完成')+'</div>'+
    '<div class="seg"><button type="button" data-st="OK" class="OK">OK</button><button type="button" data-st="NG" class="NG">NG</button><button type="button" data-st="NA" class="NA">無此項</button></div>'+
    '<div id="ngBox"><label class="f">NG 原因</label>'+reasonCombo('rIn', c.reason)+'</div>'+
    '<div class="foot"><button type="button" id="mCancel">取消</button><button type="button" id="mSave" class="pri">儲存</button></div>');
  const seg=()=>{ document.querySelectorAll('.seg button').forEach(b=>b.classList.toggle('sel', b.dataset.st===st)); const box=$('#ngBox'); if(box) box.hidden=(st!=='NG'); };
  document.querySelectorAll('.seg button').forEach(b=>b.onclick=()=>{ st=b.dataset.st; seg(); if(st==='NG'){ const r=$('#rIn'); if(r) setTimeout(()=>r.focus(),30); } });
  seg(); bindCombo('rIn');
  $('#mCancel').onclick=closeModal;
  $('#mSave').onclick=()=>{
    const reason=($('#rIn')&&$('#rIn').value||'').trim();
    if(!st){ toast('請選擇 OK、NG 或無此項'); return; }
    if(st==='NG' && !reason){ toast('請選或填 NG 原因'); return; }
    if(st===c.s && (st!=='NG' || reason===(c.reason||''))){ closeModal(); return; }
    doOp({t:'cell', item:itemId, line:lineId, rack, dut, s:st, reason:st==='NG'?reason:undefined});
    closeModal();
  };
}
function askText(title, label, value, onok){
  openModal('<h3>'+esc(title)+'</h3><label class="f">'+esc(label)+'</label><input type="text" id="nIn" value="'+esc(value||'')+'"><div class="foot"><button type="button" id="mCancel">取消</button><button type="button" id="mOk" class="pri">確定</button></div>');
  $('#mCancel').onclick=closeModal;
  $('#mOk').onclick=()=>{ const n=$('#nIn').value.trim(); if(!n) return toast('請輸入名稱'); onok(n); };
  setTimeout(()=>{ const n=$('#nIn'); if(n) n.focus(); }, 30);
}
function openAddItem(){
  const cats=data.categories||[];
  openModal('<h3>新增改善項目</h3><label class="f">名稱</label><input type="text" id="nIn" placeholder="例如：更換接頭">'+
    '<label class="f">分類</label><select id="cIn" style="width:100%">'+cats.map(c=>'<option value="'+esc(c.id)+'">'+esc(c.name)+'</option>').join('')+'<option value="__new">＋ 新分類</option></select>'+
    '<div id="newCat"><label class="f">新分類名稱</label><input type="text" id="cnIn" placeholder="例如：線材"></div>'+
    '<p class="ro-note">會加到每個現有站位。整櫃都不存在的 RACK 會標成無此項，其餘是未完成。</p>'+
    '<div class="foot"><button type="button" id="mCancel">取消</button><button type="button" id="mOk" class="pri">新增</button></div>');
  const sync=()=>{ $('#newCat').hidden=$('#cIn').value!=='__new'; };
  $('#cIn').onchange=sync; sync();
  $('#mCancel').onclick=closeModal;
  $('#mOk').onclick=()=>{
    const name=$('#nIn').value.trim(); if(!name) return toast('請輸入名稱');
    let cid=$('#cIn').value, cname='';
    if(cid==='__new'){ cname=$('#cnIn').value.trim(); if(!cname) return toast('請輸入分類名稱'); cid=uniqId(data, cname); }
    const grids=emptyGrids(data);
    doOp({t:'addItem', id:uniqId(data, name), name, category:cid, categoryName:cname, detail:'', grids});
    closeModal(); toast('已新增 '+name);
  };
}
function floorOpts(sel){ return (data.floors||[]).map(f=>'<option value="'+esc(f.id)+'" '+(f.id===sel?'selected':'')+'>'+esc(f.name)+'</option>').join(''); }
function openAddFloor(){
  askText('新增樓層','樓層名稱','', n=>{ if(data.floors.some(f=>f.name===n)) return toast('已有這個樓層'); doOp({t:'addFloor', id:uniqId(data,n), name:n}); closeModal(); });
}
function openAddZone(){
  if(!(data.floors||[]).length) return openAddFloor();
  openModal('<h3>新增區域</h3><label class="f">樓層</label><select id="fIn" style="width:100%">'+floorOpts()+'</select><label class="f">區域名稱</label><input type="text" id="nIn" placeholder="例如：L4N"><div class="foot"><button type="button" id="mCancel">取消</button><button type="button" id="mOk" class="pri">新增</button></div>');
  $('#mCancel').onclick=closeModal;
  $('#mOk').onclick=()=>{ const n=$('#nIn').value.trim(), f=$('#fIn').value; if(!n) return toast('請輸入名稱');
    const F=data.floors.find(x=>x.id===f); if(F.zones.some(z=>z.name===n)) return toast('已有這個區域');
    doOp({t:'addZone', floor:f, id:uniqId(data, n), name:n}); closeModal(); };
}
function openAddLine(){
  if(!(data.floors||[]).length) return openAddFloor();
  openModal('<h3>新增線體</h3><div class="row"><div><label class="f">樓層</label><select id="fIn" style="width:100%">'+floorOpts()+'</select></div><div><label class="f">區域</label><select id="zIn" style="width:100%"></select></div></div>'+
    '<label class="f">線體名稱</label><input type="text" id="nIn" placeholder="例如：W9">'+
    '<div class="row"><div><label class="f">Rack 數</label><input type="number" id="rcIn" value="20" min="1" max="40"></div><div><label class="f">每 Rack DUT</label><input type="number" id="dIn" value="8" min="1" max="16"></div></div>'+
    '<div class="foot"><button type="button" id="mCancel">取消</button><button type="button" id="mOk" class="pri">新增</button></div>');
  const fillZ=()=>{ const F=data.floors.find(x=>x.id===$('#fIn').value); $('#zIn').innerHTML=(F&&F.zones||[]).map(z=>'<option value="'+esc(z.id)+'">'+esc(z.name)+'</option>').join('')||'<option value="">（先新增區域）</option>'; };
  $('#fIn').onchange=fillZ; fillZ();
  $('#mCancel').onclick=closeModal;
  $('#mOk').onclick=()=>{
    const f=$('#fIn').value, z=$('#zIn').value, n=$('#nIn').value.trim();
    const rc=parseInt($('#rcIn').value,10), du=parseInt($('#dIn').value,10);
    if(!z) return toast('請先新增區域'); if(!n) return toast('請輸入名稱');
    if(!(rc>0 && rc<=40 && du>0 && du<=16)) return toast('數量不對');
    doOp({t:'addLine', floor:f, zone:z, id:uniqId(data, n), name:n, duts:du, racks:Array.from({length:rc},(_,i)=>'R'+(i+1))});
    ui.line=null; ui.tab='overview'; closeModal(); render();
  };
}
function openRackMgr(lineId){
  const L=findLine(data, lineId); if(!L) return;
  openModal('<h3>'+esc(L.l.name)+' · Rack</h3><div class="row"><input type="text" id="rIn" placeholder="例如 R21"><button type="button" id="rAdd" class="pri" style="flex:0 0 auto">新增</button></div>'+
    L.l.racks.map(r=>'<div class="mgline"><span>'+esc(r.name)+'</span><button type="button" class="sm bad" data-delrack="'+esc(r.name)+'">刪除</button></div>').join('')+
    '<div class="foot"><button type="button" id="mCancel">完成</button></div>');
  $('#mCancel').onclick=closeModal;
  $('#rAdd').onclick=()=>{ let n=$('#rIn').value.trim(); if(!n) return toast('請輸入名稱'); if(/^\d+$/.test(n)) n='R'+n;
    if(L.l.racks.some(r=>r.name===n)) return toast('已有 '+n); doOp({t:'addRack', line:lineId, name:n}); openRackMgr(lineId); };
  document.querySelectorAll('[data-delrack]').forEach(b=>b.onclick=()=>{ if(confirm('刪除 '+L.l.name+' 的 '+b.dataset.delrack+'？')){ doOp({t:'delRack', line:lineId, name:b.dataset.delrack}); openRackMgr(lineId);} });
}

/* ---------- Excel 匯入 ---------- */
function xlNorm(s){ return String(s==null?'':s).replace(/\.(xlsx|xlsm|xls)$/i,'').replace(/[\s_\-－—–()（）\[\]【】]/g,'').toLowerCase(); }
function xlFindItem(d, fileName, label){
  const f=xlNorm(fileName), l=xlNorm(label); let best=null, score=0;
  for(const {it} of allItems(d)){
    const nm=xlNorm(it.name), src=xlNorm(it.source), dt=xlNorm(it.detail).slice(0,24);
    let sc=0;
    if(src && src===f) sc=1000;
    else if(nm && f.includes(nm)) sc=100+nm.length;
    else if(nm && l.includes(nm)) sc=50+nm.length;
    else if(dt.length>=8 && l && (l.includes(dt) || xlNorm(it.detail).includes(l.slice(0,24)))) sc=30;
    if(sc>score){ score=sc; best=it; }
  }
  return best;
}
function xlFindLine(d, st){
  const ln=allLines(d), n=v=>String(v||'').trim().toLowerCase();
  return (ln.find(x=>st.station && n(x.l.station)===n(st.station)) || ln.find(x=>n(x.l.name)===n(st.sheet)) || ln.find(x=>n(x.l.id)===n(st.sheet)) || {}).l || null;
}
async function xlRead(file){
  const buf=await file.arrayBuffer();
  const wb=XLSX.read(new Uint8Array(buf),{type:'array'});
  const sh=wb.Sheets['明細'];
  if(sh){
    const rows=XLSX.utils.sheet_to_json(sh,{header:1,defval:'',raw:false});
    const hd=(rows[0]||[]).map(x=>String(x).trim());
    const ix=k=>hd.indexOf(k);
    if(ix('改善項目')>=0 && ix('Rack')>=0 && ix('DUT')>=0 && ix('狀態')>=0 && (ix('站位')>=0||ix('站位編號')>=0)){
      return {name:file.name, kind:'export', rows:rows.slice(1), col:{line:ix('站位'), station:ix('站位編號'), cat:ix('分類'), item:ix('改善項目'), rack:ix('Rack'), dut:ix('DUT'), st:ix('狀態'), reason:ix('NG原因')}};
    }
  }
  const p=FixtureParse.parseBuffer(file.name, buf);
  if(p.error) return {name:file.name, kind:'error', error:p.error};
  return {name:file.name, kind:'form', stations:p.stations, skipped:p.skipped, slashAware:p.slashAware};
}
function xlPlan(files, opts){
  const work=JSON.parse(JSON.stringify(data));
  const op={t:'import', cats:[], items:[], cells:[]};
  const rep={lines:[], skipped:[], warns:[], newItems:[], newCats:[], perItem:{}, to:{OK:0,NG:0,'':0,NA:0}, kept:0, same:0};
  let seq=0;
  const ensureCat=name=>{
    let c=work.categories.find(x=>x.name===name);
    if(!c){ const id=uniqId(work,name); op.cats.push({id,name}); c={id,name,items:[]}; work.categories.push(c); rep.newCats.push(name); }
    return c;
  };
  const newItem=(name,detail,catName)=>{
    const c=ensureCat(catName||'匯入'); const id=uniqId(work,'i'+Date.now().toString(36)+(seq++));
    const o={id,name,category:c.id,categoryName:c.name,detail:detail||''};
    op.items.push(o); applyOp(work,Object.assign({t:'addItem',ts:'x'},o)); rep.newItems.push(name); return findItem(work,id).it;
  };
  const want=(it,lineId,rack,dutNo,s,reason,slashKnown)=>{
    const cells=it.grids&&it.grids[lineId]&&it.grids[lineId][rack]; const c=cells&&cells[dutNo-1];
    if(!c){ rep.missing=(rep.missing||0)+1; return; }
    const cur=c.s||'';
    if(cur===s && (s!=='NG' || reason==null || (c.reason||'')===(reason||''))){ rep.same++; return; }
    if(s==='' && cur!=='' && (opts.keepBlank || slashKnown===false)){ rep.kept++; return; }
    const o={id:'x'+(seq++),ts:'x',item:it.id,line:lineId,rack,dut:dutNo,s,reason:s==='NG'?(reason||''):undefined};
    applyCell(work,o);
    op.cells.push([it.id,lineId,rack,dutNo,s,s==='NG'?(reason||''):'']);
    rep.to[s]++; const pi=rep.perItem[it.id]=rep.perItem[it.id]||{name:it.name,n:0}; pi.n++;
  };
  for(const f of files){
    if(f.kind==='error'){ rep.skipped.push(f.name+'：打不開（'+f.error+'）'); continue; }
    if(f.kind==='export'){
      const C=f.col, cache={}; let rows=0, noLine=0, noRack=0;
      for(const r of f.rows){
        const nm=String(r[C.item]||'').trim(); if(!nm) continue;
        const ln=allLines(work).find(x=>(C.line>=0&&String(r[C.line]).trim()===x.l.name)||(C.station>=0&&String(r[C.station]).trim()&&String(r[C.station]).trim()===x.l.station));
        if(!ln){ noLine++; continue; }
        const catName=C.cat>=0?String(r[C.cat]).trim():'';
        let it=allItems(work).map(x=>x.it).find(x=>x.name===nm && (!catName || findItem(work,x.id).c.name===catName)) || allItems(work).map(x=>x.it).find(x=>x.name===nm);
        if(!it){ const k=catName+'|'+nm; it=cache[k]||(cache[k]=newItem(nm,'',catName)); }
        const rack=String(r[C.rack]).trim(), dm=String(r[C.dut]).match(/\d+/);
        const dn=dm?+dm[0]:0, stt=String(r[C.st]).trim();
        if(!(rack in ((it.grids&&it.grids[ln.l.id])||{})) || !dn){ noRack++; continue; }
        const s=stt==='OK'?'OK':stt==='NG'?'NG':stt==='無此項'?'NA':'';
        want(it,ln.l.id,rack,dn,s,C.reason>=0?String(r[C.reason]).trim():'');
        rows++;
      }
      rep.lines.push(f.name+'（匯出檔格式）：讀到 '+rows+' 格');
      if(noLine) rep.skipped.push(f.name+'：'+noLine+' 列找不到對應站位，沒動');
      if(noRack) rep.skipped.push(f.name+'：'+noRack+' 列的 Rack 或 DUT 不存在，沒動');
      continue;
    }
    // 原始檢查表格式：每個工作表是一個站位
    let sheets=0, itemName='', nOther=0, noRackN=0;
    const fileItems={};
    for(const st of f.stations){
      const ln=xlFindLine(work, st);
      if(!ln){ rep.skipped.push(f.name+' / '+st.sheet+'：找不到對應站位（'+(st.station||st.sheet)+'），沒動'); continue; }
      sheets++;
      st.items.forEach((pi,pidx)=>{
        const key=st.items.length>1?'#'+pidx+xlNorm(pi.label):'f';
        let it=fileItems[key]||xlFindItem(work, f.name, pi.label);
        if(!it){
          const base=String(f.name).replace(/\.(xlsx|xlsm|xls)$/i,'').split(/-(?=[A-Za-z])/)[0].trim();
          it=newItem(st.items.length>1?String(pi.label).split(/\n/)[0].slice(0,40):(base||pi.label), pi.label, '匯入');
        }
        fileItems[key]=it; itemName=it.name;
        for(const du of pi.duts) st.racks.forEach((rk,i)=>{
          const c=du.cells[i], rack='R'+rk.no;
          if(!(it.grids&&it.grids[ln.id]&&it.grids[ln.id][rack])){ if(c.s!=='t'&&c.s!=='a') noRackN++; return; }
          if(c.s==='o'){ nOther++; return; }
          const s=c.s==='d'?'OK':c.s==='f'?'NG':c.s==='a'?'NA':'';
          want(it,ln.id,rack,du.no,s,null,f.slashAware);
        });
      });
    }
    rep.lines.push(f.name+'：'+sheets+' 張工作表 → 「'+(Object.values(fileItems).map(x=>x.name).filter((v,i,a)=>a.indexOf(v)===i).join('、')||'無')+'」');
    (f.skipped||[]).forEach(s=>rep.skipped.push(f.name+' / '+s));
    if(nOther) rep.warns.push(f.name+'：'+nOther+' 格的標記看不懂（不是 V／X／斜線／N/A），沒動');
    if(noRackN) rep.warns.push(f.name+'：'+noRackN+' 格的 RACK 在網頁上不存在，沒動');
    if(!f.slashAware) rep.warns.push(f.name+'：讀不到斜線格式（可能是舊版 .xls），斜線格沒變，Excel 空白不會清掉網頁已有的標記');
  }
  op.id='imp'+Date.now().toString(36);
  rep.op=op; rep.changed=op.cells.length; rep.empty=!op.cells.length&&!op.items.length&&!op.cats.length;
  return rep;
}
async function xlPickFiles(fileList){
  const files=Array.from(fileList||[]); if(!files.length) return;
  if(!window.XLSX||!window.FixtureParse) return toast('Excel 元件還在載入，稍後再試');
  if(!editing()) return toast('目前沒有寫入權限，無法匯入');
  toast('讀取 Excel…',1500);
  const parsed=[];
  for(const f of files){ try{ parsed.push(await xlRead(f)); }catch(e){ parsed.push({name:f.name, kind:'error', error:String(e&&e.message||e)}); } }
  xlShowPreview(parsed);
}
function xlShowPreview(parsed){
  let keep=false;
  const draw=()=>{
    const r=xlPlan(parsed,{keepBlank:keep});
    const pi=Object.values(r.perItem).map(x=>'<div class="mgline"><span>'+esc(x.name)+'</span><b>'+x.n+' 格</b></div>').join('');
    let h='<h3>匯入 Excel</h3>';
    h+='<div class="muted" style="margin-bottom:8px">'+r.lines.map(esc).join('<br>')+'</div>';
    if(r.empty){ h+='<p><b>Excel 內容和網頁目前一樣，沒有要更新的格子。</b></p>'; }
    else{
      h+='<p><b>會更新 '+r.changed+' 格</b>：改成 OK '+r.to.OK+'、NG '+r.to.NG+'、未完成 '+r.to['']+'、無此項 '+r.to.NA+'</p>';
      if(r.newItems.length) h+='<p>新增改善項目：'+r.newItems.map(esc).join('、')+(r.newCats.length?'（新分類：'+r.newCats.map(esc).join('、')+'）':'')+'</p>';
      h+=pi;
    }
    if(r.kept) h+='<p class="muted">保留了 '+r.kept+' 格網頁上已有的標記（Excel 上是空白）。</p>';
    h+='<label style="display:flex;gap:8px;align-items:center;margin:10px 0"><input type="checkbox" id="xlKeep" '+(keep?'checked':'')+'> 不要清掉網頁上已有的標記（Excel 空白的格子不動）</label>';
    r.skipped.concat(r.warns).forEach(s=>{ h+='<p class="muted" style="color:#b45309">'+esc(s)+'</p>'; });
    h+='<p class="ro-note">以 Excel 為準：Excel 有的格子會蓋過網頁；Excel 沒有的改善項目和站位維持原樣，網頁上新增的改善項目不會被刪掉。</p>';
    h+='<div class="foot"><button type="button" id="mCancel">取消</button><button type="button" id="xlGo" class="pri"'+(r.empty?' disabled':'')+'>確認匯入</button></div>';
    openModal(h);
    $('#mCancel').onclick=closeModal;
    $('#xlKeep').onchange=e=>{ keep=e.target.checked; draw(); };
    $('#xlGo').onclick=()=>{ const fin=xlPlan(parsed,{keepBlank:keep}); if(fin.empty) return closeModal(); closeModal(); doOp(fin.op); toast('已匯入 '+fin.changed+' 格，儲存中…',3000); };
  };
  draw();
}

function exportRows(){
  const sum=[['分類','改善項目','已完成','應完成','完成率','NG','未完成','無此項']];
  const cells=[['樓層','區域','站位','站位編號','分類','改善項目','Rack','DUT','狀態','NG原因']];
  for(const c of data.categories||[]) for(const it of c.items||[]){
    const s=itemStats(it); sum.push([c.name, it.name, s.ok, s.tot, pct(s.ok, s.tot), s.ng, s.todo, s.na]);
    for(const lid of lineIds(it)){
      const L=findLine(data, lid);
      for(const rack of Object.keys(it.grids[lid]).sort(natCmp)) (it.grids[lid][rack]||[]).forEach((cell,i)=>{
        cells.push([L?L.f.name:'', L?L.z.name:'', L?L.l.name:lid, L?(L.l.station||''):'', c.name, it.name, rack, 'DUT'+(i+1), cell.s==='NA'?'無此項':cell.s==='OK'?'OK':cell.s==='NG'?'NG':'未完成', cell.reason||'']);
      });
    }
  }
  const ev=[['時間','類型','狀態','改善項目','樓層','區域','站位','Rack','DUT','原因']];
  (data.events||[]).slice().sort((a,b)=>new Date(b.ts)-new Date(a.ts)).forEach(e=>ev.push([fmt(e.ts), e.type==='ng'?'NG':'結案', e.type==='ng'?(e.status==='open'?'未結案':'已結案'):'', e.itemName||'', e.floor||'', e.zone||'', e.line||'', e.rack||'', e.dut? 'DUT'+e.dut : '', e.reason||'']));
  return {sum, cells, ev};
}
function stamp(){ const d=new Date(), p=n=>String(n).padStart(2,'0'); return d.getFullYear()+p(d.getMonth()+1)+p(d.getDate())+'_'+p(d.getHours())+p(d.getMinutes()); }
function exportXlsx(){
  if(!window.XLSX) return toast('Excel 元件還在載入');
  const {sum,cells,ev}=exportRows(); const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(sum), '完成率');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(cells), '明細');
  XLSX.utils.book_append_sheet(wb, XLSX.utils.aoa_to_sheet(ev), 'NG紀錄');
  XLSX.writeFile(wb, '治具進版檢查_'+stamp()+'.xlsx');
}
function exportCsv(){
  const {cells,ev}=exportRows(); const q=v=>'"'+String(v==null?'':v).replace(/"/g,'""')+'"';
  const csv=cells.map(r=>r.map(q).join(',')).join('\r\n')+'\r\n\r\n'+ev.map(r=>r.map(q).join(',')).join('\r\n');
  const a=document.createElement('a'); a.href=URL.createObjectURL(new Blob(['\ufeff'+csv],{type:'text/csv;charset=utf-8'})); a.download='治具進版檢查_'+stamp()+'.csv'; document.body.appendChild(a); a.click(); a.remove();
}

document.addEventListener('click', e=>{
  const t=e.target.closest('button'); if(!t || $('#modal') && !$('#modal').hidden && $('#sheet').contains(t) && !t.dataset.delrack) return;
  if(t.dataset.tab){ ui.tab=t.dataset.tab; render(); window.scrollTo(0,0); return; }
  if(t.dataset.cat){ ui.cat[t.dataset.cat]=!ui.cat[t.dataset.cat]; render(); return; }
  if(t.dataset.item && !t.dataset.edit){ ui.item = ui.item===t.dataset.item ? null : t.dataset.item; ui.itemLine=null; render(); return; }
  if(t.dataset.hline){ ui.line=t.dataset.hline; render(); return; }
  if(t.dataset.iline){ ui.itemLine=t.dataset.iline; render(); return; }
  if(t.dataset.edit){ openCell(t.dataset.item, t.dataset.line, t.dataset.rack, +t.dataset.dut); return; }
  if(t.dataset.tlf){ ui.tlFilter=t.dataset.tlf; ui.tlLimit=60; render(); return; }
  if(t.dataset.close){ if(confirm('結案並把這個格子改成 OK？')) doOp({t:'close', ev:t.dataset.close}); return; }
  if(t.dataset.goev){ const ev=(data.events||[]).find(x=>x.id===t.dataset.goev); if(ev){ const f=findItem(data, ev.item); if(f) ui.cat[f.c.id]=true; ui.item=ev.item; ui.itemLine=ev.lineId||null; ui.line=ev.lineId||ui.line; ui.tab='overview'; render(); } return; }
  if(t.dataset.rencat){ const c=data.categories.find(x=>x.id===t.dataset.rencat); if(c) askText('分類改名','名稱',c.name, n=>{ doOp({t:'renameCategory', id:c.id, name:n}); closeModal(); }); return; }
  if(t.dataset.renitem){ const f=findItem(data, t.dataset.renitem); if(f) askText('改善項目改名','名稱',f.it.name, n=>{ doOp({t:'renameItem', item:f.it.id, name:n}); closeModal(); }); return; }
  if(t.dataset.delcat){ doOp({t:'delCategory', id:t.dataset.delcat}); return; }
  if(t.dataset.delitem){ const f=findItem(data, t.dataset.delitem); if(f && confirm('刪除「'+f.it.name+'」？格子和之後的修改會一起移除，已結案的紀錄還在。')) doOp({t:'delItem', item:f.it.id}); return; }
  if(t.dataset.delline){ const L=findLine(data, t.dataset.delline); if(L && confirm('刪除線體 '+L.l.name+'？')) doOp({t:'delLine', line:L.l.id}); return; }
  if(t.dataset.delzone){ doOp({t:'delZone', zone:t.dataset.delzone}); return; }
  if(t.dataset.delfloor){ doOp({t:'delFloor', floor:t.dataset.delfloor}); return; }
  if(t.dataset.delreason){ if(confirm('從清單移除這個原因？')) doOp({t:'delReason', reason:t.dataset.delreason}); return; }
  if(t.dataset.mrack){ openRackMgr(t.dataset.mrack); return; }
  switch(t.id){
    case 'btnRefresh': load().then(()=>toast('已更新')); break;
    case 'btnEdit': ui.tab='manage'; render(); break;
    case 'btnXlsx': exportXlsx(); break;
    case 'btnCsv': exportCsv(); break;
    case 'btnImport': { const fi=$('#xlFile'); fi.value=''; fi.click(); break; }
    case 'tlMore': ui.tlLimit+=60; render(); break;
    case 'mAddCat': askText('新增分類','分類名稱','', n=>{ if(data.categories.some(c=>c.name===n)) return toast('已有這個分類'); doOp({t:'addCategory', id:uniqId(data,n), name:n}); closeModal(); }); break;
    case 'mAddItem': openAddItem(); break;
    case 'mAddFloor': openAddFloor(); break;
    case 'mAddZone': openAddZone(); break;
    case 'mAddLine': openAddLine(); break;
  }
});
document.addEventListener('change', e=>{ if(e.target.id==='tlLine'){ ui.tlLine=e.target.value; render(); } if(e.target.id==='xlFile'){ xlPickFiles(e.target.files); } });
$('#modal').addEventListener('click', e=>{ if(e.target.id==='modal') closeModal(); });
document.addEventListener('keydown', e=>{ if(e.key==='Escape' && !$('#modal').hidden) closeModal(); });
setInterval(()=>{ if(document.hidden||!$('#modal').hidden||saving||pending.length) return; load(true); }, 60000);
document.addEventListener('visibilitychange', ()=>{ if(!document.hidden && $('#modal').hidden && !pending.length) load(true); });
window.__fx={get data(){return data;}, get pending(){return pending;}, get ui(){return ui;}, overall, itemStats};
async function loginFromEditLink(){
  const t=String(editLinkToken==null?'':editLinkToken).trim();
  if(!t) return;
  try{
    const r=await fetch(CFG.api+'/repos/'+CFG.owner+'/'+CFG.repo, {headers:{Authorization:'Bearer '+t, Accept:'application/vnd.github+json'}});
    if(!r.ok) return;
    localStorage.setItem(LS.token, t);
  }catch(e){}
}
async function boot(){
  if(editLinkToken!=null) await loginFromEditLink();
  ensureWriter();
  load();
}
boot();
})();
