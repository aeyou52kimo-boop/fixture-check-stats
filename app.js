(function(){
'use strict';
var $=function(s){return document.querySelector(s)};
var esc=function(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})};
var pct=function(a,b){return b?Math.round(a/b*1000)/10:0};
var fmtp=function(a,b){return b?(Math.round(a/b*1000)/10).toFixed(1)+'%':'—'};

/* 解析規則在 parse.js（與發布腳本共用）。 */
function colName(c){var s='',n=c+1;while(n>0){var m=(n-1)%26;s=String.fromCharCode(65+m)+s;n=Math.floor((n-1)/26)}return s}
function loadScript(src){return new Promise(function(res,rej){var el=document.createElement('script');el.src=src;el.onload=function(){res()};el.onerror=function(){rej(new Error(src))};document.head.appendChild(el)})}
var parsersReady=null;
function ensureParsers(){
  if(window.XLSX&&window.fflate)return Promise.resolve();
  if(parsersReady)return parsersReady;
  parsersReady=loadScript('fflate.min.js').then(function(){return loadScript('xlsx.full.min.js')}).catch(function(){
    return loadScript('https://cdn.jsdelivr.net/npm/fflate@0.8.2/umd/index.js').then(function(){return loadScript('https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js')});
  });
  return parsersReady;
}
function formatUpdated(iso){
  try{
    var d=new Date(iso);
    if(isNaN(d.getTime()))return String(iso||'');
    return new Intl.DateTimeFormat('zh-TW',{timeZone:'Asia/Taipei',year:'numeric',month:'2-digit',day:'2-digit',hour:'2-digit',minute:'2-digit',hour12:false}).format(d);
  }catch(e){return String(iso||'')}
}

/* ---------- 狀態 ---------- */
var publishedFiles=[],localFiles=[];
var files=publishedFiles; // 目前畫面上的檔案
var viewMode='published',generatedAt='';
var selStation=0,filterStation='all',fFile='all',fStn='all',loading=true,notice='';
var MLABEL=function(ym){return ym?ym.replace(/^(\d{4})-(\d{2})$/,function(_,y,m){return y+' 年 '+(+m)+' 月'}):''};

function paintUpdated(){
  var el=$('#updated');
  if(!el)return;
  if(loading){el.textContent='資料更新時間：讀取中…';return}
  if(viewMode==='local'){el.textContent='目前檢視的是自行上傳的 Excel，不會改到線上統計';return}
  el.textContent=generatedAt?('資料更新時間：'+formatUpdated(generatedAt)):'資料更新時間：尚無已發布的統計';
}
function useLocal(){
  if(viewMode!=='local'){viewMode='local';files=localFiles}
}
function readBuf(f){return new Promise(function(res){var fr=new FileReader();fr.onload=function(){res(fr.result)};fr.onerror=function(){res(null)};fr.readAsArrayBuffer(f)})}
function addFiles(list){
  var err=$('#err'); if(err)err.textContent=''; notice='';
  var arr=Array.prototype.slice.call(list).filter(function(f){return /\.(xlsx|xlsm|xls)$/i.test(f.name)});
  if(!arr.length){if(err)err.textContent='請選擇 .xlsx 或 .xls 檔案';return Promise.resolve()}
  return ensureParsers().catch(function(){if(err)err.textContent='無法載入 Excel 解析程式';return null}).then(function(){
    if(!window.XLSX||!window.fflate)return;
    useLocal();
    return Promise.all(arr.map(function(f){return readBuf(f).then(function(buf){return {f:f,buf:buf}})})).then(function(rs){
      var errs=[],replaced=0;
      rs.forEach(function(x){
        if(!x.buf){errs.push(x.f.name+'：讀取失敗');return}
        var r=FixtureParse.parseBuffer(x.f.name,x.buf);
        if(r.error){errs.push(x.f.name+'：'+r.error);return}
        if(!r.stations.length){errs.push(x.f.name+'：沒有找到符合格式的站位工作表'+(r.skipped.length?'（'+r.skipped.join('；')+'）':''));return}
        r.size=x.f.size;r.added=Date.now();
        var idx=-1;files.forEach(function(y,i){if(y.name===r.name)idx=i});
        if(idx>=0){files[idx]=r;replaced++}else files.push(r);
      });
      if(errs.length&&err)err.textContent=errs.join('\n');
      var added=rs.length-errs.length;
      notice=added?('已在這個瀏覽器開啟 '+added+' 個檔案'+(replaced?'（其中 '+replaced+' 個同名檔案已更新）':'')+'，不會改到線上統計'):'';
      fixFilters();render();
    });
  });
}
function fixFilters(){
  if(fFile!=='all'&&!files.some(function(f){return f.name===fFile}))fFile='all';
  var sts=allStations().filter(function(s){return fFile==='all'||s.file===fFile});
  if(fStn!=='all'&&!sts.some(function(s){return stnKey(s)===fStn}))fStn='all';
  selStation=0;filterStation='all';
}
function stnKey(s){return s.station||s.sheet}
function allStations(){var out=[];files.forEach(function(f){f.stations.forEach(function(s){out.push(s)})});return out}
function agg(list){
  var a={done:0,applic:0,tot:0,fail:0,todo:0,oth:0,na:0,slash:0,rc:0,rt:0,sig:0,n:list.length};
  list.forEach(function(s){a.done+=s.stat.done;a.applic+=s.stat.applic;a.tot+=s.stat.tot;a.fail+=s.stat.fail;a.todo+=s.stat.todo;a.oth+=s.stat.oth;a.na+=s.stat.na;a.slash+=s.stat.slash;a.rc+=s.rackStat.complete;a.rt+=s.rackStat.total;s.perRack.forEach(function(p){if(p.signedAll)a.sig++})});
  return a;
}
function setDisp(fs){
  var c1={};fs.forEach(function(s){c1[s.sheet]=(c1[s.sheet]||0)+1});
  fs.forEach(function(s){s.disp=c1[s.sheet]>1?s.sheet+' · '+s.file.replace(/\.[^.]+$/,''):s.sheet});
}

/* ---------- 畫面 ---------- */
function bar(label,d,t){
  return '<div class="bar"><div class="nm" title="'+esc(label)+'">'+esc(label)+'</div><div class="track"><div class="fill" style="width:'+pct(d,t)+'%"></div></div><div class="vl"><b>'+fmtp(d,t)+'</b> '+d+'/'+t+'</div></div>';
}
function cellHtml(c){
  var cls=c.s,txtv=c.s==='d'?'V':c.s==='f'?'X':c.s==='o'?'?':'';
  var tip=c.s==='d'?'已完成':c.s==='f'?'不合格':c.s==='a'?(c.slash?'斜線＝不存在（不計入）':'不適用（不計入）'):c.s==='o'?'無法辨識：'+c.raw:'未完成';
  return '<div class="c '+cls+'" title="'+esc(tip)+'">'+txtv+'</div>';
}
function heatmap(st){
  var h='<div class="scroll"><table class="heat"><thead><tr><th class="rl"></th>'+st.racks.map(function(r,i){return '<th'+(st.perRack[i].exists?'':' class="ab" title="整欄斜線＝此 RACK 不存在"')+'>'+r.no+'</th>'}).join('')+'</tr></thead><tbody>';
  st.items.forEach(function(it,ix){
    var t=it.label.split('\n')[0];
    h+='<tr class="itm"><th colspan="'+(st.racks.length+1)+'">'+(ix+1)+'. '+esc(t.length>40?t.slice(0,40)+'…':t)+'</th></tr>';
    it.duts.forEach(function(d){
      h+='<tr><th class="rl">'+esc(d.label)+'</th>'+d.cells.map(function(c){return '<td>'+cellHtml(c)+'</td>'}).join('')+'</tr>';
    });
  });
  h+='<tr class="itm"><th colspan="'+(st.racks.length+1)+'">RACK 完成度</th></tr>';
  h+='<tr class="sum"><th class="rl">完成</th>'+st.perRack.map(function(p){
    if(!p.exists)return '<td><div class="c a" title="不存在"></div></td>';
    var cls=p.complete?'d':(p.status==='partial'?'o':'t');
    return '<td><div class="c '+cls+'" title="'+p.d+'/'+p.applic+'">'+Math.round(p.d/p.applic*100)+'</div></td>'}).join('')+'</tr>';
  st.sigs.forEach(function(s){
    var short=(s.label.match(/Operator|施工/i)?'施工':s.label.match(/\bTE\b/)?'TE':s.label.match(/主管|Verify/i)?'主管':s.label).slice(0,6);
    h+='<tr class="sg"><th class="rl" title="'+esc(s.label)+'">'+esc(short)+'簽</th>'+s.vals.map(function(v,i){
      if(s.slash[i])return '<td><div class="c a" title="斜線＝不存在"></div></td>';
      return '<td><div class="c '+(v?'d':'t')+'" title="'+esc(v||'未簽')+'">'+(v?'✓':'')+'</div></td>'}).join('')+'</tr>';
  });
  h+='</tbody></table></div>';
  h+='<div class="legend"><span><i style="background:var(--ok)"></i>V 已完成</span><span><i style="background:var(--todo)"></i>空白＝未完成</span><span><i style="background:var(--bad)"></i>X／NG</span><span><i class="hat"></i>斜線／N/A＝不存在（不計入）</span><span><i style="background:var(--warn)"></i>? 無法辨識 / 部分完成</span><span><i style="background:#e0e7ff"></i>✓ 已簽名</span></div>';
  return h;
}
function rangeStr(nums){
  nums=nums.slice().sort(function(a,b){return a-b});var out=[],s=null,p=null;
  nums.forEach(function(n){if(s===null){s=p=n}else if(n===p+1){p=n}else{out.push(s===p?''+s:s+'–'+p);s=p=n}});
  if(s!==null)out.push(s===p?''+s:s+'–'+p);return out.join(', ');
}
function missingRows(stations){
  var rows=[];
  stations.forEach(function(st){
    st.perRack.forEach(function(p,i){
      if(!p.missing.length&&!p.fails.length)return;
      var byItem=[],map=new Map();
      p.missing.forEach(function(m){
        if(!map.has(m.it)){map.set(m.it,{it:m.it,nums:[],fail:[],oth:[]});byItem.push(map.get(m.it))}
        var g=map.get(m.it);
        if(m.fail)g.fail.push(m.d.no);else{g.nums.push(m.d.no);if(m.raw)g.oth.push(m.d.no+'='+m.raw)}
      });
      rows.push({st:st,rack:st.racks[i],p:p,byItem:byItem,total:p.t-p.a-p.d});
    });
  });
  return rows;
}
function csvDownload(stations){
  var lines=['月份,站位工作表,站位編號,RACK,DUT,改造項目,狀態,Excel儲存格,來源檔案'];
  var q=function(s){return '"'+String(s==null?'':s).replace(/"/g,'""').replace(/\n/g,' ')+'"'};
  stations.forEach(function(st){
    st.items.forEach(function(it){
      it.duts.forEach(function(d){
        d.cells.forEach(function(c,i){
          if(c.s==='d'||c.s==='a')return;
          lines.push([st.ym,st.sheet,st.station,st.racks[i].label,d.label,(it.label||'').split('\n')[0],c.s==='f'?'不合格':c.s==='o'?'無法辨識('+c.raw+')':'未完成',colName(st.racks[i].c)+d.row,st.file].map(q).join(','));
        });
      });
    });
  });
  var blob=new Blob(['\ufeff'+lines.join('\r\n')],{type:'text/csv;charset=utf-8'});
  var a=document.createElement('a');a.href=URL.createObjectURL(blob);a.download='未完成清單.csv';document.body.appendChild(a);a.click();setTimeout(function(){a.remove();URL.revokeObjectURL(a.href)},500);
}
function chipBtn(attr,val,label,on,sub){return '<button class="tab'+(on?' on':'')+'" '+attr+'="'+esc(val)+'">'+esc(label)+(sub?' <span class="sub">'+esc(sub)+'</span>':'')+'</button>'}

function render(){
  paintUpdated();
  var all=allStations();
  var up=$('#savestat');
  if(up)up.textContent=viewMode==='local'
    ?(notice||'檔案只在這個瀏覽器裡試算，重新整理後會回到線上統計。')
    :'選擇 Excel 後只在這個瀏覽器裡試算，不會上傳，也不會改到線上統計。';
  var out=$('#out');
  if(!all.length){
    if(loading){out.innerHTML='';return}
    var msg=viewMode==='local'?'還沒有上傳檔案。':'目前沒有已發布的統計。';
    var errs='';
    files.forEach(function(f){
      if(f.error)errs+='<li>'+esc(f.name)+'：'+esc(f.error)+'</li>';
      (f.skipped||[]).forEach(function(x){errs+='<li>'+esc(f.name)+' › '+esc(x)+'</li>'});
    });
    out.innerHTML='<div class="card empty">'+msg+'</div>'+(errs?'<section class="card"><h2>無法讀取的檔案</h2><ul class="warns">'+errs+'</ul></section>':'');
    return;
  }
  var inFile=all.filter(function(s){return fFile==='all'||s.file===fFile});
  var fs=inFile.filter(function(s){return fStn==='all'||stnKey(s)===fStn});
  setDisp(fs);
  var h='';
  if(viewMode==='local')h+='<section class="card localbanner"><p>目前檢視的是你自行上傳的 Excel，只在這個瀏覽器裡，不會改到線上統計。</p><button type="button" class="sm" id="backpub">返回線上統計</button></section>';

  /* 檔案管理：以檔案為分類。線上統計是唯讀的。 */
  var title=viewMode==='local'?'本機上傳的檔案':'資料檔案';
  var clearBtn=viewMode==='local'?'<button class="sm danger noprint" id="clearall">全部清除</button>':'';
  h+='<section class="card"><h2>'+title+' <small>'+files.length+' 個檔案 · '+all.length+' 張站位工作表</small><span style="flex:1"></span>'+clearBtn+'</h2>';
  files.forEach(function(f){
    var fa=agg(f.stations),on=fFile===f.name;
    var sub=f.stations.length?(f.stations.map(function(s){return esc(s.sheet)}).join('、')+' · '+fmtp(fa.done,fa.applic)+'（'+fa.done+'/'+fa.applic+'）'+(f.size?' · '+Math.round(f.size/1024)+' KB':'')):(esc(f.error||((f.skipped||[]).join('；'))||'沒有可統計的工作表'));
    var delBtn=viewMode==='local'?'<button class="sm danger noprint" data-del="'+esc(f.name)+'" aria-label="刪除 '+esc(f.name)+'">刪除</button>':'';
    h+='<div class="frow'+(on?' on':'')+'"><div class="fn"><button class="fnbtn" data-fl="'+esc(f.name)+'"><div class="fname" title="'+esc(f.name)+'">📄 '+esc(f.name)+'</div><div class="fsub">'+sub+'</div></button></div>'+delBtn+'</div>';
  });
  h+='</section>';

  /* 篩選列：檔案 + 站位 */
  var stKeys=[],seen={};
  inFile.forEach(function(s){var k=stnKey(s);if(!seen[k]){seen[k]=1;stKeys.push(s)}});
  var cntSheet={};stKeys.forEach(function(s){cntSheet[s.sheet]=(cntSheet[s.sheet]||0)+1});
  h+='<section class="card filter"><h2>檢視範圍 <small>下方所有統計都會跟著切換</small></h2>'+
    '<div class="flab">檔案</div><div class="tabs">'+chipBtn('data-fl','all','全部檔案',fFile==='all',all.length+' 站')+files.map(function(f){return chipBtn('data-fl',f.name,f.name,fFile===f.name,f.stations.length+' 站')}).join('')+'</div>'+
    '<div class="flab">站位</div><div class="tabs">'+chipBtn('data-sn','all','全部站位',fStn==='all')+stKeys.map(function(s){var k=stnKey(s);return chipBtn('data-sn',k,cntSheet[s.sheet]>1?k:s.sheet,fStn===k)}).join('')+'</div>'+
    '<p class="cur">目前：<b>'+esc(fFile==='all'?'全部檔案':fFile)+'</b> · <b>'+esc(fStn==='all'?'全部站位':fStn)+'</b> · '+fs.length+' 張工作表</p></section>';

  if(!fs.length){out.innerHTML=h+'<div class="card empty">此條件沒有資料</div>';return}

  var T=agg(fs),overall=pct(T.done,T.applic);

  /* 各檔案摘要 */
  if(files.length>1&&fStn==='all'){
    h+='<section class="card"><h2>各檔案摘要 <small>點一列可切換到該檔案</small></h2><div class="scroll"><table><thead><tr><th>檔案</th><th class="n">站位</th><th class="n">完成 / 應完成</th><th class="n">%</th><th class="n">RACK 完成</th><th class="n">未完成</th><th class="n">X</th><th class="n">斜線</th></tr></thead><tbody>'+
    files.map(function(f){var a=agg(f.stations);
      return '<tr class="click'+(fFile===f.name?' sel':'')+'" data-fl="'+esc(f.name)+'"><td><b>'+esc(f.name)+'</b></td><td class="n">'+a.n+'</td><td class="n">'+a.done+' / '+a.applic+'</td><td class="n"><b>'+fmtp(a.done,a.applic)+'</b></td><td class="n">'+a.rc+' / '+a.rt+'</td><td class="n">'+(a.todo+a.oth)+'</td><td class="n">'+a.fail+'</td><td class="n">'+a.slash+'</td></tr>'}).join('')+
    (function(){var a=agg(all);return '<tr><td><b>合計</b></td><td class="n"><b>'+a.n+'</b></td><td class="n"><b>'+a.done+' / '+a.applic+'</b></td><td class="n"><b>'+fmtp(a.done,a.applic)+'</b></td><td class="n"><b>'+a.rc+' / '+a.rt+'</b></td><td class="n"><b>'+(a.todo+a.oth)+'</b></td><td class="n"><b>'+a.fail+'</b></td><td class="n"><b>'+a.slash+'</b></td></tr>'})()+
    '</tbody></table></div></section>';
  }

  /* 總覽 */
  h+='<section class="card"><h2>完成率 <small>'+fs.length+' 張工作表（'+esc(fFile==='all'?'全部檔案':fFile)+' · '+esc(fStn==='all'?'全部站位':fStn)+'）</small></h2><div class="hero"><div class="ring" style="--p:'+overall+'"><div><span><strong>'+overall.toFixed(1)+'%</strong><br><small>'+T.done+' / '+T.applic+'</small></span></div></div><div class="kpis">'+
   '<div class="kpi"><b>'+T.done+' / '+T.applic+'</b><span>已完成格數 / 應完成格數（已排除不存在 '+T.na+' 格）</span></div>'+
   '<div class="kpi"><b>'+T.rc+' / '+T.rt+'</b><span>完整完成的 RACK（不含斜線不存在的）</span></div>'+
   '<div class="kpi warn"><b>'+(T.todo+T.oth)+'</b><span>尚未完成格數</span></div>'+
   '<div class="kpi '+(T.fail?'bad':'')+'"><b>'+T.fail+'</b><span>不合格（X／NG）格數</span></div>'+
   '<div class="kpi"><b>'+fs.filter(function(s){return s.stat.applic&&s.stat.done>=s.stat.applic}).length+' / '+fs.length+'</b><span>100% 完成的站位</span></div>'+
   '<div class="kpi"><b>'+T.sig+' / '+T.rt+'</b><span>施工與 TE 都已簽名的 RACK</span></div>'+
   '</div></div></section>';
  /* 站位長條圖 */
  h+='<section class="card"><h2>各站位完成率 <small>已完成 / 應完成（不含斜線）</small></h2><div class="bars">'+fs.map(function(s){return bar(s.disp,s.stat.done,s.stat.applic)}).join('')+'</div>'+
    '<div class="scroll" style="margin-top:12px"><table><thead><tr><th>站位</th><th>檔案</th><th>月份</th><th>站位編號</th><th class="n">完成</th><th class="n">應完成</th><th class="n">%</th><th class="n">RACK 完成</th><th class="n">未完成</th><th class="n">X</th><th class="n">斜線</th></tr></thead><tbody>'+
    fs.map(function(s){return '<tr><td><b>'+esc(s.disp)+'</b></td><td>'+esc(s.file)+'</td><td style="white-space:nowrap">'+esc(s.ym||'—')+'</td><td style="white-space:nowrap">'+esc(s.station||'—')+'</td><td class="n">'+s.stat.done+'</td><td class="n">'+s.stat.applic+'</td><td class="n">'+fmtp(s.stat.done,s.stat.applic)+'</td><td class="n">'+s.rackStat.complete+' / '+s.rackStat.total+'</td><td class="n">'+(s.stat.todo+s.stat.oth)+'</td><td class="n">'+s.stat.fail+'</td><td class="n">'+s.stat.slash+'</td></tr>'}).join('')+
    '<tr><td><b>合計</b></td><td></td><td></td><td></td><td class="n"><b>'+T.done+'</b></td><td class="n"><b>'+T.applic+'</b></td><td class="n"><b>'+fmtp(T.done,T.applic)+'</b></td><td class="n"><b>'+T.rc+' / '+T.rt+'</b></td><td class="n"><b>'+(T.todo+T.oth)+'</b></td><td class="n"><b>'+T.fail+'</b></td><td class="n"><b>'+T.slash+'</b></td></tr></tbody></table></div></section>';
  /* 表頭資訊 */
  h+='<section class="card"><h2>表頭資訊 <small>讀自每張工作表的第 3 列</small></h2><div class="scroll"><table><thead><tr><th>站位</th><th>站位編號</th><th>年度</th><th>月份</th><th>班別</th><th class="n">RACK（存在/全部）</th><th class="n">項目數</th><th class="n">DUT 列數</th><th>來源檔案</th></tr></thead><tbody>'+
    fs.map(function(s){var nd=s.items.reduce(function(a,it){return a+it.duts.length},0);return '<tr><td><b>'+esc(s.disp)+'</b></td><td style="white-space:nowrap">'+esc(s.station||'—')+'</td><td>'+esc(s.info.year||'—')+'</td><td>'+esc(s.info.month||'—')+'</td><td>'+esc(s.info.shift||'—')+'</td><td class="n">'+s.rackStat.total+' / '+s.rackStat.all+'</td><td class="n">'+s.items.length+'</td><td class="n">'+nd+'</td><td>'+esc(s.file)+'</td></tr>'}).join('')+'</tbody></table></div>'+
    (fs[0].title?'<p style="margin:10px 0 0;color:var(--mut);font-size:13px">'+esc(fs[0].title)+'</p>':'')+'</section>';
  /* 熱圖 */
  if(selStation>=fs.length)selStation=0;
  var cur=fs[selStation];
  h+='<section class="card"><h2>RACK 熱圖 <small>列 = DUT，欄 = RACK</small></h2><div class="tabs">'+fs.map(function(s,i){return '<button class="tab '+(i===selStation?'on':'')+'" data-st="'+i+'">'+esc(s.disp)+' · '+Math.round(s.stat.pct)+'%</button>'}).join('')+'</div>'+
    '<p style="margin:0 0 8px;font-size:13px;color:var(--mut)">'+esc(cur.station||cur.sheet)+(cur.file?' · '+esc(cur.file):'')+(MLABEL(cur.ym)?' · '+esc(MLABEL(cur.ym)):'')+' · '+cur.rackStat.complete+' / '+cur.rackStat.total+' 個 RACK 完成'+(cur.rackStat.partial?'，'+cur.rackStat.partial+' 個部分完成':'')+(cur.rackStat.absent?'，'+cur.rackStat.absent+' 個 RACK 不存在（斜線）':'')+'</p>'+heatmap(cur)+
    (cur.notes?'<details><summary>顯示表單備註</summary><div class="notes">'+esc(cur.notes)+'</div></details>':'')+'</section>';
  /* 每 RACK 表 */
  var mx=0;fs.forEach(function(s){mx=Math.max(mx,s.racks.length)});
  h+='<section class="card"><h2>各站位 RACK 完成度表 <small>每格 = 已完成 DUT / 應完成 DUT；斜線 = 不存在</small></h2><div class="scroll"><table><thead><tr><th>站位</th>'+(function(){var x='';for(var i=1;i<=mx;i++)x+='<th class="n">R'+i+'</th>';return x})()+'</tr></thead><tbody>'+
    fs.map(function(s){var byNo={};s.racks.forEach(function(r,i){byNo[r.no]=s.perRack[i]});var x='<tr><td><b>'+esc(s.disp)+'</b></td>';
      for(var i=1;i<=mx;i++){var p=byNo[i];if(!p){x+='<td class="n" style="color:#c0c6d0">–</td>';continue}
        if(!p.exists){x+='<td class="n"><span class="pill hatp" title="不存在">／</span></td>';continue}
        var cls=p.complete?'ok':(p.status==='partial'?'warn':'mut');x+='<td class="n"><span class="pill '+cls+'">'+p.d+'/'+p.applic+'</span></td>'}
      return x+'</tr>'}).join('')+'</tbody></table></div></section>';
  /* 項目 */
  h+='<section class="card"><h2>各改造項目統計</h2>';
  var itemKeys=[],imap={};
  fs.forEach(function(s){s.items.forEach(function(it){var k=(it.label||'').replace(/\s+/g,' ').trim();if(!imap[k]){imap[k]={label:it.label,tool:it.tool,std:it.std,per:[],t:0,d:0,a:0};itemKeys.push(k)}var g=imap[k];g.per.push({s:s,it:it});g.t+=it.stat.t;g.d+=it.stat.d;g.a+=it.stat.a})});
  itemKeys.forEach(function(k,ix){
    var g=imap[k],parts=g.label.split('\n'),zh=parts[0],en=parts.slice(1).join('\n');
    var m=0;g.per.forEach(function(q){m=Math.max(m,q.it.duts.length)});
    h+='<div class="item"><p class="t">'+(ix+1)+'. '+esc(zh)+'</p>'+(en?'<p class="en">'+esc(en)+'</p>':'')+
      '<p class="meta">'+(g.tool?'工具：'+esc(g.tool.replace(/\n/g,' / '))+'　':'')+(g.std?'<br>判定標準：'+esc(g.std.replace(/\n/g,' / ')):'')+'</p>'+
      bar('全部',g.d,g.t-g.a)+
      '<details><summary>各站位／各 DUT 明細</summary><div class="scroll"><table><thead><tr><th>站位</th><th class="n">完成</th><th class="n">%</th>'+(function(){var x='';for(var i=1;i<=m;i++)x+='<th class="n">DUT'+i+'</th>';return x})()+'</tr></thead><tbody>'+
      g.per.map(function(q){var byNo={};q.it.duts.forEach(function(d){byNo[d.no]=d});
        var x='<tr><td><b>'+esc(q.s.disp)+'</b></td><td class="n">'+q.it.stat.d+'/'+(q.it.stat.t-q.it.stat.a)+'</td><td class="n">'+fmtp(q.it.stat.d,q.it.stat.t-q.it.stat.a)+'</td>';
        for(var i=1;i<=m;i++){var d=byNo[i];x+='<td class="n">'+(d?d.stat.d+'/'+(d.stat.t-d.stat.a):'–')+'</td>'}return x+'</tr>'}).join('')+'</tbody></table></div></details></div>';
  });
  h+='</section>';
  /* 未完成清單 */
  var shown=filterStation==='all'?fs:fs.filter(function(s){return s.disp===filterStation});
  var rows=missingRows(shown),cellsMissing=rows.reduce(function(a,r){return a+r.total},0);
  h+='<section class="card"><h2>尚未完成清單 <small>'+rows.length+' 個 RACK · '+cellsMissing+' 格（不含斜線）</small></h2><div class="row noprint"><select id="fsel"><option value="all">全部站位</option>'+fs.map(function(s){return '<option value="'+esc(s.disp)+'"'+(s.disp===filterStation?' selected':'')+'>'+esc(s.disp)+'</option>'}).join('')+'</select><button class="sm" id="csv">⬇ 下載 CSV（逐格）</button><button class="sm" id="print">列印</button></div>';
  if(!rows.length)h+='<div class="empty">🎉 沒有未完成的項目</div>';
  else h+='<div class="scroll"><table><thead><tr><th>站位</th><th>RACK</th><th>未完成 DUT</th><th class="n">格數</th><th>簽章</th></tr></thead><tbody>'+rows.map(function(r){
    var d=r.byItem.map(function(g){var s=(g.nums.length===g.it.duts.length&&!g.fail.length?'全部（DUT 1–'+g.it.duts.length+'）':'DUT '+rangeStr(g.nums));
      if(g.fail.length)s+=(g.nums.length?'；':'')+'<span class="pill bad">X: DUT '+rangeStr(g.fail)+'</span>';
      if(g.oth.length)s+=' <span class="pill warn">'+esc(g.oth.join(', '))+'</span>';
      return (r.byItem.length>1?'項目 '+(r.st.items.indexOf(g.it)+1)+'：':'')+s}).join('<br>');
    var sg=r.st.sigs.length?(r.p.signedAll?'<span class="pill ok">已簽</span>':(r.p.sig.some(function(v){return v})?'<span class="pill warn">部分</span>':'<span class="pill mut">未簽</span>')):'—';
    return '<tr><td><b>'+esc(r.st.disp)+'</b></td><td style="white-space:nowrap">'+esc(r.rack.label)+'</td><td>'+d+'</td><td class="n">'+r.total+'</td><td>'+sg+'</td></tr>'}).join('')+'</tbody></table></div>';
  h+='</section>';
  /* 簽章與異常 */
  var ar=[];
  fs.forEach(function(s){s.warns.forEach(function(w){ar.push('<li><b>'+esc(s.disp)+'</b>：'+esc(w)+'</li>')})});
  var skipped=[];files.forEach(function(f){(f.skipped||[]).forEach(function(x){skipped.push('<li>'+esc(f.name)+' › '+esc(x)+'（已略過）</li>')});if(f.error)skipped.push('<li>'+esc(f.name)+'：'+esc(f.error)+'</li>')});
  h+='<section class="card"><h2>簽章與資料檢查 <small>自動偵測的異常</small></h2>'+
    '<div class="scroll"><table><thead><tr><th>站位</th><th>簽章列</th><th class="n">已簽 RACK</th></tr></thead><tbody>'+
    fs.map(function(s){return s.sigs.map(function(g){var n=g.vals.filter(function(v,i){return v!==''&&!g.slash[i]}).length;var names={};g.vals.forEach(function(v,i){if(v&&!g.slash[i])names[v]=(names[v]||0)+1});
      var nm=Object.keys(names).map(function(k){return esc(k)+'×'+names[k]}).join('、');
      return '<tr><td><b>'+esc(s.disp)+'</b></td><td>'+esc(g.label)+(nm?'<br><span class="mut" style="font-size:12px">'+nm+'</span>':'')+'</td><td class="n">'+(n?'<span class="pill ok">':'<span class="pill mut">')+n+' / '+s.rackStat.total+'</span></td></tr>'}).join('')}).join('')+'</tbody></table></div>'+
    '<ul class="warns" style="margin-top:12px">'+(ar.join('')||'<li>沒有偵測到異常</li>')+skipped.join('')+'</ul></section>';
  out.innerHTML=h;
  window.__summary=fs.map(function(s){return {sheet:s.sheet,station:s.station,ym:s.ym,file:s.file,done:s.stat.done,applic:s.stat.applic,total:s.stat.tot,slash:s.stat.slash,pct:s.stat.pct,racksComplete:s.rackStat.complete,racks:s.rackStat.total,racksAll:s.rackStat.all,fail:s.stat.fail,na:s.stat.na}});
  window.__overall={done:T.done,applic:T.applic,pct:overall,slash:T.slash};
}

/* ---------- 事件 ---------- */
var drop=$('#drop'),inp=$('#file');
drop.addEventListener('click',function(){inp.click()});
drop.addEventListener('keydown',function(e){if(e.key==='Enter'||e.key===' '){e.preventDefault();inp.click()}});
inp.addEventListener('change',function(){if(inp.files.length)addFiles(inp.files);inp.value=''});
['dragenter','dragover'].forEach(function(ev){drop.addEventListener(ev,function(e){e.preventDefault();drop.classList.add('over')})});
['dragleave','drop'].forEach(function(ev){drop.addEventListener(ev,function(e){e.preventDefault();drop.classList.remove('over')})});
drop.addEventListener('drop',function(e){if(e.dataTransfer&&e.dataTransfer.files.length)addFiles(e.dataTransfer.files)});
document.addEventListener('click',function(e){
  var t=e.target.closest?e.target.closest('[data-del],[data-fl],[data-sn],[data-st],#clearall,#csv,#print,#backpub'):null;
  if(!t)return;
  var d=t.dataset||{};
  if(d.del!=null){
    if(viewMode!=='local')return;
    if(!confirm('從本機預覽刪除「'+d.del+'」？線上統計不會改變。'))return;
    for(var i=files.length-1;i>=0;i--)if(files[i].name===d.del)files.splice(i,1);
    notice='已從本機預覽刪除 '+d.del;fixFilters();render();
  }else if(t.id==='clearall'){
    if(viewMode!=='local')return;
    if(!confirm('清除本機預覽的 '+files.length+' 個檔案？線上統計不會改變。'))return;
    localFiles.splice(0,localFiles.length);files=localFiles;notice='已清除本機預覽';fFile='all';fStn='all';fixFilters();render();
  }else if(t.id==='backpub'){
    viewMode='published';files=publishedFiles;notice='';fixFilters();render();
  }else if(d.fl!=null||d.sn!=null){
    if(d.fl!=null)fFile=d.fl;
    if(d.sn!=null)fStn=d.sn;
    if(d.fl!=null&&d.sn==null&&fStn!=='all'&&!allStations().some(function(s){return stnKey(s)===fStn&&(fFile==='all'||s.file===fFile)}))fStn='all';
    selStation=0;filterStation='all';render();
  }else if(d.st!=null){selStation=+d.st;render()}
  else if(t.id==='csv'){var all=allStations().filter(function(s){return (fFile==='all'||s.file===fFile)&&(fStn==='all'||stnKey(s)===fStn)});setDisp(all);csvDownload(filterStation==='all'?all:all.filter(function(s){return s.disp===filterStation}))}
  else if(t.id==='print')window.print();
});
document.addEventListener('change',function(e){if(e.target.id==='fsel'){filterStation=e.target.value;render()}});
window.__addFiles=addFiles;

/* ---------- 啟動：讀取已發布的 summary.json ---------- */
fetch('summary.json?v='+Date.now(),{cache:'no-store'}).then(function(r){
  if(!r.ok)throw new Error('HTTP '+r.status);
  return r.json();
}).then(function(data){
  generatedAt=data&&data.generatedAt||'';
  publishedFiles=((data&&data.files)||[]).map(function(f){
    f.skipped=f.skipped||[];
    f.stations=(f.stations||[]).filter(function(s){
      try{FixtureParse.analyze(s);return true}catch(e){f.skipped.push((s.sheet||'工作表')+'：統計失敗');return false}
    });
    return f;
  });
  publishedFiles.sort(function(a,b){return a.name<b.name?-1:1});
  files=publishedFiles;viewMode='published';
}).catch(function(){
  generatedAt='';publishedFiles=[];files=publishedFiles;viewMode='published';
  var el=$('#updated');
  if(el)el.textContent='資料更新時間：無法讀取線上統計';
}).then(function(){
  loading=false;window.__ready=true;render();
});
})();
