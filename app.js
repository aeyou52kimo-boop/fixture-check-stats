(function(){
'use strict';
var $=function(s){return document.querySelector(s)};
var esc=function(s){return String(s==null?'':s).replace(/[&<>"']/g,function(c){return{'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]})};
var pct=function(a,b){return b?Math.round(a/b*1000)/10:0};
var fmtp=function(a,b){return b?(Math.round(a/b*1000)/10).toFixed(1)+'%':'—'};

/* ---------- 解析 ---------- */
var PASS=/^(v|o|✓|✔|√|☑|pass|ok|y)$/i, FAIL=/^(x|✗|✘|×|ng|fail)$/i, NA=/^(n\/a|na|\/|／|-|—|n\.a\.)$/i;
function classify(v){
  if(v==null)return {s:'t',raw:''};
  var t=String(v).trim(); if(t==='')return {s:'t',raw:''};
  var k=t.replace(/[【】\[\]\(\)\s]/g,'');
  if(k==='O/V'||k==='V/O')return {s:'d',raw:t};
  if(PASS.test(k))return {s:'d',raw:t};
  if(FAIL.test(k))return {s:'f',raw:t};
  if(NA.test(k))return {s:'a',raw:t};
  return {s:'o',raw:t};
}
function txt(ws,r,c){var x=ws[XLSX.utils.encode_cell({r:r,c:c})];if(!x||x.v==null)return '';return String(x.w!=null&&typeof x.v!=='string'?x.w:x.v).trim()}
function colName(c){return XLSX.utils.encode_col(c)}

function parseHeaderInfo(text){
  var g=function(re){var m=text.match(re);return m?m[1].trim():''};
  return {
    year:g(/(?:年度|year)[^0-9]{0,14}?(\d{4})/i),
    month:g(/(?:月份|mon?ths?)[^0-9]{0,14}?(\d{1,2})/i),
    shift:g(/(?:班別|shift\)?)\s*\)?\s*[：:]\s*(.+?)(?=\s{2,}|站位|$)/i),
    station:g(/(?:站位編號|number\)?)\s*\)?\s*[：:]\s*(\S+)/i)
  };
}

function parseSheet(ws,name,file,slash){
  if(!ws||!ws['!ref'])return {skip:'空白工作表'};
  var rg=XLSX.utils.decode_range(ws['!ref']);
  // 找表頭列：含 RACK n 的欄位 >= 2
  var hr=-1,racks=[];
  for(var r=rg.s.r;r<=Math.min(rg.e.r,rg.s.r+40)&&hr<0;r++){
    var cs=[];
    for(var c=rg.s.c;c<=rg.e.c;c++){var t=txt(ws,r,c);var m=t.match(/^rack\s*[-_#]?\s*(\d+)$/i);if(m)cs.push({c:c,label:'RACK '+m[1],no:+m[1]})}
    if(cs.length>=2){hr=r;racks=cs}
  }
  if(hr<0)return {skip:'找不到 RACK 表頭列'};
  // 表頭資訊（表頭列以上）
  var above=[],title='';
  for(var r2=rg.s.r;r2<hr;r2++){for(var c2=rg.s.c;c2<=rg.e.c;c2++){var t2=txt(ws,r2,c2);if(t2){above.push(t2);if(!title&&!/(年度|year)/i.test(t2))title=t2}}}
  var info=parseHeaderInfo(above.join('\n'));
  // 資料列：E 欄（或表頭左側任一欄）為 DUT n
  var firstRack=racks[0].c, dutCol=-1;
  for(var cc=rg.s.c;cc<firstRack&&dutCol<0;cc++){
    for(var rr=hr+1;rr<=rg.e.r;rr++){if(/^dut\s*\d+/i.test(txt(ws,rr,cc))){dutCol=cc;break}}
  }
  if(dutCol<0)return {skip:'找不到 DUT 列'};
  var items=[],cur=null,lastNo=1e9,lastDutRow=hr,extra=0;
  var itemCols=[]; for(var ic=rg.s.c;ic<dutCol;ic++)itemCols.push(ic);
  var cells={}; // key r -> array by rack idx
  for(var r3=hr+1;r3<=rg.e.r;r3++){
    var dl=txt(ws,r3,dutCol), dm=dl.match(/^dut\s*(\d+)/i);
    if(!dm){ // 非 DUT 列：如果在資料區中間且有標記，記為額外列
      continue;
    }
    var no=+dm[1];
    var a=txt(ws,r3,rg.s.c); // 改造項目（合併儲存格，只有第一列有值）
    var tool=itemCols.length>2?txt(ws,r3,rg.s.c+2):'';
    var std=itemCols.length>3?txt(ws,r3,rg.s.c+3):'';
    if(!cur||a||no<=lastNo&&no===1){
      cur={label:a||('項目 '+(items.length+1)),tool:tool,std:std,duts:[],row0:r3+1};
      items.push(cur);
    }
    if(tool&&!cur.tool)cur.tool=tool; if(std&&!cur.std)cur.std=std;
    lastNo=no;lastDutRow=r3;
    var row=racks.map(function(rk){var cl=classify((ws[XLSX.utils.encode_cell({r:r3,c:rk.c})]||{}).v);if(slash&&slash.has(r3+','+rk.c))cl={s:'a',slash:true,raw:cl.raw};return cl});
    cur.duts.push({label:'DUT '+no,no:no,row:r3+1,cells:row});
  }
  // 簽章／備註列：最後一個 DUT 列之後
  var sigs=[],notes='';
  for(var r4=lastDutRow+1;r4<=rg.e.r;r4++){
    var A=txt(ws,r4,rg.s.c),B=txt(ws,r4,rg.s.c+1);
    var vals=racks.map(function(rk){return txt(ws,r4,rk.c)});
    var anyv=vals.some(function(v){return v!==''});
    if(A.length>60||/^備註|^remarks?/i.test(A)){notes+=(notes?'\n\n':'')+A;continue}
    var label=(B||A).replace(/[：:]\s*$/,'').replace(/\s+/g,' ');
    if(/主管確認|主管簽|\bVerify\b/i.test(label)) continue; // 主管簽名略過，不列入統計或檢查
    if(label||anyv)sigs.push({label:label||'（未命名列）',group:A&&B?A:'',row:r4+1,vals:vals,slash:racks.map(function(rk){return !!(slash&&slash.has(r4+','+rk.c))})});
  }
  var key=info.station||name;
  var ym=(info.year&&info.month)?(info.year+'-'+('0'+info.month).slice(-2)):'';
  return {sheet:name,file:file,title:title,info:info,racks:racks,items:items,sigs:sigs,notes:notes,
          station:info.station||'',key:key,ym:ym,dutCol:colName(dutCol),firstRackCol:colName(firstRack),headerRow:hr+1,
          lastDutRow:lastDutRow+1};
}

/* ---------- 統計 ---------- */
function analyze(st){
  var R=st.racks.length,tot=0,done=0,fail=0,na=0,oth=0,todo=0,slashN=0;
  var perRack=st.racks.map(function(){return {d:0,t:0,f:0,a:0,o:0,todo:0,missing:[],fails:[],others:[]}});
  st.items.forEach(function(it){
    it.stat={d:0,t:0,f:0,a:0,o:0,todo:0};
    it.duts.forEach(function(d){
      d.stat={d:0,t:0,a:0};
      d.cells.forEach(function(c,i){
        var p=perRack[i];
        tot++;it.stat.t++;p.t++;d.stat.t++;
        if(c.s==='d'){done++;it.stat.d++;p.d++;d.stat.d++}
        else if(c.s==='f'){fail++;it.stat.f++;p.f++;p.fails.push({it:it,d:d,raw:c.raw})}
        else if(c.s==='a'){na++;it.stat.a++;p.a++;d.stat.a++;if(c.slash)slashN++}
        else if(c.s==='o'){oth++;it.stat.o++;p.o++;p.others.push({it:it,d:d,raw:c.raw});p.missing.push({it:it,d:d,raw:c.raw})}
        else{todo++;it.stat.todo++;p.todo++;p.missing.push({it:it,d:d,raw:''})}
        if(c.s==='f')p.missing.push({it:it,d:d,raw:c.raw,fail:true});
      });
    });
  });
  var applic=tot-na;
  st.perRack=perRack;
  st.stat={tot:tot,done:done,fail:fail,na:na,slash:slashN,oth:oth,todo:todo,applic:applic,pct:pct(done,applic)};
  // RACK 完成狀態
  var complete=0,partial=0,none=0;
  perRack.forEach(function(p,i){
    var ap=p.t-p.a;
    p.applic=ap;
    p.exists=ap>0;
    p.complete=ap>0&&p.d===ap;
    p.status=!p.exists?'absent':p.complete?'complete':(p.d>0||p.f>0?'partial':'none');
    if(p.exists){if(p.complete)complete++;else if(p.status==='partial')partial++;else none++}
    p.sig=st.sigs.map(function(s){return s.vals[i]});
    p.signedAll=p.exists&&st.sigs.length>0&&st.sigs.every(function(s){return s.slash[i]||s.vals[i]!==''});
  });
  var existing=perRack.filter(function(p){return p.exists}).length;
  st.rackStat={complete:complete,partial:partial,none:none,total:existing,absent:R-existing,all:R};
  st.itemCount=st.items.length;
  // 異常偵測
  var w=[];
  var emptySig=st.sigs.filter(function(s){return s.vals.every(function(v,i){return v===''||s.slash[i]})});
  emptySig.forEach(function(s){w.push('「'+s.label+'」整列都沒有簽名（'+st.rackStat.total+' 個存在的 RACK 全空）')});
  var sigRows=st.sigs.filter(function(s){return s.vals.some(function(v,i){return v!==''&&!s.slash[i]})});
  var compNoSig=0,sigNoComp=0;
  perRack.forEach(function(p,i){
    if(sigRows.length&&p.exists){
      var hasSig=sigRows.some(function(s){return s.vals[i]!==''});
      if(p.complete&&!hasSig)compNoSig++;
      if(!p.complete&&hasSig)sigNoComp++;
    }
  });
  if(compNoSig)w.push(compNoSig+' 個 RACK 的 DUT 都已打 V，但沒有任何簽名');
  if(sigNoComp)w.push(sigNoComp+' 個 RACK 已有簽名，但 DUT 尚未全部完成');
  if(st.stat.fail)w.push(st.stat.fail+' 格標記為 X／NG（不合格）');
  if(st.stat.oth)w.push(st.stat.oth+' 格是無法辨識的標記（算未完成）');
  if(st.stat.slash)w.push(st.stat.slash+' 格以斜線標示為「不存在」（不計入統計）；其中 '+st.rackStat.absent+' 個 RACK 整欄不存在');
  if(st.stat.na-st.stat.slash>0)w.push((st.stat.na-st.stat.slash)+' 格填 N/A 或 /（不適用，不計入分母）');
  if(st.stat.done===0&&st.stat.fail===0&&st.stat.applic>0)w.push('整張工作表沒有任何標記，視為尚未開始');
  st.warns=w;
}
/* ---------- 斜線（不存在）偵測：直接讀 xlsx 內的 styles.xml ---------- */
function getSlashMap(buf){
  try{
    if(!window.fflate)return null;
    var z=fflate.unzipSync(new Uint8Array(buf),{filter:function(f){return /^xl\/(styles\.xml|workbook\.xml|_rels\/workbook\.xml\.rels|worksheets\/[^\/]+\.xml)$/.test(f.name)}});
    var td=function(n){return z[n]?fflate.strFromU8(z[n]):null};
    var P=new DOMParser(),sx=td('xl/styles.xml'),wx=td('xl/workbook.xml'),rx=td('xl/_rels/workbook.xml.rels');
    if(!sx||!wx||!rx)return null;
    var sd=P.parseFromString(sx,'text/xml');
    var on=function(x){return x==='1'||x==='true'};
    var bs=sd.getElementsByTagName('borders')[0];
    var borders=[].map.call(bs?bs.children:[],function(b){
      var d=b.getElementsByTagName('diagonal')[0],st=d&&d.getAttribute('style');
      return !!st&&st!=='none'&&(on(b.getAttribute('diagonalUp'))||on(b.getAttribute('diagonalDown')));
    });
    var cx=sd.getElementsByTagName('cellXfs')[0];
    var xf=[].map.call(cx?cx.children:[],function(x){return !!borders[+x.getAttribute('borderId')||0]});
    var rels={};[].forEach.call(P.parseFromString(rx,'text/xml').getElementsByTagName('Relationship'),function(r){rels[r.getAttribute('Id')]=r.getAttribute('Target')});
    var out={};
    [].forEach.call(P.parseFromString(wx,'text/xml').getElementsByTagName('sheet'),function(sh){
      var rid=sh.getAttribute('r:id')||sh.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships','id');
      var tg=rels[rid];if(!tg)return;
      var path=tg.charAt(0)==='/'?tg.slice(1):'xl/'+tg;
      var x=td(path);if(!x)return;
      var set=new Set(),re=/<c\s([^>]*?)\/?>/g,m;
      while((m=re.exec(x))){
        var a=m[1],rr=a.match(/\br="([A-Z]+)(\d+)"/),ss=a.match(/\bs="(\d+)"/);
        if(rr&&ss&&xf[+ss[1]]){var cc=XLSX.utils.decode_cell(rr[1]+rr[2]);set.add(cc.r+','+cc.c)}
      }
      out[sh.getAttribute('name')]=set;
    });
    return out;
  }catch(e){console.warn('slash parse failed',e);return null}
}

/* ---------- 瀏覽器內保存（IndexedDB） ---------- */
var db=null,persistOK=false;
function dbOpen(){return new Promise(function(res){
  try{var q=indexedDB.open('fixture-summary',1);
    q.onupgradeneeded=function(){q.result.createObjectStore('files',{keyPath:'name'})};
    q.onsuccess=function(){res(q.result)};q.onerror=function(){res(null)};q.onblocked=function(){res(null)}}catch(e){res(null)}})}
function dbTx(mode,fn){return new Promise(function(res){
  if(!db)return res(null);
  try{var tx=db.transaction('files',mode),st=tx.objectStore('files'),r=fn(st);
    tx.oncomplete=function(){res(r&&r.result!==undefined?r.result:true)};tx.onerror=tx.onabort=function(){res(null)}}catch(e){res(null)}})}
function dbAll(){return dbTx('readonly',function(s){return s.getAll()})}
function dbPut(rec){return dbTx('readwrite',function(s){return s.put(rec)})}
function dbDel(name){return dbTx('readwrite',function(s){return s.delete(name)})}
function dbClear(){return dbTx('readwrite',function(s){return s.clear()})}

/* ---------- 狀態 ---------- */
var files=[]; // {name,size,added,stations,skipped,error}
var selStation=0,filterStation='all',fFile='all',fStn='all',loading=true,notice='';
var MLABEL=function(ym){return ym?ym.replace(/^(\d{4})-(\d{2})$/,function(_,y,m){return y+' 年 '+(+m)+' 月'}):''};

function parseBuffer(name,buf){
  try{
    var wb=XLSX.read(new Uint8Array(buf),{type:'array'});
    var slash=getSlashMap(buf),st=[],sk=[];
    wb.SheetNames.forEach(function(n){
      var p=parseSheet(wb.Sheets[n],n,name,slash&&slash[n]);
      if(p.skip)sk.push(n+'：'+p.skip);else{analyze(p);st.push(p)}
    });
    return {name:name,stations:st,skipped:sk,slashAware:!!slash};
  }catch(e){return {name:name,stations:[],skipped:[],error:String(e&&e.message||e)}}
}
function readBuf(f){return new Promise(function(res){var fr=new FileReader();fr.onload=function(){res(fr.result)};fr.onerror=function(){res(null)};fr.readAsArrayBuffer(f)})}
function addFiles(list){
  $('#err').textContent='';notice='';
  var arr=Array.prototype.slice.call(list).filter(function(f){return /\.(xlsx|xlsm|xls)$/i.test(f.name)});
  if(!arr.length){$('#err').textContent='請選擇 .xlsx 或 .xls 檔案';return Promise.resolve()}
  return Promise.all(arr.map(function(f){return readBuf(f).then(function(buf){return {f:f,buf:buf}})})).then(function(rs){
    var errs=[],saved=0,replaced=0,saveFail=0,chain=Promise.resolve();
    rs.forEach(function(x){
      if(!x.buf){errs.push(x.f.name+'：讀取失敗');return}
      var r=parseBuffer(x.f.name,x.buf);
      if(r.error){errs.push(x.f.name+'：'+r.error);return}
      if(!r.stations.length){errs.push(x.f.name+'：沒有找到符合格式的站位工作表');return}
      r.size=x.f.size;r.added=Date.now();
      if(files.some(function(y){return y.name===r.name}))replaced++;
      files=files.filter(function(y){return y.name!==r.name});files.push(r);
      chain=chain.then(function(){return dbPut({name:r.name,size:r.size,added:r.added,lastModified:x.f.lastModified,buf:x.buf})}).then(function(ok){if(ok)saved++;else saveFail++});
    });
    return chain.then(function(){
      if(errs.length)$('#err').textContent=errs.join('\n');
      notice=(rs.length-errs.length)?('已加入 '+(rs.length-errs.length)+' 個檔案'+(replaced?'（其中 '+replaced+' 個同名檔案已更新）':'')+(saveFail?'；但無法保存在此瀏覽器（可能是無痕模式）':'；已保存在此瀏覽器'))+'':'';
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
  var all=allStations();
  var up=$('#savestat');
  up.textContent=loading?'讀取已保存的檔案中…':(files.length?(persistOK?'💾 檔案已保存在這支手機／瀏覽器，下次開啟仍會保留（'+files.length+' 個檔案）':'⚠️ 無法在此瀏覽器保存檔案，重新整理後會消失')+(notice?' · '+notice:''):(notice||''));
  var out=$('#out');
  if(!all.length){out.innerHTML=loading?'':'<div class="card empty">尚未載入任何檔案。上傳後會自動保存，下次開啟仍在。</div>';return}
  var inFile=all.filter(function(s){return fFile==='all'||s.file===fFile});
  var fs=inFile.filter(function(s){return fStn==='all'||stnKey(s)===fStn});
  setDisp(fs);
  var h='';

  /* 檔案管理：以檔案為分類 */
  h+='<section class="card"><h2>已保存的檔案 <small>'+files.length+' 個檔案 · '+all.length+' 張站位工作表</small><span style="flex:1"></span><button class="sm danger noprint" id="clearall">全部清除</button></h2>';
  files.forEach(function(f){
    var fa=agg(f.stations),on=fFile===f.name;
    h+='<div class="frow'+(on?' on':'')+'"><div class="fn"><button class="fnbtn" data-fl="'+esc(f.name)+'"><div class="fname" title="'+esc(f.name)+'">📄 '+esc(f.name)+'</div><div class="fsub">'+f.stations.map(function(s){return esc(s.sheet)}).join('、')+' · '+fmtp(fa.done,fa.applic)+'（'+fa.done+'/'+fa.applic+'）'+(f.size?' · '+Math.round(f.size/1024)+' KB':'')+'</div></button></div><button class="sm danger noprint" data-del="'+esc(f.name)+'" aria-label="刪除 '+esc(f.name)+'">刪除</button></div>';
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
  var skipped=[];files.forEach(function(f){f.skipped.forEach(function(x){skipped.push('<li>'+esc(f.name)+' › '+esc(x)+'（已略過）</li>')})});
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
  var t=e.target.closest?e.target.closest('[data-del],[data-fl],[data-sn],[data-st],#clearall,#csv,#print'):null;
  if(!t)return;
  var d=t.dataset||{};
  if(d.del!=null){
    if(!confirm('刪除「'+d.del+'」？'))return;
    files=files.filter(function(f){return f.name!==d.del});dbDel(d.del);notice='已刪除 '+d.del;fixFilters();render();
  }else if(t.id==='clearall'){
    if(!confirm('確定要清除全部 '+files.length+' 個檔案嗎？此動作無法復原。'))return;
    files=[];dbClear();notice='已全部清除';fFile='all';fStn='all';fixFilters();render();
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

/* ---------- 啟動：載入已保存的檔案 ---------- */
dbOpen().then(function(d){
  db=d;persistOK=!!d;
  if(navigator.storage&&navigator.storage.persist)try{navigator.storage.persist()}catch(e){}
  return d?dbAll():[];
}).then(function(recs){
  (recs||[]).forEach(function(r){
    var p=parseBuffer(r.name,r.buf);
    if(p.stations.length){p.size=r.size;p.added=r.added;files.push(p)}
  });
  files.sort(function(a,b){return a.name<b.name?-1:1});
  loading=false;window.__ready=true;render();
});
})();
