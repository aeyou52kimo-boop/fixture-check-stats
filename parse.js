/* 治具檢查表解析。瀏覽器手動上傳與發布腳本共用這一份規則。 */
(function (root) {
'use strict';
var pct=function(a,b){return b?Math.round(a/b*1000)/10:0};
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

  root.FixtureParse = { parseBuffer: parseBuffer, analyze: analyze };
})(typeof window !== 'undefined' ? window : globalThis);
