'use strict';
var invoiceState = { method:'year', limits:[30,90,180,360], file:null, results:null };
function invoiceEscape(s) { return String(s == null ? '' : s).replace(/[&<>"']/g,function(c){return {'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c];}); }
function invoiceInit() {
  var input=document.getElementById('inv-base-date');
  if(!input.value) input.value=new Date().getFullYear()+'-12-31';
  invoiceRenderBuckets();
}
function invoiceInvalidate(){invoiceState.results=null;}
function invoiceSelectMethod(method){
  invoiceState.method=method;invoiceInvalidate();
  ['year','day'].forEach(function(m){document.getElementById('inv-method-'+m).classList.toggle('selected',m===method);});
  document.getElementById('inv-day-config').classList.toggle('show',method==='day');invoiceRenderBuckets();
}
function invoiceRenderBuckets(){
  var limits=invoiceState.limits, html='';
  for(var i=0;i<limits.length;i++){
    html+='<div class="bucket-row"><span>'+(i===0?'0':(limits[i-1]+1))+' ─→ </span><input type="number" min="1" max="99999" value="'+limits[i]+'" data-inv-limit="'+i+'" onchange="invoiceReadBuckets();invoiceRenderBuckets()"><span class="bucket-row-fixed">天</span><button class="bucket-row-btn" type="button" onclick="invoiceAddBucket('+i+')" title="增加区间">+</button>'+(limits.length>1?'<button class="bucket-row-btn" type="button" onclick="invoiceRemoveBucket('+i+')" title="删除区间">−</button>':'')+'</div>';
  }
  html+='<div class="bucket-row"><span>'+(limits[limits.length-1]+1)+' ─→ ∞</span><span class="bucket-row-fixed">天</span></div>';
  document.getElementById('inv-bucket-rows').innerHTML=html;
}
function invoiceReadBuckets(){
  document.querySelectorAll('[data-inv-limit]').forEach(function(el){invoiceState.limits[Number(el.dataset.invLimit)]=Number(el.value);});invoiceInvalidate();
}
function invoiceAddBucket(i){invoiceReadBuckets();var limits=invoiceState.limits;var next=limits[i+1];var nextValue=next!==undefined?Math.floor((limits[i]+next)/2):limits[i]+30;if(nextValue<=limits[i]){showToast('相邻阈值间没有可插入的整数天数','warning');return;}limits.splice(i+1,0,nextValue);invoiceRenderBuckets();}
function invoiceRemoveBucket(i){invoiceReadBuckets();if(invoiceState.limits.length>1)invoiceState.limits.splice(i,1);invoiceRenderBuckets();}
function invoiceResetBuckets(){invoiceState.limits=[30,90,180,360];invoiceInvalidate();invoiceRenderBuckets();}
function invoiceBucketNames(){
  if(invoiceState.method==='year')return ['1年以内','1-2年','2-3年','3年以上'];
  var b=invoiceState.limits, names=[b[0]+'天以内'];for(var i=1;i<b.length;i++)names.push((b[i-1]+1)+'-'+b[i]+'天');names.push((b[b.length-1]+1)+'天及以上');return names;
}
function invoiceDetect(headers){
  var mapping={},used={};
  var patterns={account:[/科目(?:编码|代码|编号)|account\s*(?:code|number)/i],code:[/客商(?:编码|代码|编号)|客户(?:编码|代码|编号)|供应商(?:编码|代码|编号)|customer\s*(?:code|id)/i],name:[/客商名称|客户名称|供应商名称|customer\s*name/i],voucher:[/凭证(?:号|编号|号码)|voucher\s*(?:no|number|id)/i],invoice:[/发票(?:号|编号|号码)|invoice\s*(?:no|number|id)/i],date:[/凭证录账日期|凭证记账日期|录账日期|记账日期|过账日期|入账日期|posting\s*date|凭证日期/i],balance:[/本位币.*(?:期末)?余额|(?:期末)?余额.*本位币|人民币.*(?:期末)?余额|(?:期末)?余额.*人民币|本币.*(?:期末)?余额|(?:期末)?余额.*本币|local\s*currency.*balance/i]};
  Object.keys(patterns).forEach(function(k){for(var i=0;i<headers.length;i++){if(!used[i]&&patterns[k].some(function(p){return p.test(headers[i]);})){mapping[k]=i;used[i]=true;break;}}});
  return mapping;
}
function invoiceHandleFile(file){
  if(!file)return; var reader=new FileReader();
  reader.onload=function(e){try{
    var wb=XLSX.read(new Uint8Array(e.target.result),{type:'array',cellDates:false});var sheet=wb.Sheets[wb.SheetNames[0]];var rows=XLSX.utils.sheet_to_json(sheet,{header:1,defval:'',raw:true});
    if(rows.length<2)throw new Error('文件没有可读取的明细数据');
    var headers=rows[0].map(function(x){return String(x==null?'':x).trim();});
    var date1904=!!(wb.Workbook&&wb.Workbook.WBProps&&wb.Workbook.WBProps.date1904);
    var data=rows.slice(1).map(function(r,i){return {cells:r,sourceRow:i+2};}).filter(function(r){return r.cells.some(function(v){return v!==''&&v!==null&&v!==undefined;});});
    if(!data.length)throw new Error('文件没有可读取的明细数据');
    invoiceState.file={name:file.name,headers:headers,rows:data,sheet:sheet,mapping:invoiceDetect(headers),date1904:date1904};invoiceInvalidate();invoiceRenderFile();showToast('文件导入成功，共 '+data.length+' 行','success');
  }catch(err){showToast('文件解析失败：'+err.message,'error');}};reader.onerror=function(){showToast('读取文件失败','error');};reader.readAsArrayBuffer(file);
}
function invoiceIdentifier(file,row,field){var index=file.mapping[field];if(index===undefined)return '';var cell=file.sheet[XLSX.utils.encode_cell({r:row.sourceRow-1,c:index})];var raw=row.cells[index];if(cell && typeof raw==='number')return XLSX.utils.format_cell(cell);return String(raw==null?'':raw).trim();}
function invoiceRenderFile(){
  var f=invoiceState.file;if(!f)return;
  document.getElementById('inv-upload').innerHTML='<div class="file-info">📄 '+invoiceEscape(f.name)+'（共 '+f.rows.length+' 行）</div><button class="btn btn-text" onclick="document.getElementById(\'inv-file\').click()">重新上传</button>';
  var fields=[['code','客商编码（二选一）'],['name','客商名称（二选一）'],['account','科目编码（可选）'],['voucher','凭证号 *'],['invoice','发票号（可选）'],['date','凭证录账日期 *'],['balance','人民币期末余额 *']];
  var html='<div class="mapping-section"><h4>字段映射</h4><div class="mapping-grid">';
  fields.forEach(function(field){html+='<div class="mapping-row"><label>'+field[1]+'</label><select data-inv-field="'+field[0]+'" onchange="invoiceUpdateMapping()"><option value="">- 请选择 -</option>';f.headers.forEach(function(h,i){html+='<option value="'+i+'"'+(f.mapping[field[0]]===i?' selected':'')+'>'+invoiceEscape(h||('列'+(i+1)))+'</option>';});html+='</select></div>';});
  html+='</div><p class="inv-field-note">余额请映射人民币 / 本位币余额；发票号可为空。若映射科目编码，所有明细均需填写。</p></div><div class="inv-preview"><h4>原始数据预览（前5行）</h4><table class="preview-table"><thead><tr>';
  fields.forEach(function(x){html+='<th>'+x[1].replace(' *','').replace('（二选一）','').replace('（可选）','')+'</th>';});html+='</tr></thead><tbody>';
  f.rows.slice(0,5).forEach(function(r){html+='<tr>';fields.forEach(function(field){var idx=f.mapping[field[0]], v=idx===undefined?'':r.cells[idx];if(['code','name','account','voucher','invoice'].includes(field[0]))v=invoiceIdentifier(f,r,field[0]);if(field[0]==='date'&&v!==''){var d=invoiceParseDate(v,f.date1904);v=d?invoiceDateString(d):v;}html+='<td>'+invoiceEscape(v)+'</td>';});html+='</tr>';});
  html+='</tbody></table></div><div id="inv-errors"></div>';document.getElementById('inv-mapping').innerHTML=html;
}
function invoiceUpdateMapping(){var f=invoiceState.file;document.querySelectorAll('[data-inv-field]').forEach(function(el){f.mapping[el.dataset.invField]=el.value===''?undefined:Number(el.value);});invoiceInvalidate();invoiceRenderFile();}
function invoiceParseDate(value,date1904){
  if(value==null||value==='')return null;
  var y,m,d;
  if(typeof value==='number' && value < 2958466){var x=XLSX.SSF.parse_date_code(value,{date1904:date1904});if(!x)return null;y=x.y;m=x.m;d=x.d;}
  else {var str=String(value).trim(),match=str.match(/^(\d{4})[-/.年](\d{1,2})[-/.月](\d{1,2})(?:日)?(?:\s+.*)?$/)||str.match(/^(\d{4})(\d{2})(\d{2})$/);if(!match)return null;y=+match[1];m=+match[2];d=+match[3];}
  if(y<1900||m<1||m>12||d<1||d>31)return null;var t=new Date(Date.UTC(y,m-1,d));return t.getUTCFullYear()===y&&t.getUTCMonth()===m-1&&t.getUTCDate()===d?t:null;
}
function invoiceDateString(d){return d.getUTCFullYear()+'-'+String(d.getUTCMonth()+1).padStart(2,'0')+'-'+String(d.getUTCDate()).padStart(2,'0');}
function invoiceMoney(value){
  if(typeof value==='number')return Number.isFinite(value)?value:null;
  if(value===null||value===undefined||String(value).trim()==='')return null;
  var s=String(value).trim().replace(/[,，\s￥¥]/g,''),negative=/^\(.*\)$/.test(s);if(negative)s=s.slice(1,-1);if(!/^[+-]?(?:\d+(?:\.\d*)?|\.\d+)$/.test(s))return null;var n=Number(s);return Number.isFinite(n)?(negative?-n:n):null;
}
function invoiceAnniversary(base,years){var y=base.getUTCFullYear()-years,m=base.getUTCMonth(),d=base.getUTCDate(),last=new Date(Date.UTC(y,m+1,0)).getUTCDate();return Date.UTC(y,m,Math.min(d,last));}
function invoiceIndex(date,base){
  if(invoiceState.method==='day'){var days=Math.floor((base.getTime()-date.getTime())/86400000);for(var i=0;i<invoiceState.limits.length;i++)if(days<=invoiceState.limits[i])return i;return invoiceState.limits.length;}
  for(var i=1;i<=3;i++)if(date.getTime()>invoiceAnniversary(base,i))return i-1;return 3;
}
function invoiceValidateAndCalculate(){
  var f=invoiceState.file,errors=[];if(!f)throw new Error('请先上传未清项余额明细。');
  var base=invoiceParseDate(document.getElementById('inv-base-date').value,false);if(!base)throw new Error('请选择有效的期末基准日。');
  invoiceReadBuckets();if(invoiceState.method==='day'&&invoiceState.limits.some(function(n,i,a){return !Number.isInteger(n)||n<1||n>99999||(i>0&&n<=a[i-1]);}))throw new Error('天数阈值必须为递增的正整数。');
  var m=f.mapping;if(m.code===undefined&&m.name===undefined)throw new Error('客商编码与客商名称至少映射一项。');
  ['voucher','date','balance'].forEach(function(k){if(m[k]===undefined)errors.push('请映射'+({voucher:'凭证号',date:'凭证录账日期',balance:'人民币期末余额'}[k]));});
  var mapped=Object.keys(m).filter(function(k){return m[k]!==undefined;}).map(function(k){return m[k];});if(new Set(mapped).size!==mapped.length)errors.push('不同字段不能映射到同一列');if(errors.length)throw new Error(errors.join('；')+'。');
  var records=f.rows.map(function(r){function val(k){return m[k]===undefined?'':r.cells[m[k]];}var text=function(x){return String(x==null?'':x).trim();};return {sourceRow:r.sourceRow,code:invoiceIdentifier(f,r,'code'),name:invoiceIdentifier(f,r,'name'),account:invoiceIdentifier(f,r,'account'),voucher:invoiceIdentifier(f,r,'voucher'),invoice:invoiceIdentifier(f,r,'invoice'),date:invoiceParseDate(val('date'),f.date1904),balance:invoiceMoney(val('balance'))};});
  var missingCode=records.some(function(r){return !r.code;}), missingName=records.some(function(r){return !r.name;});
  if(missingCode&&missingName)errors.push('客商编码或客商名称必须有一列在所有明细行均有值');
  var useCode=!missingCode;
  var identityNames=new Map();
  if(useCode){records.forEach(function(r){if(!identityNames.has(r.code))identityNames.set(r.code,new Set());if(r.name)identityNames.get(r.code).add(r.name);});records.forEach(function(r){if(identityNames.get(r.code).size>1&&!r.name)errors.push('同一客商编码对应多个名称，所有相关行均需填写客商名称：第 '+r.sourceRow+' 行');});}
  else {var nameCodes=new Map();records.forEach(function(r){if(!nameCodes.has(r.name))nameCodes.set(r.name,new Set());if(r.code)nameCodes.get(r.name).add(r.code);});nameCodes.forEach(function(codes,name){if(codes.size>1)errors.push('客商名称“'+name+'”对应多个编码，请补齐所有客商编码以避免合并');});}
  if(m.account!==undefined&&records.some(function(r){return !r.account;}))errors.push('已映射科目编码，但部分明细的科目编码为空');
  var badVoucher=records.filter(function(r){return !r.voucher;}), badDate=records.filter(function(r){return !r.date;}), future=records.filter(function(r){return r.date&&r.date>base;}),badBalance=records.filter(function(r){return r.balance===null;});
  function rowsError(rows,reason){if(rows.length)errors.push(reason+'：第 '+rows.slice(0,8).map(function(r){return r.sourceRow;}).join('、')+' 行'+(rows.length>8?' 等 '+rows.length+' 行':''));}
  rowsError(badVoucher,'凭证号为空');rowsError(badDate,'凭证录账日期为空或格式无效');rowsError(future,'凭证录账日期晚于基准日');rowsError(badBalance,'人民币期末余额为空或不是有效数字');
  if(errors.length)throw new Error(errors.join('；')+'。');
  var groups=new Map(),names=invoiceBucketNames();records.forEach(function(r){r.days=(base-r.date)/86400000;r.bucket=invoiceIndex(r.date,base);r.key=JSON.stringify([useCode?r.code:r.name,m.account===undefined?'':r.account,useCode&&identityNames.get(r.code).size>1?r.name:'']);if(!groups.has(r.key))groups.set(r.key,{code:r.code,name:r.name,account:r.account,buckets:names.map(function(){return 0;}),balance:0,records:[]});var g=groups.get(r.key);if(!g.code)g.code=r.code;if(!g.name)g.name=r.name;g.balance+=r.balance;g.buckets[r.bucket]+=r.balance;g.records.push(r);});
  return {base:base,names:names,groups:Array.from(groups.values()),records:records,method:invoiceState.method,limits:invoiceState.limits.slice(),total:records.reduce(function(a,r){return a+r.balance;},0)};
}
function invoiceGenerate(){try{invoiceState.results=invoiceValidateAndCalculate();document.getElementById('inv-search').value='';invoiceRenderResults();switchView('invoice-results');showToast('账龄表生成成功','success');}catch(err){var box=document.getElementById('inv-errors');if(box)box.innerHTML='<div class="inv-warning">'+invoiceEscape(err.message)+'</div>';showToast(err.message,'warning');}}
function invoiceRenderResults(){
  var r=invoiceState.results;if(!r)return;var term=(document.getElementById('inv-search').value||'').trim().toLowerCase();var groups=r.groups.filter(function(g){return [g.code,g.name,g.account].some(function(v){return String(v||'').toLowerCase().includes(term);});});
  var html='<thead><tr><th>客商编码</th><th>客商名称</th><th>科目编码</th><th>期末余额</th>'+r.names.map(function(n){return '<th>'+invoiceEscape(n)+'</th>';}).join('')+'<th>账龄合计</th><th>差异</th></tr></thead><tbody>', totals=r.names.map(function(){return 0;}),total=0;
  groups.forEach(function(g){var sum=g.buckets.reduce(function(a,v){return a+v;},0);total+=g.balance;html+='<tr><td>'+invoiceEscape(g.code)+'</td><td>'+invoiceEscape(g.name)+'</td><td>'+invoiceEscape(g.account)+'</td><td>'+formatMoney(g.balance)+'</td>';g.buckets.forEach(function(v,i){totals[i]+=v;html+='<td>'+formatMoney(v)+'</td>';});html+='<td>'+formatMoney(sum)+'</td><td>'+formatMoney(sum-g.balance)+'</td></tr>';});
  html+='<tr class="totals-row"><td colspan="3">合计</td><td>'+formatMoney(total)+'</td>'+totals.map(function(v){return '<td>'+formatMoney(v)+'</td>';}).join('')+'<td>'+formatMoney(totals.reduce(function(a,v){return a+v;},0))+'</td><td>'+formatMoney(totals.reduce(function(a,v){return a+v;},0)-total)+'</td></tr></tbody>';document.getElementById('inv-results-table').innerHTML=html;
  document.getElementById('inv-summary').innerHTML='<div class="summary-card-item"><div class="summary-label">客商 / 科目组合</div><div class="summary-value">'+r.groups.length+' 条</div></div><div class="summary-card-item"><div class="summary-label">未清项余额合计</div><div class="summary-value">'+formatMoney(r.total)+' 元</div></div><div class="summary-card-item"><div class="summary-label">明细笔数</div><div class="summary-value">'+r.records.length+' 条</div></div>';
  document.getElementById('inv-reconciliation').innerHTML='<div class="reconciliation-banner ok">✓ 已归集全部明细余额</div>';
}
function invoiceExport(){
  var result=invoiceState.results;if(!result||!result.groups.length)return;
  var names=result.names,n=names.length, groups=result.groups, detailLabelRow=groups.length+4,detailHeader=detailLabelRow+1, detailFirst=detailHeader+1;
  var summaryHeaders=['客商编码','客商名称','科目编码','期末余额'].concat(names,['账龄合计','差异']);
  var detailHeaders=['原表行号','客商编码','客商名称','科目编码','凭证号','发票号','凭证录账日期','人民币期末余额','相差天数'].concat(names);
  var maxCols=Math.max(summaryHeaders.length,detailHeaders.length),ws={},bucketStart=9,summarySum=4+n,summaryDiff=summarySum+1;
  function key(c,r){return XLSX.utils.encode_cell({c:c,r:r});}
  function ref(c,r){return XLSX.utils.encode_col(c)+(r+1);}
  function put(c,r,v,format){if(v===undefined||v===null)return;var cell={t:typeof v==='number'?'n':'s',v:v};if(format)cell.z=format;ws[key(c,r)]=cell;}
  function formula(c,r,f,v){ws[key(c,r)]={t:'n',f:f,v:v,z:'#,##0.00;[Red](#,##0.00);-'};}
  put(0,0,'客商信息');put(3,0,'期末余额');put(4,0,'账龄汇总 · 基准日 '+invoiceDateString(result.base));
  summaryHeaders.forEach(function(h,i){put(i,1,h);});
  put(0,detailLabelRow,'未清项明细 · 凭证录账日期与基准日追溯');detailHeaders.forEach(function(h,i){put(i,detailHeader,h);});
  var current=detailFirst,totals=names.map(function(){return 0;}),total=0, baseExpr='DATE('+result.base.getUTCFullYear()+','+(result.base.getUTCMonth()+1)+','+result.base.getUTCDate()+')';
  groups.forEach(function(g,idx){
    var summaryRow=idx+2,start=current;
    put(0,summaryRow,g.code);put(1,summaryRow,g.name);put(2,summaryRow,g.account);
    g.records.forEach(function(r){var row=current++,dateCol=6,balanceCol=7,daysCol=8,excelDate=Math.round(r.date.getTime()/86400000)+25569;
      put(0,row,r.sourceRow);put(1,row,r.code);put(2,row,r.name);put(3,row,r.account);put(4,row,r.voucher);put(5,row,r.invoice);put(dateCol,row,excelDate,'yyyy-mm-dd');put(balanceCol,row,r.balance,'#,##0.00;[Red](#,##0.00);-');
      ws[key(daysCol,row)]={t:'n',f:baseExpr+'-'+ref(dateCol,row),v:r.days,z:'0'};
      for(var i=0;i<n;i++){
        var condition;
        if(result.method==='day'){
          var lo=i===0?null:result.limits[i-1], hi=i<result.limits.length?result.limits[i]:null;
          condition=lo===null?ref(daysCol,row)+'<='+hi:hi===null?ref(daysCol,row)+'>'+lo:'AND('+ref(daysCol,row)+'>'+lo+','+ref(daysCol,row)+'<='+hi+')';
        }else{
          var dateRef=ref(dateCol,row),upper=i===0?null:'EDATE('+baseExpr+',-'+(i*12)+')',lower=i===n-1?null:'EDATE('+baseExpr+',-'+((i+1)*12)+')';
          condition=upper===null?dateRef+'>'+lower:lower===null?dateRef+'<='+upper:'AND('+dateRef+'<='+upper+','+dateRef+'>'+lower+')';
        }
        formula(bucketStart+i,row,'IF('+condition+','+ref(balanceCol,row)+',0)',r.bucket===i?r.balance:0);
      }
    });
    var last=current-1;formula(3,summaryRow,'SUM('+ref(7,start)+':'+ref(7,last)+')',g.balance);total+=g.balance;
    for(var i=0;i<n;i++){formula(4+i,summaryRow,'SUM('+ref(bucketStart+i,start)+':'+ref(bucketStart+i,last)+')',g.buckets[i]);totals[i]+=g.buckets[i];}
    var gsum=g.buckets.reduce(function(a,v){return a+v;},0);formula(summarySum,summaryRow,'SUM('+ref(4,summaryRow)+':'+ref(3+n,summaryRow)+')',gsum);formula(summaryDiff,summaryRow,ref(summarySum,summaryRow)+'-'+ref(3,summaryRow),gsum-g.balance);
  });
  var totalRow=groups.length+2;put(1,totalRow,'合计');for(var col=3;col<=summaryDiff;col++){var cached=col===3?total:col<summarySum?totals[col-4]:col===summarySum?totals.reduce(function(a,v){return a+v;},0):totals.reduce(function(a,v){return a+v;},0)-total;formula(col,totalRow,'SUM('+ref(col,2)+':'+ref(col,totalRow-1)+')',cached);}
  ws['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:current-1,c:maxCols-1}});
  ws['!merges']=[{s:{r:0,c:0},e:{r:0,c:2}},{s:{r:0,c:4},e:{r:0,c:summaryHeaders.length-1}},{s:{r:detailLabelRow,c:0},e:{r:detailLabelRow,c:maxCols-1}}];
  ws['!cols']=Array.from({length:maxCols},function(_,i){return {wch:i===1||i===2?22:i===4||i===5?20:16};});ws['!rows']=[{hpt:25},{hpt:28}];
  var fm='#,##0.00;[Red](#,##0.00);-';
  for(var row=0;row<current;row++)for(var col=0;col<maxCols;col++){
    if(row===groups.length+3)continue;var address=key(col,row),cell=ws[address]||(ws[address]={t:'s',v:''});var isBand=row===0||row===detailLabelRow, isHeader=row===1||row===detailHeader, isTotal=row===totalRow;
    cell.s={font:{name:'Microsoft YaHei',sz:10,bold:isBand||isHeader||isTotal,color:{rgb:isBand?'FFFFFF':'30443A'}},fill:{patternType:'solid',fgColor:{rgb:isBand?'346F5C':isHeader?'E8F3ED':isTotal?'DCEBE0':row%2?'F6F9F6':'FFFFFF'}},alignment:{horizontal:isBand||isHeader?'center':((row<detailLabelRow&&col>=3)||(row>detailHeader&&col>=6)?'right':'left'),vertical:'center'},border:{bottom:{style:'thin',color:{rgb:'E1EAE3'}}}};
    if(cell.t==='n'&&!isBand&&!isHeader){if(row>detailHeader&&col===6)cell.s.numFmt='yyyy-mm-dd';else if((row<detailLabelRow&&col>=3)||(row>detailHeader&&col>=7&&col!==8))cell.s.numFmt=fm;}
  }
  var wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'发票追溯账龄表');wb.Workbook={CalcPr:{calcMode:'auto',fullCalcOnLoad:true,forceFullCalc:true}};saveWorkbook(wb);
}
