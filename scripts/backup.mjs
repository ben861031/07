const names={mailRecords:'收件',outgoingMailBatches:'寄件',departments:'部門',mailTypes:'收件類型',users:'權限',mailAuditLogs:'操作紀錄',mailLoginLogs:'登入紀錄',local:'本機寄件設定'}
const keys=Object.keys(names), archives=new Set(['users','mailAuditLogs','mailLoginLogs'])
const settings={mailOutgoingSenderProfiles:'寄件人範本',outgoingSenderName:'公司名稱',outgoingRepresentative:'代表人',outgoingSenderAddress:'公司地址',outgoingSenderPhone:'電話'}
const fail=message=>{throw Error(message)}
const plain=x=>x!==null&&typeof x==='object'&&Object.getPrototypeOf(x)===Object.prototype
const text=x=>typeof x==='string'&&x.trim().length>0
const day=x=>text(x)&&/^\d{4}-\d\d-\d\d$/.test(x)&&!isNaN(Date.parse(x))&&new Date(x).toISOString().startsWith(x)
function localRows(){
 return Object.keys(settings).flatMap(id=>{
  const value=localStorage.getItem(id)
  return value===null||value===''?[]:[{id,data:{value}}]
 })
}
// Keep timestamp nanoseconds and stable field order for comparisons.
function convert(x,T,decode=false,depth=0){
 if(depth>32)fail('欄位層級過多')
 if(x===null||typeof x==='boolean'||typeof x==='string'||Number.isFinite(x))return x
 if(!decode&&x instanceof T)return {$timestamp:[x.seconds,x.nanoseconds]}
 if(Array.isArray(x))return x.map(v=>convert(v,T,decode,depth+1))
 if(!plain(x))fail('含不支援的欄位，已停止處理')
 if(decode&&Object.hasOwn(x,'$timestamp')){
  const t=x.$timestamp
  if(Object.keys(x).length!==1||!Array.isArray(t)||t.length!==2||!t.every(Number.isInteger))fail('時間欄位異常')
  return new T(...t)
 }
 return Object.fromEntries(Object.keys(x).sort().map(k=>{
  if(['__proto__','constructor','prototype','$timestamp'].includes(k))fail('欄位名稱異常')
  return [k,convert(x[k],T,decode,depth+1)]
 }))
}
async function checksum(payload){
 const bytes=new TextEncoder().encode(JSON.stringify(payload))
 return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256',bytes)),b=>b.toString(16).padStart(2,'0')).join('')
}
async function snapshot(api,status,requested=keys){
 await api.authorize()
 const groups={}
 for(const k of requested){
  status('讀取'+names[k]+'…')
  groups[k]=k==='local'?localRows():await api.read(k)
 }
 api.guard()
 return groups
}
async function openBackup(file,api){
 const {payload,sha256}=JSON.parse(await file.text())
 if(payload?.format!=='mail-backup/1'||payload.project!==api.project||!plain(payload.groups)||!text(payload.created)||isNaN(Date.parse(payload.created)))fail('檔案格式或來源不符，請選擇本系統的完整備份 JSON')
 if(await checksum(payload)!==sha256)fail('檔案已變動或損壞，請使用原始備份')
 if(Object.keys(payload.groups).length!==keys.length)fail('備份資料不完整')
 for(const k of keys){
  const rows=payload.groups[k],seen=new Set()
  if(!Array.isArray(rows))fail('缺少'+names[k])
  for(const r of rows){
   if(!text(r?.id)||seen.has(r.id)||!plain(r.data))fail(names[k]+'格式錯誤或識別碼重複')
   seen.add(r.id)
   r.data=convert(r.data,api.Timestamp,true)
  }
 }
 return payload
}
function valid({key:k,id,data:d}){
 if(k==='local'){
  if(!Object.hasOwn(settings,id)||!text(d.value))return false
  if(id!=='mailOutgoingSenderProfiles')return true
  try{
   const profiles=JSON.parse(d.value)
   return Array.isArray(profiles)&&profiles.every(p=>plain(p)&&/^sender-\d+$/.test(p.id)&&text(p.label)&&text(p.senderName))
  }catch{return false}
 }
 if(!/^[\w-]{1,200}$/.test(id)||Object.hasOwn(d,'id'))return false
 if(['trackingNo','postalTrackingNo','postalSuffix8','remark','senderName','address','batchNo','recordNo','printBatchNo'].some(field=>d[field]!=null&&typeof d[field]!=='string'))return false
 if(k==='mailRecords')return day(d.receiveDate)&&[d.sender,d.receiver,d.department,d.mailType].every(text)
 if(k==='outgoingMailBatches')return day(d.sendDate)&&text(d.mailType)&&(d.sourceType==='general'?text(d.receiverName):
   Array.isArray(d.items)&&d.items.length>0&&d.items.every(i=>plain(i)&&text(i.receiverName)&&text(i.trackingNo)&&(!i.postalTrackingNo||/^\d{14}$|^\d{20}$/.test(i.postalTrackingNo))&&/^\d{6}$/.test(i.trackingNo)))
 return ['departments','mailTypes'].includes(k)&&text(d.name)
}
function identifiers(k,d,api){
 if(k==='departments'||k==='mailTypes')return [String(d.name).trim().toLowerCase()]
 if(k==='mailRecords')return text(d.trackingNo)?[d.receiveDate+'-'+d.trackingNo.trim()]:[]
 if(k!=='outgoingMailBatches')return []
 const nos=d.sourceType==='general'?[d.trackingNo]:(Array.isArray(d.items)?d.items:[]).map(i=>api.full(i,d)||i?.trackingNo)
 return [d.recordNo,d.batchNo,...nos].filter(text).map(n=>n.replace(/\s/g,'').toUpperCase())
}
function compare(groups,live,api){
 const result=[]
 for(const k of keys){
  if(!groups[k])continue
  const existing=new Map(live[k].map(r=>[r.id,r.data]))
  const used=new Set(live[k].flatMap(r=>identifiers(k,r.data,api)))
  const counts=new Map()
  for(const r of groups[k])for(const n of identifiers(k,r.data,api))counts.set(n,(counts.get(n)||0)+1)
  for(const {id,data} of groups[k]){
   const row={key:k,id,data},old=existing.get(id)
   if(old)row.state=JSON.stringify(convert(old,api.Timestamp))===JSON.stringify(convert(data,api.Timestamp))?'已存在':'內容不同'
   else if(archives.has(k))row.state='僅供查閱'
   else if(!valid(row))row.state='格式異常'
   else if(identifiers(k,data,api).some(n=>used.has(n)||counts.get(n)>1))row.state='疑似重複'
   else row.state='可補回'
   result.push(row)
  }
 }
 return result
}
function describe({key,id,data:d}){
 if(key==='local')return settings[id]||id
 if(key==='mailRecords')return [d.receiveDate,d.sender,'→',d.department,d.proxyDepartment,d.receiver,d.trackingNo,d.printBatchNo].filter(Boolean).join(' ')
 if(key==='outgoingMailBatches')return [d.sendDate,d.mailType,d.receiverName,d.trackingNo,d.batchNo,Array.isArray(d.items)?d.items.length+' 件（整批）':''].filter(Boolean).join(' ')
 return d.name||d.email||d.targetLabel||d.actorName||id
}
function workbook(groups,api,name){
 const book=XLSX.utils.book_new()
 for(const [key,rows] of Object.entries(groups)){
  const sheetRows=rows.flatMap(({id,data:d})=>{
   if(key==='mailRecords')return [{收件日期:d.receiveDate,類型:d.mailType,單號:d.trackingNo,寄件人:d.sender,部門:d.department,代收部門:d.proxyDepartment||"",收件人:d.receiver,備註:d.remark,已列印:d.printed?'是':'否',列印批次:d.printBatchNo,識別碼:id}]
   if(key==='outgoingMailBatches')return (d.items||[d]).map(i=>({交寄日期:d.sendDate,來源:d.sourceType==='general'?(d.entrySource==='excel'?'Excel':'一般'):'大宗',批次:d.batchNo||d.recordNo,類型:d.mailType,單號:api.full(i,d)||i.trackingNo,寄件人:d.senderName,收件人:i.receiverName,地址:i.address,備註:i.remark,識別碼:id}))
   if(key==='local')return [{設定:settings[id],內容:d.value}]
   return [{識別碼:id,...Object.fromEntries(Object.entries(d).map(([k,v])=>[k,v instanceof api.Timestamp?v.toDate().toISOString():typeof v==='object'?JSON.stringify(v).slice(0,32000):v]))}]
  })
  const sheet=XLSX.utils.json_to_sheet(sheetRows.length?sheetRows:[{說明:'無資料'}])
  sheet['!cols']=Object.keys(sheetRows[0]||{}).map(()=>({wch:24}))
  XLSX.utils.book_append_sheet(book,sheet,names[key])
 }
 XLSX.writeFile(book,name+'.xlsx')
}
export function mount(root,api){
 root.innerHTML=`<div class="bk-grid">
 <section><h3>下載備份</h3><p>包含收件與列印批次、一般與大宗寄件、部門、類型、權限、操作與登入紀錄，以及這台裝置的寄件設定。共用人員主檔不包含在內。</p>
 <div class="bk-actions"><button class="btn btn-primary" id="bkJson">完整備份 JSON</button><button class="btn btn-gray" id="bkExcel">匯出 Excel 核對表</button></div></section>
 <section><h3>選擇性還原</h3><p>請使用可信來源的原始 JSON。檔案未加密，請勿上傳至 GitHub。只補回缺少的資料，保留現有內容。權限與操作、登入紀錄僅供核對。Excel 無法用於還原。</p>
 <div class="bk-actions"><button class="btn btn-gray" id="bkPick">選擇備份檔預覽</button><input hidden type="file" id="bkFile" accept=".json"></div></section></div>
 <p id="bkStatus" role="status"></p><div id="bkPreview"></div>`
 const $=id=>root.querySelector('#bk'+id)
 const status=(msg,error=false)=>{$('Status').textContent=msg;$('Status').classList.toggle('bk-error',error)}
 let busy=false
 async function run(fn){
  if(busy)return
  busy=true
  const controls=[...root.querySelectorAll('button,input,select')].filter(c=>!c.disabled)
  controls.forEach(c=>c.disabled=true)
  try{api.guard();await fn()}
  catch(e){status(e instanceof SyntaxError?'無法解析，請使用原始 JSON 備份。':'未完成。'+e.message,true)}
  finally{busy=false;controls.forEach(c=>c.disabled=false)}
 }
 async function download(excel){
  $('Preview').replaceChildren()
  const groups=await snapshot(api,status)
  const created=new Date().toISOString(),name='郵件收發_'+created.replace(/[:.]/g,'-')
  if(excel){
   if(!await api.excel())fail('Excel 元件載入失敗')
   api.guard()
   workbook(groups,api,name)
  }else{
   const payload={format:'mail-backup/1',project:api.project,created,groups:convert(groups,api.Timestamp)}
   const sha256=await checksum(payload)
   api.guard()
   const a=document.createElement('a')
   a.href=URL.createObjectURL(new Blob([JSON.stringify({payload,sha256})],{type:'application/json'}))
   a.download=name+'.json'
   a.click()
   setTimeout(()=>URL.revokeObjectURL(a.href),60000)
  }
  status('已送出下載，請確認檔案已保存。收件 '+groups.mailRecords.length+' 筆，寄件 '+groups.outgoingMailBatches.length+' 筆（大宗每批計一筆）。')
 }
 $('Json').onclick=()=>run(()=>download(false))
 $('Excel').onclick=()=>run(()=>download(true))
 $('Pick').onclick=()=>$('File').click()
 $('File').onchange=()=>{
  const file=$('File').files[0]
  $('File').value=''
  if(!file)return
  run(async()=>{
   $('Preview').replaceChildren()
   status('檢查檔案…')
   const payload=await openBackup(file,api)
   const live=await snapshot(api,status)
   const rows=compare(payload.groups,live,api)
   status('備份時間 '+new Date(payload.created).toLocaleString('zh-TW')+'　共 '+rows.length+' 筆，尚未寫入。')
   preview(rows)
  })
 }
 function preview(rows){
  const states=['可補回','已存在','內容不同','疑似重複','格式異常','僅供查閱']
  const selected=new Set(rows.filter(r=>r.state===states[0]&&['mailRecords','outgoingMailBatches'].includes(r.key)))
  rows.sort((a,b)=>states.indexOf(a.state)-states.indexOf(b.state))
  const options=values=>values.map(([v,t])=>'<option value="'+v+'">'+t+'</option>').join('')
  $('Preview').innerHTML=`<div class="bk-totals">${states.map(s=>'<span>'+s+' <b>'+rows.filter(r=>r.state===s).length+'</b></span>').join('')}</div>
  <p>預選可補回的收寄件。部門、類型與本機設定需另行勾選。大宗整批補回，同批有重複單號會跳過整批。篩選不會取消已勾選項目。</p>
  <div class="bk-actions"><select aria-label="備份類別" id="bkType"><option value="">全部類別</option>${options(Object.entries(names))}</select>
  <select aria-label="比對結果" id="bkState"><option value="">全部結果</option>${options(states.map(s=>[s,s]))}</select>
  <input type="search" autocomplete="off" aria-label="搜尋備份摘要" id="bkSearch" placeholder="搜尋摘要或單號">
  <button class="btn btn-gray" id="bkNone">全部取消</button><button class="btn btn-gray" id="bkAll">勾選篩選結果</button></div>
  <div id="bkList"></div><div class="bk-actions"><button class="btn btn-gray" id="bkPrev">上一頁</button><span id="bkPage"></span><button class="btn btn-gray" id="bkNext">下一頁</button><button class="btn btn-primary" id="bkApply"></button><button class="btn btn-gray" id="bkClose">關閉預覽</button></div>`
  let page=0,filtered=[]
  function update(){
   $('Apply').disabled=!selected.size
   $('Apply').textContent='確認還原 '+selected.size+' 筆'
  }
  function draw(){
   const keyword=$('Search').value.trim().toLowerCase()
   filtered=rows.filter(r=>(!$('Type').value||r.key===$('Type').value)&&(!$('State').value||r.state===$('State').value)&&(!keyword||[describe(r),r.id,...identifiers(r.key,r.data,api)].join(' ').toLowerCase().includes(keyword)))
   const slice=filtered.slice(page*20,page*20+20)
   $('List').innerHTML=slice.map(r=>`<label><input type="checkbox" ${selected.has(r)?'checked':''} ${r.state===states[0]?'':'disabled'}><b>${names[r.key]}</b><span>${api.esc(describe(r))}</span><strong>${r.state}</strong></label>`).join('')||'<p>無符合資料</p>'
   $('List').querySelectorAll('input').forEach((c,i)=>c.onchange=()=>{if(c.checked)selected.add(slice[i]);else selected.delete(slice[i]);update()})
   $('Prev').disabled=!page
   $('Next').disabled=(page+1)*20>=filtered.length
   $('Page').textContent=(page+1)+' / '+Math.max(1,Math.ceil(filtered.length/20))+' 頁'
   update()
  }
  for(const k of ['Search','Type','State'])$(k).oninput=()=>{page=0;draw()}
  $('Prev').onclick=()=>{page--;draw()}
  $('Next').onclick=()=>{page++;draw()}
  $('None').onclick=()=>{selected.clear();draw()}
  $('All').onclick=()=>{filtered.filter(r=>r.state===states[0]).forEach(r=>selected.add(r));draw()}
  $('Close').onclick=()=>{$('Preview').replaceChildren();status('已關閉預覽')}
  $('Apply').onclick=()=>{
   const chosen=[...selected]
   const summary=keys.map(k=>[k,chosen.filter(r=>r.key===k).length]).filter(([,n])=>n).map(([k,n])=>names[k]+' '+n+' 筆').join('、')
   if(!chosen.length||!confirm('確定補回以下資料？\n'+summary+'\n不覆蓋現有資料。請等候完成後再離開。'))return
   $('Preview').replaceChildren()
   run(async()=>{
    let done=0
    try{
     const requested=[...new Set(chosen.map(r=>r.key))]
     const current=await snapshot(api,status,requested)
     const check=compare(Object.fromEntries(requested.map(k=>[k,chosen.filter(r=>r.key===k)])),current,api)
     if(check.some(r=>r.state!==states[0]))fail('資料已變動，請重新預覽')
     const cloud=chosen.filter(r=>r.key!=='local')
     for(let i=0;i<cloud.length;i+=30){
      status('補回中，已完成 '+done+' / '+chosen.length+' 筆')
      const chunk=cloud.slice(i,i+30)
      await api.insert(chunk)
      done+=chunk.length
     }
     if(chosen.some(r=>r.key==='local'))await api.authorize()
     for(const r of chosen.filter(r=>r.key==='local')){
      if(localStorage.getItem(r.id))fail('本機設定已變動')
      localStorage.setItem(r.id,r.data.value)
      done++
     }
    }catch(e){fail('已確認補回 '+done+' 筆。'+e.message+'。請重新整理後再預覽剩餘資料。')}
    try{await api.refresh()}catch{fail('已補回 '+done+' 筆，清單更新失敗，請重新整理。')}
    status('已補回 '+done+' 筆。'+summary+'。請重新整理後核對資料。')
   })
  }
  draw()
 }
}

