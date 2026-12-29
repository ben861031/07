let mailStartupTimer;
function setMailStartupState(state){
  clearTimeout(mailStartupTimer);
  const root=document.documentElement;
  if(state){
    root.dataset.mailStartup=state;
  }else{
    delete root.dataset.mailStartup;
  }
  if(state==="loading"){
    mailStartupTimer=setTimeout(()=>setMailStartupState("error"),20000);
  }
}
if(document.documentElement.dataset.mailStartup==="loading")setMailStartupState("loading");

(async function initializeMailSystem(){
const [
  { initializeApp },
  { getDocsFromServer, getDocFromServer, runTransaction, Timestamp, getFirestore, collection, addDoc, getDocs, getDoc, updateDoc, deleteDoc, doc, deleteField, writeBatch, query, where, limit },
  { getAuth, GoogleAuthProvider, signInWithPopup, signOut, onAuthStateChanged, setPersistence, browserLocalPersistence }
]=await Promise.all([
  import("https://www.gstatic.com/firebasejs/12.13.0/firebase-app.js"),
  import("https://www.gstatic.com/firebasejs/12.13.0/firebase-firestore.js"),
  import("https://www.gstatic.com/firebasejs/12.13.0/firebase-auth.js")
]);

const firebaseConfig={apiKey:"AIzaSyCzvPwTbxc_Lg7peKRgP0zUrlmI6kkE0b4",authDomain:"seal-management-68465.firebaseapp.com",projectId:"seal-management-68465",storageBucket:"seal-management-68465.firebasestorage.app",messagingSenderId:"933578260928",appId:"1:933578260928:web:4c5f41252fd786e1bf0825",measurementId:"G-7RKPNF7BK9"};
// 使用具名 Firebase App 隔離同網域其他系統的 Authentication 儲存空間。
// 郵件系統登入、未開通登出及手動登出只會影響此命名實例，不會改動發文平台的預設 Auth。
const MAIL_FIREBASE_APP_NAME="mail-receipt-management";
const app=initializeApp(firebaseConfig,MAIL_FIREBASE_APP_NAME); const db=getFirestore(app); const auth=getAuth(app); const provider=new GoogleAuthProvider();
await setPersistence(auth,browserLocalPersistence);
const DEFAULT_MAIL_TYPES=["掛號","限掛","平信","黑貓宅急便","其他"];
const GENERAL_OUTGOING_TYPE_ORDER=["平信","限時","印刷品","掛號函件","限時掛號","快捷郵件","雙掛號","掛號小包","掛號包裹","其他"];
let currentRole="",currentUser="系統使用者",currentUserEmail="";
let currentIsSystemAdmin=false;
let mailRecords=[],generalOutgoingRecords=[],outgoingBatches=[],departmentList=[],mailTypeList=[],userList=[],auditLogs=[],loginLogs=[];
let sharedMemberList=[],sharedMemberAccountList=[],sharedPeopleLoaded=false,sharedPeopleError="";
let editingSharedMemberId=null,pendingMemberImport=null,memberImportBusy=false;
let currentPage=1,pageSize=10,auditCurrentPage=1,auditPageSize=25,loginCurrentPage=1,loginPageSize=10;
let statsMode="month";
let selectedSheetRecords=[],sheetMode="normal",activeReprintBatchNo="",activeReprintLabel="";
let incomingSuggestionListSerial=0;
let outgoingSuggestionListSerial=0,outgoingSuggestionEntries=[];
let incomingSaveInProgress=false;
const HISTORY_LIST_PAGE_SIZE=10;
const historyListPages={print:1,general:1,bulk:1};
let excelImportWorkbook=null,excelImportRows=[],excelImportMapping={},excelImportBusy=false,excelImportCurrentSheet="";
let outgoingSuffixPrompted=false;
let outgoingCopiedDraft=false,outgoingSequenceSeed="";
const draftBaselines=Object.create(null);
const draftPageNames={registerPage:"收件登錄",generalOutgoingPage:"一般寄件登錄",outgoingPage:"大宗掛號寄件"};

function $(id){return document.getElementById(id)}
const documentLibraryUrls={
  XLSX:"https://cdn.jsdelivr.net/npm/xlsx/dist/xlsx.full.min.js",
  JSZip:"https://cdn.jsdelivr.net/npm/jszip@3.10.1/dist/jszip.min.js"
};
const documentLibraryLoads=new Map();
async function loadDocumentLibrary(name){
  if(window[name])return true;
  if(!documentLibraryLoads.has(name)){
    const script=document.createElement("script");
    script.src=documentLibraryUrls[name];
    documentLibraryLoads.set(name,new Promise(resolve=>{
      script.onload=()=>resolve(Boolean(window[name]));
      script.onerror=()=>resolve(false);
    }).then(ready=>{
      if(!ready){script.remove();documentLibraryLoads.delete(name)}
      return ready;
    }));
    document.head.append(script);
  }
  const ready=await documentLibraryLoads.get(name);
  if(!ready)showAppToast("無法載入檔案處理元件，請確認網路後再試一次。","error");
  return ready;
}
function esc(v){return String(v??"").replaceAll("&","&amp;").replaceAll("<","&lt;").replaceAll(">","&gt;").replaceAll('"',"&quot;").replaceAll("'","&#039;")}
let appToastTimer;
function showAppToast(message,kind="success"){
  const toast=$("appToast");if(!toast)return;
  $("appToastMessage").textContent=String(message||"");
  toast.dataset.kind=kind;toast.hidden=false;toast.setAttribute("role",kind==="error"?"alert":"status");
  clearTimeout(appToastTimer);appToastTimer=setTimeout(()=>{toast.hidden=true},kind==="error"?10000:4500);
}
window.showAppToast=showAppToast;
$("appToastClose")?.addEventListener("click",()=>{$("appToast").hidden=true;clearTimeout(appToastTimer)});
function askAppConfirm(title,message,{danger=false,confirmText="確認"}={}){
  const dialog=$("appConfirmDialog");if(!dialog)return Promise.resolve(confirm(message));
  $("appConfirmTitle").textContent=title;$("appConfirmMessage").textContent=message;
  const accept=$("appConfirmAccept"),cancel=$("appConfirmCancel");
  accept.textContent=confirmText;accept.className=`btn ${danger?"btn-red":"btn-primary"}`;
  return new Promise(resolve=>{
    const finish=value=>{dialog.removeEventListener("cancel",onCancel);accept.onclick=null;cancel.onclick=null;dialog.close();resolve(value)};
    const onCancel=event=>{event.preventDefault();finish(false)};
    dialog.addEventListener("cancel",onCancel);accept.onclick=()=>finish(true);cancel.onclick=()=>finish(false);dialog.showModal();cancel.focus();
  });
}
function todayStr(){const date=new Date();return [date.getFullYear(),String(date.getMonth()+1).padStart(2,"0"),String(date.getDate()).padStart(2,"0")].join("-")}
function ymStr(d=new Date()){return d.toISOString().slice(0,7)}
function formatDate(v){if(!v)return "-"; if(v.seconds)return new Date(v.seconds*1000).toLocaleString("zh-TW"); if(/^\d{4}-\d{2}-\d{2}$/.test(String(v)))return String(v).replaceAll("-","/"); return new Date(v).toLocaleString("zh-TW")}
function getTime(v){if(!v)return 0;if(typeof v.toMillis==='function')return v.toMillis();if(v.seconds)return (v.seconds*1000)+Math.floor((v.nanoseconds||0)/1000000);return new Date(v).getTime()||0}
function canAdmin(){return currentRole==="admin"}
function mailUserDisplayName(member,account,authUser){const department=String(member?.department||member?.departmentName||account?.departmentName||account?.department||"").trim();const rawName=String(member?.name||account?.employeeName||account?.name||authUser?.displayName||"").trim();const name=rawName.includes("@")?"":rawName;return [department,name].filter(Boolean).join(" ")||"使用者"}
function blockUserAdminAction(){ if(canAdmin()) return false; alert("此功能僅限 Admin 使用"); return true; }
function blockSharedMemberAction(){if(currentIsSystemAdmin)return false;alert("共用人員主檔僅限總系統管理員維護");return true}
function mailLabel(r){return r.trackingNo||r.receiver||r.id||"郵件"}
function formDraftSnapshot(pageId){
  if(pageId==="registerPage")return JSON.stringify({date:$("receiveDate")?.value||"",mailId:$("mailId")?.value||"",rows:[...document.querySelectorAll("#incomingEntryRows tr")].map(row=>({id:row.dataset.id||"",...incomingRowValues(row)}))});
  if(pageId==="generalOutgoingPage")return JSON.stringify({date:$("generalOutgoingDate")?.value||"",sender:$("generalOutgoingSender")?.value||"",suffix:$("generalPostalSuffix8")?.value||"",rows:generalOutgoingRawItems()});
  if(pageId==="outgoingPage")return JSON.stringify({id:$("outgoingBatchId")?.value||"",date:$("outgoingDate")?.value||"",type:$("outgoingType")?.value||"",sender:$("outgoingSenderName")?.value||"",representative:$("outgoingRepresentative")?.value||"",address:$("outgoingSenderAddress")?.value||"",phone:$("outgoingSenderPhone")?.value||"",suffix:$("outgoingPostalSuffix8")?.value||"",rows:outgoingRawItems()});
  return "";
}
function captureFormBaseline(pageId){draftBaselines[pageId]=formDraftSnapshot(pageId)}
function hasUnsavedForm(pageId){return Object.hasOwn(draftBaselines,pageId)&&draftBaselines[pageId]!==formDraftSnapshot(pageId)}
function confirmLeaveForm(pageId){return !hasUnsavedForm(pageId)||confirm(`「${draftPageNames[pageId]}」有未儲存的修改。切換後仍可返回繼續，但重新整理或登出會遺失。確定切換頁面？`)}
function confirmReplaceForm(pageId){return !hasUnsavedForm(pageId)||confirm(`「${draftPageNames[pageId]}」有未儲存的修改。開啟其他紀錄會取代目前內容，確定繼續？`)}
window.addEventListener("beforeunload",event=>{if(Object.keys(draftPageNames).some(hasUnsavedForm)){event.preventDefault();event.returnValue=""}});

async function writeAuditLog({action,category,targetId="",targetLabel="",before=null,after=null}){try{await addDoc(collection(db,"mailAuditLogs"),{actorName:currentUser,actorEmail:currentUserEmail,actorRole:currentRole,action,category,targetId,targetLabel,before:compact(before),after:compact(after),createdAt:new Date()})}catch(e){console.error("audit fail",e)}}
function compact(data){if(!data)return null;const out={};Object.entries(data).forEach(([k,v])=>{if(k==="id")return;if(v===null||["string","number","boolean"].includes(typeof v))out[k]=v});return out}

function applyRoleAccess(){document.querySelectorAll(".admin-only").forEach(el=>el.style.display=canAdmin()?"":"none");$("backupMenu").style.display=currentIsSystemAdmin?"":"none";$("memberMenu").style.display=currentIsSystemAdmin?"":"none";$("systemMenuTitle").style.display=canAdmin()?"":"none"}
function closeTopMenus(){document.querySelectorAll(".top-menu-group.open").forEach(group=>{group.classList.remove("open");group.querySelector(".top-menu-button")?.setAttribute("aria-expanded","false")});const focused=document.activeElement;if(focused?.closest?.(".top-menu-group"))focused.blur()}
function toggleTopMenu(id){const group=$(id),opening=!group?.classList.contains("open");closeTopMenus();if(opening&&group){group.classList.add("open");group.querySelector(".top-menu-button")?.setAttribute("aria-expanded","true")}}
window.toggleTopMenu=toggleTopMenu;
function toggleMobileNav(){const header=document.querySelector(".top-navbar"),expanded=header.classList.toggle("mobile-open");$("mobileNavToggle").setAttribute("aria-expanded",String(expanded));if(!expanded)closeTopMenus()}
function closeMobileNav(){document.querySelector(".top-navbar")?.classList.remove("mobile-open");$("mobileNavToggle")?.setAttribute("aria-expanded","false")}
window.toggleMobileNav=toggleMobileNav;
document.addEventListener("click",event=>{if(!event.target.closest(".top-menu-group"))closeTopMenus()});
document.addEventListener("keydown",event=>{if(event.key==="Escape")closeTopMenus()});
function showPage(pageId,el){const adminPages=["deptPage","mailTypePage","memberPage","permissionPage","auditLogPage","loginLogPage","backupPage"];if(!$(pageId)||(!canAdmin()&&adminPages.includes(pageId))||(["memberPage","backupPage"].includes(pageId)&&!currentIsSystemAdmin)){pageId="registerPage";el=document.querySelector('[onclick*=registerPage]')}const current=document.querySelector(".page:not(.hidden)")?.id;if(current&&current!==pageId&&!confirmLeaveForm(current))return false;document.querySelectorAll(".page").forEach(p=>p.classList.add("hidden"));$(pageId)?.classList.remove("hidden");document.querySelectorAll(".menu-item").forEach(i=>i.classList.remove("active"));if(el)el.classList.add("active");document.querySelectorAll(".top-menu-group").forEach(group=>group.classList.toggle("has-active",!!group.querySelector(".menu-item.active")));closeTopMenus();closeMobileNav();window.scrollTo({top:0,left:0,behavior:"auto"});if(pageId==="deptPage"){loadDepartments().catch(error=>{console.error("部門重新載入失敗",error);renderDepartmentMaintenanceError(error);});}if(pageId==="mailTypePage")loadMailTypes();if(pageId==="memberPage")loadMemberManagement(true).catch(error=>{console.error("人員重新載入失敗",error);const area=$("memberTableArea");if(area)area.innerHTML=`<div class="error-box">人員清單讀取失敗：${esc(error?.message||error)}</div>`});if(pageId==="permissionPage")loadUsers(true).catch(error=>{console.error("權限重新載入失敗",error);const area=$("userListArea");if(area)area.innerHTML=`<div class="error-box">權限清單讀取失敗：${esc(error?.message||error)}</div>`});if(window.lucide)lucide.createIcons();return true;}
window.showPage=showPage;
document.querySelectorAll(".menu-item").forEach(item=>{item.setAttribute("role","button");item.tabIndex=0;item.addEventListener("keydown",event=>{if(event.key==="Enter"||event.key===" "){event.preventDefault();item.click()}})});
function restoreLastPage(){localStorage.removeItem("mailLastPage");showPage("registerPage",document.querySelector('[onclick*=registerPage]'))}
function focusNextIncoming(){$("incomingEntryRows").querySelector('[data-field="trackingNo"]')?.focus()} window.focusNextIncoming=focusNextIncoming;
function openSavedSheet(){const date=$("incomingNextActions").dataset.date;if(!date)return;openSheetPage(document.querySelector('[onclick*=openSheetPage]'));if($("sheetPage").classList.contains("hidden"))return;$("sheetDate").value=date;renderSheetPage()} window.openSavedSheet=openSavedSheet;
function showSavedGeneralHistory(){const date=$("generalOutgoingNextActions").dataset.date;if(!date)return;$("generalHistoryDateFilter").value=date;$("generalHistoryStatusFilter").value="";historyListPages.general=1;renderGeneralOutgoingList();$("generalOutgoingList").closest(".panel")?.scrollIntoView({behavior:"smooth",block:"start"})} window.showSavedGeneralHistory=showSavedGeneralHistory;
function showPendingGeneralHistory(){$("generalHistoryDateFilter").value="";$("generalHistoryCompanyFilter").value="";$("generalHistoryStatusFilter").value="pending";historyListPages.general=1;renderGeneralOutgoingList();$("generalOutgoingList").closest(".panel")?.scrollIntoView({behavior:"smooth",block:"start"})} window.showPendingGeneralHistory=showPendingGeneralHistory;
function showSavedBulkHistory(){const date=$("outgoingNextActions").dataset.date;if(!date)return;$("bulkHistoryDateFilter").value=date;historyListPages.bulk=1;renderOutgoingBatchList();$("outgoingBatchList").closest(".panel")?.scrollIntoView({behavior:"smooth",block:"start"})} window.showSavedBulkHistory=showSavedBulkHistory;

function currentMailTypes(){return mailTypeList.length?mailTypeList.map(type=>type.name):DEFAULT_MAIL_TYPES}
// 舊資料的簡稱只在顯示及新匯入時對應；收件類型主檔不決定寄件選項。
function outgoingTypeGroup(value){const type=String(value||"").trim();if(type==="掛號"||type==="掛號信函")return "掛號函件";if(type==="限掛")return "限時掛號";if(type==="快捷"||type==="國內快捷")return "快捷郵件";return type}
function generalOutgoingTypes(){return [...GENERAL_OUTGOING_TYPE_ORDER]}
function renderDropdowns(){const types=currentMailTypes(),mailTypeValue=$("mailType")?.value||"",typeFilterValue=$("typeFilter")?.value||"",typeOptions=types.map(t=>`<option value="${esc(t)}">${esc(t)}</option>`).join("");if($("mailType")){$("mailType").innerHTML=typeOptions;$("mailType").value=types.includes(mailTypeValue)?mailTypeValue:(types[0]||"")}if($("typeFilter")){$("typeFilter").innerHTML=`<option value="">全部類型</option>`+typeOptions;$("typeFilter").value=types.includes(typeFilterValue)?typeFilterValue:""}const deptOptions=departmentList.map(d=>`<option value="${esc(d.name)}">${esc(d.name)}</option>`).join("");if($("department"))$("department").innerHTML=`<option value="">請選擇</option>`+deptOptions;if($("deptFilter"))$("deptFilter").innerHTML=`<option value="">全部部門</option>`+deptOptions}

async function loadDepartments(){
try{
const snap=await getDocs(collection(db,"departments"));
departmentList=[];
snap.forEach(s=>{
const data=s.data()||{};
const name=(data.name||"").trim();
if(name){
departmentList.push({id:s.id,...data,name,sortOrder:Number(data.sortOrder||999)});
}
});
departmentList.sort((a,b)=>a.sortOrder-b.sortOrder||a.name.localeCompare(b.name,"zh-Hant"));
window.mailDepartmentList=departmentList;
renderDropdowns();
renderDepartmentMaintenance();
return departmentList;
}catch(error){
console.error("讀取共用部門 departments 失敗",error);
renderDepartmentMaintenanceError(error);
throw error;
}
}
async function loadMailTypes(){
try{
const snap=await getDocs(collection(db,"mailTypes"));
mailTypeList=[];
snap.forEach(s=>{
const data=s.data()||{},name=(data.name||"").trim();
if(name)mailTypeList.push({id:s.id,...data,name,sortOrder:Number(data.sortOrder||999)});
});
mailTypeList.sort((a,b)=>a.sortOrder-b.sortOrder||a.name.localeCompare(b.name,"zh-Hant"));
if(!mailTypeList.length&&canAdmin()){
for(let i=0;i<DEFAULT_MAIL_TYPES.length;i++)await addDoc(collection(db,"mailTypes"),{name:DEFAULT_MAIL_TYPES[i],sortOrder:i+1});
return loadMailTypes();
}
renderDropdowns();
renderMailTypeMaintenance();
return mailTypeList;
}catch(error){
console.error("讀取郵件類型 mailTypes 失敗",error);
mailTypeList=[];
renderDropdowns();
renderMailTypeMaintenanceError(error);
return [];
}
}
function normalizeMailEmail(value){return String(value||"").trim().toLowerCase()}
function mailMemberEmployeeNo(member){return String(member?.employeeNo||member?.empNo||"").trim()}
function mailMemberDepartment(member){const raw=String(member?.department||member?.departmentName||member?.departmentId||"").trim();return departmentList.find(d=>d.id===raw)?.name||raw}
function mailMemberEmail(member){const account=sharedMemberAccountList.find(item=>(item.memberId||item.id)===member.id);return normalizeMailEmail(account?.email||member?.googleEmail||member?.googleAccount||member?.email||member?.gmail)}
async function loadMailSharedPeople(force=false){if(!canAdmin()||(sharedPeopleLoaded&&!force))return;const [membersResult,accountsResult]=await Promise.allSettled([getDocs(collection(db,"members")),getDocs(collection(db,"memberAccounts"))]);sharedMemberList=membersResult.status==="fulfilled"?membersResult.value.docs.map(s=>({id:s.id,...s.data()})):[];sharedMemberAccountList=accountsResult.status==="fulfilled"?accountsResult.value.docs.map(s=>({id:s.id,...s.data()})):[];sharedPeopleError=[membersResult.status==="rejected"?"共用人員名單":"",accountsResult.status==="rejected"?"Google 帳號對照":""].filter(Boolean).join("、");if(membersResult.status==="rejected")console.warn("讀取共用人員名單失敗",membersResult.reason);if(accountsResult.status==="rejected")console.warn("讀取共用帳號對照失敗",accountsResult.reason);sharedPeopleLoaded=true}
async function loadUsers(refreshPeople=false){const snap=await getDocs(collection(db,"users"));userList=[];snap.forEach(s=>userList.push({id:s.id,...s.data()}));await loadMailSharedPeople(refreshPeople);renderPermissionMemberOptions();renderUserList()}
function populateMemberDepartmentOptions(){const select=$("memberDepartment"),filter=$("memberDepartmentFilter");if(select){const current=select.value;select.innerHTML='<option value="">請選擇部門</option>'+departmentList.filter(item=>item.active!==false).map(item=>`<option value="${esc(item.name)}">${esc(item.name)}</option>`).join("");select.value=current}if(filter){const current=filter.value;filter.innerHTML='<option value="all">全部部門</option>'+departmentList.map(item=>`<option value="${esc(item.name)}">${esc(item.name)}</option>`).join("");filter.value=current}}
async function loadMemberManagement(force=false){if(!canAdmin())return;const area=$("memberTableArea");if(area)area.innerHTML='<div class="permission-empty">共用人員資料載入中...</div>';await loadMailSharedPeople(force);populateMemberDepartmentOptions();renderSharedMemberTable()}
function renderSharedMemberTable(){const area=$("memberTableArea"),summary=$("memberSummary");if(!area||!summary)return;const keyword=String($("memberSearch")?.value||"").trim().toLowerCase(),department=$("memberDepartmentFilter")?.value||"all",status=$("memberStatusFilter")?.value||"all";const rows=sharedMemberList.filter(member=>(department==="all"||mailMemberDepartment(member)===department)&&(status==="all"||(member.active!==false)===(status==="active"))&&(!keyword||[mailMemberDepartment(member),member.name,mailMemberEmployeeNo(member),mailMemberEmail(member)].some(value=>String(value||"").toLowerCase().includes(keyword)))).sort((a,b)=>mailMemberDepartment(a).localeCompare(mailMemberDepartment(b),"zh-Hant")||mailMemberEmployeeNo(a).localeCompare(mailMemberEmployeeNo(b),"zh-Hant",{numeric:true}));const active=sharedMemberList.filter(member=>member.active!==false).length,departments=new Set(sharedMemberList.map(mailMemberDepartment).filter(Boolean)).size;summary.innerHTML=`<div class="member-summary-item"><span>主檔人數</span><strong>${sharedMemberList.length}</strong></div><div class="member-summary-item"><span>啟用</span><strong>${active}</strong></div><div class="member-summary-item"><span>停用</span><strong>${sharedMemberList.length-active}</strong></div><div class="member-summary-item"><span>部門數</span><strong>${departments}</strong></div>`;const notice=sharedPeopleError?`<div class="permission-notice">無法讀取${esc(sharedPeopleError)}；請確認共用資料讀取權限後再修改人員。</div>`:"";area.innerHTML=notice+(rows.length?`<div class="table-wrap management-table-wrap"><table class="management-table"><thead><tr><th>部門</th><th>姓名</th><th>員工編號</th><th>Google 帳號</th><th>狀態</th><th>操作</th></tr></thead><tbody>${rows.map(member=>`<tr class="${member.active===false?"is-inactive":""}"><td>${esc(mailMemberDepartment(member)||"未設定")}</td><td><strong>${esc(member.name||"未設定")}</strong></td><td>${esc(mailMemberEmployeeNo(member)||"-")}</td><td>${mailMemberEmail(member)?esc(mailMemberEmail(member)):'<span class="badge badge-yellow">尚未設定</span>'}</td><td><span class="badge ${member.active===false?"badge-red":"badge-green"}">${member.active===false?"停用":"啟用"}</span></td><td><div class="management-row-actions"><button type="button" class="btn btn-gray" onclick="editSharedMember('${member.id}')">修改</button><button type="button" class="btn btn-gray" onclick="toggleSharedMember('${member.id}',${member.active===false})">${member.active===false?"啟用":"停用"}</button><button type="button" class="btn btn-red" onclick="deleteSharedMember('${member.id}')">刪除</button></div></td></tr>`).join("")}</tbody></table></div>`:'<div class="permission-empty">查無符合條件的人員</div>');if(window.lucide)lucide.createIcons()}
window.renderSharedMemberTable=renderSharedMemberTable;
function resetMemberFilters(){$("memberSearch").value="";$("memberDepartmentFilter").value="all";$("memberStatusFilter").value="all";renderSharedMemberTable()}window.resetMemberFilters=resetMemberFilters;
function fillSharedMemberForm(member){populateMemberDepartmentOptions();$("memberDepartment").value=mailMemberDepartment(member)||"";$("memberName").value=member?.name||"";$("memberEmployeeNo").value=mailMemberEmployeeNo(member);$("memberGoogleEmail").value=member?mailMemberEmail(member):"";$("memberStatus").value=String(member?.active!==false)}
function startNewSharedMember(){if(blockUserAdminAction())return;editingSharedMemberId=null;$("memberEditorTitle").textContent="新增人員";$("memberSaveButton").textContent="新增";fillSharedMemberForm(null);$("memberEditor").classList.remove("hidden");$("memberName").focus()}window.startNewSharedMember=startNewSharedMember;
function editSharedMember(id){if(blockUserAdminAction())return;const member=sharedMemberList.find(item=>item.id===id);if(!member)return;editingSharedMemberId=id;$("memberEditorTitle").textContent=`修改人員：${member.name||""}`;$("memberSaveButton").textContent="儲存變更";fillSharedMemberForm(member);$("memberEditor").classList.remove("hidden");$("memberName").focus()}window.editSharedMember=editSharedMember;
function cancelSharedMemberEdit(){$("memberEditor").classList.add("hidden");editingSharedMemberId=null}window.cancelSharedMemberEdit=cancelSharedMemberEdit;
async function persistSharedMember({existing=null,data,email,writeEmail=true}){if(!currentIsSystemAdmin)throw new Error("共用人員主檔僅限總系統管理員維護");const memberRef=existing?doc(db,"members",existing.id):doc(collection(db,"members")),memberId=memberRef.id,oldEmail=existing?mailMemberEmail(existing):"",now=new Date(),batch=writeBatch(db);const memberData={...data,updatedAt:now,updatedByEmail:normalizeMailEmail(currentUserEmail)};if(!existing){memberData.createdAt=now;memberData.createdByEmail=normalizeMailEmail(currentUserEmail)}if(writeEmail&&existing)Object.assign(memberData,{googleEmail:deleteField(),googleAccount:deleteField(),email:deleteField(),gmail:deleteField()});batch.set(memberRef,memberData,{merge:true});if(writeEmail){const accounts=sharedMemberAccountList.filter(item=>(item.memberId||item.id)===memberId);accounts.filter(item=>!email||item.id!==memberId).forEach(item=>batch.delete(doc(db,"memberAccounts",item.id)));if(email)batch.set(doc(db,"memberAccounts",memberId),{memberId,email,updatedAt:now},{merge:true});if(oldEmail&&oldEmail!==email){const oldPermissionRef=doc(db,"sealPermissions",oldEmail),oldPermission=await getDoc(oldPermissionRef);if(oldPermission.exists()){if(email)batch.set(doc(db,"sealPermissions",email),{...oldPermission.data(),email,memberId,updatedAt:now,updatedByEmail:normalizeMailEmail(currentUserEmail)},{merge:true});batch.delete(oldPermissionRef)}const alreadyUsed=userList.some(user=>normalizeMailEmail(user.email)===email&&normalizeMailEmail(user.email)!==oldEmail);if(email&&alreadyUsed)throw new Error("新 Google 帳號已在郵件白名單中使用");userList.filter(user=>normalizeMailEmail(user.email)===oldEmail).forEach(user=>batch.update(doc(db,"users",user.id),email?{email}:{enabled:false}))}}await batch.commit();return memberId}
async function refreshSharedManagement(){sharedPeopleLoaded=false;await loadMailSharedPeople(true);populateMemberDepartmentOptions();renderSharedMemberTable();await loadUsers()}
async function saveSharedMember(){if(blockUserAdminAction())return;if(sharedPeopleError){alert("共用人員資料未完整載入，請重新開啟頁面後再試");return}const existing=sharedMemberList.find(item=>item.id===editingSharedMemberId)||null,department=$("memberDepartment").value,name=$("memberName").value.trim(),employeeNo=$("memberEmployeeNo").value.trim(),email=normalizeMailEmail($("memberGoogleEmail").value),active=$("memberStatus").value==="true";if(!department||!name||!employeeNo){alert("請完整填寫部門、姓名與員工編號");return}if(email&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)){alert("請輸入有效的 Google 帳號");return}const sameNo=sharedMemberList.find(member=>member.id!==existing?.id&&mailMemberEmployeeNo(member)===employeeNo),sameEmail=email&&sharedMemberList.find(member=>member.id!==existing?.id&&mailMemberEmail(member)===email);if(sameNo||sameEmail){alert(sameNo?`員工編號已由 ${sameNo.name||"其他人員"} 使用`:`Google 帳號已由 ${sameEmail.name||"其他人員"} 使用`);return}if(existing&&mailMemberEmail(existing)!==email&&!confirm("變更 Google 帳號會同步移轉印鑑系統權限及郵件白名單；清空帳號會停用原郵件白名單。確定繼續？"))return;const button=$("memberSaveButton");button.disabled=true;try{await persistSharedMember({existing,data:{department,name,employeeNo,active},email});await writeAuditLog({action:existing?"update":"create",category:"member",targetLabel:`${department} ${name}`,before:existing,after:{department,name,employeeNo,email,active}});cancelSharedMemberEdit();await refreshSharedManagement();alert(existing?"人員資料已更新":"人員已新增")}catch(error){console.error("儲存共用人員失敗",error);alert(`人員資料儲存失敗：${error?.code==="permission-denied"?"目前帳號沒有共用人員主檔寫入權限":error?.message||error}`)}finally{button.disabled=false}}window.saveSharedMember=saveSharedMember;
async function toggleSharedMember(id,active){if(blockUserAdminAction())return;if(sharedPeopleError){alert("共用人員資料未完整載入");return}const member=sharedMemberList.find(item=>item.id===id);if(!member)return;if(!active&&!confirm(`確定停用 ${member.name||"這位人員"}？共用主檔狀態會影響其他系統；郵件權限請另至權限管理確認。`))return;try{await updateDoc(doc(db,"members",id),{active,updatedAt:new Date(),updatedByEmail:normalizeMailEmail(currentUserEmail)});await writeAuditLog({action:"update",category:"member",targetId:id,targetLabel:member.name,before:{active:member.active!==false},after:{active}});await refreshSharedManagement()}catch(error){alert(`變更人員狀態失敗：${error?.code==="permission-denied"?"沒有共用主檔寫入權限":error?.message||error}`)}}window.toggleSharedMember=toggleSharedMember;
async function deleteSharedMember(id){if(blockUserAdminAction())return;if(sharedPeopleError){alert("共用人員資料未完整載入");return}const member=sharedMemberList.find(item=>item.id===id);if(!member)return;const email=mailMemberEmail(member);if(!await askAppConfirm("刪除共用人員",`確定永久刪除 ${mailMemberDepartment(member)} ${member.name||"這位人員"}？建議離職人員優先使用「停用」。`,{danger:true,confirmText:"繼續"}))return;if(!await askAppConfirm("再次確認跨系統刪除","此動作會刪除共用人員、Google 帳號與印鑑權限，並停用對應的郵件白名單。確定繼續？",{danger:true,confirmText:"永久刪除"}))return;try{const batch=writeBatch(db);batch.delete(doc(db,"members",id));sharedMemberAccountList.filter(item=>(item.memberId||item.id)===id).forEach(item=>batch.delete(doc(db,"memberAccounts",item.id)));if(email)batch.delete(doc(db,"sealPermissions",email));userList.filter(user=>normalizeMailEmail(user.email)===email).forEach(user=>batch.update(doc(db,"users",user.id),{enabled:false}));await batch.commit();await writeAuditLog({action:"delete",category:"member",targetId:id,targetLabel:member.name,before:member});await refreshSharedManagement();showAppToast("已刪除共用人員。") }catch(error){showAppToast(`刪除共用人員失敗：${error?.code==="permission-denied"?"沒有共用主檔寫入權限":error?.message||error}`,"error")}}window.deleteSharedMember=deleteSharedMember;
function memberExportRows(){return sharedMemberList.map(member=>({"部門":mailMemberDepartment(member),"姓名":member.name||"","員工編號":mailMemberEmployeeNo(member),"Google帳號":mailMemberEmail(member),"狀態":member.active===false?"停用":"啟用"}))}
async function writeMemberWorkbook(rows,name){if(!await loadDocumentLibrary("XLSX"))return;const sheet=XLSX.utils.json_to_sheet(rows,{header:["部門","姓名","員工編號","Google帳號","狀態"]});sheet["!cols"]=[{wch:18},{wch:16},{wch:17},{wch:32},{wch:12}];const book=XLSX.utils.book_new();XLSX.utils.book_append_sheet(book,sheet,"人員名單");XLSX.writeFile(book,name)}
function downloadMemberTemplate(){writeMemberWorkbook([{"部門":"行政部","姓名":"王小明","員工編號":"7901","Google帳號":"example@gmail.com","狀態":"啟用"}],"人員匯入標準範本.xlsx")}window.downloadMemberTemplate=downloadMemberTemplate;
function exportSharedMembers(){writeMemberWorkbook(memberExportRows(),"共用人員名單.xlsx")}window.exportSharedMembers=exportSharedMembers;
function chooseMemberImport(){if(blockUserAdminAction())return;pendingMemberImport=null;$("memberImportSummary").innerHTML="";$("memberImportErrors").innerHTML="";$("memberImportReview").innerHTML="";$("memberImportMissing").innerHTML="";$("confirmMemberImportButton").disabled=true;document.querySelector('input[name="memberImportMode"][value="partial"]').checked=true;$("memberImportDialog").showModal()}window.chooseMemberImport=chooseMemberImport;
function closeMemberImport(){if(memberImportBusy)return;$("memberImportDialog").close();pendingMemberImport=null}window.closeMemberImport=closeMemberImport;
function memberCell(row,names){for(const name of names){const key=Object.keys(row).find(item=>String(item).replace(/^\uFEFF/,"").trim()===name);if(key!==undefined)return row[key]}return""}
function buildMemberImportReview(rows,mode){const emailNames=["Google帳號","Google 帳號","Google Email","Email","電子郵件"],hasEmailColumn=Object.keys(rows[0]||{}).some(key=>emailNames.includes(String(key).replace(/^\uFEFF/,"").trim())),validDepartments=new Set(departmentList.map(item=>item.name)),existingByNo=new Map(sharedMemberList.map(member=>[mailMemberEmployeeNo(member),member]).filter(item=>item[0])),seenNos=new Set(),seenEmails=new Set(),uploadedNos=new Set(),errors=[],items=[];rows.forEach((row,index)=>{const line=index+2,department=String(memberCell(row,["部門"])).trim(),name=String(memberCell(row,["姓名"])).trim(),employeeNo=String(memberCell(row,["員工編號","員編"])).trim(),email=normalizeMailEmail(memberCell(row,emailNames)),status=String(memberCell(row,["狀態"])).trim().toLowerCase();if(employeeNo)uploadedNos.add(employeeNo);if(!department||!name||!employeeNo){errors.push(`第 ${line} 列：部門、姓名與員工編號為必填`);return}if(!validDepartments.has(department)){errors.push(`第 ${line} 列：找不到部門「${department}」`);return}if(seenNos.has(employeeNo)){errors.push(`第 ${line} 列：員工編號 ${employeeNo} 重複`);return}seenNos.add(employeeNo);if(email&&!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)){errors.push(`第 ${line} 列：Google 帳號格式不正確`);return}if(email&&seenEmails.has(email)){errors.push(`第 ${line} 列：Google 帳號 ${email} 重複`);return}if(email)seenEmails.add(email);const existing=existingByNo.get(employeeNo)||null,owner=email&&sharedMemberList.find(member=>member.id!==existing?.id&&mailMemberEmail(member)===email);if(owner){errors.push(`第 ${line} 列：Google 帳號已由 ${owner.name||"其他人員"} 使用`);return}items.push({line,existing,data:{department,name,employeeNo,active:!["停用","否","false","0","no"].includes(status)},email:hasEmailColumn?email:existing?mailMemberEmail(existing):"",writeEmail:hasEmailColumn})});const missing=mode==="full"?sharedMemberList.filter(member=>member.active!==false&&!uploadedNos.has(mailMemberEmployeeNo(member))):[];return{mode,items,errors,missing,addCount:items.filter(item=>!item.existing).length,updateCount:items.filter(item=>item.existing).length}}
function renderMemberImportReview(){const state=pendingMemberImport;if(!state)return;const review=state.review;$("memberImportSummary").innerHTML=`<div><span>檔案</span><strong>${esc(state.fileName)}</strong></div><div><span>可匯入</span><strong>${review.items.length}</strong></div><div><span>新增</span><strong>${review.addCount}</strong></div><div><span>更新</span><strong>${review.updateCount}</strong></div><div><span>錯誤</span><strong>${review.errors.length}</strong></div>`;$("memberImportErrors").innerHTML=review.errors.length?`<details><summary>${review.errors.length} 筆資料有誤，匯入時會略過</summary><ul>${review.errors.map(error=>`<li>${esc(error)}</li>`).join("")}</ul></details>`:"";$("memberImportReview").innerHTML=review.items.length?`<table class="management-table"><thead><tr><th>處理</th><th>部門</th><th>姓名</th><th>員工編號</th><th>Google 帳號</th><th>狀態</th></tr></thead><tbody>${review.items.map(item=>`<tr><td>${item.existing?"更新":"新增"}</td><td>${esc(item.data.department)}</td><td>${esc(item.data.name)}</td><td>${esc(item.data.employeeNo)}</td><td>${esc(item.email||"未設定")}</td><td>${item.data.active?"啟用":"停用"}</td></tr>`).join("")}</tbody></table>`:'<div class="permission-empty">沒有可匯入的資料</div>';$("memberImportMissing").innerHTML=review.mode==="full"?`<div class="member-missing-head"><strong>檔案中未出現的啟用人員：${review.missing.length} 位</strong><span>僅勾選的人員會停用</span></div>${review.missing.length?`<div class="member-missing-list">${review.missing.map(member=>`<label><input type="checkbox" class="member-missing-check" value="${esc(member.id)}"><span>${esc(mailMemberDepartment(member))} · ${esc(member.name||"")} · ${esc(mailMemberEmployeeNo(member))}</span></label>`).join("")}</div>`:""}`:"";$("confirmMemberImportButton").disabled=!review.items.length}
function updateMemberImportMode(){if(!pendingMemberImport)return;pendingMemberImport.review=buildMemberImportReview(pendingMemberImport.rows,document.querySelector('input[name="memberImportMode"]:checked')?.value||"partial");renderMemberImportReview()}window.updateMemberImportMode=updateMemberImportMode;
async function importSharedMembers(file){if(!file)return;if(!await loadDocumentLibrary("XLSX"))return;if(sharedPeopleError){alert("共用人員資料未完整載入，無法安全比對匯入資料");return}try{const workbook=XLSX.read(await file.arrayBuffer(),{type:"array"}),sheet=workbook.Sheets[workbook.SheetNames[0]],rows=XLSX.utils.sheet_to_json(sheet,{defval:"",raw:false});if(!rows.length)throw new Error("檔案沒有可匯入的資料");pendingMemberImport={fileName:file.name,rows,review:buildMemberImportReview(rows,document.querySelector('input[name="memberImportMode"]:checked')?.value||"partial")};renderMemberImportReview()}catch(error){pendingMemberImport=null;$("memberImportErrors").innerHTML=`<div class="error-box">讀取失敗：${esc(error?.message||error)}</div>`;$("confirmMemberImportButton").disabled=true}}window.importSharedMembers=importSharedMembers;
async function confirmSharedMemberImport(){if(blockUserAdminAction()||memberImportBusy||!pendingMemberImport)return;const review=pendingMemberImport.review,disableIds=review.mode==="full"?[...document.querySelectorAll(".member-missing-check:checked")].map(input=>input.value):[];if(!review.items.length)return;memberImportBusy=true;const button=$("confirmMemberImportButton");button.disabled=true;button.textContent="匯入中...";let saved=0,disabled=0;try{for(const item of review.items){await persistSharedMember(item);saved++}for(const id of disableIds){await updateDoc(doc(db,"members",id),{active:false,updatedAt:new Date(),updatedByEmail:normalizeMailEmail(currentUserEmail)});disabled++}await writeAuditLog({action:"update",category:"member",targetLabel:"共用人員 Excel 匯入",after:{fileName:pendingMemberImport.fileName,added:review.addCount,updated:review.updateCount,disabled}});memberImportBusy=false;closeMemberImport();await refreshSharedManagement();alert(`匯入完成：${saved} 位人員${disabled?`，另停用 ${disabled} 位`:""}`)}catch(error){console.error("匯入共用人員失敗",error);memberImportBusy=false;try{await refreshSharedManagement();updateMemberImportMode()}catch(reloadError){console.error(reloadError)}alert(`已處理 ${saved} 位人員、停用 ${disabled} 位後停止。請核對資料再重試。\n${error?.code==="permission-denied"?"目前帳號沒有共用主檔寫入權限":error?.message||error}`)}finally{button.disabled=false;button.textContent="確認匯入"}}window.confirmSharedMemberImport=confirmSharedMemberImport;
async function loadMailRecords(){const snap=await getDocs(collection(db,"mailRecords"));mailRecords=[];snap.forEach(s=>mailRecords.push({id:s.id,...s.data()}));mailRecords.sort((a,b)=>(getTime(b.createdTime)||Date.parse(b.receiveDate||0))-(getTime(a.createdTime)||Date.parse(a.receiveDate||0)));renderDashboard();renderMailTable();renderSheetPage();refreshIncomingSenderSuggestions();refreshAllIncomingReceiverSuggestions()}
async function loadOutgoingBatches(){const snap=await getDocs(collection(db,"outgoingMailBatches"));outgoingBatches=[];generalOutgoingRecords=[];snap.forEach(s=>{const record={id:s.id,...s.data()};if(record.sourceType==="general")generalOutgoingRecords.push(record);else outgoingBatches.push(record)});outgoingBatches.sort((a,b)=>(getTime(b.createdTime)||Date.parse(b.sendDate||0))-(getTime(a.createdTime)||Date.parse(a.sendDate||0)));generalOutgoingRecords.sort((a,b)=>(getTime(b.updatedTime)||getTime(b.createdTime)||Date.parse(b.sendDate||0))-(getTime(a.updatedTime)||getTime(a.createdTime)||Date.parse(a.sendDate||0)));refreshOutgoingHistorySuggestions();renderDashboard();renderOutgoingBatchList();renderGeneralOutgoingList();renderMailTable();}

function buildOutgoingSuggestionEntries(general=generalOutgoingRecords,bulk=outgoingBatches){const entries=[];for(const record of general){entries.push({receiverName:String(record.receiverName||"").trim(),address:String(record.address||"").trim(),senderName:String(record.senderName||"").trim(),time:getTime(record.updatedTime)||getTime(record.createdTime)||Date.parse(record.sendDate||0)||0})}for(const batch of bulk){const time=getTime(batch.updatedTime)||getTime(batch.createdTime)||Date.parse(batch.sendDate||0)||0;for(const item of batch.items||[]){entries.push({receiverName:String(item.receiverName||"").trim(),address:String(item.address||"").trim(),senderName:String(batch.senderName||"").trim(),time})}}return entries.sort((a,b)=>b.time-a.time)}
function uniqueOutgoingSuggestions(entries,field){const seen=new Set(),values=[];for(const entry of entries){const value=entry[field];if(!value)continue;const key=value.toLocaleLowerCase();if(seen.has(key))continue;seen.add(key);values.push(value)}return values}
function setOutgoingSuggestionOptions(list,values){if(!list)return;const fragment=document.createDocumentFragment();for(const value of values){const option=document.createElement("option");option.value=value;fragment.appendChild(option)}list.replaceChildren(fragment)}
function outgoingAddressesForRecipient(name){const key=String(name||"").trim().toLocaleLowerCase();if(!key)return[];return uniqueOutgoingSuggestions(outgoingSuggestionEntries.filter(entry=>entry.receiverName.toLocaleLowerCase()===key),"address")}
function refreshOutgoingAddressSuggestions(row){const input=row?.querySelector('[data-field="address"]'),list=row?.querySelector(".outgoing-address-suggestion-list");if(!input||!list)return[];const addresses=outgoingAddressesForRecipient(row.querySelector('[data-field="receiverName"]')?.value);setOutgoingSuggestionOptions(list,addresses);input.setAttribute("list",addresses.length?list.id:"outgoingAddressOptions");return addresses}
function refreshAllOutgoingAddressSuggestions(){document.querySelectorAll("#generalOutgoingRows tr,#outgoingEntryRows tr").forEach(refreshOutgoingAddressSuggestions)}
function refreshOutgoingHistorySuggestions(){outgoingSuggestionEntries=buildOutgoingSuggestionEntries();setOutgoingSuggestionOptions($("outgoingSenderOptions"),uniqueOutgoingSuggestions(outgoingSuggestionEntries,"senderName"));setOutgoingSuggestionOptions($("outgoingRecipientOptions"),uniqueOutgoingSuggestions(outgoingSuggestionEntries,"receiverName"));setOutgoingSuggestionOptions($("outgoingAddressOptions"),uniqueOutgoingSuggestions(outgoingSuggestionEntries,"address"));refreshAllOutgoingAddressSuggestions()}
function updateOutgoingRecipientSuggestions(input){const row=input.closest("tr"),address=row?.querySelector('[data-field="address"]');if(!row||!address)return;const name=input.value.trim();if(address.dataset.suggestedFor&&address.dataset.suggestedFor!==name){if(address.value===address.dataset.suggestedAddress)address.value="";delete address.dataset.suggestedFor;delete address.dataset.suggestedAddress}const addresses=refreshOutgoingAddressSuggestions(row);if(addresses.length===1&&!address.value.trim()){address.value=addresses[0];address.dataset.suggestedFor=name;address.dataset.suggestedAddress=addresses[0]}}
function openOutgoingSuggestions(button){const input=button.closest(".receiver-combobox")?.querySelector("input");if(!input)return;input.focus();try{if(typeof input.showPicker==="function")input.showPicker()}catch(error){console.debug("寄件歷史建議選單需由瀏覽器自動展開",error)}}window.openOutgoingSuggestions=openOutgoingSuggestions;

function incomingRowHtml(item={}, index=0){
  const types = currentMailTypes();
  const receiverListId=`incomingReceiverOptions${++incomingSuggestionListSerial}`;
  const typeOpts = types.map((t,i)=>`<option value="${esc(t)}" ${item.mailType===t?'selected':''}>${i+1}. ${esc(t)}</option>`).join("");
  const typeHtml = item.mailType && !types.includes(item.mailType)
    ? `<option value="${esc(item.mailType)}" selected>${esc(item.mailType)} (歷史)</option>` + typeOpts
    : typeOpts;
  const deptOpts = departmentList.map((d,i)=>`<option value="${esc(d.name)}" ${item.department===d.name?'selected':''}>${i+1}. ${esc(d.name)}</option>`).join("");
  const deptHtml = `<option value="">請選擇</option>` + deptOpts;
  return `<tr class="outgoing-entry-row incoming-entry-row" data-id="${esc(item.id||'')}">
    <td class="incoming-seq" style="text-align:center">${index+1}</td>
    <td data-label="郵件類型"><select data-field="mailType" style="width:100%;border:1px solid #dbe4f0;border-radius:8px;padding:8px;font-size:14px;background:#fff">${typeHtml}</select></td>
    <td data-label="掛號／單號"><input data-field="trackingNo" value="${esc(item.trackingNo||"")}" style="width:100%;padding:9px;border:1px solid #dbe4f0;border-radius:8px;"></td>
    <td class="incoming-sender-cell" data-label="寄件人／寄件單位"><div class="receiver-combobox"><input data-field="sender" value="${esc(item.sender||"")}" list="incomingSenderOptions" autocomplete="off" aria-label="寄件人或寄件單位，可輸入關鍵字或展開歷史名單"><button type="button" class="receiver-combobox-toggle" aria-label="展開歷史寄件人或寄件單位" onclick="openSenderSuggestions(this)"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6"></path></svg></button></div></td>
    <td data-label="收件部門"><select data-field="department" style="width:100%;border:1px solid #dbe4f0;border-radius:8px;padding:8px;font-size:14px;background:#fff">${deptHtml}</select></td>
    <td class="incoming-receiver-cell" data-label="收件人"><div class="receiver-combobox"><input data-field="receiver" value="${esc(item.receiver||"")}" list="${receiverListId}" autocomplete="off" aria-label="收件人，可輸入姓名或展開近期收件人"><button type="button" class="receiver-combobox-toggle" aria-label="展開近期收件人" onclick="openReceiverSuggestions(this)"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6"></path></svg></button><datalist id="${receiverListId}" class="receiver-suggestion-list"></datalist></div><span class="proxy-tag" hidden></span>${proxyEditor(item)}</td>
    <td class="incoming-row-actions"><input type="hidden" data-field="remark" value="${esc(item.remark||"")}">${item.id?'<span class="editing-row-note">編輯既有資料</span>'+proxyControl():'<div class="row-action-group">'+proxyControl()+'<button type="button" class="btn btn-gray row-action-btn" title="複製上一列內容" onclick="copyPreviousIncomingRow(this)">複製</button><button type="button" class="btn btn-gray row-action-btn" title="在下方新增空白列" onclick="addBlankIncomingRow(this)">新增</button><button type="button" class="btn btn-red row-action-btn" title="刪除這一列" onclick="removeIncomingRow(this)">刪除</button></div>'}</td>
  </tr>`;
}
function renderIncomingRows(items=[]){
  const rows=[...items];
  if(rows.length===0) rows.push({mailType: currentMailTypes()[0]||"掛號"});
  $("incomingEntryRows").innerHTML=rows.map((item,i)=>incomingRowHtml(item,i)).join("");
  bindIncomingGrid();
  refreshAllIncomingReceiverSuggestions();
  refreshIncomingRows();
}
function refreshIncomingRows(){
  const rows=[...document.querySelectorAll(".incoming-entry-row")];
  let count=0;
  rows.forEach((row,i)=>{
    row.querySelector(".incoming-seq").textContent=i+1;
    const sender=row.querySelector('[data-field="sender"]').value.trim();
    const receiver=row.querySelector('[data-field="receiver"]').value.trim();
    const dept=row.querySelector('[data-field="department"]').value;
    displayProxy(row);
    const isComplete = sender && receiver && dept;
    row.classList.toggle("is-complete", Boolean(isComplete));
    if(isComplete) count++;
  });
  $("incomingItemCount").textContent=`有效資料 ${count} 件`;
  if(!$("incomingValidationMessage").hidden)validateIncomingForm(false);
}
function bindIncomingGrid(){
  const body=$("incomingEntryRows");
  body.oninput=()=>{hideIncomingSaveStatus();refreshIncomingRows()};
  body.onchange=event=>{
    if(["department","proxyDepartment"].includes(event.target.dataset.field))syncProxy(event.target.closest("tr"),event.target.dataset.field);
    if(event.target?.dataset?.field==="department")refreshIncomingReceiverSuggestions(event.target.closest("tr"));
    hideIncomingSaveStatus();
    refreshIncomingRows();
  };
  $("receiveDate").onchange=()=>{hideIncomingSaveStatus();if(!$("incomingValidationMessage").hidden)validateIncomingForm(false)};
  body.onkeydown=event=>{
    if(event.target?.dataset?.field==="proxyDepartment")return;
    if(event.target?.dataset?.field&&["ArrowUp","ArrowDown","ArrowLeft","ArrowRight","Enter"].includes(event.key)){
      event.preventDefault();
      moveIncomingCell(event.target,event.key);
    }
  }
}
function moveIncomingCell(input,key){
  let rows=[...document.querySelectorAll(".incoming-entry-row")];
  const rowIndex=rows.indexOf(input.closest("tr"));
  const fields=["mailType","trackingNo","sender","department","receiver"];
  const fieldIndex=fields.indexOf(input.dataset.field);
  if(rowIndex<0||fieldIndex<0)return;
  let nextRow=rowIndex,nextField=fieldIndex;
  if(key==="ArrowUp")nextRow--;
  if(key==="ArrowDown"||key==="Enter")nextRow++;
  if(key==="ArrowLeft")nextField--;
  if(key==="ArrowRight")nextField++;
  if(nextField<0){nextRow--;nextField=fields.length-1}
  if(nextField>=fields.length){nextRow++;nextField=0}
  
  if(nextRow>=rows.length && (key==="ArrowDown"||key==="Enter"||key==="ArrowRight")){
    const lastRow = rows[rows.length-1];
    const prevType = lastRow.querySelector('[data-field="mailType"]').value;
    const prevDept = lastRow.querySelector('[data-field="department"]').value;
    $("incomingEntryRows").insertAdjacentHTML("beforeend", incomingRowHtml({
      mailType: prevType,
      department: prevDept
    }, rows.length));
    rows=[...document.querySelectorAll(".incoming-entry-row")];
    refreshIncomingReceiverSuggestions(rows[rows.length-1]);
    refreshIncomingRows();
  }
  
  if(nextRow<0||nextRow>=rows.length)return;
  const target=rows[nextRow].querySelector(`[data-field="${fields[nextField]}"]`);
  if(target){target.focus();if(target.select&&target.tagName!=="SELECT")target.select()}
}
function recentReceiversForDepartment(department,limit=20){if(!department)return[];const seen=new Set(),results=[];const ordered=[...mailRecords].sort((a,b)=>(getTime(b.createdTime)||Date.parse(b.receiveDate||0))-(getTime(a.createdTime)||Date.parse(a.receiveDate||0)));for(const record of ordered){const receiver=(record.receiver||"").trim();if(record.department===department&&receiver&&!seen.has(receiver)){seen.add(receiver);results.push(receiver);if(results.length>=limit)break}}return results}
function refreshIncomingSenderSuggestions(){const list=$("incomingSenderOptions");if(!list)return;const seen=new Set();list.replaceChildren();const fragment=document.createDocumentFragment();for(const record of mailRecords){const sender=String(record.sender||"").trim();if(!sender||seen.has(sender))continue;seen.add(sender);const option=document.createElement("option");option.value=sender;fragment.appendChild(option)}list.appendChild(fragment)}
function refreshIncomingReceiverSuggestions(row){if(!row)return;const department=row.querySelector('[data-field="department"]')?.value||"",list=row.querySelector(".receiver-suggestion-list");if(!list)return;const names=recentReceiversForDepartment(department);list.innerHTML=names.map(name=>`<option value="${esc(name)}"></option>`).join("")}
function refreshAllIncomingReceiverSuggestions(){document.querySelectorAll(".incoming-entry-row").forEach(refreshIncomingReceiverSuggestions)}
function openSenderSuggestions(button){const input=button.closest(".receiver-combobox")?.querySelector('[data-field="sender"]');if(!input)return;input.focus();try{if(typeof input.showPicker==="function")input.showPicker()}catch(error){console.debug("寄件人建議選單需由瀏覽器自動展開",error)}} window.openSenderSuggestions=openSenderSuggestions;
function openReceiverSuggestions(button){const input=button.closest(".receiver-combobox")?.querySelector('[data-field="receiver"]');if(!input)return;input.focus();try{if(typeof input.showPicker==="function")input.showPicker()}catch(error){console.debug("收件人建議選單需由瀏覽器自動展開",error)}} window.openReceiverSuggestions=openReceiverSuggestions;
// 收件部門供搜尋與統計使用，簽收單按交付部門分組。
function deliveryRecord(record){
  return record.proxyDepartment?{...record,department:record.proxyDepartment}:record;
}
function keepPrintHistory(before,patch){
  if(before?.printed&&!before.printSnapshot){
    patch.printSnapshot={...printSnapshotOf(deliveryRecord(before)),reconstructed:true};
  }
}
function proxyOptions(value=""){
  const names=departmentList.map(d=>d.name);
  if(value&&!names.includes(value))names.push(value);
  return names.map(name=>`<option value="${esc(name)}" ${name===value?"selected":""}>${esc(name)}</option>`).join("");
}
function proxyControl(){
  return `<button type="button" class="btn btn-gray row-action-btn proxy-toggle" aria-expanded="false" onclick="toggleProxy(this)">代收</button>`;
}
function proxyEditor(item){
  return `<div class="proxy-editor" hidden><select data-field="proxyDepartment" aria-label="代收部門"><option value="">無代收（交原部門）</option>${proxyOptions(item.proxyDepartment)}</select></div>`;
}
function displayProxy(row,expanded){
  const el=row.querySelector(".proxy-editor"),btn=row.querySelector(".proxy-toggle"),badge=row.querySelector(".proxy-tag");
  const val=el.querySelector("select").value;
  if(expanded!==undefined)el.hidden=!expanded;
  btn.setAttribute("aria-expanded",String(!el.hidden));
  btn.classList.toggle("has-proxy",!!val);
  badge.hidden=!val;
  badge.textContent=val?val+"代收":"";
}
window.toggleProxy=btn=>{
  const row=btn.closest("tr"),editor=row.querySelector(".proxy-editor");
  displayProxy(row,editor.hidden);
  if(!editor.hidden)editor.querySelector("select").focus();
};
function syncProxy(row,field){
  const select=row.querySelector('[data-field="proxyDepartment"]');
  if(select.value&&select.value===row.querySelector('[data-field="department"]').value){
    select.value="";
    showAppToast("與收件部門相同，已改為交原部門。");
  }
  displayProxy(row,field==="proxyDepartment"?false:undefined);
}
function proxyChip(r){
  return r.proxyDepartment?`<span class="proxy-tag">${esc(r.proxyDepartment)}代收</span>`:"";
}

window.openProxyBatch=()=>{
  if($("directionFilter").value==="outgoing")return;
  const records=getFilteredRecords();
  if(!records.length){showAppToast("目前沒有可修正的收件資料。");return}
  const dialog=$("proxyBatch"),body=$("proxyList"),status=$("proxyStatus"),apply=$("proxyApply");
  const chosen=new Map(),uid=auth.currentUser?.uid,session=authRun;
  let reviewing=false,busy=false,page=0;
  const recipientDept=r=>r.proxyDepartment||r.department;
  const opts=proxyOptions();
  const summary=r=>[formatDate(r.receiveDate),r.receiver,r.sender,r.trackingNo,r.printed?"已列印":"未列印"].filter(Boolean).join(" · ");
  const filtered=()=>{
    const kw=$("proxySearch").value.trim().toLowerCase();
    return records.filter(r=>(summary(r)+" "+r.department+" "+recipientDept(r)).toLowerCase().includes(kw));
  };
  const ok=(r,dept)=>!!dept&&dept!==r.department&&dept!==recipientDept(r);
  function update(){
    const invalid=[...chosen].filter(([r,dept])=>!ok(r,dept)).length;
    status.textContent="已選 "+chosen.size+" 筆"+(invalid?"，請為 "+invalid+" 筆選擇不同的實際部門":"");
    apply.textContent=reviewing?"確認修正 "+chosen.size+" 筆":"預覽修正";
    apply.disabled=!chosen.size||invalid>0||chosen.size>50;
    $("proxyBack").hidden=!reviewing;
    $("proxyTools").hidden=reviewing;
    $("proxyNav").hidden=reviewing;
    $("proxyTitle").textContent=reviewing?"確認代收修正":"批次修正代收";
  }
  function render(){
    const list=reviewing?[...chosen.keys()]:filtered();
    const shown=reviewing?list:list.slice(page*20,page*20+20);
    $("proxyPage").textContent=(page+1)+" / "+Math.max(1,Math.ceil(list.length/20))+" 頁，共 "+list.length+" 筆";
    $("proxyPrev").disabled=page===0;
    $("proxyNext").disabled=(page+1)*20>=list.length;
    body.innerHTML=shown.map((r,i)=>{
      const target=chosen.get(r)||"";
      const change=reviewing?`<b>${esc(r.department)} → ${esc(target)}</b>`:`<select aria-label="第 ${i+1} 筆實際收件部門"><option value="">實際收件部門</option>${opts}</select>`;
      return `<div class="proxy-item"><label>${reviewing?"":`<input type="checkbox" ${chosen.has(r)?"checked":""}>`}<span><strong>${esc(summary(r))}</strong><small>原登錄 ${esc(r.department)}　·　${esc(recipientDept(r))}代收</small></span></label>${change}</div>`;
    }).join("")||"<p>查無符合的收件資料</p>";
    if(!reviewing)Array.from(body.children).forEach((el,i)=>{
      const r=shown[i];if(!r)return;
      const check=el.querySelector("input"),select=el.querySelector("select");
      select.value=chosen.get(r)||"";
      for(const option of select.options)if(option.value&&!ok(r,option.value))option.disabled=true;
      const set=on=>{
        if(on&&!chosen.has(r)&&chosen.size>=50){check.checked=false;select.value="";status.textContent="一次最多 50 筆，請分批修正。";return}
        check.checked=on;
        if(on)chosen.set(r,select.value);
        else{chosen.delete(r);select.value=""}
        update();
      };
      check.onchange=()=>set(check.checked);
      select.onchange=()=>set(true);
    });
    body.scrollTop=0;
    update();
  }
  function close(){if(!busy)dialog.close()}
  dialog.oncancel=e=>{if(busy)e.preventDefault()};
  dialog.onclose=()=>{body.replaceChildren();apply.onclick=null;dialog.oncancel=null;for(const e of dialog.querySelectorAll("button,input,select")){e.onclick=null;e.oninput=null;e.disabled=false}};
  $("proxySearch").value="";
  $("proxySearch").oninput=()=>{page=0;render()};
  $("proxyPrev").onclick=()=>{page--;render()};
  $("proxyNext").onclick=()=>{page++;render()};
  $("proxyCancel").onclick=close;
  $("proxyBack").onclick=()=>{reviewing=false;render()};
  $("proxyClear").onclick=()=>{chosen.clear();render()};
  apply.onclick=async()=>{
    if(busy||!chosen.size||chosen.size>50||[...chosen].some(([r,d])=>!ok(r,d)))return;
    if(!reviewing){reviewing=true;render();return}
    const entries=[...chosen];
    if(entries.some(([r])=>Array.from(document.querySelectorAll(".incoming-entry-row")).some(row=>row.dataset.id===r.id))){
      status.textContent="有勾選的郵件正在收件登錄編輯中，請先結束編輯。";return;
    }
    busy=true;
    dialog.querySelectorAll("button,input,select").forEach(el=>el.disabled=true);
    status.textContent="正在核對並修正…";
    try{
      await runTransaction(db,async tx=>{
        if(!uid||session!==authRun||uid!==auth.currentUser?.uid)throw Error("請重新登入");
        const refs=entries.map(([r])=>doc(db,"mailRecords",r.id));
        const snaps=await Promise.all(refs.map(ref=>tx.get(ref)));
        const changes=[];
        entries.forEach(([r,dept],i)=>{
          const live=snaps[i].data();
          if(!live||["department","proxyDepartment","receiver","sender","receiveDate","trackingNo","printed","printBatchNo","mailType"].some(k=>live[k]!==r[k]))throw Error("資料已變更，請重新整理後再選取");
          const patch={department:dept,proxyDepartment:recipientDept(live)};
          keepPrintHistory(live,patch);
          tx.update(refs[i],patch);
          changes.push({id:r.id,receiver:r.receiver||"",from:r.department,to:dept,proxy:patch.proxyDepartment});
        });
        tx.set(doc(collection(db,"mailAuditLogs")),{actorName:currentUser,actorEmail:currentUserEmail,actorRole:currentRole,action:"update",category:"mailRecord",targetLabel:"批次修正代收 "+entries.length+" 筆",after:{count:entries.length,changes},createdAt:new Date()});
      });
    }catch(e){
      busy=false;
      dialog.querySelectorAll("button,input,select").forEach(el=>el.disabled=false);
      status.textContent="修正未確認完成。"+e.message+"，請重新整理核對。";
      apply.disabled=true;
      return;
    }
    busy=false;close();
    try{await loadMailRecords();showAppToast("已修正 "+entries.length+" 筆，原列印批次已保留。")}
    catch{showAppToast("已完成修正，請重新整理核對清單。","error")}
  };
  render();dialog.showModal();
};

function incomingRowValues(row){const value=name=>row.querySelector(`[data-field="${name}"]`)?.value||"";return {mailType:value("mailType"),trackingNo:value("trackingNo"),sender:value("sender"),department:value("department"),proxyDepartment:value("proxyDepartment"),receiver:value("receiver"),remark:value("remark")}}
function copyPreviousIncomingRow(button){const row=button.closest("tr"),rows=[...document.querySelectorAll(".incoming-entry-row")],index=rows.indexOf(row);if(index<=0){alert("第一列沒有上一列可以複製");return}const values=incomingRowValues(rows[index-1]);Object.entries(values).forEach(([field,value])=>{const control=row.querySelector(`[data-field="${field}"]`);if(control)control.value=value});row.dataset.id="";refreshIncomingReceiverSuggestions(row);refreshIncomingRows();row.querySelector('[data-field="trackingNo"]').focus()} window.copyPreviousIncomingRow=copyPreviousIncomingRow;
function addBlankIncomingRow(button){const row=button.closest("tr"),index=[...document.querySelectorAll(".incoming-entry-row")].indexOf(row);row.insertAdjacentHTML("afterend",incomingRowHtml({mailType:currentMailTypes()[0]||"掛號"},index+1));const added=row.nextElementSibling;refreshIncomingReceiverSuggestions(added);refreshIncomingRows();added.querySelector('[data-field="mailType"]').focus()} window.addBlankIncomingRow=addBlankIncomingRow;
function removeIncomingRow(button){const row=button.closest("tr"),rows=[...document.querySelectorAll(".incoming-entry-row")];if(rows.length===1){renderIncomingRows([]);return}row.remove();refreshIncomingRows()} window.removeIncomingRow=removeIncomingRow;
function resetMailForm(){
  $("receiveDate").value=todayStr();
  hideIncomingValidation();
  hideIncomingSaveStatus();
  $("incomingNextActions").hidden=true;
  renderIncomingRows([]);
  captureFormBaseline("registerPage");
} window.resetMailForm=resetMailForm;
function hideIncomingValidation(){const box=$("incomingValidationMessage");box.hidden=true;box.textContent="";$("receiveDate").classList.remove("incoming-field-invalid");$("receiveDate").removeAttribute("aria-invalid")}
function hideIncomingSaveStatus(){const box=$("incomingSaveStatus");box.hidden=true;box.textContent="";box.classList.remove("incoming-form-warning")}
function showIncomingSaveStatus(message,warning=false){const box=$("incomingSaveStatus");box.textContent=message;box.hidden=false;box.classList.toggle("incoming-form-warning",warning)}
function setIncomingSaving(saving){incomingSaveInProgress=saving;$("saveIncomingButton").disabled=saving;$("incomingResetButton").disabled=saving;$("receiveDate").disabled=saving;document.querySelectorAll("#incomingEntryRows input,#incomingEntryRows select,#incomingEntryRows button").forEach(control=>control.disabled=saving)}
function readIncomingEntries(){
  return [...document.querySelectorAll(".incoming-entry-row")].map((row,index)=>{
    const get=name=>row.querySelector(`[data-field="${name}"]`).value.trim();
    return {row,index,item:{
      id: row.dataset.id||"",
      mailType: get("mailType"),
      trackingNo: get("trackingNo"),
      sender: get("sender"),
      department: get("department"),proxyDepartment:get("proxyDepartment"),
      receiver: get("receiver"),
      remark: get("remark")
    }}
  });
}
function validateIncomingForm(focusError=true){
  const entries=readIncomingEntries(),issues=[],ready=[];
  const date=$("receiveDate").value;
  $("receiveDate").classList.toggle("incoming-field-invalid",!date);
  if(date)$("receiveDate").removeAttribute("aria-invalid");else $("receiveDate").setAttribute("aria-invalid","true");
  for(const entry of entries){
    const {row,item,index}=entry;
    const started=Boolean(item.id||item.trackingNo||item.sender||item.receiver||item.proxyDepartment||item.remark);
    const missing=started?[["sender","寄件人／寄件單位"],["department","收件部門"],["receiver","收件人"]].filter(([field])=>!item[field]):[];
    row.classList.toggle("incoming-row-invalid",missing.length>0);
    for(const field of ["sender","department","receiver"]){const control=row.querySelector(`[data-field="${field}"]`),invalid=missing.some(([name])=>name===field);control.classList.toggle("incoming-field-invalid",invalid);if(invalid)control.setAttribute("aria-invalid","true");else control.removeAttribute("aria-invalid")}
    if(missing.length)issues.push({index:index+1,row,missing});else if(started)ready.push(entry);
  }
  const box=$("incomingValidationMessage");
  if(!date)box.textContent="請先填寫收件日期。";
  else if(issues.length){const detail=issues.slice(0,4).map(issue=>`第 ${issue.index} 列缺少${issue.missing.map(([,label])=>label).join("、")}`).join("；");box.textContent=`${detail}${issues.length>4?`；另有 ${issues.length-4} 列未完成`:""}。請補齊後再儲存。`}
  else if(!ready.length)box.textContent="請至少填寫一筆郵件的寄件人、收件部門與收件人。";
  else if(ready.length>500)box.textContent="單次最多儲存 500 筆；請分批登錄。";
  else box.textContent="";
  box.hidden=!box.textContent;
  if(box.textContent&&focusError){const target=!date?$("receiveDate"):issues.length?issues[0].row.querySelector(`[data-field="${issues[0].missing[0][0]}"]`):entries[0]?.row.querySelector('[data-field="sender"]');target?.focus();target?.scrollIntoView({block:"center",behavior:"smooth"})}
  return {valid:!box.textContent,entries:ready,date};
}

async function saveMailRecord(){
  if(incomingSaveInProgress)return;
  const {valid,entries,date}=validateIncomingForm();
  if(!valid)return;
  const last=entries[entries.length-1].item;
  setIncomingSaving(true);
  try{
    let added=0, updated=0;
    let baseTime=Date.now();
    const batch=writeBatch(db),audits=[];
    for(const {row,item} of entries){
      const data={receiveDate:date, mailType:item.mailType, trackingNo:item.trackingNo, sender:item.sender, department:item.department, proxyDepartment:item.proxyDepartment, receiver:item.receiver, remark:item.remark};
      if(!item.id&&!item.proxyDepartment)delete data.proxyDepartment;
      if(item.id){
        const before=mailRecords.find(r=>r.id===item.id);
        keepPrintHistory(before,data);
        batch.update(doc(db,"mailRecords",item.id),data);
        audits.push({action:"update",targetId:item.id,targetLabel:mailLabel(data),before,after:{...before,...data}});
        updated++;
      }else{
        const ref=row.dataset.pendingId?doc(db,"mailRecords",row.dataset.pendingId):doc(collection(db,"mailRecords"));
        row.dataset.pendingId=ref.id;
        if(!row.dataset.pendingCreatedTime)row.dataset.pendingCreatedTime=new Date(++baseTime).toISOString();
        const createData={...data,printed:false,createdBy:currentUser,createdByEmail:currentUserEmail,createdTime:new Date(row.dataset.pendingCreatedTime)};
        batch.set(ref,createData);
        audits.push({action:"create",targetId:ref.id,targetLabel:mailLabel(data),after:{...data,printed:false}});
        added++;
      }
    }
    await batch.commit();
    hideIncomingValidation();
    $("receiveDate").value=date;
    renderIncomingRows([{mailType:last.mailType,department:last.department}]);
    captureFormBaseline("registerPage");
    showIncomingSaveStatus(`已儲存：新增 ${added} 筆、更新 ${updated} 筆。可直接輸入下一筆。`);
    setIncomingSaving(false);
    $("incomingEntryRows").querySelector('[data-field="trackingNo"]')?.focus();
    const auditJob=(async()=>{const auditBatch=writeBatch(db);for(const audit of audits)auditBatch.set(doc(collection(db,"mailAuditLogs")),{actorName:currentUser,actorEmail:currentUserEmail,actorRole:currentRole,action:audit.action,category:"mailRecord",targetId:audit.targetId,targetLabel:audit.targetLabel,before:compact(audit.before),after:compact(audit.after),createdAt:new Date()});await auditBatch.commit()})();
    const [reloadResult,auditResult]=await Promise.allSettled([loadMailRecords(),auditJob]);
    const warnings=[];
    if(reloadResult.status==="rejected"){console.error("儲存後清單更新失敗",reloadResult.reason);warnings.push("清單更新失敗，請重新整理查看")}
    if(auditResult.status==="rejected"){console.error("儲存後操作紀錄寫入失敗",auditResult.reason);warnings.push("操作紀錄更新失敗，請通知管理員")}
    if(warnings.length)showIncomingSaveStatus(`郵件已儲存 ${added+updated} 筆，但${warnings.join("；")}。`,true);
    $("incomingNextActions").hidden=false;$("incomingNextActions").dataset.date=date;
  }catch(e){
    console.error(e);
    const box=$("incomingValidationMessage");box.textContent="這次提交未確認成功，原輸入內容已保留。請先核對郵件查詢，再重試："+(e.message||e);box.hidden=false;
  }finally{
    if(incomingSaveInProgress)setIncomingSaving(false);
  }
} window.saveMailRecord=saveMailRecord;

function editMail(id){
  const r=mailRecords.find(x=>x.id===id);
  if(!r)return;
  if(!confirmReplaceForm("registerPage")||!showPage("registerPage",document.querySelector('[onclick*=registerPage]')))return;
  hideIncomingValidation();
  hideIncomingSaveStatus();
  $("incomingNextActions").hidden=true;
  $("receiveDate").value=r.receiveDate||todayStr();
  renderIncomingRows([r]);
  captureFormBaseline("registerPage");
} window.editMail=editMail;
async function deleteMail(id){const r=mailRecords.find(x=>x.id===id);if(!await askAppConfirm("刪除收件紀錄","確定刪除此筆郵件資料？",{danger:true,confirmText:"刪除"}))return;try{await deleteDoc(doc(db,"mailRecords",id));await writeAuditLog({action:"delete",category:"mailRecord",targetId:id,targetLabel:mailLabel(r),before:r});await loadMailRecords();showAppToast("已刪除收件紀錄。") }catch(error){showAppToast(`刪除失敗：${error?.message||error}`,"error")}}
window.deleteMail=deleteMail;
async function togglePrinted(id,printed){const r=mailRecords.find(x=>x.id===id);await updateDoc(doc(db,"mailRecords",id),{printed:!printed,printedAt:!printed?new Date():null,printedBy:!printed?currentUser:""});await writeAuditLog({action:"update",category:"mailRecord",targetId:id,targetLabel:mailLabel(r),before:r,after:{...r,printed:!printed}});await loadMailRecords();}
window.togglePrinted=togglePrinted;

function requiresOutgoingTracking(mailType){return /掛號|限掛|快捷/.test(mailType||"")}
function generalPostalDigits(value){return PostalTracking.digits(String(value??"").normalize("NFKC"))}
function resolveGeneralTrackingNumber(value,suffix=""){const number=generalPostalDigits(value),tail=generalPostalDigits(suffix);if(!number)return {number:"",error:""};if(PostalTracking.validFull(number))return {number,error:""};if(/^\d{6}$/.test(number))return PostalTracking.validSuffix(tail)?{number:number+tail,error:""}:{number:"",error:"前 6 碼須補同批後 8 碼，或直接填完整 14／20 碼"};return {number:"",error:"掛號號碼須為完整 14 或 20 碼；只有前 6 碼時請填同批後 8 碼"}}
function generalOutgoingTrackingStatus(record){const number=generalPostalDigits(record.trackingNo);if(PostalTracking.validFull(number))return "completed";if(number||requiresOutgoingTracking(record.mailType))return "pending";return "not_required"}
function generalOutgoingStatusLabel(status){return {pending:"待補號碼",completed:"已有號碼",not_required:"無須單號"}[status]||"未分類"}
function generalOutgoingStatusBadge(record){const status=generalOutgoingTrackingStatus(record),className=status==="pending"?"badge-yellow":status==="completed"?"badge-green":"badge-gray",label=record.trackingNo&&!PostalTracking.validFull(generalPostalDigits(record.trackingNo))?"待補完整碼":generalOutgoingStatusLabel(status);return `<span class="badge ${className}">${label}</span>`}
function generalOutgoingRecordLabel(record){return record.trackingNo||record.recordNo||record.receiverName||record.id||"一般寄件"}
function generalOutgoingTypeOptions(selected=""){const types=generalOutgoingTypes();if(selected&&!types.includes(selected))types.push(selected);return types.map(type=>`<option value="${esc(type)}" ${type===selected?"selected":""}>${esc(type)}${!GENERAL_OUTGOING_TYPE_ORDER.includes(type)?"（舊資料）":""}</option>`).join("")}
function generalOutgoingRowHtml(item={},index=0){const type=item.mailType||"平信",addressListId=`outgoingAddressOptions${++outgoingSuggestionListSerial}`;return `<tr class="general-outgoing-entry-row" data-id="${esc(item.id||"")}">
  <td class="general-outgoing-seq">${index+1}</td>
  <td data-label="郵件種類"><select data-field="mailType">${generalOutgoingTypeOptions(type)}</select></td>
  <td data-label="收件人／單位"><div class="receiver-combobox"><input data-field="receiverName" value="${esc(item.receiverName||"")}" list="outgoingRecipientOptions" autocomplete="off" placeholder="姓名或單位" aria-label="收件人或單位，可輸入關鍵字或展開寄件歷史名單"><button type="button" class="receiver-combobox-toggle" aria-label="展開歷史收件人或單位" onclick="openOutgoingSuggestions(this)"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6"></path></svg></button></div></td>
  <td data-label="寄達地址"><div class="receiver-combobox"><input data-field="address" value="${esc(item.address||"")}" list="outgoingAddressOptions" autocomplete="off" placeholder="完整寄達地址" aria-label="寄達地址，可輸入關鍵字或展開歷史地址"><button type="button" class="receiver-combobox-toggle" aria-label="展開歷史寄達地址" onclick="openOutgoingSuggestions(this)"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6"></path></svg></button><datalist id="${addressListId}" class="outgoing-address-suggestion-list"></datalist></div></td>
  <td data-label="掛號號碼"><input data-field="trackingNo" inputmode="numeric" maxlength="30" value="${esc(item.trackingNo||"")}" placeholder="完整 14／20 碼或前 6 碼"></td>
  <td data-label="備註"><input data-field="remark" value="${esc(item.remark||"")}" placeholder="選填"></td>
  <td class="incoming-row-actions"><div class="row-action-group"><button type="button" class="btn btn-gray row-action-btn" title="複製上一列內容" onclick="copyPreviousGeneralOutgoingRow(this)">複製</button><button type="button" class="btn btn-gray row-action-btn" title="在下方新增空白列" onclick="addBlankGeneralOutgoingRow(this)">新增</button><button type="button" class="btn btn-red row-action-btn" title="刪除這一列" onclick="removeGeneralOutgoingRow(this)">刪除</button></div></td>
</tr>`}
function generalOutgoingRowValues(row){const value=name=>row.querySelector(`[data-field="${name}"]`)?.value.trim()||"";return {id:row.dataset.id||"",mailType:value("mailType"),receiverName:value("receiverName"),address:value("address"),trackingNo:value("trackingNo"),remark:value("remark")}}
function generalOutgoingRawItems(){return [...document.querySelectorAll(".general-outgoing-entry-row")].map(generalOutgoingRowValues)}
function syncGeneralOutgoingTrackingInput(row){const type=row.querySelector('[data-field="mailType"]')?.value||"",input=row.querySelector('[data-field="trackingNo"]');if(!input)return;const required=requiresOutgoingTracking(type);input.placeholder=required?"完整 14／20 碼，可稍後補登":"有號碼請填完整 14／20 碼";row.classList.toggle("tracking-pending",required&&!resolveGeneralTrackingNumber(input.value,$("generalPostalSuffix8")?.value||"").number)}
function refreshGeneralOutgoingRows(){const rows=[...document.querySelectorAll(".general-outgoing-entry-row")],suffix=$("generalPostalSuffix8")?.value||"";rows.forEach((row,index)=>{row.querySelector(".general-outgoing-seq").textContent=index+1;syncGeneralOutgoingTrackingInput(row)});const valid=rows.map(generalOutgoingRowValues).filter(item=>item.receiverName&&item.address).length,shorts=rows.map(generalOutgoingRowValues).filter(item=>item.receiverName&&item.address&&/^\d{6}$/.test(generalPostalDigits(item.trackingNo)));$("generalOutgoingItemCount").textContent=`有效資料 ${valid} 件`;const preview=$("generalTrackingPreview");if(preview)preview.textContent=shorts.length?(PostalTracking.validSuffix(generalPostalDigits(suffix))?`將補齊 ${shorts.length} 筆 14 碼；例如 ${generalPostalDigits(shorts[0].trackingNo)+generalPostalDigits(suffix)}。請核對執據。`:`有 ${shorts.length} 筆只填前 6 碼，請填同批後 8 碼，或直接輸入完整 14／20 碼。`):"";const tool=$("generalSuffixTool");if(tool){if(shorts.length&&!tool.dataset.autoOpened){tool.open=true;tool.dataset.autoOpened="true"}if(!shorts.length)delete tool.dataset.autoOpened}if(window.lucide)lucide.createIcons()}
function useLatestGeneralPostalSuffix(){const latest=latestPostalSuffixBatch();if(!latest){alert("目前沒有已確認的大宗後 8 碼，請依郵局執據手動填寫。");return}$("generalPostalSuffix8").value=latest.postalSuffix8;refreshGeneralOutgoingRows()} window.useLatestGeneralPostalSuffix=useLatestGeneralPostalSuffix;
function moveGeneralOutgoingCell(control,key){const row=control.closest(".general-outgoing-entry-row"),rows=[...document.querySelectorAll(".general-outgoing-entry-row")],fields=["mailType","receiverName","address","trackingNo","remark"],rowIndex=rows.indexOf(row),fieldIndex=fields.indexOf(control.dataset.field);if(rowIndex<0||fieldIndex<0)return;let nextRow=rowIndex,nextField=fieldIndex;if(key==="ArrowUp")nextRow--;if(key==="ArrowDown"||key==="Enter")nextRow++;if(key==="ArrowLeft")nextField--;if(key==="ArrowRight")nextField++;if(nextField<0){nextRow--;nextField=fields.length-1}if(nextField>=fields.length){nextRow++;nextField=0}if(nextRow>=rows.length){rows[rows.length-1].insertAdjacentHTML("afterend",generalOutgoingRowHtml({mailType:control.dataset.field==="mailType"?control.value:"平信"},rows.length));bindGeneralOutgoingGrid();rows=[...document.querySelectorAll(".general-outgoing-entry-row")]}if(nextRow<0||nextRow>=rows.length)return;const target=rows[nextRow].querySelector(`[data-field="${fields[nextField]}"]`);if(target){target.focus();if(target.select&&target.tagName!=="SELECT")target.select()}}
function bindGeneralOutgoingGrid(){const body=$("generalOutgoingRows");if(!body)return;body.oninput=event=>{if(event.target.dataset.field==="receiverName")updateOutgoingRecipientSuggestions(event.target);if(event.target.dataset.field==="address"){delete event.target.dataset.suggestedFor;delete event.target.dataset.suggestedAddress}if(event.target.dataset.field==="trackingNo")syncGeneralOutgoingTrackingInput(event.target.closest("tr"));refreshGeneralOutgoingRows()};body.onchange=event=>{if(event.target.dataset.field==="mailType")syncGeneralOutgoingTrackingInput(event.target.closest("tr"));refreshGeneralOutgoingRows()};body.onkeydown=event=>{if(["ArrowUp","ArrowDown","ArrowLeft","ArrowRight","Enter"].includes(event.key)){event.preventDefault();moveGeneralOutgoingCell(event.target,event.key)}}}
function renderGeneralOutgoingRows(items=[]){const rows=items.length?items:[{mailType:"平信"},{mailType:"平信"}];$("generalOutgoingRows").innerHTML=rows.map(generalOutgoingRowHtml).join("");bindGeneralOutgoingGrid();refreshAllOutgoingAddressSuggestions();refreshGeneralOutgoingRows()}
function prepareGeneralOutgoingPage(){if(!$("generalOutgoingDate").value)$("generalOutgoingDate").value=todayStr();if(!$("generalOutgoingRows").children.length)renderGeneralOutgoingRows();if(!$("generalOutgoingSender").value)$("generalOutgoingSender").value=localStorage.getItem("outgoingSenderName")||"";if(!Object.hasOwn(draftBaselines,"generalOutgoingPage"))captureFormBaseline("generalOutgoingPage");renderGeneralOutgoingList()} window.prepareGeneralOutgoingPage=prepareGeneralOutgoingPage;
function resetGeneralOutgoingForm(force=false){const hasInput=generalOutgoingRawItems().some(item=>item.receiverName||item.address||item.trackingNo||item.remark);if(!force&&hasInput&&!confirm("目前填寫的寄件資料將會清除，確定要清空重填嗎？"))return;$("generalOutgoingDate").value=todayStr();$("generalOutgoingSender").value=localStorage.getItem("outgoingSenderName")||"";$("generalPostalSuffix8").value="";renderGeneralOutgoingRows();clearGeneralOutgoingValidation();$("generalOutgoingSaveStatus").hidden=true;$("generalOutgoingNextActions").hidden=true;captureFormBaseline("generalOutgoingPage")} window.resetGeneralOutgoingForm=resetGeneralOutgoingForm;
function copyPreviousGeneralOutgoingRow(button){const row=button.closest("tr"),rows=[...document.querySelectorAll(".general-outgoing-entry-row")],index=rows.indexOf(row);if(index<=0){alert("第一列沒有上一列可以複製");return}const values=generalOutgoingRowValues(rows[index-1]);Object.entries(values).forEach(([field,value])=>{if(field==="id")return;const control=row.querySelector(`[data-field="${field}"]`);if(control)control.value=value});row.dataset.id="";delete row.dataset.pendingId;delete row.dataset.pendingCreatedTime;delete row.dataset.pendingRecordNo;refreshOutgoingAddressSuggestions(row);refreshGeneralOutgoingRows();row.querySelector('[data-field="receiverName"]').focus()} window.copyPreviousGeneralOutgoingRow=copyPreviousGeneralOutgoingRow;
function addBlankGeneralOutgoingRow(button){const row=button.closest("tr"),index=[...document.querySelectorAll(".general-outgoing-entry-row")].indexOf(row);row.insertAdjacentHTML("afterend",generalOutgoingRowHtml({mailType:"平信"},index+1));bindGeneralOutgoingGrid();refreshGeneralOutgoingRows();row.nextElementSibling.querySelector('[data-field="mailType"]').focus()} window.addBlankGeneralOutgoingRow=addBlankGeneralOutgoingRow;
function removeGeneralOutgoingRow(button){const row=button.closest("tr"),rows=[...document.querySelectorAll(".general-outgoing-entry-row")];if(rows.length===1){renderGeneralOutgoingRows();return}row.remove();refreshGeneralOutgoingRows()} window.removeGeneralOutgoingRow=removeGeneralOutgoingRow;
function clearGeneralOutgoingValidation(){const box=$("generalOutgoingValidationMessage");box.hidden=true;box.textContent="";$("generalOutgoingPage").querySelectorAll(".form-invalid").forEach(control=>{control.classList.remove("form-invalid");control.removeAttribute("aria-invalid")})}
function showGeneralOutgoingValidation(message,target){if(target){target.focus();target.classList.add("form-invalid");target.setAttribute("aria-invalid","true");target.scrollIntoView({block:"center",behavior:"smooth"})}const box=$("generalOutgoingValidationMessage");box.textContent=message;box.hidden=false}
function showGeneralOutgoingSaveStatus(message,warning=false){const box=$("generalOutgoingSaveStatus");box.textContent=message;box.hidden=false;box.classList.toggle("incoming-form-warning",warning)}
let generalOutgoingSaveInProgress=false;
async function saveGeneralOutgoingRecords(){
  if(generalOutgoingSaveInProgress)return;
  const sendDate=$("generalOutgoingDate").value,senderName=$("generalOutgoingSender").value.trim();
  clearGeneralOutgoingValidation();
  if(!sendDate){showGeneralOutgoingValidation("請填寫交寄日期。",$("generalOutgoingDate"));return}
  if(!senderName){showGeneralOutgoingValidation("請填寫寄件公司名稱。",$("generalOutgoingSender"));return}
  const entries=[...document.querySelectorAll(".general-outgoing-entry-row")].map((row,index)=>({row,index,item:generalOutgoingRowValues(row)}));
  const incomplete=entries.filter(({item})=>Boolean(item.receiverName)!==Boolean(item.address));
  if(incomplete.length){const first=incomplete[0];showGeneralOutgoingValidation(`第 ${first.index+1} 列請補齊收件人與寄達地址。`,first.row.querySelector(`[data-field="${first.item.receiverName?"address":"receiverName"}"]`));return}
  const items=entries.filter(({item})=>item.receiverName&&item.address);
  if(!items.length){showGeneralOutgoingValidation("請至少完整填寫一筆收件人與寄達地址。",entries[0]?.row.querySelector('[data-field="receiverName"]'));return}
  if(items.length>500){showGeneralOutgoingValidation("單次最多儲存 500 筆，請分批登錄。",items[500].row);return}
  const suffix=$("generalPostalSuffix8").value.trim();
  if(suffix&&!PostalTracking.validSuffix(generalPostalDigits(suffix))){showGeneralOutgoingValidation("同批後 8 碼須為 8 位數字；請核對郵局執據。",$("generalPostalSuffix8"));return}
  const shortTypes=[...new Set(items.filter(({item})=>/^\d{6}$/.test(generalPostalDigits(item.trackingNo))).map(({item})=>item.mailType))];
  if(shortTypes.length>1&&!confirm(`前 6 碼資料包含 ${shortTypes.join("、")}，都將使用同一組後 8 碼。請確認郵局執據上的種類碼相同，是否繼續？`))return;
  for(const {row,index,item} of items){const resolved=resolveGeneralTrackingNumber(item.trackingNo,suffix);if(resolved.error){showGeneralOutgoingValidation(`第 ${index+1} 列：${resolved.error}。`,row.querySelector('[data-field="trackingNo"]'));return}item.trackingNo=resolved.number}
  localStorage.setItem("outgoingSenderName",senderName);
  generalOutgoingSaveInProgress=true;$("saveGeneralOutgoingButton").disabled=true;
  try{
    let added=0,updated=0,baseTime=Date.now();
    const batch=writeBatch(db),audits=[];
    for(const {row,index,item} of items){
      const trackingStatus=generalOutgoingTrackingStatus(item);
      const data={sendDate,mailType:item.mailType,receiverName:item.receiverName,address:item.address,trackingNo:item.trackingNo,remark:item.remark,senderName,trackingStatus,sourceType:"general",entrySource:"manual"};
      if(item.id){
        const before=generalOutgoingRecords.find(record=>record.id===item.id);
        batch.update(doc(db,"outgoingMailBatches",item.id),{...data,updatedTime:new Date(),updatedBy:currentUser,updatedByEmail:currentUserEmail});
        audits.push({action:"update",targetId:item.id,targetLabel:generalOutgoingRecordLabel({...before,...data}),before,after:{...before,...data}});
        updated++;
      }else{
        const ref=row.dataset.pendingId?doc(db,"outgoingMailBatches",row.dataset.pendingId):doc(collection(db,"outgoingMailBatches"));
        row.dataset.pendingId=ref.id;
        if(!row.dataset.pendingCreatedTime)row.dataset.pendingCreatedTime=new Date(++baseTime).toISOString();
        if(!row.dataset.pendingRecordNo)row.dataset.pendingRecordNo=`OUT-${sendDate.replaceAll("-","")}-${baseTime.toString(36).toUpperCase()}-${index+1}`;
        const recordNo=row.dataset.pendingRecordNo;
        batch.set(ref,{...data,recordNo,createdTime:new Date(row.dataset.pendingCreatedTime),createdBy:currentUser,createdByEmail:currentUserEmail});
        audits.push({action:"create",targetId:ref.id,targetLabel:generalOutgoingRecordLabel({...data,recordNo}),after:{...data,recordNo}});
        added++;
      }
    }
    await batch.commit();
    resetGeneralOutgoingForm(true);
    showGeneralOutgoingSaveStatus(`已儲存：新增 ${added} 筆、更新 ${updated} 筆一般寄件。`);
    $("generalDispatchAfterSaveButton").hidden=true;
    $("generalOutgoingNextActions").hidden=false;$("generalOutgoingNextActions").dataset.date=sendDate;
    const auditJob=(async()=>{const auditBatch=writeBatch(db);for(const audit of audits)auditBatch.set(doc(collection(db,"mailAuditLogs")),{actorName:currentUser,actorEmail:currentUserEmail,actorRole:currentRole,action:audit.action,category:"outgoingMailRecord",targetId:audit.targetId,targetLabel:audit.targetLabel,before:compact(audit.before),after:compact(audit.after),createdAt:new Date()});await auditBatch.commit()})();
    const [reloadResult,auditResult]=await Promise.allSettled([loadOutgoingBatches(),auditJob]);
    const warnings=[];
    if(reloadResult.status==="rejected"){console.error("寄件清單更新失敗",reloadResult.reason);warnings.push("清單暫時無法更新")}
    if(auditResult.status==="rejected"){console.error("操作紀錄寫入失敗",auditResult.reason);warnings.push("操作紀錄未更新")}
    if(warnings.length)showGeneralOutgoingSaveStatus(`寄件已儲存 ${added+updated} 筆，但${warnings.join("；")}。`,true);
    if(reloadResult.status==="fulfilled"){
      $("generalDispatchAfterSaveButton").hidden=!generalDispatchRecordsForDate(sendDate).length;
    }
    $("generalOutgoingPendingAction").hidden=!generalOutgoingRecords.some(record=>generalOutgoingTrackingStatus(record)==="pending");
  }catch(error){console.error(error);showGeneralOutgoingValidation("這次提交未確認成功，原輸入內容已保留。請先核對寄件紀錄，再重試："+(error?.message||error))}
  finally{generalOutgoingSaveInProgress=false;$("saveGeneralOutgoingButton").disabled=false}
} window.saveGeneralOutgoingRecords=saveGeneralOutgoingRecords;
function editGeneralOutgoingRecord(id,focusTracking=false){const record=generalOutgoingRecords.find(item=>item.id===id);if(!record||!confirmReplaceForm("generalOutgoingPage")||!showPage("generalOutgoingPage",document.querySelector('[onclick*=generalOutgoingPage]')))return;$("generalOutgoingDate").value=record.sendDate||todayStr();$("generalOutgoingSender").value=record.senderName||"";$("generalPostalSuffix8").value="";renderGeneralOutgoingRows([record]);clearGeneralOutgoingValidation();$("generalOutgoingSaveStatus").hidden=true;$("generalOutgoingNextActions").hidden=true;captureFormBaseline("generalOutgoingPage");if(focusTracking)requestAnimationFrame(()=>{const input=$("generalOutgoingRows").querySelector('[data-field="trackingNo"]');input?.focus();input?.select()})} window.editGeneralOutgoingRecord=editGeneralOutgoingRecord;
async function deleteGeneralOutgoingRecord(id){const record=generalOutgoingRecords.find(item=>item.id===id);if(!record||!await askAppConfirm("刪除寄件紀錄",`確定刪除寄給「${record.receiverName||""}」的寄件紀錄？`,{danger:true,confirmText:"刪除"}))return;try{await deleteDoc(doc(db,"outgoingMailBatches",id));await writeAuditLog({action:"delete",category:"outgoingMailRecord",targetId:id,targetLabel:generalOutgoingRecordLabel(record),before:record});await loadOutgoingBatches();showAppToast("已刪除寄件紀錄。") }catch(error){showAppToast(`刪除失敗：${error?.message||error}`,"error")}} window.deleteGeneralOutgoingRecord=deleteGeneralOutgoingRecord;
function updateHistorySelect(id,values,allLabel){
  const select=$(id);if(!select)return;
  const current=select.value;
  const options=[{value:"",label:allLabel},...values.filter(Boolean).sort((a,b)=>String(b).localeCompare(String(a),"zh-Hant")).map(value=>({value,label:id.includes("Date")?formatDate(value):value}))];
  setSelectOptions(select,options,current);
}
function renderHistoryListPager(kind,count){
  const ids={print:"printBatchHistoryPagination",general:"generalHistoryPagination",bulk:"bulkHistoryPagination"};
  const area=$(ids[kind]);if(!area)return;
  const total=Math.max(1,Math.ceil(count/HISTORY_LIST_PAGE_SIZE));
  historyListPages[kind]=Math.min(historyListPages[kind],total);
  if(total<=1){area.innerHTML="";return}
  renderCompactPagination(ids[kind],total,historyListPages[kind],page=>{
    historyListPages[kind]=page;
    ({print:renderPrintBatchHistory,general:renderGeneralOutgoingList,bulk:renderOutgoingBatchList})[kind]();
  });
}
function changeHistoryListFilter(kind){
  historyListPages[kind]=1;
  ({print:renderPrintBatchHistory,general:renderGeneralOutgoingList,bulk:renderOutgoingBatchList})[kind]();
} window.changeHistoryListFilter=changeHistoryListFilter;
function renderGeneralOutgoingList(){
  const area=$("generalOutgoingList");if(!area)return;
  const pending=generalOutgoingRecords.filter(record=>generalOutgoingTrackingStatus(record)==="pending");
  $("generalOutgoingPendingCount").textContent=pending.length;
  updateHistorySelect("generalHistoryDateFilter",[...new Set(generalOutgoingRecords.map(record=>record.sendDate))],"全部日期");
  updateHistorySelect("generalHistoryCompanyFilter",[...new Set(generalOutgoingRecords.map(record=>record.senderName))],"全部公司");
  const date=$("generalHistoryDateFilter").value,company=$("generalHistoryCompanyFilter").value;
  const status=$("generalHistoryStatusFilter").value;
  const ordered=generalOutgoingRecords
    .filter(record=>(!date||record.sendDate===date)&&(!company||record.senderName===company)&&(!status||generalOutgoingTrackingStatus(record)===status))
    .sort((a,b)=>compareMailDateOrder(a,b,"sendDate"));
  $("generalHistoryCount").textContent=`共 ${ordered.length} 筆`;
  renderHistoryListPager("general",ordered.length);
  const page=ordered.slice((historyListPages.general-1)*HISTORY_LIST_PAGE_SIZE,historyListPages.general*HISTORY_LIST_PAGE_SIZE);
  area.innerHTML=page.length?page.map(record=>{
    const status=generalOutgoingTrackingStatus(record);
    const action=status==="pending"?`<button class="btn btn-yellow" onclick="editGeneralOutgoingRecord('${record.id}',true)">補登號碼</button>`:`<button class="btn btn-gray" onclick="editGeneralOutgoingRecord('${record.id}')">編輯</button>`;
    return `<div class="maintenance-item general-outgoing-record"><div><strong>${esc(record.receiverName||"-")}</strong> ${generalOutgoingStatusBadge(record)} ${record.entrySource==="excel"?'<span class="badge badge-blue">Excel 匯入</span>':""}<br><span>${esc(formatDate(record.sendDate))} · ${esc(record.mailType||"-")} · ${esc(record.address||"-")} · ${esc(record.senderName||"-")}</span></div><div class="maintenance-actions">${action}<button class="btn btn-red" onclick="deleteGeneralOutgoingRecord('${record.id}')">刪除</button></div></div>`;
  }).join(""):`<p class="page-desc">沒有符合篩選條件的一般寄件紀錄。</p>`;
  if(window.lucide)lucide.createIcons();
}
function openOutgoingHistory(){if(!showPage("historyPage",document.querySelector('[onclick*=historyPage]')))return;$("directionFilter").value="outgoing";$("outgoingSourceFilter").value="general";currentPage=1;renderMailTable()} window.openOutgoingHistory=openOutgoingHistory;

const GENERAL_DISPATCH_TYPES=new Set(["平信","限時","印刷品"]);
const GENERAL_DISPATCH_PAGE_SIZE=15;
let generalDispatchRecords=[];

function generalDispatchRecordsForDate(date){
  if(!date)return [];
  return generalOutgoingRecords
    .filter(record=>record.sendDate===date&&GENERAL_DISPATCH_TYPES.has(record.mailType)&&!String(record.trackingNo??"").trim())
    .sort((a,b)=>getTime(a.createdTime)-getTime(b.createdTime)||String(a.id).localeCompare(String(b.id)));
}

function openGeneralDispatchSheet(date){
  const dialog=$("generalDispatchDialog");
  $("generalDispatchDate").value=date||$("generalHistoryDateFilter").value||todayStr();
  renderGeneralDispatchPreview();
  dialog.showModal();
}
window.openGeneralDispatchSheet=openGeneralDispatchSheet;

function renderGeneralDispatchPreview(){
  generalDispatchRecords=generalDispatchRecordsForDate($("generalDispatchDate").value);
  $("generalDispatchRows").innerHTML=generalDispatchRecords.length?generalDispatchRecords.map((record,index)=>`
    <tr class="general-dispatch-row">
      <td data-label="編號">${index+1}</td>
      <td data-label="類別">${esc(record.mailType)}<label class="general-dispatch-stamp"><input type="checkbox" data-stamp> 自貼郵票</label></td>
      <td data-label="收件人">${esc(record.receiverName||"-")}</td>
      <td data-label="寄達地址">${esc(record.address||"")}</td>
      <td data-label="郵資"><input type="number" inputmode="numeric" min="0" max="999999" step="1" data-postage aria-label="第 ${index+1} 筆郵資（元）" placeholder="元"></td>
      <td data-label="備註">${esc(record.remark||"")}</td>
    </tr>`).join(""):`<tr><td colspan="6" class="general-dispatch-empty">這個日期沒有可列印的郵寄明細。</td></tr>`;
  updateGeneralDispatchSummary();
}

function readGeneralDispatchPostage(){
  const inputs=[...$("generalDispatchRows").querySelectorAll("[data-postage]")];
  const entries=inputs.map(input=>{
    const selfStamped=input.disabled;
    const postage=selfStamped?0:input.value===""?null:Number(input.value);
    return {input,selfStamped,postage};
  });
  const invalid=entries.find(({input})=>!input.validity.valid);
  const missing=entries.filter(entry=>entry.postage===null).length;
  const total=entries.reduce((sum,entry)=>sum+(entry.postage||0),0);
  return {entries,invalid,missing,total};
}

function updateGeneralDispatchSummary(){
  const {invalid,missing,total}=readGeneralDispatchPostage();
  const count=generalDispatchRecords.length;
  const postageText=invalid?"請將郵資填為有效的整數金額":missing
    ?`已填郵資 ${total.toLocaleString("zh-TW")} 元，${missing} 筆郵資留白`
    :`本日支付郵資 ${total.toLocaleString("zh-TW")} 元`;
  $("generalDispatchSummary").textContent=count?`共 ${count} 筆｜${postageText}`:"共 0 筆";
  $("printGeneralDispatchButton").disabled=!count||Boolean(invalid);
}

function buildGeneralDispatchPages(date,records,postage){
  const [year,month,day]=date.split("-").map(Number);
  const pageCount=Math.ceil(records.length/GENERAL_DISPATCH_PAGE_SIZE);
  return Array.from({length:pageCount},(_,pageIndex)=>{
    const start=pageIndex*GENERAL_DISPATCH_PAGE_SIZE;
    const rows=Array.from({length:GENERAL_DISPATCH_PAGE_SIZE},(_,rowIndex)=>{
      const index=start+rowIndex;
      const record=records[index];
      if(!record)return "<tr><td></td><td></td><td></td><td></td><td></td><td></td></tr>";
      const {postage:amount,selfStamped}=postage.entries[index];
      return `<tr><td>${index+1}</td><td>${esc(record.mailType)}${selfStamped?"<small>自貼郵票</small>":""}</td><td>${esc(record.receiverName||"-")}</td><td class="general-dispatch-address">${esc(record.address||"")}</td><td>${amount??""}</td><td>${esc(record.remark||"")}</td></tr>`;
    }).join("");
    const total=postage.missing?"":postage.total.toLocaleString("zh-TW");
    return `<section class="general-dispatch-paper">
      <header><h1>郵寄明細</h1><p>民國 ${year-1911} 年 ${month} 月 ${day} 日</p></header>
      <table>
        <colgroup><col style="width:7%"><col style="width:13%"><col style="width:19%"><col style="width:39%"><col style="width:9%"><col style="width:13%"></colgroup>
        <thead><tr><th>編號</th><th>類別</th><th>收件人</th><th>寄達地址</th><th>郵資</th><th>備註</th></tr></thead>
        <tbody>${rows}</tbody>
      </table>
      <footer>
        ${pageIndex===pageCount-1?`<div class="general-dispatch-total-line">本日支付郵資：<span class="general-dispatch-total">${total}</span> 元</div>`:""}
        ${pageCount>1?`<small>第 ${pageIndex+1}／${pageCount} 頁</small>`:""}
      </footer>
    </section>`;
  }).join("");
}

function printGeneralDispatchSheet(){
  const date=$("generalDispatchDate").value;
  if(!generalDispatchRecords.length||generalDispatchRecords[0].sendDate!==date)return;
  const postage=readGeneralDispatchPostage();
  if(postage.invalid){postage.invalid.input.reportValidity();return}
  $("generalDispatchPrintArea").innerHTML=buildGeneralDispatchPages(date,generalDispatchRecords,postage);
  document.body.classList.add("printing-general-dispatch");
  window.print();
}

$("generalDispatchDate").addEventListener("change",renderGeneralDispatchPreview);
$("generalDispatchRows").addEventListener("input",event=>{
  if(event.target.matches("[data-stamp]")){
    event.target.closest("tr").querySelector("[data-postage]").disabled=event.target.checked;
  }
  updateGeneralDispatchSummary();
});
$("printGeneralDispatchButton").addEventListener("click",printGeneralDispatchSheet);
window.addEventListener("afterprint",()=>{
  if(!document.body.classList.contains("printing-general-dispatch"))return;
  document.body.classList.remove("printing-general-dispatch");
  $("generalDispatchPrintArea").replaceChildren();
});

function excelImportMatrix(sheetName){
  const sheet=excelImportWorkbook?.Sheets[sheetName];
  if(!sheet)return [];
  const matrix=XLSX.utils.sheet_to_json(sheet,{header:1,defval:"",raw:false,blankrows:true,dateNF:"yyyy/mm/dd"});
  const firstRow=sheet["!ref"]?XLSX.utils.decode_range(sheet["!ref"]).s.r:0;
  return firstRow?[...Array.from({length:firstRow},()=>[]),...matrix]:matrix;
}
function excelImportColumns(matrix,headerRow){
  return Math.min(60,Math.max(0,...matrix.slice(0,Math.min(matrix.length,50)).map(row=>row?.length||0),headerRow>=0?(matrix[headerRow]?.length||0):0));
}
async function openExcelImportPreview(file){
  if(!file)return;
  try{
    if(file.size>10*1024*1024)throw new Error("檔案超過 10 MB，請先拆分或精簡工作表");
    if(!await loadDocumentLibrary("XLSX"))return;
    excelImportWorkbook=XLSX.read(await file.arrayBuffer(),{type:"array",cellDates:false});
    if(!excelImportWorkbook.SheetNames.length)throw new Error("檔案中沒有工作表");
    const ranked=excelImportWorkbook.SheetNames.map(name=>{
      const matrix=excelImportMatrix(name),headerRow=MailExcelImport.findHeaderRow(matrix),mapping=MailExcelImport.guessColumns(matrix[headerRow]||[]);
      return {name,headerRow,score:["trackingNo","receiverName","address"].filter(key=>mapping[key]>=0).length,matrix};
    }).sort((a,b)=>b.score-a.score||b.matrix.length-a.matrix.length);
    const choice=ranked[0];
    $("excelImportFilename").textContent=file.name;
    $("excelImportSuffix8").value="";
    $("excelImportSheet").innerHTML=excelImportWorkbook.SheetNames.map(name=>`<option value="${esc(name)}">${esc(name)}</option>`).join("");
    $("excelImportSheet").value=choice.name;
    excelImportCurrentSheet=choice.name;
    setExcelImportHeaderOptions(choice.matrix,choice.headerRow);
    rebuildExcelImportPreview();
    const dialog=$("excelImportDialog");
    if(!dialog.open)dialog.showModal();
  }catch(error){
    console.error("Excel 檔案讀取失敗",error);
    excelImportWorkbook=null;
    showAppToast("Excel 讀取失敗："+(error?.message||error),"error");
  }finally{$("generalImportFile").value=""}
} window.openExcelImportPreview=openExcelImportPreview;
function setExcelImportHeaderOptions(matrix,selected){
  const options=['<option value="-1">沒有欄名，從第 1 列開始</option>'];
  for(let index=0;index<Math.min(30,matrix.length);index++){
    const label=(matrix[index]||[]).slice(0,4).map(value=>String(value??"").trim()).filter(Boolean).join("、").slice(0,45);
    options.push(`<option value="${index}">第 ${index+1} 列${label?`：${esc(label)}`:""}</option>`);
  }
  $("excelImportHeaderRow").innerHTML=options.join("");
  $("excelImportHeaderRow").value=String(selected);
}
function changeExcelImportSource(){
  const sheetName=$("excelImportSheet").value,matrix=excelImportMatrix(sheetName);
  if(!matrix.length){$("excelImportRows").innerHTML="";$("excelImportSummary").textContent="這個工作表沒有資料";$("confirmExcelImportButton").disabled=true;return}
  const selected=Number($("excelImportHeaderRow").value);
  if(sheetName!==excelImportCurrentSheet){excelImportCurrentSheet=sheetName;setExcelImportHeaderOptions(matrix,MailExcelImport.findHeaderRow(matrix))}
  else if(!Number.isInteger(selected)||selected>=matrix.length)setExcelImportHeaderOptions(matrix,MailExcelImport.findHeaderRow(matrix));
  else if($("excelImportHeaderRow").options.length!==Math.min(30,matrix.length)+1)setExcelImportHeaderOptions(matrix,MailExcelImport.findHeaderRow(matrix));
  rebuildExcelImportPreview();
} window.changeExcelImportSource=changeExcelImportSource;
function renderExcelImportMapping(matrix,headerRow){
  const headers=headerRow>=0?(matrix[headerRow]||[]):[];
  const count=excelImportColumns(matrix,headerRow);
  $("excelImportMappingFields").innerHTML=MailExcelImport.fields.map(field=>{
    const options=['<option value="-1">未對應／使用頁面預設</option>'];
    for(let index=0;index<count;index++)options.push(`<option value="${index}">${MailExcelImport.excelColumn(index)} · ${esc(String(headers[index]||`第 ${index+1} 欄`).slice(0,35))}</option>`);
    return `<label>${field.label}<select data-field="${field.key}" onchange="changeExcelImportMapping(this)">${options.join("")}</select></label>`;
  }).join("");
  for(const select of $("excelImportMappingFields").querySelectorAll("select"))select.value=String(excelImportMapping[select.dataset.field]??-1);
}
function rebuildExcelImportPreview(){
  const matrix=excelImportMatrix($("excelImportSheet").value),headerRow=Number($("excelImportHeaderRow").value);
  excelImportMapping=headerRow>=0?MailExcelImport.guessColumns(matrix[headerRow]||[]):Object.fromEntries(MailExcelImport.fields.map(field=>[field.key,-1]));
  renderExcelImportMapping(matrix,headerRow);
  createExcelImportDraft(matrix,headerRow);
}
function changeExcelImportMapping(select){
  excelImportMapping[select.dataset.field]=Number(select.value);
  const matrix=excelImportMatrix($("excelImportSheet").value);
  createExcelImportDraft(matrix,Number($("excelImportHeaderRow").value));
} window.changeExcelImportMapping=changeExcelImportMapping;
function createExcelImportDraft(matrix,headerRow){
  excelImportRows=MailExcelImport.makeDraftRows(matrix,headerRow,excelImportMapping,{
    sendDate:$("generalOutgoingDate").value||todayStr(),senderName:$("generalOutgoingSender").value.trim()||localStorage.getItem("outgoingSenderName")||"",mailType:"掛號函件"
  });
  excelImportRows.forEach(row=>{row.mailType=outgoingTypeGroup(row.mailType)||"掛號函件"});
  const trackingColumn=excelImportMapping.trackingNo;
  const sheet=excelImportWorkbook?.Sheets[$("excelImportSheet").value];
  if(trackingColumn>=0&&sheet)for(const row of excelImportRows){
    const cell=sheet[`${MailExcelImport.excelColumn(trackingColumn)}${row.sourceRow}`];
    row.unsafeTracking=cell?.t==="n"&&String(cell.v??"").replace(/\D/g,"").length>=15;
    row.originalTracking=row.trackingNo;
  }
  if(excelImportRows.length>1000){
    excelImportRows=[];
    $("excelImportRows").innerHTML="";
    $("excelImportSummary").textContent="此檔超過單次 1,000 筆上限，請拆成較小檔案後再匯入。";
    $("excelImportErrors").textContent="";
    $("confirmExcelImportButton").disabled=true;
    return;
  }
  renderExcelImportRows();
}
function useLatestExcelPostalSuffix(){const latest=latestPostalSuffixBatch();if(!latest){alert("目前沒有已確認的大宗後 8 碼，請依郵局執據手動填寫。");return}$("excelImportSuffix8").value=latest.postalSuffix8;refreshExcelImportValidation()} window.useLatestExcelPostalSuffix=useLatestExcelPostalSuffix;
function renderExcelImportRows(){
  const types=[...new Set([...generalOutgoingTypes(),...excelImportRows.map(row=>row.mailType).filter(Boolean)])];
  $("excelImportRows").innerHTML=excelImportRows.map((row,index)=>`<tr id="excelImportRow${index}">
    <td><input type="checkbox" aria-label="匯入第 ${row.sourceRow} 列" ${row.excluded?"":"checked"} ${row.imported?"disabled":""} onchange="toggleExcelImportRow(${index},this.checked)"></td>
    <td>${row.sourceRow}</td>
    <td><input type="date" value="${esc(row.sendDate)}" oninput="updateExcelImportCell(${index},'sendDate',this.value)"></td>
    <td><select onchange="updateExcelImportCell(${index},'mailType',this.value)">${types.map(type=>`<option value="${esc(type)}" ${type===row.mailType?"selected":""}>${esc(type)}</option>`).join("")}</select></td>
    <td><input type="text" value="${esc(row.trackingNo)}" oninput="updateExcelImportCell(${index},'trackingNo',this.value)"></td>
    <td><input type="text" value="${esc(row.receiverName)}" oninput="updateExcelImportCell(${index},'receiverName',this.value)"></td>
    <td><input type="text" value="${esc(row.address)}" oninput="updateExcelImportCell(${index},'address',this.value)"></td>
    <td><input type="text" value="${esc(row.senderName)}" oninput="updateExcelImportCell(${index},'senderName',this.value)"></td>
    <td><input type="text" value="${esc(row.remark)}" oninput="updateExcelImportCell(${index},'remark',this.value)"></td>
    <td id="excelImportStatus${index}"></td>
  </tr>`).join("");
  refreshExcelImportValidation();
}
function updateExcelImportCell(index,field,value){
  if(!excelImportRows[index]||excelImportRows[index].imported)return;
  excelImportRows[index][field]=value.trim();
  refreshExcelImportValidation();
} window.updateExcelImportCell=updateExcelImportCell;
function toggleExcelImportRow(index,included){
  if(!excelImportRows[index]||excelImportRows[index].imported)return;
  excelImportRows[index].excluded=!included;
  refreshExcelImportValidation();
} window.toggleExcelImportRow=toggleExcelImportRow;
function existingOutgoingTrackingKeys(){
  return new Set([...generalOutgoingRecords.map(record=>record.trackingNo),...outgoingBatches.flatMap(batch=>(batch.items||[]).map(item=>PostalTracking.fullNumber(item,batch)||item.trackingNo))].map(MailExcelImport.trackingKey).filter(Boolean));
}
function validateExcelImportRows(){
  const existing=existingOutgoingTrackingKeys(),seen=new Set(),suffix=$("excelImportSuffix8").value.trim();
  return excelImportRows.map(row=>{
    if(row.imported)return ["已匯入"];
    if(row.excluded)return [];
    const errors=[];
    if(!row.sendDate)errors.push("缺交寄日期");
    if(!row.mailType)errors.push("缺郵件種類");
    if(!row.receiverName)errors.push("缺收件人");
    if(!row.address)errors.push("缺寄達地址");
    if(!row.senderName)errors.push("缺寄件公司");
    const resolved=resolveGeneralTrackingNumber(row.trackingNo,suffix);
    if(row.trackingNo&&resolved.error)errors.push(resolved.error);
    const key=MailExcelImport.trackingKey(resolved.number);
    if(key){
      if(/^\d+(?:\.\d+)?E[+-]?\d+$/i.test(row.trackingNo))errors.push("編號為科學記號，請核對原始號碼");
      if(row.unsafeTracking&&row.trackingNo===row.originalTracking)errors.push("Excel 數字超過 15 位，請依原始單據重新輸入");
      if(existing.has(key))errors.push("系統已有相同掛號編號");
      if(seen.has(key))errors.push("檔案內掛號編號重複");
      seen.add(key);
    }
    return errors;
  });
}
function refreshExcelImportValidation(){
  const checks=validateExcelImportRows();
  const active=excelImportRows.filter(row=>!row.excluded&&!row.imported).length;
  const invalid=checks.filter((errors,index)=>!excelImportRows[index].excluded&&!excelImportRows[index].imported&&errors.length).length;
  const excluded=excelImportRows.filter(row=>row.excluded).length,imported=excelImportRows.filter(row=>row.imported).length;
  $("excelImportSummary").innerHTML=`<span>讀取成功 ${excelImportRows.length} 筆</span><span class="ready">即將匯入 ${Math.max(0,active-invalid)} 筆</span><span class="${invalid?"invalid":""}">需修正 ${invalid} 筆</span><span>略過 ${excluded} 筆</span>${imported?`<span>已匯入 ${imported} 筆</span>`:""}`;
  $("excelImportErrors").textContent=invalid?"請修正紅色資料列，或取消勾選不匯入的列。6 碼需補同批後 8 碼；完整號碼也會與系統既有寄件紀錄比對。":"";
  for(let index=0;index<checks.length;index++){
    const row=$("excelImportRow"+index),status=$("excelImportStatus"+index),record=excelImportRows[index];
    if(!row||!status)continue;
    row.classList.toggle("has-error",!record.excluded&&!record.imported&&checks[index].length>0);
    row.classList.toggle("is-excluded",record.excluded||record.imported);
    status.className=checks[index].length&&!record.excluded&&!record.imported?"row-error":"row-ready";
    const completed=resolveGeneralTrackingNumber(record.trackingNo,$("excelImportSuffix8").value).number;
    status.textContent=record.imported?"已匯入":record.excluded?"略過":checks[index].length?checks[index].join("、"):!record.trackingNo?(requiresOutgoingTracking(record.mailType)?"待補號碼":"無須單號"):/^\d{6}$/.test(generalPostalDigits(record.trackingNo))?`將存為 ${completed}`:"可匯入";
  }
  $("confirmExcelImportButton").disabled=excelImportBusy||active===0||invalid>0;
  $("confirmExcelImportButton").textContent=excelImportBusy?"匯入中…":`確定匯入 ${Math.max(0,active-invalid)} 筆`;
  const lockSource=excelImportBusy||imported>0;
  $("excelImportSheet").disabled=lockSource;
  $("excelImportHeaderRow").disabled=lockSource;
  $("excelImportSuffix8").disabled=excelImportBusy;
  $("excelImportSuffix8").closest(".excel-import-suffix").querySelector("button").disabled=excelImportBusy;
  $("excelImportMappingFields").querySelectorAll("select").forEach(select=>select.disabled=lockSource);
  $("excelImportDialog").querySelectorAll(".excel-import-close,.excel-import-footer .btn-gray").forEach(button=>button.disabled=excelImportBusy);
  return {active,invalid};
}
function closeExcelImportDialog(){if(excelImportBusy)return;$("excelImportDialog").close();excelImportWorkbook=null;excelImportRows=[]} window.closeExcelImportDialog=closeExcelImportDialog;
$("excelImportDialog").addEventListener("cancel",event=>{if(excelImportBusy)event.preventDefault();else{excelImportWorkbook=null;excelImportRows=[]}});
async function confirmExcelImport(){
  const {active,invalid}=refreshExcelImportValidation();
  if(excelImportBusy||invalid||!active)return;
  excelImportBusy=true;refreshExcelImportValidation();
  const rows=excelImportRows.filter(row=>!row.excluded&&!row.imported),sourceFile=$("excelImportFilename").textContent,suffix=$("excelImportSuffix8").value.trim();
  const shortTypes=[...new Set(rows.filter(row=>/^\d{6}$/.test(generalPostalDigits(row.trackingNo))).map(row=>row.mailType))];
  if(shortTypes.length>1&&!await askAppConfirm("確認匯入單號",`6 碼資料包含 ${shortTypes.join("、")}，都將使用同一組後 8 碼。請確認郵局執據上的種類碼相同。`,{confirmText:"繼續匯入"})){excelImportBusy=false;refreshExcelImportValidation();return}
  let saved=0;
  try{
    for(let offset=0;offset<rows.length;offset+=400){
      const chunk=rows.slice(offset,offset+400),batch=writeBatch(db),baseTime=Date.now()+offset;
      for(const [index,row] of chunk.entries()){
        const ref=doc(collection(db,"outgoingMailBatches"));
        const recordNo=`OUT-${row.sendDate.replaceAll("-","")}-${(baseTime+index).toString(36).toUpperCase()}-${index+1}`;
        const trackingNo=resolveGeneralTrackingNumber(row.trackingNo,suffix).number;
        batch.set(ref,{sendDate:row.sendDate,mailType:row.mailType,receiverName:row.receiverName,address:row.address,trackingNo,remark:row.remark,senderName:row.senderName,trackingStatus:generalOutgoingTrackingStatus({...row,trackingNo}),sourceType:"general",entrySource:"excel",importFileName:sourceFile,importRow:row.sourceRow,recordNo,createdTime:new Date(baseTime+index),createdBy:currentUser,createdByEmail:currentUserEmail});
      }
      await batch.commit();
      chunk.forEach(row=>row.imported=true);
      saved+=chunk.length;
      renderExcelImportRows();
    }
    await writeAuditLog({action:"create",category:"outgoingMailImport",targetLabel:sourceFile,after:{count:saved,source:"excel"}});
    await loadOutgoingBatches();
    excelImportBusy=false;
    closeExcelImportDialog();
    showAppToast(`匯入完成，共新增 ${saved} 筆寄件紀錄。`);
  }catch(error){
    console.error("Excel 匯入失敗",error);
    try{await loadOutgoingBatches()}catch(reloadError){console.error("匯入後重新載入失敗",reloadError)}
    excelImportBusy=false;
    renderExcelImportRows();
    showAppToast(saved?`已匯入 ${saved} 筆，但後續寫入失敗。未完成的資料仍在預覽中，請確認後重試。\n${error?.message||error}`:`匯入失敗，尚未寫入資料：${error?.message||error}`,"error");
  }
} window.confirmExcelImport=confirmExcelImport;

function setStatsMode(mode){if(mode==="year"&&statsMode==="month"&&$("statsMonth").value)$("statsYear").value=$("statsMonth").value.slice(0,4);statsMode=mode==="year"?"year":"month";$("statsMonthMode").classList.toggle("active",statsMode==="month");$("statsYearMode").classList.toggle("active",statsMode==="year");$("statsMonthMode").setAttribute("aria-pressed",String(statsMode==="month"));$("statsYearMode").setAttribute("aria-pressed",String(statsMode==="year"));$("statsMonthControl").classList.toggle("hidden",statsMode!=="month");$("statsYearControl").classList.toggle("hidden",statsMode!=="year");renderDashboard()}window.setStatsMode=setStatsMode;
function statsToday(){const now=new Date();return `${now.getFullYear()}-${String(now.getMonth()+1).padStart(2,"0")}-${String(now.getDate()).padStart(2,"0")}`}
function statsPeriod(){const today=statsToday();if(!$("statsMonth").value)$("statsMonth").value=today.slice(0,7);if(!$("statsYear").value)$("statsYear").value=today.slice(0,4);if(statsMode==="year"){let year=Number($("statsYear").value);if(!Number.isInteger(year)||year<2000||year>2100){year=Number(today.slice(0,4));$("statsYear").value=String(year)}return String(year)}return $("statsMonth").value}
function statsCountBy(rows,key){const counts=new Map();rows.forEach(row=>{const label=String(row[key]||"").trim()||"未分類";counts.set(label,(counts.get(label)||0)+1)});return [...counts].sort((a,b)=>b[1]-a[1]||a[0].localeCompare(b[0],"zh-Hant"))}
function statsBars(rows,total,emptyText){if(!rows.length)return `<p class="stats-empty">${esc(emptyText)}</p>`;const max=rows[0][1];return rows.map(([name,count],index)=>`<div class="stats-rank-row"><span class="stats-rank-order">${index+1}</span><div class="stats-rank-main"><div class="stats-rank-info"><strong>${esc(name)}</strong><span>${count} 件 <small>(${Math.round(count/total*100)}%)</small></span></div><div class="stats-rank-track"><span style="width:${Math.max(4,Math.round(count/max*100))}%"></span></div></div></div>`).join("")}
function renderDashboard(){const period=statsPeriod(),within=date=>String(date||"").startsWith(period),incoming=mailRecords.filter(record=>within(record.receiveDate)),general=generalOutgoingRecords.filter(record=>within(record.sendDate)),bulk=outgoingBatches.flatMap(batch=>within(batch.sendDate)?(Array.isArray(batch.items)?batch.items:[]).map(item=>({...item,mailType:item.mailType||batch.mailType})):[]),outgoing=[...general,...bulk];$("statsPeriodLabel").textContent=statsMode==="year"?`${period} 年統計`:`${period.replace("-"," 年 ")} 月統計`;$("statsIncomingCount").textContent=incoming.length;$("statsOutgoingCount").textContent=outgoing.length;$("statsGeneralCount").textContent=general.length;$("statsBulkCount").textContent=bulk.length;$("statsTodayIncoming").textContent=`${mailRecords.filter(record=>record.receiveDate===statsToday()).length} 件`;$("statsPendingPrint").textContent=`${mailRecords.filter(record=>!record.printed).length} 件`;const departments=statsCountBy(incoming,"department");$("statsDepartmentCount").textContent=`${departments.length} 個部門`;$("statsDepartmentRanking").innerHTML=statsBars(departments,incoming.length,"此期間沒有收件資料");$("statsIncomingTypes").innerHTML=statsBars(statsCountBy(incoming,"mailType"),incoming.length,"此期間沒有收件資料");$("statsOutgoingTypes").innerHTML=statsBars(statsCountBy(outgoing.map(record=>({...record,mailType:outgoingTypeGroup(record.mailType)})),"mailType"),outgoing.length,"此期間沒有寄件資料")}
window.renderDashboard=renderDashboard;
function openPendingPrint(){const menu=document.querySelector('[onclick*=openSheetPage]');if(!showPage("sheetPage",menu))return;setSheetMode("normal");clearSheetPreview();$("sheetOnlyUnprinted").checked=true;$("sheetDate").value="";renderSheetPage()} window.openPendingPrint=openPendingPrint;
function groupCount(list,key){const m={};list.forEach(r=>{const k=r[key]||"未分類";m[k]=(m[k]||0)+1});return Object.entries(m).sort((a,b)=>b[1]-a[1])}
function renderSummary(id,rows){$(id).innerHTML=rows.length?rows.map(([k,v])=>`<div class="summary-item"><strong>${esc(k)}</strong><span>${v} 件</span></div>`).join(""):`<div class="summary-item"><strong>目前無資料</strong><span>0 件</span></div>`}

function compareMailDateOrder(a,b,dateField){
  return getTime(b[dateField])-getTime(a[dateField])||getTime(b.createdTime)-getTime(a.createdTime);
}

function getFilteredRecords(){const kw=($("searchInput")?.value||"").toLowerCase();const type=$("typeFilter")?.value||"";const dept=$("deptFilter")?.value||"";const printed=$("printedFilter")?.value||"";const start=$("dateStart")?.value||"";const end=$("dateEnd")?.value||"";return mailRecords.filter(r=>{const text=[r.trackingNo,r.sender,r.department,r.proxyDepartment,r.receiver,r.remark,r.mailType].join(" ").toLowerCase();return (!kw||text.includes(kw))&&(!type||r.mailType===type)&&(!dept||r.department===dept)&&(!printed||(printed==="printed"?r.printed:!r.printed))&&(!start||r.receiveDate>=start)&&(!end||r.receiveDate<=end)}).sort((a,b)=>compareMailDateOrder(a,b,"receiveDate"))}
function normalizedOutgoingRecords(){const general=generalOutgoingRecords.map(record=>({...record,sourceType:"general",sourceLabel:record.entrySource==="excel"?"Excel 匯入":"一般寄件",trackingStatus:generalOutgoingTrackingStatus(record),senderDisplay:record.senderName||"",postalTrackingNo:PostalTracking.validFull(generalPostalDigits(record.trackingNo))?generalPostalDigits(record.trackingNo):""}));const bulk=outgoingBatches.flatMap(batch=>(batch.items||[]).map((item,index)=>({...item,sourceType:"bulk",sourceLabel:"大宗寄件",batchId:batch.id,batchNo:batch.batchNo||batch.id,sendDate:batch.sendDate,createdTime:batch.createdTime,mailType:batch.mailType,senderName:batch.senderName,senderDisplay:batch.senderName||"",postalTrackingNo:PostalTracking.fullNumber(item,batch),trackingStatus:item.trackingNo?"completed":"pending",itemNo:index+1})));return [...general,...bulk].map(record=>({...record,originalMailType:record.mailType,mailType:outgoingTypeGroup(record.mailType)}))}
function getFilteredOutgoingRecords(){const kw=($("searchInput")?.value||"").toLowerCase(),type=$("typeFilter")?.value||"",source=$("outgoingSourceFilter")?.value||"",status=$("printedFilter")?.value||"",start=$("dateStart")?.value||"",end=$("dateEnd")?.value||"";return normalizedOutgoingRecords().filter(record=>{const text=[record.trackingNo,record.postalTrackingNo,record.receiverName,record.address,record.senderName,record.batchNo,record.recordNo,record.remark,record.mailType,record.originalMailType,record.sourceLabel].join(" ").toLowerCase();return (!kw||text.includes(kw))&&(!type||record.mailType===type)&&(!source||record.sourceType===source)&&(!status||record.trackingStatus===status)&&(!start||record.sendDate>=start)&&(!end||record.sendDate<=end)}).sort((a,b)=>compareMailDateOrder(a,b,"sendDate"))}
function setSelectOptions(select,options,current){select.innerHTML=options.map(option=>`<option value="${esc(option.value)}">${esc(option.label)}</option>`).join("");select.value=options.some(option=>option.value===current)?current:""}
function syncHistoryFilterMode(outgoing){$("proxyOpen").hidden=outgoing;const deptCard=$("deptFilter").closest(".filter-card"),statusSelect=$("printedFilter"),sourceCard=document.querySelector(".outgoing-source-filter"),typeSelect=$("typeFilter"),currentType=typeSelect.value,currentStatus=statusSelect.value;deptCard.style.display=outgoing?"none":"";sourceCard.hidden=!outgoing;sourceCard.style.display=outgoing?"": "none";const types=outgoing?[...new Set([...generalOutgoingTypes(),...generalOutgoingRecords.map(record=>record.mailType),...outgoingBatches.map(batch=>batch.mailType)].map(outgoingTypeGroup).filter(Boolean))]:currentMailTypes();setSelectOptions(typeSelect,[{value:"",label:"全部類型"},...types.map(type=>({value:type,label:type}))],outgoing?outgoingTypeGroup(currentType):currentType);const statuses=outgoing?[{value:"",label:"全部寄件狀態"},{value:"pending",label:"待補單號"},{value:"completed",label:"已有單號"},{value:"not_required",label:"無須單號"}]:[{value:"",label:"全部列印狀態"},{value:"unprinted",label:"未列印"},{value:"printed",label:"已列印"}];setSelectOptions(statusSelect,statuses,currentStatus);$("dateStartLabel").textContent=outgoing?"交寄日期起":"收件日期起";$("dateEndLabel").textContent=outgoing?"交寄日期迄":"收件日期迄"}
function outgoingQueryStatusBadge(record){if(record.trackingNo&&!record.postalTrackingNo)return '<span class="badge badge-yellow">待補完整碼</span>';const className=record.trackingStatus==="pending"?"badge-yellow":record.trackingStatus==="completed"?"badge-green":"badge-gray";return `<span class="badge ${className}">${generalOutgoingStatusLabel(record.trackingStatus)}</span>`}
function renderActiveFilterChips(){const area=$("activeFilterChips");if(!area)return;const filters=[["searchInput","關鍵字"],["typeFilter","類型"],["outgoingSourceFilter","來源"],["deptFilter","部門"],["printedFilter","狀態"],["dateStart","起日"],["dateEnd","迄日"]].filter(([id])=>$(id)?.value&&!(id==="deptFilter"&&$("directionFilter").value==="outgoing")&&!(id==="outgoingSourceFilter"&&$("directionFilter").value!=="outgoing"));area.replaceChildren();area.hidden=!filters.length;if(!filters.length)return;const label=document.createElement("span");label.textContent="已套用：";area.appendChild(label);for(const [id,name] of filters){const field=$(id),value=field.tagName==="SELECT"?field.selectedOptions[0]?.textContent:field.value;const button=document.createElement("button");button.type="button";button.className="active-filter-chip";button.textContent=`${name}：${value} ×`;button.setAttribute("aria-label",`清除${name}篩選`);button.onclick=()=>{field.value="";currentPage=1;renderMailTable()};area.appendChild(button)}}
const POSTAL_TRACKING_URL="https://postserv.post.gov.tw/pstmail/main_mail.html";
function shareableNumber(record,outgoing){
  if(!record||(!outgoing&&!POSTAL_INCOMING_TYPES.has(String(record.mailType||"").trim())))return "";
  const number=PostalTracking.digits(outgoing?record.postalTrackingNo:record.trackingNo);
  return PostalTracking.validFull(number)?number:"";
}
const queryPaths={
  edit:'M15 5l4 4M4 20l4-1L21 6a2.8 2.8 0 0 0-4-4L4 15z',
  batch:'M3 7V5a2 2 0 0 1 2-2h5l3 3h6a2 2 0 0 1 2 2v2M3 7v12a2 2 0 0 0 2 2h14l3-11H7L4 20',
  share:'M9 12a3 3 0 1 1-6 0 3 3 0 1 1 6 0M21 5a3 3 0 1 1-6 0 3 3 0 1 1 6 0M21 19a3 3 0 1 1-6 0 3 3 0 1 1 6 0M8.6 10.5l6.8-4M8.6 13.5l6.8 4',
  more:'M5 12h.1M12 12h.1M19 12h.1'
};
function queryActions(row,index,outgoing){
  const button=(key,label)=>`<button type="button" class="query-icon query-${key} ${key==="share"?"share-tracking-btn":""}" title="${label}" aria-label="${label}" data-row="${index}" data-query="${key}" ${key==="more"?'aria-controls="queryMore" aria-expanded="false"':""}>${key==="pending"?label:`<svg viewBox="0 0 24 24" width="18" height="18" fill="none" stroke="currentColor" stroke-linecap="round" stroke-linejoin="round" stroke-width="${key==="more"?3.5:1.9}" aria-hidden="true"><path d="${queryPaths[key]}"/></svg>`}</button>`;
  const primary=outgoing&&row.sourceType!=="general"?button("batch","開啟批次"):outgoing&&row.trackingStatus==="pending"?button("pending","補登號碼"):button("edit","編輯");
  const share=shareableNumber(row,outgoing)?button("share","分享查詢"):"";
  return `<div class="query-row-actions ${outgoing?"sent":"received"}">${primary}${share}${outgoing?"":button("more","更多操作")}</div>`;
}
let queryAnchor=null;
function closeQueryMore(){
  if(!queryAnchor)return;
  queryAnchor.setAttribute("aria-expanded","false");
  queryAnchor=null;
  $("queryMore").hidden=true;
  $("queryMore").onclick=null;
}
document.addEventListener("click",e=>{if(queryAnchor&&!queryAnchor.contains(e.target)&&!$("queryMore").contains(e.target))closeQueryMore()});
document.addEventListener("keydown",e=>{if(queryAnchor&&e.key==="Escape"){const anchor=queryAnchor;closeQueryMore();anchor.focus()}});
document.addEventListener("focusin",e=>{if(queryAnchor&&!queryAnchor.contains(e.target)&&!$("queryMore").contains(e.target))closeQueryMore()});
window.addEventListener("scroll",closeQueryMore,true);
window.addEventListener("resize",closeQueryMore);
function openQueryMore(anchor,r){
  const same=queryAnchor===anchor;
  closeQueryMore();
  if(same)return;
  queryAnchor=anchor;
  anchor.setAttribute("aria-expanded","true");
  const el=$("queryMore"),rect=anchor.getBoundingClientRect();
  el.firstElementChild.textContent=r.printed?"改為未列印":"標記為已列印";
  el.hidden=false;
  el.style.left=Math.max(8,Math.min(innerWidth-8,rect.right)-el.offsetWidth)+"px";
  el.style.top=(rect.bottom+el.offsetHeight+12<innerHeight?rect.bottom+6:Math.max(8,rect.top-el.offsetHeight-6))+"px";
  el.onclick=e=>{
    const btn=e.target.closest("button");
    if(!btn)return;
    closeQueryMore();
    anchor.focus({preventScroll:true});
    if(btn===el.firstElementChild)togglePrinted(r.id,!!r.printed);
    else deleteMail(r.id);
  };
  el.firstElementChild.focus({preventScroll:true});
}
function bindQueryRows(table,rows,outgoing){
  closeQueryMore();
  table.onclick=e=>{
    const btn=e.target.closest("button[data-query]");
    if(!btn)return;
    const r=rows[Number(btn.dataset.row)];
    switch(btn.dataset.query){
      case "edit":return outgoing?editGeneralOutgoingRecord(r.id,false):editMail(r.id);
      case "batch":return editOutgoingBatch(r.batchId);
      case "pending":return editGeneralOutgoingRecord(r.id,true);
      case "share":return openTrackingShare(r,outgoing);
      case "more":return openQueryMore(btn,r);
    }
  };
}
function openTrackingShare(record,outgoing){
  const number=shareableNumber(record,outgoing);
  if(!number){showAppToast("請先補齊完整掛號單號，再分享查詢資訊。","error");return}
  const lines=outgoing
    ?[`寄件日期：${formatDate(record.sendDate)}`,`收件者：${record.receiverName||"-"}`]
    :[`收件日期：${formatDate(record.receiveDate)}`,`寄件者：${record.sender||"-"}`,`收件者：${record.receiver||"-"}`];
  $("shareTrackingText").value=[...lines,`郵件種類：${(outgoing&&record.originalMailType)||record.mailType||"-"}`,`郵局郵件查詢網址：${POSTAL_TRACKING_URL}`,`單號：${number}`].join("\n");
  $("shareTrackingDialog").showModal();
}
function copyTrackingShareText(){const field=$("shareTrackingText");const value=field.value;const copy=navigator.clipboard?.writeText?navigator.clipboard.writeText(value):Promise.reject(new Error("Clipboard API unavailable"));copy.catch(()=>{field.focus();field.select();if(!document.execCommand("copy"))throw new Error("無法複製")}).then(()=>showAppToast("已複製查詢資訊，可貼到 LINE 或 Email。"),()=>showAppToast("複製失敗，請選取視窗中的文字手動複製。","error"))}
window.copyTrackingShareText=copyTrackingShareText;
function copyPostalTrackingNumber(value){
  const number=String(value||"").trim();
  if(!number)return;
  const field=document.createElement("textarea");
  field.value=number;
  field.style.cssText="position:fixed;left:-9999px;top:0;opacity:0";
  document.body.appendChild(field);
  field.select();
  try{document.execCommand("copy")}catch(error){console.debug("同步複製掛號號碼失敗",error)}
  field.remove();
  if(navigator.clipboard?.writeText)navigator.clipboard.writeText(number).catch(()=>{});
} window.copyPostalTrackingNumber=copyPostalTrackingNumber;
function postalTrackingLink(value,allowAny=false){
  const number=String(value||"").trim();
  return (allowAny||PostalTracking.validFull(number))&&number?`<a class="postal-tracking-link" href="${POSTAL_TRACKING_URL}" target="_blank" rel="noopener noreferrer" data-tracking="${esc(number)}" onclick="copyPostalTrackingNumber(this.dataset.tracking)" title="開啟中華郵政查詢頁並複製號碼；若號碼不完整，請先核對補齊" aria-label="開啟郵局查詢並複製號碼 ${esc(number)}">${esc(number)}<span aria-hidden="true">↗</span></a>`:number?esc(number):"-";
}
function postalTrackingCell(record){if(record.postalTrackingNo)return postalTrackingLink(record.postalTrackingNo);return record.trackingNo?`${esc(record.trackingNo)}<br><small class="postal-pending">待補完整碼</small>`:"-"}
const POSTAL_INCOMING_TYPES=new Set(["掛號","掛號包裹","限掛","限時掛號","快捷","快捷郵件","國內快捷","掛號函件"]);
function incomingPostalTrackingCell(record){const number=String(record.trackingNo||"").trim(),type=String(record.mailType||"").trim();return number&&POSTAL_INCOMING_TYPES.has(type)?postalTrackingLink(number,true):esc(number||"-")}
function renderMailTable(){const table=$("mailTable");if(!table)return;const outgoing=$("directionFilter")?.value==="outgoing";syncHistoryFilterMode(outgoing);renderActiveFilterChips();const filtered=outgoing?getFilteredOutgoingRecords():getFilteredRecords();$("recordCount").textContent=filtered.length;if($("paginationRecordCount"))$("paginationRecordCount").textContent=filtered.length;const total=Math.ceil(filtered.length/pageSize)||1;if(currentPage>total)currentPage=1;const pageRows=filtered.slice((currentPage-1)*pageSize,currentPage*pageSize),head=table.closest("table").querySelector("thead");table.closest("table").classList.toggle("outgoing-results",outgoing);if(outgoing){head.innerHTML="<tr><th>交寄日期</th><th>類型</th><th>掛號號碼</th><th>收件人</th><th>寄達地址</th><th>來源</th><th>狀態</th><th>操作</th></tr>";table.innerHTML=pageRows.length?pageRows.map((record,index)=>{return `<tr><td>${esc(formatDate(record.sendDate))}</td><td>${esc(record.mailType)}</td><td>${postalTrackingCell(record)}</td><td>${esc(record.receiverName)}</td><td class="outgoing-address-cell">${esc(record.address)}</td><td><span class="badge badge-gray">${esc(record.sourceLabel)}</span></td><td>${outgoingQueryStatusBadge(record)}</td><td>${queryActions(record,index,true)}</td></tr>`}).join(""):`<tr><td colspan="8">目前沒有符合條件的寄件資料</td></tr>`}else{head.innerHTML="<tr><th>收件日期</th><th>類型</th><th>掛號 / 單號</th><th>寄件人</th><th>部門</th><th>收件人</th><th>狀態</th><th>操作</th></tr>";table.innerHTML=pageRows.length?pageRows.map((r,index)=>`<tr><td>${esc(formatDate(r.receiveDate))}</td><td>${esc(r.mailType)}</td><td>${incomingPostalTrackingCell(r)}</td><td>${esc(r.sender)}</td><td>${esc(r.department)}</td><td>${esc(r.receiver)}${proxyChip(r)}</td><td>${r.printed?'<span class="badge badge-green">已列印</span>':'<span class="badge badge-yellow">未列印</span>'}</td><td>${queryActions(r,index,false)}</td></tr>`).join(""):`<tr><td colspan="8">目前沒有符合條件的郵件資料</td></tr>`}bindQueryRows(table,pageRows,outgoing);renderPagination(total)}
function renderCompactPagination(id,total,current,onChange){const area=$(id);if(!area)return;area.innerHTML="";area.classList.add("compact-pagination","select-pagination");const createButton=(label,page,ariaLabel)=>{const button=document.createElement("button");button.type="button";button.className="btn pagination-btn pagination-nav";button.textContent=label;button.setAttribute("aria-label",ariaLabel);button.disabled=page===current;button.onclick=()=>{if(page!==current)onChange(page)};return button};area.appendChild(createButton("上一頁",Math.max(1,current-1),"上一頁"));const label=document.createElement("label");label.className="pagination-jump";const hidden=document.createElement("span");hidden.className="sr-only";hidden.textContent="選擇頁面";const select=document.createElement("select");select.className="pagination-page-select";select.setAttribute("aria-label",`選擇頁面，共 ${total} 頁`);for(let page=1;page<=total;page++){const option=document.createElement("option");option.value=String(page);option.textContent=`第 ${page} / ${total} 頁`;option.selected=page===current;select.appendChild(option)}select.onchange=()=>onChange(Number(select.value));label.append(hidden,select);area.appendChild(label);area.appendChild(createButton("下一頁",Math.min(total,current+1),"下一頁"))}
function renderPagination(total){renderCompactPagination("paginationArea",total,currentPage,page=>{currentPage=page;renderMailTable()})}
function changePageSize(){pageSize=parseInt($("pageSizeSelect").value);currentPage=1;renderMailTable()} window.changePageSize=changePageSize;
function resetHistoryFilter(){["searchInput","typeFilter","outgoingSourceFilter","deptFilter","printedFilter","dateStart","dateEnd"].forEach(id=>$(id).value="");const panel=$("advancedFilter"),button=$("advancedFilterButton");panel.classList.remove("show");button.classList.remove("is-active");button.setAttribute("aria-expanded","false");$("filterToggleText").textContent="進階篩選";currentPage=1;renderMailTable()} window.resetHistoryFilter=resetHistoryFilter;
function toggleAdvancedFilter(){const panel=$("advancedFilter"),button=$("advancedFilterButton"),opened=panel.classList.toggle("show");button.classList.toggle("is-active",opened);button.setAttribute("aria-expanded",String(opened));$("filterToggleText").textContent=opened?"收合篩選":"進階篩選"} window.toggleAdvancedFilter=toggleAdvancedFilter;
async function exportExcel(){const outgoing=$("directionFilter")?.value==="outgoing";const data=outgoing?getFilteredOutgoingRecords().map(record=>({交寄日期:formatDate(record.sendDate),郵件類型:record.mailType,郵局執據種類:record.sourceType==="bulk"?record.originalMailType||"":"",掛號號碼:record.postalTrackingNo||record.trackingNo||"",大宗前6碼:record.sourceType==="bulk"?record.trackingNo||"":"",收件人:record.receiverName,寄達地址:record.address,寄件公司名稱:record.senderName||"",來源:record.sourceLabel,狀態:generalOutgoingStatusLabel(record.trackingStatus),備註:record.remark||"",批次編號:record.batchNo||record.recordNo||""})):getFilteredRecords().map(r=>({收件日期:formatDate(r.receiveDate),郵件類型:r.mailType,掛號單號:r.trackingNo||"",寄件人:r.sender,收件部門:r.department,代收部門:r.proxyDepartment||"",收件人:r.receiver,備註:r.remark||"",列印狀態:r.printed?"已列印":"未列印",登錄人:r.createdBy||""}));if(!await loadDocumentLibrary("XLSX"))return;const ws=XLSX.utils.json_to_sheet(data),wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,outgoing?"寄件紀錄":"郵件簽收紀錄");XLSX.writeFile(wb,outgoing?"寄件紀錄.xlsx":"郵件簽收紀錄.xlsx")} window.exportExcel=exportExcel;

function printSnapshotOf(record){return {receiveDate:record.receiveDate||"",mailType:record.mailType||"",trackingNo:record.trackingNo||"",sender:record.sender||"",department:record.department||"",receiver:record.receiver||"",remark:record.remark||""}}
function originalPrintRecord(record){return record.printSnapshot?{...record,...record.printSnapshot,id:record.id}:record}
function setSheetMode(mode,{batchNo="",label=""}={}){sheetMode=mode;activeReprintBatchNo=batchNo;activeReprintLabel=label;const notice=$("sheetModeNotice"),markButton=$("markSheetPrintedButton");if(mode==="reprint"){notice.hidden=false;notice.innerHTML=`<strong>補印模式</strong><span>${esc(label||"已列印郵件")}；不會變更首次列印時間與列印人員。</span>`;markButton.hidden=true}else{notice.hidden=true;notice.innerHTML="";markButton.hidden=false}}
function clearSheetPreview(){selectedSheetRecords=[];const preview=$("signSheetPreview");preview.classList.add("empty-preview");preview.innerHTML="請先勾選部門並產生簽收單。"}
function openSheetPage(menu){if(!showPage("sheetPage",menu))return;setSheetMode("normal");clearSheetPreview();renderSheetPage()} window.openSheetPage=openSheetPage;
function prepareReprint(records,{batchNo="",label=""}={}){if(!records.length){showAppToast("找不到可補印的郵件資料","error");return}const dates=[...new Set(records.map(r=>(r.printSnapshot?.receiveDate||r.receiveDate||"")).filter(Boolean))];if(dates.length!==1){showAppToast("補印資料包含不同收件日期，請先依日期篩選後再選取。","error");return}const menu=document.querySelector('[onclick*=openSheetPage]');if(!showPage("sheetPage",menu))return;$("sheetDate").value=dates[0];$("sheetOnlyUnprinted").checked=false;renderSheetPage();selectedSheetRecords=records.map(originalPrintRecord).sort((a,b)=>(getTime(a.createdTime)||0)-(getTime(b.createdTime)||0));setSheetMode("reprint",{batchNo,label});const preview=$("signSheetPreview");preview.classList.remove("empty-preview");preview.innerHTML=buildSignSheetHtml(selectedSheetRecords,dates[0]);preview.scrollIntoView({behavior:"smooth",block:"start"});if(window.lucide)lucide.createIcons()}
function renderSheetPage(){if(!$("sheetDeptList"))return;if(!$("sheetDate").value)$("sheetDate").value=todayStr();const date=$("sheetDate").value,only=$("sheetOnlyUnprinted").checked,allRows=mailRecords.filter(r=>!date||r.receiveDate===date),pendingRows=allRows.filter(r=>!r.printed),rows=only?pendingRows:allRows,grouped=groupCount(rows.map(deliveryRecord),"department");if($("sheetPendingCount"))$("sheetPendingCount").textContent=`${pendingRows.length} 件`;if($("sheetAllCount"))$("sheetAllCount").textContent=`${allRows.length} 件`;document.querySelectorAll('input[name="sheetScope"]').forEach(input=>input.checked=input.value===(only?"unprinted":"all"));$("sheetDeptList").innerHTML=grouped.length?grouped.map(([dept,count])=>`<label class="dept-check-card"><div><strong>${esc(dept)}</strong><br><span>${count} 件郵件</span></div><input type="checkbox" class="sheet-dept-check" value="${esc(dept)}" onchange="updateSheetGenerateButton()"></label>`).join(""):`<div class="sheet-empty-state"><i data-lucide="inbox"></i><div><strong>${only?'此日期沒有待列印郵件':'此日期沒有郵件資料'}</strong><span>${only&&allRows.length?'可選擇上方「全部郵件」查看已列印資料。':'請更換收件日期後再試一次。'}</span></div><b>0 件</b></div>`;updateSheetGenerateButton();clearSheetPreview();renderPrintBatchHistory();if(window.lucide)lucide.createIcons()}
window.renderSheetPage=renderSheetPage;
function setSheetScope(value){$("sheetOnlyUnprinted").checked=value!=="all";renderSheetPage()} window.setSheetScope=setSheetScope;
function updateSheetGenerateButton(){const button=$("sheetGenerateButton");if(button)button.disabled=!document.querySelector(".sheet-dept-check:checked")} window.updateSheetGenerateButton=updateSheetGenerateButton;
function selectAllSheetDepartments(flag){document.querySelectorAll(".sheet-dept-check").forEach(c=>c.checked=flag);updateSheetGenerateButton()} window.selectAllSheetDepartments=selectAllSheetDepartments;
function generateSignSheet(){const depts=[...document.querySelectorAll(".sheet-dept-check:checked")].map(c=>c.value);if(!depts.length){showAppToast("請先選擇至少一個部門","error");return}const date=$("sheetDate").value;const only=$("sheetOnlyUnprinted").checked;selectedSheetRecords=mailRecords.map(deliveryRecord).filter(r=>(!date||r.receiveDate===date)&&depts.includes(r.department)&&(!only||!r.printed));if(!selectedSheetRecords.length){showAppToast("選取部門沒有可列印郵件","error");return}selectedSheetRecords.sort((a,b)=>(getTime(a.createdTime)||Date.parse(a.receiveDate||0))-(getTime(b.createdTime)||Date.parse(b.receiveDate||0)));setSheetMode("normal");$("signSheetPreview").classList.remove("empty-preview");$("signSheetPreview").innerHTML=buildSignSheetHtml(selectedSheetRecords,date);$("signSheetPreview").scrollIntoView({behavior:"smooth",block:"start"});showAppToast(`已產生 ${selectedSheetRecords.length} 筆簽收單預覽。`)}
window.generateSignSheet=generateSignSheet;
function signSheetTypeNumber(record){
  const type=String(record.mailType||"").trim(),no=String(record.trackingNo||"").trim();
  if(!no)return type;
  const shortNo=no.slice(0,6),isPostal=/(掛號|限掛|快捷)/.test(type);
  return `${type?type+" ":""}${shortNo}${no.length>6||isPostal?"…":""}`;
}
function signSheetColumnPercents(rows){
  const typeNeed=Math.max(0,...rows.map(row=>wordVisualLength(signSheetTypeNumber(row))));
  const senderNeed=Math.max(0,...rows.map(row=>wordVisualLength(row.sender)));
  // 一般名單沿用原範本比例；僅在當次內容過長時移動前兩欄的分界。
  const desired=23.5+Math.max(0,typeNeed-8)*4-Math.max(0,senderNeed-14)*1.5;
  const typeWidth=Math.max(20,Math.min(37,Math.round(desired*2)/2));
  return [typeWidth,71-typeWidth,17,12];
}
function buildSignSheetHtml(rows,date){
  const departments=[...new Set(rows.map(row=>row.department).filter(Boolean))];
  const parts=(date||todayStr()).split("-").map(Number);
  const rocDateText=`${parts[0]-1911}年${String(parts[1]).padStart(2,"0")}月${String(parts[2]).padStart(2,"0")}日`;
  const columns=signSheetColumnPercents(rows).map(width=>`<col style="width:${width}%">`).join("");
  const body=rows.map(row=>`<tr><td>${esc(signSheetTypeNumber(row))}</td><td>${esc(row.sender||"")}</td><td>${esc(row.receiver||"")}</td><td></td></tr>`).join("");
  return `<div class="company-sign-doc"><div class="company-sign-logo"><img src="./公司Logo.png" alt="環興科技股份有限公司"></div><h1>信件簽收單</h1><div class="company-sign-meta"><span>部門：${esc(departments.join("、"))}</span><span>${esc(rocDateText)}</span></div><table class="company-sign-table"><colgroup>${columns}</colgroup><thead><tr><th>類型／單號</th><th>寄件者</th><th>收件者</th><th>簽收</th></tr></thead><tbody>${body}</tbody></table></div>`;
}
function setCompanySignSheetHeader(paragraph,departmentText,dateText,rightTabPosition="9776"){const xmlDoc=paragraph.ownerDocument,pPr=[...paragraph.children].find(node=>node.localName==="pPr")||paragraph.insertBefore(xmlDoc.createElementNS(WORD_NS,"w:pPr"),paragraph.firstChild),oldTabs=[...pPr.children].find(node=>node.localName==="tabs");if(oldTabs)oldTabs.remove();const tabs=xmlDoc.createElementNS(WORD_NS,"w:tabs"),tab=xmlDoc.createElementNS(WORD_NS,"w:tab");tab.setAttributeNS(WORD_NS,"w:val","right");tab.setAttributeNS(WORD_NS,"w:pos",String(rightTabPosition||"9776"));tabs.appendChild(tab);pPr.appendChild(tabs);[...paragraph.children].filter(node=>node.localName!=="pPr").forEach(node=>node.remove());const addRun=value=>{const run=xmlDoc.createElementNS(WORD_NS,"w:r"),rPr=xmlDoc.createElementNS(WORD_NS,"w:rPr"),fonts=xmlDoc.createElementNS(WORD_NS,"w:rFonts"),size=xmlDoc.createElementNS(WORD_NS,"w:sz"),sizeCs=xmlDoc.createElementNS(WORD_NS,"w:szCs"),text=xmlDoc.createElementNS(WORD_NS,"w:t");["ascii","hAnsi","eastAsia","cs"].forEach(name=>fonts.setAttributeNS(WORD_NS,`w:${name}`,"標楷體"));size.setAttributeNS(WORD_NS,"w:val","32");sizeCs.setAttributeNS(WORD_NS,"w:val","32");rPr.append(fonts,size,sizeCs);run.appendChild(rPr);if(value===null){run.appendChild(xmlDoc.createElementNS(WORD_NS,"w:tab"))}else{text.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");text.textContent=value;run.appendChild(text)}paragraph.appendChild(run)};addRun(departmentText);addRun(null);addRun(dateText)}
function wordVisualLength(value){return [...String(value||"")].reduce((total,char)=>total+(/[\x00-\xff]/.test(char)?.55:1),0)}
function setSignSheetWordWidths(table,percents,totalWidth){
  const width=Math.round(Number(totalWidth))||9776;
  const values=percents.map((percent,index)=>index===3?0:Math.round(width*percent/100));
  values[3]=width-values[0]-values[1]-values[2];
  const grid=[...table.children].find(node=>node.localName==="tblGrid");
  if(grid)[...grid.children].filter(node=>node.localName==="gridCol").forEach((column,index)=>{if(values[index])column.setAttributeNS(WORD_NS,"w:w",String(values[index]))});
  [...table.children].filter(node=>node.localName==="tr").forEach(row=>{
    [...row.children].filter(node=>node.localName==="tc").forEach((cell,index)=>{
      if(!values[index])return;
      const properties=[...cell.children].find(node=>node.localName==="tcPr");
      const cellWidth=properties&&[...properties.children].find(node=>node.localName==="tcW");
      if(cellWidth){cellWidth.setAttributeNS(WORD_NS,"w:w",String(values[index]));cellWidth.setAttributeNS(WORD_NS,"w:type","dxa")}
    });
  });
}
function fillCompanySignSheetXml(xmlText,rows,date){
  const xmlDoc=new DOMParser().parseFromString(xmlText,"application/xml");
  if(xmlDoc.getElementsByTagName("parsererror").length)throw new Error("公司簽收單範本 XML 解析失敗");
  const table=xmlDoc.getElementsByTagNameNS(WORD_NS,"tbl")[0];
  if(!table)throw new Error("公司簽收單範本找不到明細表格");
  const paragraphs=[...xmlDoc.getElementsByTagNameNS(WORD_NS,"p")].filter(p=>!p.getElementsByTagNameNS(WORD_NS,"p").length);
  const header=paragraphs.find(p=>{const text=wordTextNodes(p).map(node=>node.textContent).join("");return text.includes("部門：")&&text.includes("年")&&text.includes("月")&&text.includes("日")});
  if(!header)throw new Error("公司簽收單範本找不到部門與日期欄位");
  const tableWidth=[...table.getElementsByTagNameNS(WORD_NS,"tblW")][0]?.getAttributeNS(WORD_NS,"w")||"9776";
  const departments=[...new Set(rows.map(row=>row.department).filter(Boolean))],parts=(date||todayStr()).split("-").map(Number);
  setCompanySignSheetHeader(header,`部門：${departments.join("、")}`,`${parts[0]-1911}年${String(parts[1]).padStart(2,"0")}月${String(parts[2]).padStart(2,"0")}日`,tableWidth);
  const tableRows=[...table.children].filter(node=>node.localName==="tr");
  if(tableRows.length<2)throw new Error("公司簽收單範本缺少資料列");
  setSignSheetWordWidths(table,signSheetColumnPercents(rows),tableWidth);
  const heading=[...tableRows[0].children].filter(node=>node.localName==="tc")[0];
  if(heading)setWordCellText(heading,"類型／單號");
  const templateRow=tableRows[1].cloneNode(true);
  tableRows.slice(1).forEach(row=>row.remove());
  rows.forEach(record=>{
    const row=templateRow.cloneNode(true),cells=[...row.children].filter(node=>node.localName==="tc");
    const values=[signSheetTypeNumber(record),record.sender||"",record.receiver||"",""];
    const senderLength=wordVisualLength(record.sender),fontSizes=[32,senderLength>20?28:senderLength>15?30:32,32,32];
    values.forEach((value,index)=>{if(cells[index])setWordCellText(cells[index],value,fontSizes[index])});
    table.appendChild(row);
  });
  return new XMLSerializer().serializeToString(xmlDoc);
}
async function logReprint(method){if(sheetMode!=="reprint")return;await writeAuditLog({action:"reprint",category:"signSheet",targetLabel:activeReprintBatchNo||activeReprintLabel||"補印",after:{count:selectedSheetRecords.length,departments:[...new Set(selectedSheetRecords.map(r=>r.department))].join(","),receiveDate:$("sheetDate").value||"",method,sourceBatchNo:activeReprintBatchNo||""}})}
async function printCompanySignSheet(){if(!selectedSheetRecords.length){showAppToast("請先產生簽收單","error");return}await logReprint("列印預覽");window.print()} window.printCompanySignSheet=printCompanySignSheet;
async function downloadCompanySignSheet(){if(!selectedSheetRecords.length){showAppToast("請先勾選部門並產生簽收單","error");return}const date=$("sheetDate").value||todayStr(),records=selectedSheetRecords.slice(),mode=sheetMode;if(!await loadDocumentLibrary("JSZip"))return;try{const templateUrl=`./公司信件簽收單_原始範本.docx?refresh=${Date.now()}`,response=await fetch(templateUrl,{cache:"no-store"});if(!response.ok)throw new Error(`無法讀取公司簽收單範本（${response.status}）`);const zip=await JSZip.loadAsync(await response.arrayBuffer()),documentFile=zip.file("word/document.xml");if(!documentFile)throw new Error("公司簽收單範本缺少 document.xml");zip.file("word/document.xml",fillCompanySignSheetXml(await documentFile.async("string"),records,date));const blob=await zip.generateAsync({type:"blob",mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document",compression:"DEFLATE"}),url=URL.createObjectURL(blob),link=document.createElement("a"),departments=[...new Set(records.map(row=>row.department))].join("_");link.href=url;link.download=`${mode==="reprint"?"補印_":""}信件簽收單_${date}_${departments}.docx`;document.body.appendChild(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);await logReprint("下載 Word");showAppToast("Word 簽收單已開始下載。")}catch(error){console.error(error);showAppToast("產生公司版簽收單失敗：" + (error?.message||error),"error")}} window.downloadCompanySignSheet=downloadCompanySignSheet;
async function markSelectedAsPrinted(){if(sheetMode==="reprint"){showAppToast("補印模式不會變更首次列印資料","error");return}if(!selectedSheetRecords.length){showAppToast("請先產生簽收單","error");return}if(!await askAppConfirm("標記為已列印",`確定將 ${selectedSheetRecords.length} 筆郵件標記為已列印？`,{confirmText:"確認標記"}))return;const batchNo=`MAIL-${Date.now()}`;for(const r of selectedSheetRecords){await updateDoc(doc(db,"mailRecords",r.id),{printed:true,printBatchNo:batchNo,printedAt:new Date(),printedBy:currentUser,printSnapshot:printSnapshotOf(r)})}await writeAuditLog({action:"print",category:"signSheet",targetLabel:batchNo,after:{count:selectedSheetRecords.length,departments:[...new Set(selectedSheetRecords.map(r=>r.department))].join(",")}});showAppToast("已標記為已列印。");selectedSheetRecords=[];setSheetMode("normal");await loadMailRecords();}
window.markSelectedAsPrinted=markSelectedAsPrinted;

function printBatchGroups(){const groups=new Map();mailRecords.filter(r=>r.printed&&r.printBatchNo).forEach(r=>{if(!groups.has(r.printBatchNo))groups.set(r.printBatchNo,[]);groups.get(r.printBatchNo).push(r)});return [...groups.entries()].map(([batchNo,records])=>({batchNo,records,printedAt:records.reduce((latest,r)=>getTime(r.printedAt)>getTime(latest)?r.printedAt:latest,null),printedBy:records.find(r=>r.printedBy)?.printedBy||"-",exact:records.every(r=>r.printSnapshot&&!r.printSnapshot.reconstructed),reconstructed:records.some(r=>r.printSnapshot?.reconstructed),dates:[...new Set(records.map(r=>r.printSnapshot?.receiveDate||r.receiveDate).filter(Boolean))],departments:[...new Set(records.map(r=>r.printSnapshot?.department||r.department).filter(Boolean))].join("、")})).sort((a,b)=>getTime(b.printedAt)-getTime(a.printedAt))}
function renderPrintBatchHistory(){
  const area=$("printBatchHistory");if(!area)return;
  const groups=printBatchGroups();
  const departments=[...new Set(groups.flatMap(group=>group.records.map(record=>record.printSnapshot?.department||record.department).filter(Boolean)))];
  updateHistorySelect("printBatchDateFilter",[...new Set(groups.flatMap(group=>group.dates))],"全部日期");
  updateHistorySelect("printBatchDepartmentFilter",departments,"全部部門");
  const date=$("printBatchDateFilter").value,department=$("printBatchDepartmentFilter").value;
  const filtered=groups.filter(group=>(!date||group.dates.includes(date))&&(!department||group.records.some(record=>(record.printSnapshot?.department||record.department)===department)));
  $("printBatchHistoryCount").textContent=`共 ${filtered.length} 筆`;
  renderHistoryListPager("print",filtered.length);
  const page=filtered.slice((historyListPages.print-1)*HISTORY_LIST_PAGE_SIZE,historyListPages.print*HISTORY_LIST_PAGE_SIZE);
  area.innerHTML=page.length?page.map(group=>`<div class="maintenance-item print-batch-item"><div><strong>${esc(formatDate(group.printedAt))} · ${esc(group.departments||"未分類")}</strong><br><span>${esc(group.dates.map(formatDate).join("、")||"-")} · ${group.records.length} 件 · ${esc(group.printedBy)}</span><div class="print-batch-meta"><span class="badge ${group.exact?'badge-green':'badge-yellow'}">${group.exact?'保留原始快照':group.reconstructed?'含依修正前資料重建的紀錄':'舊批次／依目前資料重建'}</span><code>${esc(group.batchNo)}</code></div></div><div class="maintenance-actions"><button class="btn btn-primary" onclick="openPrintBatch('${group.batchNo}')">開啟補印</button></div></div>`).join(""):`<p class="page-desc">沒有符合篩選條件的列印批次。</p>`;
}
function openPrintBatch(batchNo){const records=mailRecords.filter(r=>r.printed&&r.printBatchNo===batchNo);prepareReprint(records,{batchNo,label:`原列印批次 ${batchNo}`})} window.openPrintBatch=openPrintBatch;

function outgoingRowHtml(item={}){const addressListId=`outgoingAddressOptions${++outgoingSuggestionListSerial}`;return `<tr class="outgoing-entry-row"><td class="outgoing-seq-cell"><span class="outgoing-seq"></span></td><td><input data-field="trackingNo" value="${esc(item.trackingNo||"")}" inputmode="numeric" maxlength="6"></td><td><div class="receiver-combobox"><input data-field="receiverName" value="${esc(item.receiverName||"")}" list="outgoingRecipientOptions" autocomplete="off" aria-label="收件人姓名，可輸入關鍵字或展開寄件歷史名單"><button type="button" class="receiver-combobox-toggle" aria-label="展開歷史收件人" onclick="openOutgoingSuggestions(this)"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6"></path></svg></button></div></td><td><div class="receiver-combobox"><input data-field="address" value="${esc(item.address||"")}" list="outgoingAddressOptions" autocomplete="off" aria-label="寄達地址，可輸入關鍵字或展開歷史地址"><button type="button" class="receiver-combobox-toggle" aria-label="展開歷史寄達地址" onclick="openOutgoingSuggestions(this)"><svg viewBox="0 0 24 24" aria-hidden="true"><path d="m6 9 6 6 6-6"></path></svg></button><datalist id="${addressListId}" class="outgoing-address-suggestion-list"></datalist></div></td><td class="outgoing-advanced-col"><input type="checkbox" data-field="returnReceipt" ${item.returnReceipt?"checked":""}></td><td class="outgoing-advanced-col"><input type="checkbox" data-field="printedMatter" ${item.printedMatter?"checked":""}></td><td class="outgoing-advanced-col"><input data-field="weight" value="${esc(item.weight||"")}"></td><td class="outgoing-advanced-col"><input data-field="postage" value="${esc(item.postage||"")}"></td><td class="outgoing-advanced-col"><input data-field="contents" value="${esc(item.contents||"")}"></td><td class="outgoing-advanced-col"><input data-field="postalTrackingNo" inputmode="numeric" aria-label="個別郵局單號，可填換貼的新 20 碼" placeholder="完整 14／20 碼" value="${esc(item.postalTrackingNo||"")}"></td><td class="outgoing-roster-col"><span class="outgoing-row-tools"><button type="button" class="outgoing-row-tool" aria-label="上移這筆" onclick="moveOutgoingRosterRow(this,-1)">上移</button><button type="button" class="outgoing-row-tool" aria-label="下移這筆" onclick="moveOutgoingRosterRow(this,1)">下移</button><button type="button" class="outgoing-row-tool outgoing-row-delete" aria-label="刪除這筆" onclick="deleteOutgoingRosterRow(this)">刪除</button></span></td></tr>`}
function outgoingRawItems(){return [...document.querySelectorAll("#outgoingEntryRows .outgoing-entry-row")].map((row,index)=>{const get=name=>row.querySelector(`[data-field="${name}"]`);return {row:index+1,trackingNo:get("trackingNo").value.trim(),receiverName:get("receiverName").value.trim(),address:get("address").value.trim(),returnReceipt:get("returnReceipt").checked,printedMatter:get("printedMatter").checked,weight:get("weight").value.trim(),postage:get("postage").value.trim(),contents:get("contents").value.trim(),postalTrackingNo:PostalTracking.digits(get("postalTrackingNo").value)}})}
function refreshOutgoingRows(){const rows=[...document.querySelectorAll("#outgoingEntryRows .outgoing-entry-row")];$("outgoingEntryRows").closest("table").classList.toggle("show-roster-actions",!$("outgoingBatchId").value);rows.forEach((row,index)=>{row.querySelector(".outgoing-seq").textContent=index+1;const receiver=row.querySelector('[data-field="receiverName"]').value.trim(),address=row.querySelector('[data-field="address"]').value.trim();row.classList.toggle("is-complete",Boolean(receiver&&address));row.classList.toggle("is-incomplete",Boolean(receiver)!==Boolean(address));row.classList.toggle("has-roster-entry",Boolean(receiver||address))});const active=rows.filter(row=>row.classList.contains("has-roster-entry"));active.forEach((row,index)=>{const buttons=row.querySelectorAll(".outgoing-row-tool");buttons[0].disabled=index===0;buttons[1].disabled=index===active.length-1});$("outgoingItemCount").textContent=`有效資料 ${rows.filter(row=>row.classList.contains("is-complete")).length} 件／共 20 列`}
function nextTrackingNo(value){const text=String(value||"").trim();if(!/^\d+$/.test(text))return "";return String(BigInt(text)+1n).padStart(text.length,"0")}
function resequenceOutgoingTracking(seed=outgoingSequenceSeed){if($("outgoingBatchId").value||!/^\d{6}$/.test(seed))return;const rows=[...document.querySelectorAll("#outgoingEntryRows .outgoing-entry-row")];let lastActive=-1;rows.forEach((row,index)=>{if(row.querySelector('[data-field="receiverName"]').value.trim()||row.querySelector('[data-field="address"]').value.trim())lastActive=index});let next=BigInt(seed);for(const [index,row] of rows.entries()){const input=row.querySelector('[data-field="trackingNo"]'),receiver=row.querySelector('[data-field="receiverName"]').value.trim(),address=row.querySelector('[data-field="address"]').value.trim();if((receiver||address||index>lastActive)&&next<=999999n){input.value=String(next++).padStart(6,"0");input.dataset.autoTracking="true"}else{input.value="";delete input.dataset.autoTracking}}refreshOutgoingRows()}
function fillOutgoingTrackingFrom(source){const rows=[...document.querySelectorAll("#outgoingEntryRows .outgoing-entry-row")],sourceRow=source.closest("tr"),start=rows.indexOf(sourceRow);if(outgoingCopiedDraft){const firstActive=rows.find(row=>row.querySelector('[data-field="receiverName"]').value.trim()&&row.querySelector('[data-field="address"]').value.trim())||rows[0];if(sourceRow===firstActive||!outgoingSequenceSeed)outgoingSequenceSeed=source.value.trim();if(/^\d{6}$/.test(outgoingSequenceSeed))resequenceOutgoingTracking();else if(sourceRow===firstActive)rows.filter(row=>row!==sourceRow).forEach(row=>{const input=row.querySelector('[data-field="trackingNo"]');input.value="";delete input.dataset.autoTracking});return}let previous=source.value.trim();delete source.dataset.autoTracking;for(let index=start+1;index<rows.length;index++){const input=rows[index].querySelector('[data-field="trackingNo"]');if(input.value.trim()&&!input.dataset.autoTracking){previous=input.value.trim();continue}const next=nextTrackingNo(previous);input.value=next;if(next)input.dataset.autoTracking="true";else delete input.dataset.autoTracking;previous=next}}
function outgoingGridFields(){return $("outgoingEntryRows").closest("table").classList.contains("show-advanced")?["trackingNo","receiverName","address","returnReceipt","printedMatter","weight","postage","contents","postalTrackingNo"]:["trackingNo","receiverName","address"]}
function moveOutgoingCell(input,key){const rows=[...document.querySelectorAll("#outgoingEntryRows .outgoing-entry-row")],rowIndex=rows.indexOf(input.closest("tr")),fields=outgoingGridFields(),fieldIndex=fields.indexOf(input.dataset.field);if(rowIndex<0||fieldIndex<0)return;let nextRow=rowIndex,nextField=fieldIndex;if(key==="ArrowUp")nextRow--;if(key==="ArrowDown"||key==="Enter")nextRow++;if(key==="ArrowLeft")nextField--;if(key==="ArrowRight")nextField++;if(nextField<0){nextRow--;nextField=fields.length-1}if(nextField>=fields.length){nextRow++;nextField=0}if(nextRow<0||nextRow>=rows.length)return;const target=rows[nextRow].querySelector(`[data-field="${fields[nextField]}"]`);if(target){target.focus();if(target.select&&target.type!=="checkbox")target.select()}}
function bindOutgoingGrid(){const body=$("outgoingEntryRows");body.oninput=event=>{if(event.target.dataset.field==="receiverName")updateOutgoingRecipientSuggestions(event.target);if(event.target.dataset.field==="address"){delete event.target.dataset.suggestedFor;delete event.target.dataset.suggestedAddress}if(event.target.dataset.field==="trackingNo")fillOutgoingTrackingFrom(event.target);else if(outgoingCopiedDraft&&["receiverName","address"].includes(event.target.dataset.field))resequenceOutgoingTracking();refreshOutgoingRows()};body.onchange=refreshOutgoingRows;body.onkeydown=event=>{if(["ArrowUp","ArrowDown","ArrowLeft","ArrowRight","Enter"].includes(event.key)){event.preventDefault();moveOutgoingCell(event.target,event.key)}}}
function toggleOutgoingAdvanced(){const table=$("outgoingEntryRows").closest("table"),show=table.classList.toggle("show-advanced");$("outgoingAdvancedToggle").textContent=show?"隱藏進階欄位":"顯示進階欄位"} window.toggleOutgoingAdvanced=toggleOutgoingAdvanced;
function getOutgoingItems(){if(outgoingCopiedDraft&&/^\d{6}$/.test(outgoingSequenceSeed))resequenceOutgoingTracking();return outgoingRawItems().filter(item=>item.receiverName&&item.address).map(({row,...item})=>item)}
function outgoingRosterSeed(active){return outgoingCopiedDraft?outgoingSequenceSeed:active[0]?.querySelector('[data-field="trackingNo"]')?.value.trim()||""}
function moveOutgoingRosterRow(button,direction){if($("outgoingBatchId").value)return;const row=button.closest("tr"),active=[...$("outgoingEntryRows").querySelectorAll(".outgoing-entry-row.has-roster-entry")],index=active.indexOf(row),target=active[index+direction];if(!target)return;const seed=outgoingRosterSeed(active);if(direction<0)target.before(row);else target.after(row);if(/^\d{6}$/.test(seed))resequenceOutgoingTracking(seed);else refreshOutgoingRows()} window.moveOutgoingRosterRow=moveOutgoingRosterRow;
async function deleteOutgoingRosterRow(button){if($("outgoingBatchId").value)return;const row=button.closest("tr"),active=[...$("outgoingEntryRows").querySelectorAll(".outgoing-entry-row.has-roster-entry")],receiver=row.querySelector('[data-field="receiverName"]').value.trim(),seed=outgoingRosterSeed(active);if(!await askAppConfirm("刪除名單",`確定刪除${receiver?`「${receiver}」`:"這"}筆名單？`,{danger:true,confirmText:"刪除"}))return;row.remove();$("outgoingEntryRows").insertAdjacentHTML("beforeend",outgoingRowHtml());if(/^\d{6}$/.test(seed))resequenceOutgoingTracking(seed);else refreshOutgoingRows()} window.deleteOutgoingRosterRow=deleteOutgoingRosterRow;
const OUTGOING_SENDER_PROFILES_KEY="mailOutgoingSenderProfiles";
function outgoingSenderProfiles(){try{const profiles=JSON.parse(localStorage.getItem(OUTGOING_SENDER_PROFILES_KEY)||"[]");return Array.isArray(profiles)?profiles:[]}catch(error){console.error("寄件人範本讀取失敗",error);return[]}}
function renderOutgoingSenderProfiles(selectedId=$("outgoingSenderProfile")?.value||""){const select=$("outgoingSenderProfile");if(!select)return;const profiles=outgoingSenderProfiles();select.innerHTML='<option value="">選擇寄件人範本</option>'+profiles.map(profile=>`<option value="${esc(profile.id)}">${esc(profile.label)}</option>`).join("");select.value=profiles.some(profile=>profile.id===selectedId)?selectedId:"";$("deleteSenderProfileButton").disabled=!select.value}
function applyOutgoingSenderProfile(id){const profile=outgoingSenderProfiles().find(item=>item.id===id);$("deleteSenderProfileButton").disabled=!profile;if(!profile)return;$("outgoingSenderName").value=profile.senderName||"";$("outgoingRepresentative").value=profile.representative||"";$("outgoingSenderAddress").value=profile.senderAddress||"";$("outgoingSenderPhone").value=profile.senderPhone||""} window.applyOutgoingSenderProfile=applyOutgoingSenderProfile;
function saveOutgoingSenderProfile(){const senderName=$("outgoingSenderName").value.trim(),representative=$("outgoingRepresentative").value.trim(),senderAddress=$("outgoingSenderAddress").value.trim(),senderPhone=$("outgoingSenderPhone").value.trim();if(!senderName){alert("請先填寫公司名稱");return}const label=prompt("請輸入這組寄件人範本名稱",representative?`${senderName}－${representative}`:senderName)?.trim();if(!label)return;const profiles=outgoingSenderProfiles(),existing=profiles.find(profile=>profile.label===label),profile={id:existing?.id||`sender-${Date.now()}`,label,senderName,representative,senderAddress,senderPhone};if(existing)profiles[profiles.indexOf(existing)]=profile;else profiles.push(profile);localStorage.setItem(OUTGOING_SENDER_PROFILES_KEY,JSON.stringify(profiles));renderOutgoingSenderProfiles(profile.id);alert(existing?"寄件人範本已更新":"寄件人範本已建立")} window.saveOutgoingSenderProfile=saveOutgoingSenderProfile;
async function deleteOutgoingSenderProfile(){const id=$("outgoingSenderProfile").value,profiles=outgoingSenderProfiles(),profile=profiles.find(item=>item.id===id);if(!profile)return;if(!await askAppConfirm("刪除寄件人範本",`確定刪除寄件人範本「${profile.label}」？`,{danger:true,confirmText:"刪除"}))return;localStorage.setItem(OUTGOING_SENDER_PROFILES_KEY,JSON.stringify(profiles.filter(item=>item.id!==id)));renderOutgoingSenderProfiles()} window.deleteOutgoingSenderProfile=deleteOutgoingSenderProfile;
function updateOutgoingSuffixStatus(){const suffix=$("outgoingPostalSuffix8").value,confirmed=PostalTracking.validSuffix(suffix);$("outgoingSuffixStatus").textContent=confirmed?"已確認":"待補登";$("outgoingSuffixValue").textContent=confirmed?suffix:"尚未設定";$("outgoingSuffixStrip").classList.toggle("is-confirmed",confirmed)}
function latestPostalSuffixBatch(){return outgoingBatches.find(batch=>PostalTracking.validSuffix(batch.postalSuffix8))}
function openOutgoingSuffixDialog(){
  const current=$("outgoingPostalSuffix8").value;
  const latest=latestPostalSuffixBatch();
  const suggestion=current||(latest?.postalSuffix8||"");
  $("outgoingOfficeCode").value=suggestion.slice(0,6);
  $("outgoingMailCode").value=suggestion.slice(6,8);
  $("outgoingSuffixSource").textContent=current
    ?"目前批次已填後 8 碼；請對照郵局執據確認。"
    :latest
      ?`建議沿用最近已確認批次 ${latest.batchNo||latest.id}（${formatDate(latest.sendDate)}）的後 8 碼；請先核對執據。`
      :"尚無已確認的歷史後 8 碼，請對照郵局執據填寫，或交寄後補登。";
  $("outgoingSuffixDialog").showModal();
  outgoingSuffixPrompted=true;
}
window.openOutgoingSuffixDialog=openOutgoingSuffixDialog;
function confirmOutgoingSuffix(){const suffix=$("outgoingOfficeCode").value.trim()+$("outgoingMailCode").value.trim();if(!PostalTracking.validSuffix(suffix)){alert("請分別填入 6 碼收寄局碼及 2 碼郵件種類碼");return}$("outgoingPostalSuffix8").value=suffix;updateOutgoingSuffixStatus();$("outgoingSuffixDialog").close()} window.confirmOutgoingSuffix=confirmOutgoingSuffix;
function deferOutgoingSuffix(){$("outgoingPostalSuffix8").value="";updateOutgoingSuffixStatus();$("outgoingSuffixDialog").close()} window.deferOutgoingSuffix=deferOutgoingSuffix;
function prepareOutgoingPage(){renderOutgoingSenderProfiles();if(!$("outgoingDate").value||!$("outgoingEntryRows").children.length)resetOutgoingForm(false);else refreshOutgoingRows();renderOutgoingBatchList();if(!$("outgoingPage").classList.contains("hidden")&&!$("outgoingBatchId").value&&!outgoingSuffixPrompted)openOutgoingSuffixDialog()}
window.prepareOutgoingPage=prepareOutgoingPage;
function startNewOutgoingForm(){const hasInput=outgoingRawItems().some(item=>item.trackingNo||item.receiverName||item.address||item.weight||item.postage||item.contents);if(hasInput&&!confirm("目前填寫的寄件明細將會清除，確定要清空重填嗎？"))return;resetOutgoingForm();openOutgoingSuffixDialog()} window.startNewOutgoingForm=startNewOutgoingForm;
function renderOutgoingRows(items=[]){const rows=items.slice(0,20);while(rows.length<20)rows.push({});$("outgoingEntryRows").innerHTML=rows.map(outgoingRowHtml).join("");bindOutgoingGrid();refreshAllOutgoingAddressSuggestions();refreshOutgoingRows()}
function resetOutgoingForm(){["outgoingBatchId","outgoingRepresentative","outgoingSenderAddress","outgoingSenderPhone","outgoingPostalSuffix8"].forEach(id=>$(id).value="");$("outgoingDate").value=todayStr();$("outgoingType").value="掛號函件";$("outgoingSenderName").value=localStorage.getItem("outgoingSenderName")||"";$("outgoingRepresentative").value=localStorage.getItem("outgoingRepresentative")||"";$("outgoingSenderAddress").value=localStorage.getItem("outgoingSenderAddress")||"";$("outgoingSenderPhone").value=localStorage.getItem("outgoingSenderPhone")||"";outgoingCopiedDraft=false;outgoingSequenceSeed="";$("outgoingCopyNotice").hidden=true;outgoingSuffixPrompted=false;updateOutgoingSuffixStatus();renderOutgoingRows();captureFormBaseline("outgoingPage");setOutgoingSaveStatus("");$("outgoingNextActions").hidden=true} window.resetOutgoingForm=resetOutgoingForm;
function outgoingFormData(){return {sendDate:$("outgoingDate").value,mailType:$("outgoingType").value,senderName:$("outgoingSenderName").value.trim(),representative:$("outgoingRepresentative").value.trim(),senderAddress:$("outgoingSenderAddress").value.trim(),senderPhone:$("outgoingSenderPhone").value.trim(),postalSuffix8:$("outgoingPostalSuffix8").value,items:getOutgoingItems()}}
function outgoingFieldError(message,target){if(target){target.focus();target.classList.add("form-invalid");target.setAttribute("aria-invalid","true");target.scrollIntoView({block:"center",behavior:"smooth"})}setOutgoingSaveStatus(message,"error");return false}
function validateOutgoing(data){
  $("outgoingPage").querySelectorAll(".form-invalid").forEach(control=>{control.classList.remove("form-invalid");control.removeAttribute("aria-invalid")});
  const rows=[...document.querySelectorAll("#outgoingEntryRows .outgoing-entry-row")];
  const active=rows.filter(row=>row.querySelector('[data-field="receiverName"]')?.value.trim()&&row.querySelector('[data-field="address"]')?.value.trim());
  if(!data.sendDate)return outgoingFieldError("請填寫交寄日期。",$("outgoingDate"));
  if(!data.senderName)return outgoingFieldError("請填寫公司名稱。",$("outgoingSenderName"));
  const incomplete=rows.find(row=>Boolean(row.querySelector('[data-field="receiverName"]')?.value.trim())!==Boolean(row.querySelector('[data-field="address"]')?.value.trim()));
  if(incomplete){const receiver=incomplete.querySelector('[data-field="receiverName"]');return outgoingFieldError("收件人與寄達地名請一起填寫。",receiver.value.trim()?incomplete.querySelector('[data-field="address"]'):receiver)}
  if(!data.items.length)return outgoingFieldError("請至少完整填寫一筆收件人姓名與寄達地名。",rows[0]?.querySelector('[data-field="receiverName"]'));
  if(!/^\d{6}$/.test(data.items[0].trackingNo))return outgoingFieldError("第一筆有效資料的掛號編號須為前 6 碼。",active[0]?.querySelector('[data-field="trackingNo"]'));
  const badIndex=data.items.findIndex(item=>!/^\d{6}$/.test(item.trackingNo));
  if(badIndex>=0)return outgoingFieldError("大宗掛號編號請填前 6 碼；完整碼請使用後 8 碼或進階欄位。",active[badIndex]?.querySelector('[data-field="trackingNo"]'));
  if(data.postalSuffix8&&!PostalTracking.validSuffix(data.postalSuffix8))return outgoingFieldError("郵局查詢後 8 碼格式錯誤。",$("outgoingPostalSuffix8"));
  const overrideIndex=data.items.findIndex(({postalTrackingNo,trackingNo})=>
    postalTrackingNo&&(!PostalTracking.validFull(postalTrackingNo)||(postalTrackingNo.length===14&&!postalTrackingNo.startsWith(trackingNo)))
  );
  if(overrideIndex>=0){
    const field=active[overrideIndex]?.querySelector('[data-field="postalTrackingNo"]');
    if(!$("outgoingEntryRows").closest("table").classList.contains("show-advanced"))toggleOutgoingAdvanced();
    return outgoingFieldError("個別郵局單號須填完整 14 或 20 碼。14 碼的前 6 碼須與該列相同，換貼的 20 碼可直接輸入。",field);
  }
  return true;
}
function makeOutgoingBatchNo(data){return `OUT-${data.sendDate.replaceAll("-","")}-${data.items[0].trackingNo}`}
function setOutgoingSaveStatus(message,warning=false){const box=$("outgoingSaveStatus");if(!box)return;box.textContent=message;box.hidden=!message;box.classList.toggle("is-warning",warning===true);box.classList.toggle("is-error",warning==="error")}
let outgoingSaveInProgress=false;
async function saveOutgoingBatch({silent=false}={}){
  if(outgoingSaveInProgress)return false;
  const id=$("outgoingBatchId").value,data=outgoingFormData();
  if(!validateOutgoing(data))return false;
  outgoingSaveInProgress=true;
  $("saveOutgoingOnlyButton").disabled=true;
  $("saveAndDownloadOutgoingButton").disabled=true;
  try{["outgoingSenderName","outgoingRepresentative","outgoingSenderAddress","outgoingSenderPhone"].forEach(key=>localStorage.setItem(key,$(key).value.trim()))}catch(error){console.warn("寄件人本機預設值無法更新",error)}
  setOutgoingSaveStatus("");
  try{
    try{
      if(id){
        const before=outgoingBatches.find(batch=>batch.id===id);
        await updateDoc(doc(db,"outgoingMailBatches",id),{...data,updatedTime:new Date(),updatedBy:currentUser});
        await writeAuditLog({action:"update",category:"outgoingMailBatch",targetId:id,targetLabel:before?.batchNo||id,before,after:data});
      }else{
        const batchNo=makeOutgoingBatchNo(data);
        if(outgoingBatches.some(batch=>batch.batchNo===batchNo))return outgoingFieldError(`寄件紀錄編號 ${batchNo} 已存在，請確認交寄日期或第一筆掛號號碼。`,$("outgoingEntryRows").querySelector('[data-field="trackingNo"]'));
        const ref=await addDoc(collection(db,"outgoingMailBatches"),{...data,batchNo,createdTime:new Date(),createdBy:currentUser,createdByEmail:currentUserEmail});
        $("outgoingBatchId").value=ref.id;
        await writeAuditLog({action:"create",category:"outgoingMailBatch",targetId:ref.id,targetLabel:batchNo,after:{...data,batchNo,itemCount:data.items.length}});
      }
    }catch(error){console.error(error);setOutgoingSaveStatus("儲存失敗："+(error?.message||error),"error");return false}
    if(!id){outgoingCopiedDraft=false;outgoingSequenceSeed="";$("outgoingCopyNotice").hidden=true;refreshOutgoingRows()}
    captureFormBaseline("outgoingPage");
    try{await loadOutgoingBatches()}catch(error){console.error("大宗清單重新載入失敗",error);setOutgoingSaveStatus("資料已儲存，但清單更新失敗；請稍後重新整理確認。",true)}
    if(!$("outgoingSaveStatus").hidden){/* 保留清單更新警示 */}else setOutgoingSaveStatus(id?"寄件資料已更新。":"寄件資料已儲存。");
    $("outgoingNextActions").hidden=false;$("outgoingNextActions").dataset.date=data.sendDate;
    return true;
  }finally{
    outgoingSaveInProgress=false;
    $("saveOutgoingOnlyButton").disabled=false;
    if(!outgoingSaveAndDownloadBusy)$("saveAndDownloadOutgoingButton").disabled=false;
  }
} window.saveOutgoingBatch=saveOutgoingBatch;
function editOutgoingBatch(id){const batch=outgoingBatches.find(b=>b.id===id);if(!batch||!confirmReplaceForm("outgoingPage")||!showPage("outgoingPage",document.querySelector('[onclick*=outgoingPage]')))return;$("outgoingBatchId").value=batch.id;$("outgoingDate").value=batch.sendDate||todayStr();$("outgoingType").value=batch.mailType||"掛號函件";$("outgoingSenderName").value=batch.senderName||"";$("outgoingRepresentative").value=batch.representative||"";$("outgoingSenderAddress").value=batch.senderAddress||"";$("outgoingSenderPhone").value=batch.senderPhone||"";$("outgoingPostalSuffix8").value=batch.postalSuffix8||"";outgoingCopiedDraft=false;outgoingSequenceSeed="";$("outgoingCopyNotice").hidden=true;outgoingSuffixPrompted=true;updateOutgoingSuffixStatus();renderOutgoingRows(batch.items||[]);captureFormBaseline("outgoingPage");setOutgoingSaveStatus("");$("outgoingNextActions").hidden=true} window.editOutgoingBatch=editOutgoingBatch;
function copyOutgoingBatchRoster(id){
  const batch=outgoingBatches.find(item=>item.id===id);
  if(!batch||!batch.items?.length){alert("此批次沒有可複製的名單");return}
  if(hasUnsavedForm("outgoingPage")&&!confirmReplaceForm("outgoingPage"))return;
  if(!showPage("outgoingPage",document.querySelector('[onclick*=outgoingPage]')))return;
  $("outgoingBatchId").value="";$("outgoingDate").value=todayStr();$("outgoingType").value=batch.mailType||"掛號函件";
  $("outgoingSenderName").value=batch.senderName||"";$("outgoingRepresentative").value=batch.representative||"";
  $("outgoingSenderAddress").value=batch.senderAddress||"";$("outgoingSenderPhone").value=batch.senderPhone||"";
  $("outgoingPostalSuffix8").value="";outgoingCopiedDraft=true;outgoingSequenceSeed="";outgoingSuffixPrompted=true;
  renderOutgoingSenderProfiles("");updateOutgoingSuffixStatus();
  renderOutgoingRows(batch.items.map(item=>({...item,trackingNo:"",postalTrackingNo:""})));
  const notice=$("outgoingCopyNotice");
  notice.textContent=`已複製 ${formatDate(batch.sendDate)} 的 ${batch.items.length} 筆名單；舊掛號編號與郵局查詢後 8 碼未帶入。可上移、下移或刪除，再輸入新首碼自動連號。`;
  notice.hidden=false;
  setOutgoingSaveStatus("");
  openOutgoingSuffixDialog();
} window.copyOutgoingBatchRoster=copyOutgoingBatchRoster;
async function deleteOutgoingBatch(id){const batch=outgoingBatches.find(b=>b.id===id);if(!await askAppConfirm("刪除寄件批次",`確定刪除寄件批次 ${batch?.batchNo||""}？`,{danger:true,confirmText:"刪除"}))return;try{await deleteDoc(doc(db,"outgoingMailBatches",id));await writeAuditLog({action:"delete",category:"outgoingMailBatch",targetId:id,targetLabel:batch?.batchNo||id,before:batch});if($("outgoingBatchId").value===id)resetOutgoingForm();await loadOutgoingBatches();showAppToast("已刪除寄件批次。") }catch(error){showAppToast(`刪除失敗：${error?.message||error}`,"error")}} window.deleteOutgoingBatch=deleteOutgoingBatch;
function renderOutgoingBatchList(){
  const area=$("outgoingBatchList");if(!area)return;
  updateHistorySelect("bulkHistoryDateFilter",[...new Set(outgoingBatches.map(batch=>batch.sendDate))],"全部日期");
  updateHistorySelect("bulkHistoryCompanyFilter",[...new Set(outgoingBatches.map(batch=>batch.senderName))],"全部公司");
  const date=$("bulkHistoryDateFilter").value,company=$("bulkHistoryCompanyFilter").value;
  const filtered=outgoingBatches.filter(batch=>(!date||batch.sendDate===date)&&(!company||batch.senderName===company));
  $("bulkHistoryCount").textContent=`共 ${filtered.length} 筆`;
  renderHistoryListPager("bulk",filtered.length);
  const page=filtered.slice((historyListPages.bulk-1)*HISTORY_LIST_PAGE_SIZE,historyListPages.bulk*HISTORY_LIST_PAGE_SIZE);
  area.innerHTML=page.length?page.map(batch=>`<div class="maintenance-item"><div><strong>${esc(batch.batchNo||batch.id)}</strong><br><span>${esc(formatDate(batch.sendDate))} · ${esc(batch.mailType)} · ${batch.items?.length||0} 件 · ${esc(batch.senderName||"-")}</span></div><div class="maintenance-actions"><button class="btn btn-gray" onclick="editOutgoingBatch('${batch.id}')">開啟</button><button class="btn btn-primary" onclick="copyOutgoingBatchRoster('${batch.id}')">複製名單</button><button class="btn btn-red" onclick="deleteOutgoingBatch('${batch.id}')">刪除</button></div></div>`).join(""):`<p class="page-desc">沒有符合篩選條件的大宗寄件紀錄。</p>`;
}
function selectedBulkSuffixBatches(){return [...$("bulkSuffixBatchList").querySelectorAll('input[type="checkbox"]:checked')].map(input=>outgoingBatches.find(batch=>batch.id===input.value)).filter(Boolean)}
function openBulkSuffixDialog(){const eligible=outgoingBatches.filter(batch=>(batch.items||[]).some(item=>/^\d{6}$/.test(item.trackingNo||"")));$("bulkSuffixBatchList").innerHTML=eligible.length?eligible.map(batch=>`<label class="postal-batch-option"><input type="checkbox" value="${esc(batch.id)}" onchange="previewBulkSuffix()"><span><strong>${esc(batch.batchNo||batch.id)}</strong><small>${esc(formatDate(batch.sendDate))} · ${esc(batch.mailType)} · ${(batch.items||[]).length} 件 · ${batch.postalSuffix8?`目前 ${esc(batch.postalSuffix8)}`:"尚未補登"}</small></span></label>`).join(""):'<p class="page-desc">沒有可補登的 6 碼大宗批次。</p>';$("bulkOfficeCode").value="";$("bulkMailCode").value="";previewBulkSuffix();$("bulkSuffixDialog").showModal()} window.openBulkSuffixDialog=openBulkSuffixDialog;
function previewBulkSuffix(){const batches=selectedBulkSuffixBatches(),suffix=$("bulkOfficeCode").value.trim()+$("bulkMailCode").value.trim(),valid=PostalTracking.validSuffix(suffix),items=batches.flatMap(batch=>(batch.items||[]).filter(item=>/^\d{6}$/.test(item.trackingNo||"")&&!PostalTracking.validFull(item.postalTrackingNo))),overwrites=batches.filter(batch=>batch.postalSuffix8&&batch.postalSuffix8!==suffix);$("applyBulkSuffixButton").disabled=!valid||!batches.length;$("bulkSuffixPreview").textContent=!batches.length?"請先選擇要補登的批次。":!valid?`已選 ${batches.length} 批；請輸入完整 8 碼。`:`將更新 ${batches.length} 批，影響 ${items.length} 筆；例如 ${items.slice(0,3).map(item=>item.trackingNo+suffix).join("、")||"無未覆寫的 6 碼資料"}${overwrites.length?`。其中 ${overwrites.length} 批已有不同後 8 碼，將被覆蓋。`:""}`;return {batches,suffix,items,overwrites}} window.previewBulkSuffix=previewBulkSuffix;
async function applyBulkSuffix(){const {batches,suffix,items,overwrites}=previewBulkSuffix();if(!batches.length||!PostalTracking.validSuffix(suffix))return;const types=[...new Set(batches.map(batch=>batch.mailType))];const warning=`確定把後 8 碼 ${suffix} 補到 ${batches.length} 個批次（${items.length} 筆）？${overwrites.length?`\n其中 ${overwrites.length} 批原有不同後 8 碼，會覆蓋。`:""}${types.length>1?"\n所選批次包含不同郵件種類，請確認郵局執據的種類碼相同。":""}`;if(!await askAppConfirm("批次補登查詢號碼",warning,{confirmText:"確認補登"}))return;const button=$("applyBulkSuffixButton");button.disabled=true;try{for(let start=0;start<batches.length;start+=400){const chunk=writeBatch(db);batches.slice(start,start+400).forEach(batch=>chunk.update(doc(db,"outgoingMailBatches",batch.id),{postalSuffix8:suffix,postalSuffixUpdatedAt:new Date(),postalSuffixUpdatedBy:currentUser,updatedTime:new Date(),updatedBy:currentUser}));await chunk.commit()}await writeAuditLog({action:"update",category:"outgoingMailBatch",targetId:batches.map(batch=>batch.id).join(","),targetLabel:`批次補登後 8 碼 ${batches.length} 批`,after:{postalSuffix8:suffix,batchIds:batches.map(batch=>batch.id),itemCount:items.length}});$("bulkSuffixDialog").close();await loadOutgoingBatches();const edited=outgoingBatches.find(batch=>batch.id===$("outgoingBatchId").value);if(edited){$("outgoingPostalSuffix8").value=edited.postalSuffix8||"";updateOutgoingSuffixStatus()}showAppToast(`已補登 ${batches.length} 批、${items.length} 筆查詢號碼`)}catch(error){console.error(error);showAppToast("批次補登失敗，請重新整理並核對已儲存的批次："+(error?.message||error),"error")}finally{button.disabled=false}} window.applyBulkSuffix=applyBulkSuffix;
function rocDate(date){const [y,m,d]=(date||todayStr()).split("-").map(Number);return `中華民國 ${y-1911} 年 ${m} 月 ${d} 日`}
function buildOutgoingPrintHtml(data){const rows=[...data.items];while(rows.length<20)rows.push({});const body=rows.map((item,index)=>`<tr><td>${index+1}</td><td>${esc(item.trackingNo||"")}</td><td>${esc(item.receiverName||"")}</td><td>${esc(item.address||"")}</td><td>${item.returnReceipt?"✓":""}</td><td>${item.printedMatter?"✓":""}</td><td>${esc(item.weight||"")}</td><td>${esc(item.postage||"")}</td><td>${esc(item.contents||"")}</td></tr>`).join("");return `<div class="postal-form"><div class="postal-code-box">□□□□□□　□□<br><small>收寄局碼　郵件種類碼（由收寄局填寫）</small></div><div class="postal-stamp">郵局郵戳</div><div class="postal-title">中 華 民 國 郵 政<h1>交寄大宗 ${esc(data.mailType)} 執據</h1></div><div class="postal-date">${rocDate(data.sendDate)}</div><div class="postal-sender"><div>寄件人名稱：${esc(data.senderName)}</div><div>寄件人代表：${esc(data.representative)}</div><div>詳細地址：${esc(data.senderAddress)}</div><div>電話號碼：${esc(data.senderPhone)}</div></div><table class="postal-table"><thead><tr><th rowspan="2">順序<br>號碼</th><th rowspan="2">掛號號碼</th><th colspan="2">收件人</th><th rowspan="2">是否<br>回執</th><th rowspan="2">是否<br>印刷物</th><th rowspan="2">重量</th><th rowspan="2">郵資</th><th rowspan="2">內裝物品名稱</th></tr><tr><th>姓名</th><th>寄達地名（或地址）</th></tr></thead><tbody>${body}</tbody></table><div class="postal-footer"><div>上開 ${esc(data.mailType)} 共 ${data.items.length} 件照收無誤</div><div>郵資共計 __________ 元　　經辦員簽署 __________________</div><div>寄件人簽章：__________________</div></div><div class="postal-note">本表依「交寄大宗限時掛號及掛號函件執據存根2聯單」欄位製作；列印 2 份作為執據及存根。</div></div>`}
function printOutgoingForm(){const data=outgoingFormData();if(!validateOutgoing(data))return;$("outgoingPrintArea").innerHTML=buildOutgoingPrintHtml(data)+buildOutgoingPrintHtml(data);document.body.classList.add("printing-outgoing");window.print();setTimeout(()=>document.body.classList.remove("printing-outgoing"),500)} window.printOutgoingForm=printOutgoingForm;
const WORD_NS="http://schemas.openxmlformats.org/wordprocessingml/2006/main";
function wordTextNodes(parent){return [...parent.getElementsByTagNameNS(WORD_NS,"t")]}
function setWordParagraphText(paragraph,text){const nodes=wordTextNodes(paragraph);if(nodes.length){nodes[0].textContent=text;nodes[0].setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");nodes.slice(1).forEach(node=>node.textContent="");return}const run=paragraph.ownerDocument.createElementNS(WORD_NS,"w:r"),textNode=paragraph.ownerDocument.createElementNS(WORD_NS,"w:t");textNode.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");textNode.textContent=text;run.appendChild(textNode);paragraph.appendChild(run)}
function setWordCellText(cell,text,fontSizeHalfPoints){const paragraph=cell.getElementsByTagNameNS(WORD_NS,"p")[0];if(!paragraph)return;setWordParagraphText(paragraph,text);if(!fontSizeHalfPoints)return;[...paragraph.getElementsByTagNameNS(WORD_NS,"r")].forEach(run=>{let rPr=[...run.children].find(node=>node.localName==="rPr");if(!rPr){rPr=paragraph.ownerDocument.createElementNS(WORD_NS,"w:rPr");run.insertBefore(rPr,run.firstChild)};["sz","szCs"].forEach(name=>{let size=[...rPr.children].find(node=>node.localName===name);if(!size){size=paragraph.ownerDocument.createElementNS(WORD_NS,`w:${name}`);rPr.appendChild(size)}size.setAttributeNS(WORD_NS,"w:val",String(fontSizeHalfPoints))})})}
function fillWordHeader(xmlDoc,data){const paragraphs=[...xmlDoc.getElementsByTagNameNS(WORD_NS,"p")].filter(p=>!p.getElementsByTagNameNS(WORD_NS,"p").length);const dateParts=(data.sendDate||todayStr()).split("-").map(Number),rocYear=dateParts[0]-1911;const allTexts=wordTextNodes(xmlDoc);for(let i=0;i<allTexts.length-6;i++){if(allTexts[i].textContent==="中華民國"&&allTexts[i+2]?.textContent==="年"&&allTexts[i+4]?.textContent==="月"){allTexts[i+1].textContent=` ${rocYear} `;allTexts[i+3].textContent=` ${dateParts[1]} `;allTexts[i+5].textContent=` ${dateParts[2]} `;break}}const nameParagraph=paragraphs.find(p=>wordTextNodes(p).map(n=>n.textContent).join("").includes("名稱："));if(nameParagraph)setWordParagraphText(nameParagraph,`　　　　　名稱：${data.senderName}`);const detailParagraph=paragraphs.find(p=>{const text=wordTextNodes(p).map(n=>n.textContent).join("");return text.includes("寄件人代表")&&text.includes("詳細地址")&&text.includes("電話號碼")});if(detailParagraph)setWordParagraphText(detailParagraph,`寄件人代表　${data.representative||""}　　　詳細地址：${data.senderAddress||""}　　　電話號碼：${data.senderPhone||""}`)}
function fillWordItems(xmlDoc,items){const table=xmlDoc.getElementsByTagNameNS(WORD_NS,"tbl")[0];if(!table)throw new Error("原始 Word 找不到明細表格");const rows=[...table.getElementsByTagNameNS(WORD_NS,"tr")];for(let index=0;index<20;index++){const row=rows[index+2],item=items[index]||{};if(!row)continue;const cells=[...row.getElementsByTagNameNS(WORD_NS,"tc")];const values=[String(index+1),item.trackingNo||"",item.receiverName||"",item.address||"",item.returnReceipt?"✓":"",item.printedMatter?"✓":"",item.weight||"",item.postage||"",item.contents||""];values.forEach((value,cellIndex)=>{if(cells[cellIndex])setWordCellText(cells[cellIndex],value)})}}
function updateWordCount(xmlDoc,data){const paragraphs=[...xmlDoc.getElementsByTagNameNS(WORD_NS,"p")].filter(p=>!p.getElementsByTagNameNS(WORD_NS,"p").length);paragraphs.forEach(p=>{const text=wordTextNodes(p).map(n=>n.textContent).join("");if(text.includes("件照收無誤")&&text.includes("共"))setWordParagraphText(p,`     ${data.mailType} / 共 ${data.items.length} 件照收無誤`)})}
async function downloadOutgoingWord(){const data=outgoingFormData();if(!validateOutgoing(data))return;if(!await loadDocumentLibrary("JSZip"))return;try{const templateUrl=`./交寄大宗限時掛號及掛號函件執據存根2聯單_原始範本.docx?refresh=${Date.now()}`,response=await fetch(templateUrl,{cache:"no-store"});if(!response.ok)throw new Error(`無法讀取 Word 範本（${response.status}）`);const zip=await JSZip.loadAsync(await response.arrayBuffer()),documentFile=zip.file("word/document.xml");if(!documentFile)throw new Error("Word 範本缺少 document.xml");const parser=new DOMParser(),xmlDoc=parser.parseFromString(await documentFile.async("string"),"application/xml");if(xmlDoc.getElementsByTagName("parsererror").length)throw new Error("Word 範本 XML 解析失敗");fillWordHeader(xmlDoc,data);fillWordItems(xmlDoc,data.items);updateWordCount(xmlDoc,data);zip.file("word/document.xml",new XMLSerializer().serializeToString(xmlDoc));const blob=await zip.generateAsync({type:"blob",mimeType:"application/vnd.openxmlformats-officedocument.wordprocessingml.document",compression:"DEFLATE"}),url=URL.createObjectURL(blob),link=document.createElement("a"),generatedAt=new Date().toLocaleTimeString("zh-TW",{hour12:false}).replaceAll(":","");link.href=url;link.download=`大宗掛號執據_${data.sendDate}_${generatedAt}.docx`;document.body.appendChild(link);link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),1000)}catch(error){console.error(error);alert("產生原版 Word 失敗：" + (error?.message||error))}} window.downloadOutgoingWord=downloadOutgoingWord;
const EXCEL_NS="http://schemas.openxmlformats.org/spreadsheetml/2006/main";
function getExcelCell(xmlDoc,ref){return [...xmlDoc.getElementsByTagNameNS(EXCEL_NS,"c")].find(cell=>cell.getAttribute("r")===ref)}
function clearExcelCellValue(cell){[...cell.children].filter(node=>["f","v","is"].includes(node.localName)).forEach(node=>node.remove())}
function setExcelCellText(xmlDoc,ref,value){const cell=getExcelCell(xmlDoc,ref);if(!cell)throw new Error(`Excel 範本缺少儲存格 ${ref}`);clearExcelCellValue(cell);cell.setAttribute("t","inlineStr");const inline=xmlDoc.createElementNS(EXCEL_NS,"is"),text=xmlDoc.createElementNS(EXCEL_NS,"t");text.setAttributeNS("http://www.w3.org/XML/1998/namespace","xml:space","preserve");text.textContent=String(value??"");inline.appendChild(text);cell.appendChild(inline)}
function setExcelCellNumber(xmlDoc,ref,value){const cell=getExcelCell(xmlDoc,ref);if(!cell)throw new Error(`Excel 範本缺少儲存格 ${ref}`);clearExcelCellValue(cell);cell.removeAttribute("t");const node=xmlDoc.createElementNS(EXCEL_NS,"v");node.textContent=String(value);cell.appendChild(node)}
function fillOutgoingExcelSheet(xmlText,data){const xmlDoc=new DOMParser().parseFromString(xmlText,"application/xml");if(xmlDoc.getElementsByTagName("parsererror").length)throw new Error("Excel 工作表 XML 解析失敗");const [year,month,day]=data.sendDate.split("-").map(Number),rocYear=year-1911;[["D3",rocYear],["G3",month],["J3",day],["D41",rocYear],["G41",month],["J41",day]].forEach(([ref,value])=>setExcelCellNumber(xmlDoc,ref,value));[["H5",data.senderName],["E6",data.representative],["R6",data.senderAddress],["AH6",data.senderPhone],["H43",data.senderName],["E44",data.representative],["R44",data.senderAddress],["AH44",data.senderPhone]].forEach(([ref,value])=>setExcelCellText(xmlDoc,ref,value));for(let index=0;index<20;index++){const item=data.items[index]||{};for(const row of [10+index,48+index]){setExcelCellText(xmlDoc,`C${row}`,item.trackingNo||"");setExcelCellText(xmlDoc,`H${row}`,item.receiverName||"");setExcelCellText(xmlDoc,`O${row}`,item.address||"");setExcelCellText(xmlDoc,`AC${row}`,item.returnReceipt?"ˇ":"");setExcelCellText(xmlDoc,`AE${row}`,"");setExcelCellText(xmlDoc,`AG${row}`,item.printedMatter?"ˇ":"");setExcelCellText(xmlDoc,`AI${row}`,item.weight||"");setExcelCellText(xmlDoc,`AL${row}`,item.postage||"");setExcelCellText(xmlDoc,`AO${row}`,item.contents||"")}}return new XMLSerializer().serializeToString(xmlDoc)}
function markOutgoingExcelType(xmlText,mailType){
  const typeRow={"限時掛號":2,"掛號函件":3,"快捷郵件":4}[mailType];
  if(!Number.isInteger(typeRow))throw new Error("找不到大宗郵件種類："+mailType);
  const drawingNs="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing";
  const shapeNs="http://schemas.openxmlformats.org/drawingml/2006/main";
  const parser=new DOMParser();
  const drawing=parser.parseFromString(xmlText,"application/xml");
  if(drawing.documentElement.namespaceURI!==drawingNs||drawing.documentElement.localName!=="wsDr")throw new Error("Excel 範本圖形無法解析");
  let nextId=Math.max(0,...Array.from(drawing.getElementsByTagNameNS(drawingNs,"cNvPr"),node=>Number(node.getAttribute("id"))))+1;
  const emuPerPixel=9525;
  // U:X 是種類文字所在欄位。從 T 欄尾端起畫，留出字形與橢圓之間的空隙。
  const width=82*emuPerPixel,height=24*emuPerPixel,left=2773846;
  const copies=[
    {name:"執據",row:typeRow,top:619125},
    {name:"存根",row:typeRow+38,top:10754139},
  ];
  for(const copy of copies){
    const top=copy.top+(typeRow-2)*height;
    const anchor=parser.parseFromString(
      '<xdr:oneCellAnchor xmlns:xdr="'+drawingNs+'" xmlns:a="'+shapeNs+'">'+
      '<xdr:from><xdr:col>19</xdr:col><xdr:colOff>'+6*emuPerPixel+'</xdr:colOff><xdr:row>'+(copy.row-1)+'</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from>'+
      '<xdr:ext cx="'+width+'" cy="'+height+'"/>'+
      '<xdr:sp><xdr:nvSpPr><xdr:cNvPr id="'+nextId+'" name="郵件種類圈選（'+copy.name+'）"/><xdr:cNvSpPr/></xdr:nvSpPr>'+
      '<xdr:spPr><a:xfrm><a:off x="'+left+'" y="'+top+'"/><a:ext cx="'+width+'" cy="'+height+'"/></a:xfrm>'+
      '<a:prstGeom prst="ellipse"><a:avLst/></a:prstGeom><a:noFill/><a:ln w="9525"><a:solidFill><a:srgbClr val="000000"/></a:solidFill></a:ln></xdr:spPr></xdr:sp>'+
      '<xdr:clientData fPrintsWithSheet="1"/></xdr:oneCellAnchor>',
      "application/xml"
    );
    drawing.documentElement.appendChild(drawing.importNode(anchor.documentElement,true));
    nextId++;
  }
  return new XMLSerializer().serializeToString(drawing);
}
async function removeExcelCalcChain(zip){const relPath="xl/_rels/workbook.xml.rels",typePath="[Content_Types].xml",relsFile=zip.file(relPath),typesFile=zip.file(typePath);if(relsFile){const rels=new DOMParser().parseFromString(await relsFile.async("string"),"application/xml");[...rels.documentElement.children].filter(node=>(node.getAttribute("Type")||"").endsWith("/calcChain")).forEach(node=>node.remove());zip.file(relPath,new XMLSerializer().serializeToString(rels))}if(typesFile){const types=new DOMParser().parseFromString(await typesFile.async("string"),"application/xml");[...types.documentElement.children].filter(node=>node.getAttribute("PartName")==="/xl/calcChain.xml").forEach(node=>node.remove());zip.file(typePath,new XMLSerializer().serializeToString(types))}zip.remove("xl/calcChain.xml")}
async function downloadOutgoingExcel({skipValidation=false}={}){
  const data=outgoingFormData();
  if(!skipValidation&&!validateOutgoing(data))return false;
  if(!await loadDocumentLibrary("JSZip"))return false;
  try{
    const templateUrl=`./交寄大宗限時掛號及掛號函件執據存根_原始範本.xlsx?refresh=${Date.now()}`;
    const response=await fetch(templateUrl,{cache:"no-store"});
    if(!response.ok)throw new Error(`無法讀取 Excel 範本（${response.status}）`);
    const zip=await JSZip.loadAsync(await response.arrayBuffer());
    for(const sheetNumber of [2,3,4]){
      const sheetPath="xl/worksheets/sheet"+sheetNumber+".xml";
      const drawingPath="xl/drawings/drawing"+(sheetNumber-1)+".xml";
      const sheet=zip.file(sheetPath),drawing=zip.file(drawingPath);
      if(!sheet)throw new Error("Excel 範本缺少 "+sheetPath);
      if(!drawing)throw new Error("Excel 範本缺少 "+drawingPath);
      zip.file(sheetPath,fillOutgoingExcelSheet(await sheet.async("string"),data));
      zip.file(drawingPath,markOutgoingExcelType(await drawing.async("string"),data.mailType));
    }
    await removeExcelCalcChain(zip);
    const blob=await zip.generateAsync({type:"blob",mimeType:"application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",compression:"DEFLATE"});
    const url=URL.createObjectURL(blob),link=document.createElement("a");
    link.href=url;
    link.download=`大宗掛號執據_${data.sendDate}_${data.items[0].trackingNo}.xlsx`;
    document.body.appendChild(link);
    link.click();link.remove();setTimeout(()=>URL.revokeObjectURL(url),1000);
    return true;
  }catch(error){console.error(error);alert("產生原版 Excel 失敗："+(error?.message||error));return false}
} window.downloadOutgoingExcel=downloadOutgoingExcel;
let outgoingSaveAndDownloadBusy=false;
async function saveAndDownloadOutgoingExcel(){
  if(outgoingSaveAndDownloadBusy)return;
  outgoingSaveAndDownloadBusy=true;
  $("saveAndDownloadOutgoingButton").disabled=true;
  $("saveOutgoingOnlyButton").disabled=true;
  try{
    if(!await loadDocumentLibrary("JSZip"))return;
    if(!await saveOutgoingBatch({silent:true}))return;
    const refreshWarning=$("outgoingSaveStatus").hidden?"":$("outgoingSaveStatus").textContent;
    if(await downloadOutgoingExcel({skipValidation:true}))setOutgoingSaveStatus(refreshWarning?`Excel 已開始下載。${refreshWarning}`:"寄件資料已儲存，Excel 已開始下載。",Boolean(refreshWarning));
    else setOutgoingSaveStatus("寄件資料已儲存，但 Excel 未能下載。請再按「儲存並下載 Excel」重試；不會新增重複批次。",true);
  }finally{
    outgoingSaveAndDownloadBusy=false;
    $("saveAndDownloadOutgoingButton").disabled=false;
    $("saveOutgoingOnlyButton").disabled=false;
  }
} window.saveAndDownloadOutgoingExcel=saveAndDownloadOutgoingExcel;

function renderDepartmentMaintenance(){
const area=$("deptListArea");
if(!area)return;
if(!departmentList.length){
area.innerHTML="<p class='page-desc'>目前共用部門主檔 departments 尚無資料，或尚未成功載入。</p>";
return;
}
area.innerHTML=`<div class="dept-sync-note">目前讀取共用主檔：<b>departments</b>，共 <b>${departmentList.length}</b> 個部門。</div>`+
departmentList.map(d=>`<div class="maintenance-item"><div><strong>${esc(d.name)}</strong><br><span>排序：${esc(d.sortOrder)}</span></div><div class="maintenance-actions"><button class="btn btn-gray" onclick="moveDept('${d.id}',-1)">上移</button><button class="btn btn-gray" onclick="moveDept('${d.id}',1)">下移</button><button class="btn btn-red" onclick="deleteDepartment('${d.id}')">刪除</button></div></div>`).join("");
}
function renderDepartmentMaintenanceError(error){
const area=$("deptListArea");
if(!area)return;
area.innerHTML=`<div class="error-box"><b>部門讀取失敗</b><br>${esc(error?.message||error||"未知錯誤")}<br><span>請確認 Firestore Rules 已允許 departments 讀取。</span></div>`;
}
async function addDepartment(){if(blockUserAdminAction())return;const name=$("newDept").value.trim(),sortOrder=parseInt($("newDeptOrder").value||departmentList.length+1);if(!name){alert("請輸入部門名稱");return}const ref=await addDoc(collection(db,"departments"),{name,sortOrder});await writeAuditLog({action:"create",category:"department",targetId:ref.id,targetLabel:name,after:{name,sortOrder}});$("newDept").value="";$("newDeptOrder").value="";await loadDepartments()} window.addDepartment=addDepartment;
async function deleteDepartment(id){if(blockUserAdminAction())return;const d=departmentList.find(x=>x.id===id);if(!await askAppConfirm("刪除部門",`確定刪除部門 ${d?.name||""}？`,{danger:true,confirmText:"刪除"}))return;await deleteDoc(doc(db,"departments",id));await writeAuditLog({action:"delete",category:"department",targetId:id,targetLabel:d?.name||id,before:d});await loadDepartments()} window.deleteDepartment=deleteDepartment;
async function moveDept(id,dir){if(blockUserAdminAction())return;const idx=departmentList.findIndex(d=>d.id===id);const ni=idx+dir;if(idx<0||ni<0||ni>=departmentList.length)return;[departmentList[idx],departmentList[ni]]=[departmentList[ni],departmentList[idx]];for(let i=0;i<departmentList.length;i++){await updateDoc(doc(db,"departments",departmentList[i].id),{sortOrder:i+1})}await loadDepartments()} window.moveDept=moveDept;

function renderMailTypeMaintenance(){
const area=$("mailTypeListArea");
if(!area)return;
const list=mailTypeList.length?mailTypeList:DEFAULT_MAIL_TYPES.map((name,index)=>({name,sortOrder:index+1,fallback:true}));
area.innerHTML=list.map(type=>`<div class="maintenance-item"><div><strong>${esc(type.name)}</strong><br><span>排序：${esc(type.sortOrder)}</span></div><div class="maintenance-actions">${type.fallback?"<span class='badge badge-yellow'>預設備援</span>":`<button class="btn btn-gray" onclick="renameMailType('${type.id}')">改名</button><button class="btn btn-gray" onclick="moveMailType('${type.id}',-1)">上移</button><button class="btn btn-gray" onclick="moveMailType('${type.id}',1)">下移</button><button class="btn btn-red" onclick="deleteMailType('${type.id}')">刪除</button>`}</div></div>`).join("");
}
function renderMailTypeMaintenanceError(error){
const area=$("mailTypeListArea");
if(!area)return;
 area.innerHTML=`<div class="error-box"><b>收件類型主檔讀取失敗</b><br>${esc(error?.message||error||"未知錯誤")}<br><span>目前仍使用程式內建類型。請確認 Firestore Rules 已允許 mailTypes 讀寫。</span></div>`;
}
async function addMailType(){if(blockUserAdminAction())return;const name=$("newMailType").value.trim(),sortOrder=parseInt($("newMailTypeOrder").value||mailTypeList.length+1);if(!name){alert("請輸入收件類型名稱");return}if(currentMailTypes().some(type=>type.toLowerCase()===name.toLowerCase())){alert("此收件類型已存在");return}const ref=await addDoc(collection(db,"mailTypes"),{name,sortOrder});await writeAuditLog({action:"create",category:"mailType",targetId:ref.id,targetLabel:name,after:{name,sortOrder}});$("newMailType").value="";$("newMailTypeOrder").value="";await loadMailTypes()} window.addMailType=addMailType;
async function renameMailType(id){if(blockUserAdminAction())return;const type=mailTypeList.find(item=>item.id===id);if(!type)return;const name=prompt("請輸入新的收件類型名稱",type.name)?.trim();if(!name||name===type.name)return;if(mailTypeList.some(item=>item.id!==id&&item.name.toLowerCase()===name.toLowerCase())){alert("此收件類型已存在");return}await updateDoc(doc(db,"mailTypes",id),{name});await writeAuditLog({action:"update",category:"mailType",targetId:id,targetLabel:name,before:type,after:{...type,name}});await loadMailTypes()} window.renameMailType=renameMailType;
async function deleteMailType(id){if(blockUserAdminAction())return;const type=mailTypeList.find(item=>item.id===id);if(!type)return;const usedCount=mailRecords.filter(record=>record.mailType===type.name).length;if(!await askAppConfirm("刪除收件類型",usedCount?`已有 ${usedCount} 筆歷史收件使用「${type.name}」。刪除後歷史資料仍會保留，但新登錄無法再選擇。確定刪除？`:`確定刪除收件類型「${type.name}」？`,{danger:true,confirmText:"刪除"}))return;await deleteDoc(doc(db,"mailTypes",id));await writeAuditLog({action:"delete",category:"mailType",targetId:id,targetLabel:type.name,before:type});await loadMailTypes()} window.deleteMailType=deleteMailType;
async function moveMailType(id,dir){if(blockUserAdminAction())return;const idx=mailTypeList.findIndex(type=>type.id===id),nextIndex=idx+dir;if(idx<0||nextIndex<0||nextIndex>=mailTypeList.length)return;[mailTypeList[idx],mailTypeList[nextIndex]]=[mailTypeList[nextIndex],mailTypeList[idx]];for(let i=0;i<mailTypeList.length;i++)await updateDoc(doc(db,"mailTypes",mailTypeList[i].id),{sortOrder:i+1});await loadMailTypes()} window.moveMailType=moveMailType;

function renderPermissionMemberOptions(){const select=$("permissionMemberSelect");if(!select)return;const selected=select.value,existing=new Set(userList.map(user=>normalizeMailEmail(user.email)));const members=sharedMemberList.map(member=>({member,email:mailMemberEmail(member)})).filter(item=>item.email&&item.member.active!==false&&!existing.has(item.email)).sort((a,b)=>mailMemberDepartment(a.member).localeCompare(mailMemberDepartment(b.member),"zh-Hant")||String(a.member.name||"").localeCompare(String(b.member.name||""),"zh-Hant"));select.innerHTML='<option value="">請選擇共用人員</option>'+members.map(({member,email})=>`<option value="${esc(email)}">${esc(mailMemberDepartment(member)||"未設定部門")}｜${esc(member.name||"未設定姓名")}｜${esc(mailMemberEmployeeNo(member)||email)}</option>`).join("");select.value=members.some(item=>item.email===selected)?selected:""}
function selectPermissionMember(){const email=$("permissionMemberSelect")?.value||"";if(email)$("newUserEmail").value=email}window.selectPermissionMember=selectPermissionMember;
function openPermissionCreateModal(){if(blockUserAdminAction())return;renderPermissionMemberOptions();$("permissionMemberSelect").value="";$("newUserEmail").value="";$("newUserRole").value="user";$("permissionCreateOverlay").classList.remove("hidden");$("permissionMemberSelect").focus()}window.openPermissionCreateModal=openPermissionCreateModal;
function closePermissionCreateModal(){$("permissionCreateOverlay").classList.add("hidden")}window.closePermissionCreateModal=closePermissionCreateModal;
function resetPermissionFilters(){$("permissionSearch").value="";$("permissionRoleFilter").value="all";$("permissionStatusFilter").value="all";renderUserList()}window.resetPermissionFilters=resetPermissionFilters;
function markPermissionDirty(select){const button=select.closest("tr")?.querySelector(".permission-save-btn");if(button)button.disabled=select.value===select.dataset.originalRole}window.markPermissionDirty=markPermissionDirty;
async function savePermissionRole(id,button){const select=button.closest("tr")?.querySelector(".permission-role-select");if(!select||select.value===select.dataset.originalRole)return;button.disabled=true;try{await changeRole(id,select.value)}catch(error){button.disabled=false;alert(`角色更新失敗：${error?.message||error}`)}}window.savePermissionRole=savePermissionRole;
function renderUserList(){const area=$("userListArea");if(!area)return;const keyword=String($("permissionSearch")?.value||"").trim().toLowerCase(),role=$("permissionRoleFilter")?.value||"all",status=$("permissionStatusFilter")?.value||"all",byEmail=new Map(sharedMemberList.map(member=>[mailMemberEmail(member),member]).filter(item=>item[0]));const rows=userList.map(u=>({u,member:sharedMemberList.find(member=>member.id===u.memberId)||byEmail.get(normalizeMailEmail(u.email))})).filter(({u,member})=>(role==="all"||u.role===role)&&(status==="all"||!!u.enabled===(status==="active"))&&(!keyword||[u.email,member?.name,mailMemberDepartment(member),mailMemberEmployeeNo(member)].some(value=>String(value||"").toLowerCase().includes(keyword))));const notice=sharedPeopleError?`<div class="permission-notice">無法讀取${esc(sharedPeopleError)}；姓名與部門可能無法完整顯示。請檢查共用資料讀取權限。</div>`:"";const count=`<div class="permission-count">顯示 ${rows.length}／${userList.length} 位帳號</div>`;area.innerHTML=notice+count+(rows.length?`<div class="table-wrap management-table-wrap"><table class="management-table permission-table"><thead><tr><th>部門</th><th>姓名</th><th>員工編號</th><th>角色</th><th>狀態</th><th>操作</th></tr></thead><tbody>${rows.map(({u,member})=>`<tr class="${u.enabled?"":"is-inactive"}"><td>${esc(mailMemberDepartment(member)||"未設定部門")}</td><td><strong>${esc(member?.name||"未對應共用人員")}</strong>${member?.active===false?'<small class="permission-member-warning">共用人員已停用</small>':""}<small class="permission-email">${esc(u.email||"未設定 Email")}</small></td><td>${esc(mailMemberEmployeeNo(member)||"-")}</td><td><select class="permission-role-select" data-original-role="${esc(u.role||"user")}" onchange="markPermissionDirty(this)" aria-label="${esc(member?.name||u.email||"使用者")}的角色"><option value="user" ${u.role!=="admin"?"selected":""}>一般使用者</option><option value="admin" ${u.role==="admin"?"selected":""}>系統管理員</option></select></td><td><span class="badge ${u.enabled?"badge-green":"badge-red"}">${u.enabled?"啟用":"停用"}</span></td><td><div class="management-row-actions"><button type="button" class="btn btn-primary permission-save-btn" onclick="savePermissionRole('${u.id}',this)" disabled>儲存變更</button><button type="button" class="btn btn-gray" onclick="toggleUser('${u.id}',${!!u.enabled})">${u.enabled?'停用權限':'啟用權限'}</button><button type="button" class="btn btn-red" onclick="deleteUser('${u.id}')">移除權限</button></div></td></tr>`).join("")}</tbody></table></div>`:`<div class="permission-empty">${userList.length?"查無符合條件的權限":"尚未設定郵件系統權限"}</div>`);if(window.lucide)lucide.createIcons()}
window.renderUserList=renderUserList;
async function addWhitelistUser(){if(blockUserAdminAction())return;const chosen=$("permissionMemberSelect").value,email=normalizeMailEmail(chosen||$("newUserEmail").value),role=$("newUserRole").value==="admin"?"admin":"user",member=sharedMemberList.find(item=>mailMemberEmail(item)===email);if(!email||!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)){alert("請選擇已有 Google 帳號的共用人員，或輸入有效的 Email");return}if(userList.some(user=>normalizeMailEmail(user.email)===email)){alert("此 Email 已在白名單，請直接調整下方權限");return}try{const data={email,role,enabled:true};if(member)data.memberId=member.id;const ref=await addDoc(collection(db,"users"),data);await writeAuditLog({action:"permission",category:"user",targetId:ref.id,targetLabel:email,after:data});closePermissionCreateModal();await loadUsers()}catch(error){alert(`新增權限失敗：${error?.code==="permission-denied"?"沒有白名單寫入權限":error?.message||error}`)}} window.addWhitelistUser=addWhitelistUser;
async function changeRole(id,role){if(blockUserAdminAction())return;const u=userList.find(x=>x.id===id);await updateDoc(doc(db,"users",id),{role});await writeAuditLog({action:"permission",category:"user",targetId:id,targetLabel:u?.email,before:u,after:{...u,role}});await loadUsers()} window.changeRole=changeRole;
async function toggleUser(id,enabled){if(blockUserAdminAction())return;const u=userList.find(x=>x.id===id);await updateDoc(doc(db,"users",id),{enabled:!enabled});await writeAuditLog({action:"permission",category:"user",targetId:id,targetLabel:u?.email,before:u,after:{...u,enabled:!enabled}});await loadUsers()} window.toggleUser=toggleUser;
async function deleteUser(id){if(blockUserAdminAction())return;const u=userList.find(x=>x.id===id);if(u?.role==="admin"){alert("管理員不可刪除");return}if(!await askAppConfirm("刪除使用者","確定刪除使用者？",{danger:true,confirmText:"刪除"}))return;await deleteDoc(doc(db,"users",id));await writeAuditLog({action:"permission",category:"user",targetId:id,targetLabel:u?.email,before:u,after:{deleted:true}});await loadUsers()} window.deleteUser=deleteUser;


const AUDIT_ACTION_LABELS={restore:"還原",create:"新增",update:"修改",delete:"刪除",print:"列印",reprint:"補印",permission:"權限異動",login:"登入"};
const AUDIT_CATEGORY_LABELS={backup:"郵件備份",
  mailRecord:"收件",outgoingMailRecord:"一般寄件",outgoingMailBatch:"大宗寄件",outgoingMailImport:"寄件匯入",
  department:"部門",mailType:"收件類型",user:"使用者權限",member:"共用人員",signSheet:"簽收單"
};
const AUDIT_FIELD_LABELS={
  receiveDate:"收件日期",sendDate:"交寄日期",mailType:"郵件類型",sender:"寄件人",senderName:"寄件公司",
  department:"部門",proxyDepartment:"代收部門",receiver:"收件人",receiverName:"收件人或單位",address:"寄達地址",trackingNo:"郵件單號",
  postalTrackingNo:"完整郵局單號",postalSuffix8:"郵局查詢後 8 碼",trackingStatus:"單號狀態",
  printed:"列印狀態",printBatchNo:"列印批次",printedAt:"列印時間",printedBy:"列印人員",
  sourceBatchNo:"原列印批次",batchNo:"寄件批次",recordNo:"寄件紀錄編號",departments:"部門",
  count:"件數",itemCount:"件數",method:"輸出方式",representative:"寄件人代表",senderAddress:"公司地址",
  senderPhone:"電話",remark:"備註",name:"名稱或姓名",employeeNo:"員工編號",email:"Email",
  role:"角色",enabled:"帳號狀態",active:"啟用狀態",deleted:"刪除狀態",sortOrder:"排序",
  added:"新增筆數",updated:"修改筆數",disabled:"停用筆數",fileName:"檔名",importFileName:"匯入檔名",
  importRow:"匯入列號",source:"來源",sourceType:"寄件方式",entrySource:"登錄方式",memberId:"人員識別碼",
  createdBy:"建立人員",createdByEmail:"建立者 Email",createdTime:"建立時間",updatedBy:"修改人員",
  updatedByEmail:"修改者 Email",updatedTime:"修改時間",batchIds:"批次識別碼",items:"寄件明細"
};

function auditLabel(map,key,fallback){
  return Object.hasOwn(map,key)?map[key]:fallback;
}
function auditRole(role){
  return auditLabel({admin:"管理員",user:"一般使用者"},role,role||"—");
}
function auditSnapshot(value){
  return value&&typeof value==="object"&&!Array.isArray(value)?value:{};
}
function auditFieldValue(key,value){
  if(value===undefined)return "—";
  if(value===null||value==="")return "未填";
  if(typeof value==="boolean"){
    if(key==="printed")return value?"已列印":"未列印";
    if(key==="active"||key==="enabled")return value?"已啟用":"已停用";
    if(key==="deleted")return value?"已刪除":"未刪除";
    return value?"是":"否";
  }
  if(key==="role")return auditRole(value);
  if(key==="trackingStatus")return generalOutgoingStatusLabel(value);
  if(key==="departments")return String(value).split(/[,，、]/).map(part=>part.trim()).filter(Boolean).join("、");
  if(key==="source"||key==="entrySource"||key==="sourceType"){
    return auditLabel({excel:"Excel 匯入",manual:"手動登錄",general:"一般寄件",bulk:"大宗寄件"},value,value);
  }
  if(Array.isArray(value))return value.map(item=>typeof item==="object"?JSON.stringify(item):String(item)).join("、")||"—";
  if(value instanceof Date||typeof value?.seconds==="number")return formatDate(value);
  return typeof value==="object"?JSON.stringify(value):String(value);
}

function describeAuditLog(log){
  const before=auditSnapshot(log.before),after=auditSnapshot(log.after);
  const data={...before,...after};
  const action=auditLabel(AUDIT_ACTION_LABELS,log.action,"操作");
  const category=auditLabel(AUDIT_CATEGORY_LABELS,log.category,"紀錄");
  const target=log.targetLabel||log.targetId||"";
  if(log.category==="mailRecord"&&Array.isArray(after.changes)&&target.startsWith("批次修正代收"))return {title:target,detail:after.changes.map(c=>c.receiver+"　"+c.from+" → "+c.to+"（"+c.proxy+"代收）").join("、")};
  if(log.category==="signSheet"){
    const count=data.count==null?"":`（${data.count} 件）`;
    return {title:`${action}簽收單${count}`,detail:[data.departments?auditFieldValue("departments",data.departments):"",data.receiveDate].filter(Boolean).join(" · ")||target};
  }
  if(log.category==="mailRecord"||log.category==="outgoingMailRecord"){
    let title=`${action}${category}`;
    if(log.category==="mailRecord"&&log.action==="update"&&typeof before.printed==="boolean"&&typeof after.printed==="boolean"&&before.printed!==after.printed){
      title=after.printed?"標記為已列印":"改回未列印";
    }
    if(data.mailType)title+=` · ${data.mailType}`;
    const recipient=[data.department,data.receiver||data.receiverName].filter(Boolean).join(" ");
    const sender=data.sender||data.senderName;
    const detail=[sender&&`寄件：${sender}`,recipient&&`收件：${recipient}`].filter(Boolean).join("　");
    return {title,detail:detail||target};
  }
  if(log.category==="outgoingMailImport"){
    return {title:`匯入寄件${data.count==null?"":`（${data.count} 件）`}`,detail:target};
  }
  if(log.category==="outgoingMailBatch"&&log.action==="update"&&data.postalSuffix8&&target.startsWith("批次補登")){
    return {title:"批次補登郵局後 8 碼",detail:target};
  }
  return {title:log.action==="permission"?action:`${action}${category}`,detail:target};
}

function auditFieldOrder(before,after){
  const keys=new Set([...Object.keys(before),...Object.keys(after)]);
  const known=Object.keys(AUDIT_FIELD_LABELS).filter(key=>keys.delete(key));
  return [...known,...[...keys].sort()];
}

function openAuditDetails(log){
  if(!canAdmin())return;
  const before=auditSnapshot(log.before),after=auditSnapshot(log.after);
  const keys=auditFieldOrder(before,after);
  const both=Object.keys(before).length>0&&Object.keys(after).length>0;
  const summary=describeAuditLog(log);
  const target=log.targetLabel||log.targetId||"";
  const valueCell=(data,key)=>`<td>${esc(auditFieldValue(key,data[key]))}</td>`;
  const rows=keys.map(key=>{
    const label=auditLabel(AUDIT_FIELD_LABELS,key,key);
    const changed=both&&auditFieldValue(key,before[key])!==auditFieldValue(key,after[key]);
    const values=both?valueCell(before,key)+valueCell(after,key):valueCell(Object.hasOwn(after,key)?after:before,key);
    return `<tr${changed?' class="audit-field-changed"':""}><th scope="row">${esc(label)}</th>${values}</tr>`;
  }).join("");
  $("auditDetailsContent").innerHTML=`
    <h3>${esc(summary.title)}</h3>
    <p class="audit-details-meta">${esc([formatDate(log.createdAt),log.actorName||"未記錄姓名",log.actorEmail,auditRole(log.actorRole),target].filter(Boolean).join(" · "))}</p>
    ${rows?`<table class="audit-details-table"><thead><tr><th scope="col">欄位</th>${both?'<th scope="col">異動前</th><th scope="col">異動後</th>':'<th scope="col">紀錄內容</th>'}</tr></thead><tbody>${rows}</tbody></table>`
      :'<p class="audit-details-meta">這筆紀錄沒有附欄位資料。</p>'}`;
  $("auditDetailsDialog").showModal();
}

async function loadAuditLogs(){
  if(!canAdmin())return;
  try{
    const snapshot=await getDocs(collection(db,"mailAuditLogs"));
    auditLogs=snapshot.docs.map(record=>({id:record.id,...record.data()}));
    auditLogs.sort((a,b)=>getTime(b.createdAt)-getTime(a.createdAt));
    renderAuditLogs();
  }catch(error){
    console.error("操作紀錄載入失敗",error);
    $("auditLogTable").innerHTML='<tr><td colspan="4">操作紀錄載入失敗，請重新開啟此頁後再試。</td></tr>';
  }
}
window.loadAuditLogs=loadAuditLogs;

function renderAuditLogs(){
  const keyword=$("auditSearch").value.trim().toLowerCase();
  const action=$("auditActionFilter").value;
  const rows=auditLogs.filter(log=>{
    if(action&&log.action!==action)return false;
    if(!keyword)return true;
    const summary=describeAuditLog(log);
    return [log.actorName,log.actorEmail,log.targetLabel,log.targetId,summary.title,summary.detail,
      JSON.stringify(log.before||{}),JSON.stringify(log.after||{})].join(" ").toLowerCase().includes(keyword);
  });
  $("auditCount").textContent=`(${rows.length} 筆)`;
  $("auditPaginationCount").textContent=rows.length;
  const total=Math.ceil(rows.length/auditPageSize)||1;
  if(auditCurrentPage>total)auditCurrentPage=1;
  const page=rows.slice((auditCurrentPage-1)*auditPageSize,auditCurrentPage*auditPageSize);
  const table=$("auditLogTable");
  table.innerHTML=page.length?page.map((log,index)=>{
    const summary=describeAuditLog(log);
    return `<tr class="audit-list-row">
      <td class="audit-list-time">${esc(formatDate(log.createdAt))}</td>
      <td class="audit-list-actor"><strong>${esc(log.actorName||log.actorEmail||"—")}</strong><span>${esc(auditRole(log.actorRole))}</span></td>
      <td class="audit-list-summary"><strong>${esc(summary.title)}</strong>${summary.detail?`<span>${esc(summary.detail)}</span>`:""}</td>
      <td class="audit-list-action"><button type="button" class="btn btn-gray" data-audit-index="${index}">查看明細</button></td>
    </tr>`;
  }).join(""):'<tr><td colspan="4">目前沒有符合條件的操作紀錄</td></tr>';
  table.querySelectorAll("[data-audit-index]").forEach(button=>{
    button.addEventListener("click",()=>openAuditDetails(page[Number(button.dataset.auditIndex)]));
  });
  renderSimplePagination("auditPagination",total,auditCurrentPage,next=>{auditCurrentPage=next;renderAuditLogs()});
}
function changeAuditPageSize(){auditPageSize=parseInt($("auditPageSize").value);auditCurrentPage=1;renderAuditLogs()} window.changeAuditPageSize=changeAuditPageSize;function resetAuditFilter(){$("auditSearch").value="";$("auditActionFilter").value="";auditCurrentPage=1;renderAuditLogs()} window.resetAuditFilter=resetAuditFilter;
async function loadLoginLogs(){if(!canAdmin())return;const snap=await getDocs(collection(db,"mailLoginLogs"));loginLogs=[];snap.forEach(s=>loginLogs.push({id:s.id,...s.data()}));loginLogs.sort((a,b)=>getTime(b.loginTime)-getTime(a.loginTime));renderLoginLogs()} window.loadLoginLogs=loadLoginLogs;
function renderLoginLogs(){const total=Math.ceil(loginLogs.length/loginPageSize)||1;if(loginCurrentPage>total)loginCurrentPage=1;const page=loginLogs.slice((loginCurrentPage-1)*loginPageSize,loginCurrentPage*loginPageSize);$("loginCount").textContent=`(${loginLogs.length}筆)`;if($("loginPaginationCount"))$("loginPaginationCount").textContent=loginLogs.length;$("loginLogTable").innerHTML=page.length?page.map(l=>`<tr><td>${esc(formatDate(l.loginTime))}</td><td>${esc(l.name||"-")}</td><td>${esc(l.email||"-")}</td><td>${esc(l.role||"-")}</td></tr>`).join(""):`<tr><td colspan="4">目前沒有登入紀錄</td></tr>`;renderSimplePagination("loginPagination",total,loginCurrentPage,p=>{loginCurrentPage=p;renderLoginLogs()})}
function changeLoginPageSize(){loginPageSize=parseInt($("loginPageSize").value);loginCurrentPage=1;renderLoginLogs()} window.changeLoginPageSize=changeLoginPageSize;
function renderSimplePagination(id,total,current,cb){renderCompactPagination(id,total,current,cb)}

["searchInput","typeFilter","outgoingSourceFilter","deptFilter","printedFilter","dateStart","dateEnd"].forEach(id=>document.addEventListener("input",e=>{if(e.target?.id===id){currentPage=1;renderMailTable()}}));document.addEventListener("change",e=>{if(e.target?.id==="directionFilter"){["typeFilter","outgoingSourceFilter","deptFilter","printedFilter"].forEach(id=>$(id).value="")}if(["directionFilter","typeFilter","outgoingSourceFilter","deptFilter","printedFilter","dateStart","dateEnd"].includes(e.target?.id)){currentPage=1;renderMailTable()}if(["auditSearch","auditActionFilter"].includes(e.target?.id)){auditCurrentPage=1;renderAuditLogs()}});
async function googleLogin(){try{await signInWithPopup(auth,provider)}catch(e){alert(e.message)}} window.googleLogin=googleLogin;
document.addEventListener("input",event=>{const target=event.target;if(!(target instanceof HTMLElement))return;if(target.closest("#generalOutgoingPage")){target.classList.remove("form-invalid");target.removeAttribute("aria-invalid");clearGeneralOutgoingValidation()}if(target.closest("#outgoingPage")){target.classList.remove("form-invalid");target.removeAttribute("aria-invalid");if($("outgoingSaveStatus").classList.contains("is-error"))setOutgoingSaveStatus("")}});
document.addEventListener("change",event=>{const target=event.target;if(!(target instanceof HTMLElement))return;if(target.closest("#generalOutgoingPage"))clearGeneralOutgoingValidation();if(target.closest("#outgoingPage")&&$("outgoingSaveStatus").classList.contains("is-error"))setOutgoingSaveStatus("")});
async function logout(){if(Object.keys(draftPageNames).some(hasUnsavedForm)&&!confirm("尚有未儲存的郵件資料。登出後這些修改會遺失，確定登出？"))return;await signOut(auth);resetMailForm();resetGeneralOutgoingForm(true);resetOutgoingForm();sessionStorage.removeItem("mailLoginLogged");localStorage.removeItem("mailUserRole");localStorage.removeItem("mailUserEmail");localStorage.removeItem("mailUserName")} window.logout=logout;

let authRun=0;
window.openMailBackup=async menu=>{
  if(!currentIsSystemAdmin||!canAdmin()||!showPage("backupPage",menu))return;
  const root=$("backupBody"),session=authRun,uid=auth.currentUser?.uid;
  if(root.childElementCount)return;
  root.textContent="正在開啟備份工具…";
  const guard=()=>{
    if(!uid||session!==authRun||uid!==auth.currentUser?.uid||!currentIsSystemAdmin||!canAdmin())throw Error("登入狀態已變更，請重新登入");
  };
  try{
    const {mount}=await import("./scripts/backup.mjs?v=1.9.48");
    guard();
    mount(root,{
      project:firebaseConfig.projectId,Timestamp,guard,esc,full:PostalTracking.fullNumber,
      excel:()=>loadDocumentLibrary("XLSX"),
      async authorize(){
        guard();
        const role=(await getDocFromServer(doc(db,"users",uid))).data();
        guard();
        if(role?.role!=="admin"||role.enabled===false)throw Error("僅限啟用中的總系統管理員");
      },
      async read(key){
        guard();
        const snap=await getDocsFromServer(collection(db,key));
        guard();
        return snap.docs.map(d=>({id:d.id,data:d.data()}));
      },
      async insert(rows){
        guard();
        return runTransaction(db,async tx=>{
          guard();
          const role=(await tx.get(doc(db,"users",uid))).data();
          if(role?.role!=="admin"||role.enabled===false)throw Error("無還原權限");
          const refs=rows.map(r=>doc(db,r.key,r.id));
          const existing=await Promise.all(refs.map(ref=>tx.get(ref)));
          guard();
          if(existing.some(s=>s.exists()))throw Error("資料已變動，請重新預覽");
          rows.forEach((r,i)=>tx.set(refs[i],r.data));
          tx.set(doc(collection(db,"mailAuditLogs")),{actorName:currentUser,actorEmail:currentUserEmail,actorRole:currentRole,action:"restore",category:"backup",targetLabel:"補回 "+rows.length+" 筆",after:{count:rows.length},createdAt:new Date()});
        });
      },
      async refresh(){guard();await Promise.all([loadMailRecords(),loadOutgoingBatches(),loadDepartments(),loadMailTypes()]);renderOutgoingSenderProfiles()}
    });
  }catch(e){if(session===authRun)root.textContent="無法開啟備份工具，請重新進入。"+e.message}
};
onAuthStateChanged(auth,async(user)=>{
  if($("proxyBatch").open)$("proxyBatch").close();
  const run=++authRun;
  $("backupBody").replaceChildren();$("backupMenu").style.display="none";
  currentIsSystemAdmin=false;
  if(!user){
    $("loginPage").style.display="flex";
    $("systemArea").style.display="none";
    setMailStartupState();
    return;
  }
  setMailStartupState("loading");
  try{
    const email=normalizeMailEmail(user.email),snap=await getDocs(collection(db,"users"));
    let found=null;snap.forEach(s=>{const data=s.data();if(normalizeMailEmail(data.email)===email&&data.enabled===true)found=data});
    if(!found){alert("此帳號未開通");await signOut(auth);return}
    try{const globalSnap=await getDoc(doc(db,"users",user.uid));currentIsSystemAdmin=globalSnap.exists()&&globalSnap.data().role==="admin"&&globalSnap.data().enabled!==false}catch(error){console.warn("總系統管理員身分暫時無法確認",error)}
    let memberId=found.memberId||"";
    if(!memberId){try{const accounts=await getDocs(query(collection(db,"memberAccounts"),where("email","==",email),limit(1)));if(!accounts.empty)memberId=accounts.docs[0].data().memberId||accounts.docs[0].id}catch(error){console.warn("共用人員帳號對照暫時無法讀取，沿用原郵件白名單登入",error)}}
    let member=null;
    if(memberId){try{const memberSnap=await getDoc(doc(db,"members",memberId));if(memberSnap.exists())member={id:memberSnap.id,...memberSnap.data()}}catch(error){console.warn("共用人員主檔暫時無法讀取，沿用原郵件白名單登入",error)}}
    if(member?.active===false&&!currentIsSystemAdmin){alert("此共用人員帳號已停用，請洽系統管理員");await signOut(auth);return}
    if(run!==authRun)return;
    currentRole=currentIsSystemAdmin?"admin":found.role||"user";currentUser=mailUserDisplayName(member,found,user);currentUserEmail=user.email;
    localStorage.setItem("mailUserRole",currentRole);localStorage.setItem("mailUserEmail",user.email);localStorage.setItem("mailUserName",currentUser);
    $("sidebarUserName").textContent=currentUser;
    applyRoleAccess();

    await Promise.all([loadDepartments(),loadMailTypes(),loadMailRecords(),loadOutgoingBatches()]);
    if(run!==authRun)return;
    resetMailForm();
    $("incomingResetButton").disabled=false;
    $("saveIncomingButton").disabled=false;
    restoreLastPage();
    $("loginPage").style.display="none";
    $("systemArea").style.display="block";
    $("systemArea").style.opacity="1";
    setMailStartupState();
    if(!sessionStorage.getItem("mailLoginLogged")){
      addDoc(collection(db,"mailLoginLogs"),{name:currentUser,email:user.email,role:currentRole,loginTime:new Date()})
        .then(()=>{if(run===authRun)sessionStorage.setItem("mailLoginLogged","true")})
        .catch(error=>console.warn("登入紀錄寫入失敗",error));
    }
  }catch(error){
    if(run!==authRun)return;
    console.error("郵件系統載入失敗",error);
    setMailStartupState("error");
  }
});
})().catch(error=>{
  console.error("郵件系統初始化失敗",error);
  setMailStartupState("error");
});
