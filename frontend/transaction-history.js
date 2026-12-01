/* Persistent 9D HO/RT transaction history via SharePoint Documents.
   Master inventory is authoritative for assets; this folder stores document metadata.
   Legacy PDFs are discovered independently so history remains visible after sign-out.
 */
(() => {
'use strict';
const SITE='ninedistribution.sharepoint.com,13d8bc75-67a0-4dbf-b579-8b26c2dd2e9f,dedddf0b-d21b-4660-84ad-259b6ffb0ab4';
const ROOT='https://graph.microsoft.com/v1.0/sites/'+SITE+'/drive';
const BASE='9D Asset Documents';
const RECORDS=BASE+'/Transaction Records';
const PDF_FOLDERS=['รับมอบ (HO)','ส่งคืน (RT)'];
const s=x=>String(x??'');
const enc=x=>encodeURIComponent(x);
const route=path=>path.split('/').map(enc).join('/');
const readUrl=path=>ROOT+'/root:/'+route(path);
const escapeHTML=x=>s(x).replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
let inFlight=false;
function activeAuth(){
 const auth=window.nineGraphAuth;
 if(!auth?.client||!auth.account)throw Error('กรุณาเข้าสู่ระบบ Microsoft 365');
 return auth;
}
async function access(scope,interactive=false){
 const a=activeAuth();
 const request={account:a.account,scopes:[scope]};
 try{return (await a.client.acquireTokenSilent(request)).accessToken}
 catch(e){if(!interactive)throw e;return (await a.client.acquireTokenPopup(request)).accessToken}
}
async function getJSON(url,interactive=false){
 const accessToken=await access('Sites.Read.All',interactive);
 const r=await fetch(url,{headers:{Authorization:'Bearer '+accessToken}});
 if(r.status===404)return null;
 if(!r.ok)throw Error('SharePoint Read '+r.status+': '+(await r.text()).slice(0,220));
 return r.json();
}
async function paged(url){
 const rows=[];
 while(url){const r=await getJSON(url);if(!r)break;rows.push(...(r.value||[]));url=r['@odata.nextLink']}
 return rows;
}
async function getFileJSON(item){
 // Download URL is a time-limited SharePoint download link, not stored or shared.
 try{
  const data=await getJSON(ROOT+'/items/'+enc(item.id));
  const download=data?.['@microsoft.graph.downloadUrl'];
  if(download){
   const r=await fetch(download,{cache:'no-store'});
   if(r.ok)return await r.json();
  }
 }catch(e){console.debug('Direct download unavailable',e)}
 const token=await access('Sites.Read.All');
 const resp=await fetch(ROOT+'/items/'+enc(item.id)+'/content',{headers:{Authorization:'Bearer '+token}});
 if(!resp.ok)throw Error('ไม่สามารถอ่านข้อมูลเอกสาร '+item.name+' ('+resp.status+')');
 return resp.json();
}
function validTransaction(tx){
 return !!(tx&&typeof tx==='object'&&typeof tx.docNo==='string'&&
 /^((HO)|(RT))-\d{8}-[A-Za-z0-9-]+$/.test(tx.docNo)&&
 ['CHECKOUT','CHECKIN'].includes(tx.type)&&tx.employee&&typeof tx.employee.name==='string'&&Array.isArray(tx.items));
}
function recordName(tx){return tx.docNo+'.json'}
function cleaned(tx){
 // Store the transaction needed to reproduce an approved handover/return document.
 // Omit transient UI flags and unknown properties.
 return {schema:'nine.asset.transaction.v1',docNo:tx.docNo,type:tx.type,
  date:tx.date||'',employee:{
   empId:s(tx.employee.empId),name:s(tx.employee.name),
   department:s(tx.employee.department),position:s(tx.employee.position),
   contact:s(tx.employee.contact),company:s(tx.employee.company)
  },items:(tx.items||[]).map(a=>({
    id:s(a.id),category:s(a.category),brand:s(a.brand),model:s(a.model),serial:s(a.serial),condition:s(a.condition)
  })),
  note:s(tx.note),officerName:s(tx.officerName),
  pdfStatus:s(tx.pdfStatus),pdfUrl:s(tx.pdfUrl),pdfName:s(tx.pdfName),
  createdAt:s(tx.createdAt||new Date().toISOString())
 };
}
async function save(tx,{interactive=true}={}){
 if(!validTransaction(tx)||tx.archiveOnly)throw Error('ข้อมูลธุรกรรมไม่ครบหรือเป็นรายการ PDF เก่าที่ไม่มีรายละเอียด');
 const doc=cleaned(tx),target=readUrl(RECORDS+'/'+recordName(tx));
 const accessToken=await access('Sites.ReadWrite.All',interactive);
 const headers={Authorization:'Bearer '+accessToken};
 let existing=null;
 const peek=await fetch(target,{headers});
 if(peek.ok){existing=await peek.json()}else if(peek.status!==404){
  throw Error('อ่านประวัติเดิมไม่สำเร็จ ('+peek.status+')');
 }
 if(existing){
  let old=null;
  try{old=await getFileJSON(existing)}catch(e){throw Error('ตรวจสอบไฟล์ประวัติเดิมไม่ได้: '+e.message)}
  if(old&&old.docNo===doc.docNo){
   const sameEmployee=s(old.employee?.name).trim()===doc.employee.name.trim();
   const sameType=old.type===doc.type;
   const oldIds=JSON.stringify((old.items||[]).map(a=>a.id).sort());
   const newIds=JSON.stringify(doc.items.map(a=>a.id).sort());
   if(!sameEmployee||!sameType||(old.items?.length&&oldIds!==newIds))
    throw Error('พบเลขที่เอกสารซ้ำที่มีข้อมูลต่างกัน กรุณาตรวจสอบเลขที่ '+doc.docNo+' ใน SharePoint');
   // Keep any newer PDF URL when updating a legacy record from another browser.
   if(!doc.pdfUrl&&old.pdfUrl){doc.pdfUrl=old.pdfUrl;doc.pdfStatus=old.pdfStatus||'saved';doc.pdfName=old.pdfName||''}
   doc.createdAt=old.createdAt||doc.createdAt;
  }else throw Error('เลขที่เอกสารซ้ำกับไฟล์อื่นใน SharePoint');
 }
 const put=await fetch(target+':/content',{
  method:'PUT',headers:{Authorization:'Bearer '+accessToken,'Content-Type':'application/json',
   ...(existing?.eTag?{'If-Match':existing.eTag}:{'If-None-Match':'*'})},
  body:JSON.stringify(doc,null,2)
 });
 if(!put.ok)throw Error('บันทึกประวัติลง SharePoint ไม่สำเร็จ ('+put.status+'): '+(await put.text()).slice(0,190));
 return await put.json();
}
async function listFolder(path){
 const url=readUrl(path)+':/children?$top=200&$select=id,name,webUrl,size,file,createdDateTime';
 try{return await paged(url)}
 catch(e){console.warn('Cannot access document folder',path,e);return[]}
}
function fromFilename(item,kind){
 if(!item?.name?.toLowerCase().endsWith('.pdf'))return null;
 const match=/^((HO|RT)-(\d{8})-([A-Za-z0-9-]+))_(.+)\.pdf$/i.exec(item.name);
 if(!match)return null;
 const docNo=match[1],date=match[3];
 return {
  docNo,type:kind==='HO'?'CHECKOUT':'CHECKIN',
  date:date.slice(0,4)+'-'+date.slice(4,6)+'-'+date.slice(6,8),
  employee:{empId:'',name:match[5],department:'',position:'',company:''},
  items:[],note:'',officerName:'',pdfStatus:'saved',pdfUrl:item.webUrl||'',pdfName:item.name,
  archiveOnly:true
 };
}
function storedSession(){
 try{return JSON.parse(sessionStorage.getItem('nine-transactions-session')||'[]').filter(validTransaction)}catch{return[]}
}
function reconcile(records,pdfRows,local){
 const map=new Map();
 for(const tx of pdfRows)map.set(tx.docNo,tx);
 for(const tx of local){
  const old=map.get(tx.docNo);
  if(!old||old.archiveOnly){map.set(tx.docNo,{...tx,pdfStatus:old?.pdfStatus||tx.pdfStatus,pdfUrl:old?.pdfUrl||tx.pdfUrl,pdfName:old?.pdfName||tx.pdfName})}
 }
 for(const tx of records){
  const old=map.get(tx.docNo);
  // Persistent SharePoint metadata wins; archive discoveries fill missing PDF URLs.
  map.set(tx.docNo,{...tx,archiveOnly:false,
   pdfUrl:tx.pdfUrl||old?.pdfUrl||'',pdfName:tx.pdfName||old?.pdfName||'',
   pdfStatus:tx.pdfUrl?'saved':old?.pdfUrl?'saved':tx.pdfStatus});
 }
 return [...map.values()].sort((a,b)=>s(b.date).localeCompare(s(a.date))||s(b.docNo).localeCompare(s(a.docNo)));
}
async function restore(){
 if(inFlight||!window.nineGraphAuth)return;
 inFlight=true;
 try{
  const local=storedSession();
  const [recFiles,hoFiles,rtFiles]=await Promise.all([
   listFolder(RECORDS),listFolder(BASE+'/'+PDF_FOLDERS[0]),listFolder(BASE+'/'+PDF_FOLDERS[1])
  ]);
  const jsonFiles=recFiles.filter(f=>f.name?.endsWith('.json'));
  const loaded=[];
  // Limit simultaneous downloads to avoid throttling Microsoft Graph.
  for(let i=0;i<jsonFiles.length;i+=5){
   const results=await Promise.all(jsonFiles.slice(i,i+5).map(async file=>{
    try{const tx=await getFileJSON(file);
      return validTransaction(tx)?tx:null
    }catch(err){console.warn('Cannot read transaction metadata',file.name,err);return null}
   }));
   loaded.push(...results.filter(Boolean));
  }
  const legacyPdf=[...hoFiles.map(f=>fromFilename(f,'HO')),...rtFiles.map(f=>fromFilename(f,'RT'))].filter(Boolean);
  transactions=reconcile(loaded,legacyPdf,local);
  try{sessionStorage.setItem('nine-transactions-session',JSON.stringify(transactions.filter(t=>!t.archiveOnly)))}catch(e){console.warn(e)}
  if(typeof renderHistory==='function')renderHistory();
  const recovered=legacyPdf.filter(x=>!loaded.some(t=>t.docNo===x.docNo)&&!local.some(t=>t.docNo===x.docNo)).length;
  const note=document.getElementById('nine-history-persistence-note');
  if(note){
   note.classList.remove('hidden');
   note.textContent='ประวัติเอกสารจาก SharePoint: '+loaded.length+' รายการ พร้อมรายละเอียด · '+recovered+' รายการพบเฉพาะ PDF (ไม่สามารถพิมพ์ฟอร์มเดิมซ้ำได้จนกว่าจะมีข้อมูลธุรกรรม)';
  }
  if(local.length){
   const unsynced=local.filter(x=>!loaded.some(t=>t.docNo===x.docNo));
   const migrate=document.getElementById('nine-history-migrate');
   if(migrate){migrate.classList.toggle('hidden',unsynced.length===0);migrate.textContent='บันทึกประวัติเดิมที่พบในเบราว์เซอร์ ('+unsynced.length+') ลง SharePoint'}
  }
 }catch(err){console.warn('History SharePoint load failed',err);showToast('ดึงประวัติเอกสาร SharePoint ไม่สำเร็จ: '+err.message,'error')}
 finally{inFlight=false}
}
async function migrateLocal(){
 const local=storedSession().filter(t=>!t.archiveOnly);
 if(!local.length)return showToast('ไม่พบประวัติเดิมที่บันทึกไว้ในเบราว์เซอร์','error');
 if(!confirm('บันทึกข้อมูลประวัติ '+local.length+' รายการลง SharePoint หรือไม่? ระบบจะไม่ทำรายการเบิก–คืนซ้ำ'))return;
 let ok=0,errors=[];
 for(const tx of local)try{await save(tx);ok++}catch(err){errors.push(tx.docNo+': '+err.message)}
 showToast('ซิงค์ประวัติเดิมสำเร็จ '+ok+' รายการ'+(errors.length?' · ผิดพลาด '+errors.length+' รายการ':''),
   errors.length?'error':'success');
 await restore();
}
window.nineHistoryStore={save,restore,migrateLocal,reconcile};
})();