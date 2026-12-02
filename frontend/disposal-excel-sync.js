/* SharePoint Excel disposal register — append-only mirror of disposed Master assets.
 * Master Inventory remains source of truth. Sync can be retried without duplicating rows.
 */
(()=>{
'use strict';
const SITE='ninedistribution.sharepoint.com,13d8bc75-67a0-4dbf-b579-8b26c2dd2e9f,dedddf0b-d21b-4660-84ad-259b6ffb0ab4';
const LIST='509b2348-ae5e-410e-b8af-eff3595e752b';
const DRIVE='b!dbzYE6Bnv021eYsmwt0unwvf3d4b0mBGhK0lm2_7CrSCxpw-NQNITq3g7yhDm-WB';
const FILE='01QMJ6IZMFNQGXUYIDQJH2U2KQCBFKVESM';
const TABLE='DisposedAssetsRegister';
const EXCEL='https://graph.microsoft.com/v1.0/drives/'+encodeURIComponent(DRIVE)+'/items/'+encodeURIComponent(FILE)+'/workbook/tables/'+TABLE+'/rows';
const MASTER='https://graph.microsoft.com/v1.0/sites/'+SITE+'/lists/'+LIST+'/items?$top=100&$expand=fields';
const LINK='https://ninedistribution.sharepoint.com/sites/Inventory/_layouts/15/Doc.aspx?sourcedoc=%7B7A0D6C85-0361-4F82-AA69-50104AAA924C%7D&file=9D_Disposed_Assets_Register.xlsx&action=default&mobileredirect=true';
let syncing=false;
function show(msg,failed=false){
 const el=document.getElementById('nine-life-excel-status');
 if(el){el.textContent=msg;el.className='text-xs mt-2 '+(failed?'text-rose-700':'text-slate-600')}
}
async function token(scopes,interactive=false){
 const auth=window.nineGraphAuth;
 if(!auth?.account||!auth.client)throw Error('กรุณา Login Microsoft 365 ก่อน');
 const opts={account:auth.account,scopes};
 try{return (await auth.client.acquireTokenSilent(opts)).accessToken}
 catch(e){if(!interactive)throw Error('Microsoft 365 ยังไม่ได้อนุญาตสิทธิ์ Excel กรุณากดซิงค์ด้วยตนเอง');return (await auth.client.acquireTokenPopup(opts)).accessToken}
}
async function graph(url,method='GET',body,scopes=['Sites.Read.All'],interactive=false){
 const bearer=await token(scopes,interactive);
 const res=await fetch(url,{method,headers:{Authorization:'Bearer '+bearer,...(body?{'Content-Type':'application/json'}:{})},body:body?JSON.stringify(body):undefined});
 if(!res.ok)throw Error('Microsoft Graph '+res.status+': '+(await res.text()).slice(0,260));
 return res.status===204?{}:res.json();
}
async function all(url,scopes,interactive){
 const items=[];
 while(url){const p=await graph(url,'GET',null,scopes,interactive);items.push(...(p.value||[]));url=p['@odata.nextLink'];interactive=false}
 return items;
}
function rowValues(f,id){
 const numeric=v=>v===undefined||v===null||v===''?'':Number.isFinite(Number(v))?Number(v):'';
 return [
  String(f.DisposalDocNo||''),String(f.DisposalDate||''),
  String(f.AssetID||f.Title||''),String(f.Vendor||''),String(f.Model||''),
  String(f.Assetorserialnumber||''),String(f.ItemType||''),String(f.Company||''),
  numeric(f.AssetValue),String(f.DisposalMethod||''),numeric(f.DisposalValue),
  String(f.DisposalReason||''),String(f.LifecycleOperator||''),
  String(f.RetirementDate||''),String(f.RetirementDocNo||''),String(id)
 ];
}
async function sync({interactive=true}={}){
 if(syncing)return {ok:false,error:'กำลังซิงค์ Excel'};
 syncing=true;
 const btn=document.getElementById('nine-life-excel-sync');
 if(btn)btn.disabled=true;
 try{
  show('กำลังอ่านสถานะตัดจำหน่ายจาก Master Inventory...');
  const source=await all(MASTER,['Sites.Read.All'],interactive);
  const disposed=source.filter(a=>String(a.fields?.Status||'').toLowerCase()==='disposed');
  show('พบรายการตัดจำหน่าย '+disposed.length+' รายการ กำลังตรวจ Excel...');
  // Excel REST delegated access can require Files.ReadWrite.All consent from the M365 admin.
  const sheetRows=await all(EXCEL,['Files.ReadWrite.All'],interactive);
  const registered=new Set(sheetRows.map(x=>[String(x.values?.[0]?.[0]||''),String(x.values?.[0]?.[2]||'')].join('|')));
  const newRows=disposed.map(a=>rowValues(a.fields||{},a.id))
   .filter(r=>r[0]&&r[2]&&!registered.has([r[0],r[2]].join('|')));
  const missingDoc=disposed.filter(a=>!a.fields?.DisposalDocNo);
  if(missingDoc.length)throw Error('Master มี '+missingDoc.length+' รายการตัดจำหน่ายที่ยังไม่มีเลขเอกสาร กรุณาตรวจสอบก่อนซิงค์');
  if(newRows.length){
   // Add a batch in a single Graph request; do not modify previously recorded disposal rows.
   await graph(EXCEL+'/add','POST',{index:null,values:newRows},['Files.ReadWrite.All'],interactive);
  }
  show('ซิงค์ Excel สำเร็จ: เพิ่ม '+newRows.length+' รายการ · ทั้งหมด '+disposed.length+' รายการ');
  return {ok:true,added:newRows.length,total:disposed.length};
 }catch(err){
  show('ซิงค์ Excel ไม่สำเร็จ: '+err.message+' (สถานะใน Master ไม่ถูกย้อนกลับ)',true);
  return {ok:false,error:err.message};
 }finally{syncing=false;if(btn)btn.disabled=false}
}
function mount(){
 const root=document.getElementById('nine-life-excel-box');
 if(!root||root.dataset.mounted)return;
 root.dataset.mounted='yes';
 root.innerHTML='<div class="flex flex-wrap items-center justify-between gap-3"><div><h3 class="font-semibold">ทะเบียนตัดจำหน่าย Excel (SharePoint)</h3><p class="text-xs text-slate-500 mt-1">ซิงค์รายการ Disposed จาก Master Inventory โดยไม่เพิ่มแถวซ้ำ</p></div>'+
 '<div class="flex flex-wrap gap-2"><a href="'+LINK+'" rel="noopener noreferrer" target="_blank" class="rounded-lg border px-3 py-2 text-sm text-blue-700">เปิด Excel ใน SharePoint</a>'+
 '<button type="button" id="nine-life-excel-sync" class="rounded-lg bg-blue-600 text-white px-3 py-2 text-sm">ซิงค์ Excel</button></div></div>'+
 '<p id="nine-life-excel-status" class="text-xs text-slate-500 mt-2" role="status">พร้อมซิงค์ทะเบียนตัดจำหน่าย</p>';
 document.getElementById('nine-life-excel-sync').onclick=async()=>{
   const result=await sync({interactive:true});
   if(result.ok)showToast('ซิงค์ Excel แล้ว '+result.added+' รายการ','success');
   else showToast('ซิงค์ Excel ไม่สำเร็จ: '+result.error,'error');
 };
}
window.nineDisposalExcel={mount,sync,link:LINK};
})();