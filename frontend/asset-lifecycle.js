/* Lifecycle module — retirement warehouse + controlled disposal.
   The Master SharePoint list remains the system of record. Asset records are never deleted.
   Retired and Disposed are separate, explicit statuses. Legacy Lost/Not available are not
   silently classified as disposed. Inventory value is the recorded value, not depreciation.
 */
(()=>{
'use strict';
const SITE='ninedistribution.sharepoint.com,13d8bc75-67a0-4dbf-b579-8b26c2dd2e9f,dedddf0b-d21b-4660-84ad-259b6ffb0ab4';
const LIST='509b2348-ae5e-410e-b8af-eff3595e752b';
const BASE='https://graph.microsoft.com/v1.0/sites/'+SITE+'/lists/'+LIST;
const EXTRA=['RetirementDate','RetirementReason','RetirementDocNo','DisposalDate','DisposalReason','DisposalMethod','DisposalValue','DisposalDocNo','LifecycleOperator','RestorationDate','RestorationReason','RestorationStatus','RestorationDocNo','RestorationOperator','RetirementOriginalStatus'];
const $=id=>document.getElementById(id);
const esc=x=>String(x??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const hasVal=a=>a?.assetValue!==null&&a?.assetValue!==undefined&&a?.assetValue!==''&&Number.isFinite(Number(a.assetValue));
const money=x=>Number(x).toLocaleString('th-TH',{minimumFractionDigits:2,maximumFractionDigits:2});
const raw=a=>String(a?._sp?.rawStatus||'').trim().toLowerCase();
const retired=a=>raw(a)==='retired';
const disposed=a=>raw(a)==='disposed';
const legacy=a=>['not available','lost'].includes(raw(a));
const admin=()=>!!(window.nineGraphAuth&&currentUser&&['nutsarun@ninedistribution.com','satit@ninedistribution.com'].includes(String(currentUser.email).toLowerCase()));
let view='retired',busy=false,columnsReady=false,selected=null,operation='retire';
const timestamp=()=>new Date().toLocaleString('th-TH',{dateStyle:'medium',timeStyle:'short'});
function renderColumns(){
 const page=$('tab-lifecycle');if(!page)return;
 const live=assets.filter(a=>!retired(a)&&!disposed(a)&&!legacy(a));
 const resting=assets.filter(retired);
 const finished=assets.filter(disposed);
 const reviewing=assets.filter(legacy);
 const group={retired:resting,disposed:finished,legacy:reviewing}[view]||resting;
 const sum=arr=>arr.filter(hasVal).reduce((x,a)=>x+Number(a.assetValue),0);
 const stats=[
  {id:'retired',name:'คลังปลดระวาง',number:resting.length,value:sum(resting)},
  {id:'disposed',name:'ตัดจำหน่ายแล้ว',number:finished.length,value:sum(finished)},
  {id:'legacy',name:'รอตรวจสอบสถานะเดิม',number:reviewing.length,value:sum(reviewing)}
 ];
 const info=page.querySelector('#nine-life-stats');
 if(info)info.innerHTML=stats.map(x=>'<button data-life-view="'+x.id+'" class="text-left rounded-xl border p-4 '+(view===x.id?'border-blue-500 bg-blue-50':'bg-white')+'"><div class="text-sm font-semibold">'+x.name+'</div><div class="font-bold text-xl mt-1">'+x.number+' รายการ</div><div class="text-sm text-slate-600 mt-1">มูลค่าที่บันทึก ฿'+money(x.value)+'</div></button>').join('');
 page.querySelectorAll('[data-life-view]').forEach(b=>b.onclick=()=>{view=b.dataset.lifeView;renderColumns()});
 const select=$('nine-life-asset');
 if(select){
  const previous=select.value;
  select.innerHTML='<option value="">เลือกอุปกรณ์สถานะปลดระวาง (Retired)</option>'+resting.map(a=>
   '<option value="'+esc(a.id)+'">'+esc(a.id)+' — '+esc([a.brand,a.model].filter(Boolean).join(' '))+'</option>').join('');
  if([...select.options].some(x=>x.value===previous))select.value=previous;
 }
 const fromInventory=$('nine-life-new-asset');
 if(fromInventory){
  const previous=fromInventory.value;
  fromInventory.innerHTML='<option value="">เลือกอุปกรณ์จากคลังใช้งานเพื่อปลดระวาง</option>'+
   live.filter(a=>a.status!=='assigned').map(a=>'<option value="'+esc(a.id)+'">'+esc(a.id)+' — '+esc([a.brand,a.model].filter(Boolean).join(' '))+'</option>').join('');
  if([...fromInventory.options].some(x=>x.value===previous))fromInventory.value=previous;
 }
 const restoreBtn=$('nine-life-restore-selected'),disposeBtn=$('nine-life-dispose-selected');
 if(restoreBtn)restoreBtn.disabled=!select?.value||!admin();
 if(disposeBtn)disposeBtn.disabled=!select?.value||!admin();
 const tbody=$('nine-life-rows');if(!tbody)return;
 const title=$('nine-life-list-title');if(title)title.textContent=stats.find(x=>x.id===view)?.name||'คลังปลดระวาง';
 tbody.innerHTML=group.length?group.map(a=>{
  const f=a._sp?.rawFields||{};
  const day=view==='disposed'?f.DisposalDate:f.RetirementDate;
  const reason=view==='disposed'?f.DisposalReason:f.RetirementReason;
  const docNo=view==='disposed'?f.DisposalDocNo:f.RetirementDocNo;
  return '<tr class="border-t hover:bg-slate-50"><td class="p-3 font-semibold font-mono break-all">'+esc(a.id)+'</td>'+
   '<td class="p-3 break-words">'+esc(a.brand)+' '+esc(a.model)+'</td>'+
   '<td class="p-3">'+esc(a._sp?.rawStatus||'')+'</td>'+
   '<td class="p-3 whitespace-nowrap">'+(hasVal(a)?'฿'+money(a.assetValue):'<span class="text-amber-700">ยังไม่ระบุ</span>')+'</td>'+
   '<td class="p-3 text-xs">'+esc(day||'—')+'<div class="text-slate-500 break-words mt-1">'+esc(reason||'')+'</div></td>'+
   '<td class="p-3"><div class="flex flex-wrap gap-2">'+
    (view==='retired'&&admin()?'<button class="rounded-md bg-emerald-600 px-2 py-1.5 text-xs text-white" data-life-restore="'+esc(a.id)+'">คืนสถานะ</button><button class="rounded-md bg-rose-700 px-2 py-1.5 text-xs text-white" data-life-dispose="'+esc(a.id)+'">ตัดจำหน่าย</button>':'')+
    (view==='legacy'&&['not available','lost'].includes(raw(a))&&admin()?'<button class="rounded-md border border-blue-200 px-2 py-1.5 text-xs text-blue-700" data-life-retire="'+esc(a.id)+'">ตรวจสอบและปลดระวาง</button>':'')+
    (docNo?'<button class="rounded-md border px-2 py-1.5 text-xs" data-life-print="'+esc(a.id)+'">พิมพ์เอกสาร</button>':'')+
    (view==='disposed'&&f.RetirementDocNo?'<button class="rounded-md border px-2 py-1.5 text-xs" data-life-print-retire="'+esc(a.id)+'">ใบปลดระวางเดิม</button>':'')+
   '</div></td></tr>';
 }).join(''):'<tr><td colspan="6" class="p-8 text-center text-slate-500">ไม่มีรายการในกลุ่มนี้</td></tr>';
 page.querySelectorAll('[data-life-restore]').forEach(b=>b.onclick=()=>showModal('restore',b.dataset.lifeRestore));
 page.querySelectorAll('[data-life-dispose]').forEach(b=>b.onclick=()=>showModal('dispose',b.dataset.lifeDispose));
 page.querySelectorAll('[data-life-retire]').forEach(b=>b.onclick=()=>showModal('retire',b.dataset.lifeRetire));
 page.querySelectorAll('[data-life-print]').forEach(b=>b.onclick=()=>printReport(b.dataset.lifePrint));
 page.querySelectorAll('[data-life-print-retire]').forEach(b=>b.onclick=()=>printReport(b.dataset.lifePrintRetire,'retire'));
}
function showModal(mode,id){
 if(!admin())return showToast('ต้องใช้สิทธิ์ Super Admin','error');
 const a=assets.find(x=>x.id===id);
 if(!a)return showToast('ไม่พบ Asset ID','error');
 if(mode==='dispose'&&!retired(a))return showToast('ต้องปลดระวางก่อนจึงจะตัดจำหน่ายได้','error');
 if(mode==='restore'&&!retired(a))return showToast('คืนสถานะได้เฉพาะ Retired ไม่รวมรายการตัดจำหน่าย','error');
 if(mode==='retire'&&(a.status==='assigned'||disposed(a)))return showToast('อุปกรณ์ไม่อยู่ในสถานะที่ปลดระวางได้','error');
 selected=id;operation=mode;
 const modal=$('nine-life-modal');if(!modal)return;
 $('nine-life-modal-title').textContent=mode==='restore'?'คืนสถานะจากคลังปลดระวาง':mode==='dispose'?'ตัดจำหน่ายทรัพย์สิน':'ย้ายเข้าคลังปลดระวาง';
 $('nine-life-modal-asset').textContent=a.id+' · '+a.brand+' '+a.model;
 $('nine-life-asset-value').textContent=hasVal(a)?'฿'+money(a.assetValue):'ยังไม่ระบุมูลค่า';
 const localNow=new Date();
 $('nine-life-date').value=[localNow.getFullYear(),String(localNow.getMonth()+1).padStart(2,'0'),String(localNow.getDate()).padStart(2,'0')].join('-');
 $('nine-life-reason').value=mode==='retire'&&raw(a)==='lost'?'อุปกรณ์สูญหาย — ':'';
 $('nine-life-method').value='ขาย';
 $('nine-life-proceeds').value='';
 $('nine-life-restoration-status').value='Stock';
 $('nine-life-dispose-fields').classList.toggle('hidden',mode!=='dispose');
 $('nine-life-restore-fields').classList.toggle('hidden',mode!=='restore');
 $('nine-life-confirm').textContent=mode==='restore'?'ยืนยันคืนสถานะ':'ยืนยันและออกเอกสาร';
 modal.classList.remove('hidden');$('nine-life-reason').focus();
}
function closeModal(){$('nine-life-modal')?.classList.add('hidden');selected=null}
async function req(url,method='GET',body=null,scope='Sites.Read.All',etag){
 const a=window.nineGraphAuth;if(!a)throw Error('กรุณา Login Microsoft 365 ใหม่');
 const opts={account:a.account,scopes:[scope]};
 let token;try{token=(await a.client.acquireTokenSilent(opts)).accessToken}
 catch(e){token=(await a.client.acquireTokenPopup(opts)).accessToken}
 const headers={Authorization:'Bearer '+token};
 if(body!==null)headers['Content-Type']='application/json';
 if(etag)headers['If-Match']=etag;
 const r=await fetch(url,{method,headers,body:body===null?undefined:JSON.stringify(body)});
 if(!r.ok)throw Error('SharePoint '+r.status+': '+(await r.text()).slice(0,210));
 return r.status===204?{}:r.json();
}
async function ensureColumns(){
 if(columnsReady)return;
 const cols=await req(BASE+'/columns?$top=200');
 const known=new Set(cols.value.map(c=>c.name));
 for(const name of EXTRA){
  if(known.has(name))continue;
  const type=name==='DisposalValue'?{number:{decimalPlaces:'two'}}:{text:{}};
  await req(BASE+'/columns','POST',{name,...type},'Sites.Manage.All');
 }
 columnsReady=true;
}
function docNumber(mode,asset,date){
 // One asset per document ensures stable, audit-friendly identifiers without using shared counters.
 return (mode==='dispose'?'DP':mode==='restore'?'RS':'RV')+'-'+date.replaceAll('-','')+'-'+asset.replace(/[^a-zA-Z0-9-]/g,'');
}
async function commit(){
 if(busy||!selected||!admin())return;
 const a=assets.find(x=>x.id===selected),mode=operation;
 const date=$('nine-life-date').value,reason=$('nine-life-reason').value.trim();
 const method=$('nine-life-method').value;
 const proceedsText=$('nine-life-proceeds').value.trim();
 const restorationStatus=$('nine-life-restoration-status').value;
 if(mode==='restore'&&!['Stock','Repair'].includes(restorationStatus))
  return showToast('สถานะคืนไม่ถูกต้อง','error');
 if(!a||!date||!reason)return showToast('กรุณาเลือกวันที่และระบุเหตุผล','error');
 const today=new Date();const todayLocal=[today.getFullYear(),String(today.getMonth()+1).padStart(2,'0'),String(today.getDate()).padStart(2,'0')].join('-');
 if(date>todayLocal)return showToast('วันที่ต้องไม่เป็นอนาคต','error');
 if(reason.length>250)return showToast('เหตุผลต้องไม่เกิน 250 อักขระ','error');
 if(mode==='dispose'&&proceedsText!==''&&(!Number.isFinite(Number(proceedsText))||Number(proceedsText)<0))return showToast('มูลค่าการจำหน่ายไม่ถูกต้อง','error');
 const docNo=docNumber(mode,a.id,date);
 const confirmText=mode==='restore'?'คืนสถานะเป็น '+(restorationStatus==='Stock'?'พร้อมใช้งาน':'ส่งซ่อม'):mode==='retire'?'ย้ายเข้าคลังปลดระวาง':'ตัดจำหน่ายออกจากคลัง';
 if(!confirm('ยืนยัน'+confirmText+'\\nAsset ID: '+a.id+'\\nวันที่: '+date+'\\nมูลค่าเดิม: '+(hasVal(a)?'฿'+money(a.assetValue):'ยังไม่ระบุ')+'\\n\\nหมายเลขทรัพย์สินจะคงเดิมและเก็บประวัติไว้ใน SharePoint'))return;
 busy=true;$('nine-life-confirm').disabled=true;
 try{
  await ensureColumns();
  const live=await req(BASE+'/items/'+a._sp.itemId+'?$expand=fields');
  const f=live.fields||{},current=String(f.Status||'').toLowerCase().trim();
  const owner=String(f.UserName0||'').trim();
  if(f.AssetID!==a.id||f.Title!==a.id)throw Error('Asset ID ใน SharePoint ไม่ตรง กรุณารีเฟรชข้อมูล');
  if(owner||/borrow|use|assign|ยืม|ใช้งาน/.test(current))throw Error('มีผู้ถือครอง ต้องรับคืนก่อนดำเนินการ');
  if(mode==='retire'&&!['stock','repair','not available','lost'].includes(current))throw Error('สถานะปัจจุบันไม่สามารถปลดระวางได้: '+current);
  if(mode==='dispose'&&current!=='retired')throw Error('ต้องอยู่ในคลังปลดระวางก่อน');
  if(mode==='restore'&&current!=='retired')throw Error('คืนสถานะได้เฉพาะ Retired; สถานะปัจจุบัน '+current);
  // Retain the original retirement fields as an audit trail; do not erase Asset ID or asset value.
  const update=mode==='retire'
   ?{Status:'Retired',RetirementDate:date,RetirementReason:reason,RetirementDocNo:docNo,RetirementOriginalStatus:f.Status||'',LifecycleOperator:currentUser.email}
   :mode==='restore'
   ?{Status:restorationStatus,RestorationDate:date,RestorationReason:reason,
     RestorationStatus:restorationStatus,RestorationDocNo:docNo,RestorationOperator:currentUser.email}
   :{Status:'Disposed',DisposalDate:date,DisposalReason:reason,DisposalMethod:method,DisposalValue:proceedsText===''?null:Number(proceedsText),DisposalDocNo:docNo,LifecycleOperator:currentUser.email};
  await req(BASE+'/items/'+a._sp.itemId+'/fields','PATCH',update,'Sites.ReadWrite.All',live['@odata.etag']);
  const verified=await req(BASE+'/items/'+a._sp.itemId+'?$expand=fields');
  if(String(verified.fields?.Status).toLowerCase()!==(mode==='retire'?'retired':mode==='restore'?restorationStatus.toLowerCase():'disposed'))
   throw Error('สถานะที่บันทึกอ่านกลับจาก SharePoint ไม่ตรง');
  closeModal();
  showToast('บันทึก'+confirmText+'สำเร็จ เอกสาร '+docNo,'success');
  await window.nineRefreshDashboard?.();
  view=mode==='restore'?'retired':mode==='retire'?'retired':'disposed';
  renderColumns();
  if(mode==='restore')showToast('คืนสถานะสำเร็จ อุปกรณ์กลับไปแสดงในคลัง Inventory พร้อมเก็บประวัติเดิม','success');
  else showToast('กดปุ่มพิมพ์เอกสารในคลังปลดระวาง เพื่อพิมพ์หรือ Save as PDF','info');
 }catch(e){showToast('ไม่สามารถบันทึก: '+e.message,'error')}
 finally{busy=false;$('nine-life-confirm').disabled=false}
}
function printReport(id,mode){
 const a=assets.find(x=>x.id===id);if(!a)return;
 const f=a._sp?.rawFields||{},isDisposed=mode==='retire'?false:disposed(a);
 const date=isDisposed?f.DisposalDate:f.RetirementDate;
 const reason=isDisposed?f.DisposalReason:f.RetirementReason;
 const doc=isDisposed?f.DisposalDocNo:f.RetirementDocNo;
 if(!doc)return showToast('รายการนี้ยังไม่มีเลขที่เอกสารปลดระวาง/ตัดจำหน่าย','error');
 const html='<!doctype html><html lang="th"><head><meta charset="utf-8"><title>'+esc(doc)+'</title><style>'+
 '@page{size:A4;margin:18mm}body{font-family:Sarabun,Arial,sans-serif;color:#172033;font-size:13px}h1{font-size:22px;margin:0 0 8px}.sub{color:#475569}.hdr{border-bottom:2px solid #1d4ed8;padding-bottom:16px;margin-bottom:22px}.meta{display:grid;grid-template-columns:1fr 1fr;gap:10px;margin:16px 0}.line{margin:12px 0}table{width:100%;border-collapse:collapse;margin:18px 0}td,th{border:1px solid #cbd5e1;text-align:left;padding:10px}.sign{display:flex;justify-content:space-between;margin-top:95px;gap:50px}.sig{text-align:center;flex:1}.foot{position:fixed;bottom:0;color:#64748b;font-size:11px}@media print{button{display:none}}</style></head><body>'+
 '<div class="hdr"><div class="sub">Nine Distribution / After Nine · 9D IT Asset Pro</div><h1>'+(isDisposed?'ใบตัดจำหน่ายทรัพย์สิน':'ใบปลดระวางทรัพย์สิน')+'</h1><div>เลขที่เอกสาร: <b>'+esc(doc)+'</b></div></div>'+
 '<div class="meta"><div>วันที่ทำรายการ: <b>'+esc(date||'-')+'</b></div><div>บริษัท: <b>'+esc(a.company||'-')+'</b></div></div>'+
 '<table><thead><tr><th>Asset ID</th><th>ประเภท / ยี่ห้อ / รุ่น</th><th>Serial Number</th><th>มูลค่าทรัพย์สิน (บาท)</th></tr></thead><tbody><tr>'+
 '<td>'+esc(a.id)+'</td><td>'+esc(a.assetType||a.category)+' · '+esc(a.brand)+' '+esc(a.model)+'</td><td>'+esc(a.serial||'-')+'</td>'+
 '<td>'+(hasVal(a)?money(a.assetValue):'ยังไม่ระบุ')+'</td></tr></tbody></table>'+
 '<div class="line"><b>สถานะก่อนปลดระวาง:</b> '+esc(f.RetirementOriginalStatus||'ไม่ระบุ')+'</div>'+
 '<div class="line"><b>เหตุผล:</b> '+esc(reason||'-')+'</div>'+
 (isDisposed?'<div class="line"><b>วิธีตัดจำหน่าย:</b> '+esc(f.DisposalMethod||'-')+'</div><div class="line"><b>มูลค่าที่จำหน่ายได้:</b> ฿'+(f.DisposalValue===null||f.DisposalValue===undefined||f.DisposalValue===''?'ยังไม่ระบุ':money(f.DisposalValue))+'</div>':'')+
 '<div class="line"><b>ผู้ดำเนินการ:</b> '+esc(f.LifecycleOperator||'-')+'</div>'+
 '<div class="sign"><div class="sig">........................................<br>ผู้ดำเนินการ / วันที่</div><div class="sig">........................................<br>ผู้อนุมัติ / วันที่</div></div>'+
 '<div class="foot">เอกสารออกโดยระบบ 9D IT Asset Pro · ข้อมูลอ้างอิงจาก SharePoint Master Inventory</div>'+
 '</body></html>';
 const w=window.open('','_blank');if(!w)return showToast('กรุณาอนุญาต Pop-ups เพื่อเปิดเอกสาร','error');
 w.document.open();w.document.write(html);w.document.close();w.focus();w.addEventListener('load',()=>w.print(),{once:true});
}

const LEGACY_RETIRE_IMPORT=[
 {id:'IT-N1911-10',serial:'5HJK902',model:'Inspiron 13 5000',brand:'Dell',type:'Notebook'},
 {id:'IT-N1911-09',serial:'5FLH902',model:'Inspiron 13 5000',brand:'Dell',type:'Notebook'},
 {id:'IT-N1911-14',serial:'5JJK902',model:'Inspiron 13 5370',brand:'Dell',type:'Notebook'},
 {id:'9D-IT-N2001-01',serial:'F25QPT2',model:'Inspiron 14 5490',brand:'Dell',type:'Notebook'},
 {id:'IT-N2103-01',serial:'9Q0JX93',model:'Latitude 3410',brand:'Dell',type:'Notebook'}
];
function refreshBatchRows(){
 const root=$('nine-life-batch-rows');if(!root)return;
 const known=new Map(assets.map(a=>[String(a.id).toLowerCase(),a]));
 root.innerHTML=LEGACY_RETIRE_IMPORT.map((r,i)=>{
  const found=known.get(r.id.toLowerCase()),same=found&&String(found.serial||'').trim().toLowerCase()===r.serial.toLowerCase();
  return '<tr class="border-t"><td class="p-2 text-center"><input type="checkbox" data-retire-import="'+i+'" '+(found?'disabled':'checked')+' aria-label="เลือก '+esc(r.id)+'"></td>'+
   '<td class="p-2 font-mono text-xs">'+esc(r.id)+'</td>'+
   '<td class="p-2">'+esc(r.model)+'</td><td class="p-2 font-mono text-xs">'+esc(r.serial)+'</td>'+
   '<td class="p-2">'+(found?(same?'<span class="text-emerald-700">มีใน Master แล้ว · '+esc(found._sp?.rawStatus||found.status)+'</span>':'<span class="text-rose-700">Asset ID ซ้ำ แต่ Serial ไม่ตรง</span>'):'<span class="text-blue-700">รอนำเข้า</span>')+'</td></tr>';
 }).join('');
}
async function getMasterRows(){
 let url=BASE+'/items?$top=100&$expand=fields',out=[];
 while(url){const data=await req(url);out.push(...(data.value||[]));url=data['@odata.nextLink']}
 return out;
}
async function importLegacyRetired(){
 if(busy||!admin())return showToast('เฉพาะ Super Admin เท่านั้น','error');
 const checked=[...document.querySelectorAll('[data-retire-import]:checked')].map(el=>LEGACY_RETIRE_IMPORT[Number(el.dataset.retireImport)]).filter(Boolean);
 if(!checked.length)return showToast('ไม่มีรายการใหม่ที่เลือกนำเข้า','error');
 const company=$('nine-life-batch-company')?.value;
 if(!['Nine distribution co.,ltd','After Nine Co.,ltd'].includes(company))return showToast('กรุณาเลือกบริษัทเจ้าของทรัพย์สิน','error');
 const d=new Date(),date=[d.getFullYear(),String(d.getMonth()+1).padStart(2,'0'),String(d.getDate()).padStart(2,'0')].join('-');
 if(!confirm('สร้างทะเบียน '+checked.length+' รายการใน SharePoint Master Inventory และกำหนดสถานะ Retired ทันทีหรือไม่?\n\nบริษัท: '+company+'\nวันที่ปลดระวาง: '+date+'\nมูลค่า: ยังไม่ระบุ (ไม่มีข้อมูลต้นทุน)\nสถานะก่อนปลดระวาง: Not available\n\nรายการเดิมจะไม่ถูกเขียนทับ และจะหยุดรายการที่พบ Asset ID หรือ Serial Number ซ้ำ'))return;
 busy=true;const btn=$('nine-life-import-run');if(btn){btn.disabled=true;btn.textContent='กำลังตรวจสอบและนำเข้า...'}
 const status=$('nine-life-import-status');let created=0,errors=[];
 try{
  // Verify the complete live list, not just the browser's potentially stale cache.
  const rows=await getMasterRows(),existingIds=new Set(),serials=new Set();
  for(const row of rows){
   const ff=row.fields||{},id=String(ff.AssetID||ff.Title||'').trim().toLowerCase(),
    sn=String(ff.Assetorserialnumber||'').trim().toLowerCase();
   if(id)existingIds.add(id);if(sn)serials.add(sn);
  }
  const blocked=checked.filter(r=>existingIds.has(r.id.toLowerCase())||serials.has(r.serial.toLowerCase()));
  if(blocked.length)throw Error('ตรวจพบรายการซ้ำใน Master: '+blocked.map(r=>r.id).join(', ')+' — ไม่มีการสร้างรายการใด');
  await ensureColumns();
  for(const row of checked){
   try{
    const fields={
     Title:row.id,AssetID:row.id,HostName:row.id,Vendor:row.brand,Model:row.model,
     Assetorserialnumber:row.serial,ItemType:row.type,Company:company,
     Status:'Retired',UserName0:'',RetirementOriginalStatus:'Not available',
     RetirementDate:date,RetirementReason:'นำเข้ารายการอุปกรณ์เดิมสถานะ Not available เพื่อปลดระวาง',
     RetirementDocNo:docNumber('retire',row.id,date),LifecycleOperator:currentUser.email
    };
    // Does not invent AssetValue, purchase date or warranty.
    await req(BASE+'/items','POST',{fields},'Sites.ReadWrite.All');
    created++;existingIds.add(row.id.toLowerCase());serials.add(row.serial.toLowerCase());
    if(status)status.textContent='นำเข้าแล้ว '+created+'/'+checked.length;
   }catch(e){errors.push(row.id+': '+e.message)}
  }
  if(created)await window.nineRefreshDashboard?.();
  view='retired';renderColumns();refreshBatchRows();
  if(errors.length){if(status)status.textContent='เพิ่ม '+created+' รายการ ไม่สำเร็จ '+errors.length+': '+errors.join(' | ');showToast('นำเข้าได้ '+created+' รายการ มีข้อผิดพลาด '+errors.length+' รายการ','error')}
  else{if(status)status.textContent='นำเข้าสำเร็จ '+created+' รายการ ตรวจสอบในคลังปลดระวางได้แล้ว';showToast('นำเข้าและปลดระวาง '+created+' รายการสำเร็จ','success')}
 }catch(e){if(status)status.textContent='ไม่สามารถนำเข้า: '+e.message;showToast('นำเข้าไม่สำเร็จ: '+e.message,'error')}
 finally{busy=false;if(btn){btn.disabled=false;btn.textContent='ยืนยันนำเข้า 5 รายการเข้าสู่คลังปลดระวาง'}}
}

function mount(){
 if($('tab-lifecycle'))return;
 const inventoryBtn=document.querySelector('#sidebar button[data-tab="inventory"]');
 if(!inventoryBtn)return;
 const nav=document.createElement('button');nav.id='nav-lifecycle';nav.dataset.tab='lifecycle';
 nav.className='nav-btn w-full flex items-center gap-3 px-4 py-3 rounded-xl text-sm font-medium transition-all hover:bg-slate-800 hover:text-white';
 nav.innerHTML='<i data-lucide="archive" class="w-5 h-5"></i><span>ปลดระวาง / ตัดจำหน่าย</span>';nav.onclick=()=>switchTab('lifecycle');
 inventoryBtn.after(nav);
 const sec=document.createElement('section');sec.id='tab-lifecycle';sec.className='tab-content hidden space-y-5';
 sec.innerHTML='<div><h2 class="text-2xl font-bold">คลังทรัพย์สินปลดระวางและตัดจำหน่าย</h2><p class="text-sm text-slate-500 mt-1">แยกจากคลังที่ใช้งาน · คง Asset ID และข้อมูลประวัติใน SharePoint โดยไม่ลบรายการจริง</p></div>'+
 '<div id="nine-life-stats" class="grid grid-cols-1 md:grid-cols-3 gap-3"></div>'+
 '<div class="bg-white border rounded-xl p-4 space-y-3" id="nine-life-retire-panel"><div class="font-semibold">จัดการทรัพย์สินในคลังปลดระวาง (Retired)</div>'+
 '<p class="text-xs text-slate-500">รายการด้านล่างนี้ดึงเฉพาะอุปกรณ์ที่มีสถานะ Retired ใน SharePoint Master Inventory</p>'+
 '<div class="flex flex-wrap gap-2"><select id="nine-life-asset" class="flex-1 min-w-0 border rounded-lg px-3 py-2 text-sm" aria-label="เลือกทรัพย์สินปลดระวาง"></select>'+
 '<button id="nine-life-restore-selected" type="button" class="bg-emerald-600 disabled:opacity-50 text-white px-4 py-2 rounded-lg text-sm">คืนสถานะ</button>'+
 '<button id="nine-life-dispose-selected" type="button" class="bg-rose-700 disabled:opacity-50 text-white px-4 py-2 rounded-lg text-sm">ตัดจำหน่าย</button></div></div>'+
 '<details class="bg-white border rounded-xl p-4 space-y-3" id="nine-life-add-panel"><summary class="cursor-pointer font-semibold text-slate-800">นำอุปกรณ์จากคลังใช้งานเข้าคลังปลดระวาง</summary>'+
 '<p class="text-xs text-slate-500 my-3">สำหรับการปลดระวางครั้งแรก เลือกจากอุปกรณ์ที่ไม่มีผู้ถือครอง หากยังถูกเบิกอยู่ต้อง Check-In ก่อน ส่วน Lost / Not available ใช้กลุ่มรอตรวจสอบสถานะเดิม</p>'+
 '<div class="flex flex-wrap gap-2"><select id="nine-life-new-asset" class="flex-1 min-w-0 border rounded-lg px-3 py-2 text-sm" aria-label="เลือกอุปกรณ์จากคลังใช้งาน"></select>'+
 '<button id="nine-life-open" type="button" class="bg-blue-600 text-white px-4 py-2 rounded-lg text-sm">ปลดระวางอุปกรณ์</button></div></details>'+
 '<details id="nine-life-batch" class="rounded-xl border bg-white p-4"><summary class="cursor-pointer font-semibold">นำเข้าทรัพย์สินเดิม 5 รายการ (Dell Notebook · Not available)</summary>'+
 '<p class="text-xs text-slate-600 mt-3">ทั้ง 5 Asset ID ยังไม่มีอยู่ใน Master Inventory ระบบจะตรวจสอบข้อมูลซ้ำก่อนสร้าง และบันทึกสถานะ Retired โดยเก็บสถานะเดิม Not available มูลค่าจะยังไม่ระบุ</p>'+
 '<div class="overflow-x-auto mt-3"><table class="w-full min-w-[650px] text-sm"><thead class="bg-slate-50"><tr><th class="p-2">เลือก</th><th class="p-2 text-left">Asset ID</th><th class="p-2 text-left">Model</th><th class="p-2 text-left">Serial</th><th class="p-2 text-left">สถานะการนำเข้า</th></tr></thead><tbody id="nine-life-batch-rows"></tbody></table></div>'+
 '<div class="flex flex-wrap gap-2 items-center mt-3"><label class="text-sm">บริษัทเจ้าของทรัพย์สิน <select id="nine-life-batch-company" class="block p-2 border rounded-lg mt-1"><option value="Nine distribution co.,ltd">Nine Distribution (9D)</option><option value="After Nine Co.,ltd">After Nine (A9)</option></select></label>'+
 '<button type="button" id="nine-life-import-run" class="rounded-lg bg-blue-600 text-white px-4 py-2 text-sm">ยืนยันนำเข้า 5 รายการเข้าสู่คลังปลดระวาง</button></div>'+
 '<p id="nine-life-import-status" class="text-xs text-slate-600 mt-2" role="status"></p></details>'+
 '<div class="bg-white border rounded-xl overflow-hidden"><div class="p-4 border-b flex justify-between items-center"><b id="nine-life-list-title">คลังปลดระวาง</b><span class="text-xs text-slate-500">กดพิมพ์เอกสารเพื่อ Save as PDF ได้</span></div>'+
 '<div class="overflow-x-auto"><table class="w-full min-w-[800px] text-sm"><thead class="bg-slate-50"><tr>'+
 '<th class="p-3 text-left">Asset ID</th><th class="p-3 text-left">อุปกรณ์</th><th class="p-3 text-left">สถานะ</th><th class="p-3 text-left">มูลค่าเดิม</th><th class="p-3 text-left">วันที่ / เหตุผล</th><th class="p-3 text-left">จัดการ</th>'+
 '</tr></thead><tbody id="nine-life-rows"></tbody></table></div></div>'+
 '<div id="nine-life-modal" class="fixed inset-0 z-[90] bg-slate-950/60 hidden overflow-y-auto p-3"><div class="bg-white rounded-xl shadow-xl max-w-lg mx-auto my-10 p-5 space-y-4">'+
 '<div class="flex items-center justify-between"><h3 id="nine-life-modal-title" class="font-bold text-lg"></h3><button type="button" id="nine-life-close" class="text-slate-500 text-xl" aria-label="ปิด">×</button></div>'+
 '<div id="nine-life-modal-asset" class="font-semibold"></div><div>มูลค่าที่บันทึกไว้: <b id="nine-life-asset-value"></b></div>'+
 '<label class="block text-sm">วันที่ดำเนินการ <input type="date" id="nine-life-date" class="mt-1 block w-full border rounded-lg p-2"></label>'+
 '<label class="block text-sm">เหตุผล * <textarea id="nine-life-reason" rows="3" maxlength="250" class="mt-1 block w-full border rounded-lg p-2" placeholder="ระบุสาเหตุการปลดระวางหรือตัดจำหน่าย"></textarea></label>'+
 '<div id="nine-life-dispose-fields" class="hidden space-y-3"><label class="block text-sm">วิธีตัดจำหน่าย <select id="nine-life-method" class="block w-full border rounded-lg p-2 mt-1"><option>ขาย</option><option>บริจาค</option><option>ทำลาย</option><option>อื่น ๆ</option></select></label>'+
 '<label class="block text-sm">มูลค่าที่จำหน่ายได้ (บาท) <input type="number" id="nine-life-proceeds" min="0" step="0.01" class="block w-full border rounded-lg p-2 mt-1" placeholder="0.00"></label></div>'+
 '<div id="nine-life-restore-fields" class="hidden"><label class="block text-sm">คืนสถานะเป็น <select id="nine-life-restoration-status" class="block w-full mt-1 border rounded-lg p-2"><option value="Stock">พร้อมใช้งาน (Stock)</option><option value="Repair">ส่งซ่อม (Repair)</option></select></label><p class="text-xs text-slate-500 mt-2">เก็บประวัติปลดระวางเดิม และไม่อนุญาตคืนสถานะรายการตัดจำหน่าย</p></div>'+
 '<p class="text-xs text-amber-700 bg-amber-50 p-3 rounded-lg">ระบบจะเก็บข้อมูลใน Master List แต่แยกอุปกรณ์ออกจากคลังใช้งาน รายการจะไม่ถูกลบจริง</p>'+
 '<div class="flex justify-end gap-2"><button id="nine-life-cancel" class="border rounded-lg px-4 py-2">ยกเลิก</button><button id="nine-life-confirm" class="bg-rose-700 text-white rounded-lg px-4 py-2">ยืนยันและออกเอกสาร</button></div></div></div>';
 document.querySelector('#app-shell main')?.append(sec);
 $('nine-life-open').onclick=()=>{const id=$('nine-life-new-asset').value;if(id)showModal('retire',id);else showToast('กรุณาเลือกทรัพย์สินจากคลังใช้งาน','error')};
 $('nine-life-asset').onchange=()=>{const id=$('nine-life-asset').value;
  $('nine-life-restore-selected').disabled=!id||!admin();
  $('nine-life-dispose-selected').disabled=!id||!admin();
 };
 $('nine-life-restore-selected').onclick=()=>{const id=$('nine-life-asset').value;if(id)showModal('restore',id)};
 $('nine-life-dispose-selected').onclick=()=>{const id=$('nine-life-asset').value;if(id)showModal('dispose',id)};
 $('nine-life-import-run').onclick=importLegacyRetired;
 refreshBatchRows();
 $('nine-life-close').onclick=closeModal;$('nine-life-cancel').onclick=closeModal;$('nine-life-confirm').onclick=commit;
 window.lucide?.createIcons();
 renderColumns();
}
const oldRender=renderAll;
renderAll=function(){oldRender();if(!$('#tab-lifecycle'))mount();renderColumns()};
window.nineLifecycle={mount,draw:renderColumns,printReport};
document.addEventListener('DOMContentLoaded',mount);
})();