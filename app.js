import {buildExcel,saveExcel} from './excel-export.js?v=3';
import * as store from './backend.js?v=1';

'use strict';
const $=id=>document.getElementById(id),KEY='nubip-personal-documents-v1';
const fields=[['appendix12','Додаток 12'],['appendix15','Додаток 15'],['appendix18','Додаток 18'],['dissertation','Дисертація'],['application','Заява'],['council','Вчена рада'],['payment','Оплата'],['reviews','Рецензії'],['feedback','Відгуки'],['defense','Захист'],['decision','Рішення'],['diploma','Диплом'],['supplement','Додаток до диплома']];
const extraFields=new Set(["reviews","feedback","decision"]);
const baseOptions=[["pending","Не виконано"],["done","Виконано"]];
const paymentOptions=[...baseOptions,["notRequired","Оплата не передбачена"]];
const options=key=>key==='payment'?paymentOptions:baseOptions;
const initial=JSON.parse($('initial-data').textContent);let records=initial,lastSaved=null,editing=null,draftRestore=null,revision=0,ready=false,saving=false,ownerUid=null,loading=0,listMode='active';
const esc=s=>String(s??'').replace(/[&<>"']/g,c=>({'&':'&amp;','<':'&lt;','>':'&gt;','"':'&quot;',"'":'&#39;'}[c]));
const normalize=s=>String(s??'').normalize('NFC').toLocaleLowerCase('uk').replace(/[’ʼ']/g,'').trim();
const date=s=>new Date(s).toLocaleString('uk-UA');
function message(text,error=false){$('message').textContent=text;$('message').classList.toggle('error',error);$('message').hidden=false;}
function validate(value){if(!value||value.format!=='nubip-personal-documents'||value.version!==1||!Array.isArray(value.records)||value.records.length>20000)throw Error('Це не резервна копія цього застосунку.');const ids=new Set();return value.records.map(r=>{if(typeof r.id!=='string'||!r.id||ids.has(r.id)||typeof r.name!=='string'||!r.name.trim()||r.name.length>200)throw Error('У файлі є некоректні або повторні записи.');ids.add(r.id);for(const k of ['program','councilNumber','notes'])if(typeof r[k]!=='string'||r[k].length>(k==='notes'?5000:250))throw Error('Некоректний текст у резервній копії.');const statuses={};for(const [key]of fields){const value=r.statuses?.[key] ?? (key==='defense'?'unknown':extraFields.has(key)?'pending':undefined);if(!["pending","done","unknown","processing","notRequired"].includes(value))throw Error('Некоректна відмітка документа.');statuses[key]=value==="notRequired"&&key==="payment"?value:value==="done"||value==="notRequired"?"done":"pending";}return {id:r.id,...(typeof r.trashedAt==="string"&&r.trashedAt?{trashedAt:r.trashedAt,trashReason:r.trashReason==="Відраховано до захисту"?r.trashReason:""}:{}),name:r.name.trim(),program:r.program,councilNumber:r.councilNumber,notes:r.notes,statuses,createdAt:typeof r.createdAt==='string'?r.createdAt:null,updatedAt:typeof r.updatedAt==='string'?r.updatedAt:null};});}
const payload=items=>({format:'nubip-personal-documents',version:1,savedAt:new Date().toISOString(),records:items});
async function loadRecords(){
 const ticket=++loading,uid=ownerUid;
 try{const data=await store.load();if(ticket!==loading||uid!==ownerUid)return;const loaded=validate({format:'nubip-personal-documents',version:1,records:data.records});records=loaded;revision=data.revision;lastSaved=data.updatedAt;ready=true;render();for(const id of ['add','backup','restore','export-excel'])$(id).disabled=false;if(records.length){$('message').hidden=true;}else{message('Поки немає записів. Натисніть «Імпорт / відновлення» та оберіть особистий файл даних.');}}catch(e){if(uid===ownerUid)message(store.errorText(e),true);}
}
async function persist(next){if(!ready||!ownerUid)throw Error('Дочекайтеся завантаження даних.');if(saving)throw Error('Попереднє збереження ще триває.');const uid=ownerUid;saving=true;try{const result=await store.save(next,revision);if(ownerUid!==uid)throw Error('Сеанс завершено.');records=next;revision=result.revision;lastSaved=result.updatedAt;render();}catch(e){throw Error(store.errorText(e));}finally{saving=false;}}
const councilCollator=new Intl.Collator('uk',{numeric:true,sensitivity:'base'});
function displayName(value){return String(value??'').trim().replace(/^\S+/u,surname=>surname.toLocaleUpperCase('uk'));}
function compareCouncil(a,b){const clean=r=>String(r.councilNumber||'').replace(/^РСВР\s*/iu,'').trim(),left=clean(a),right=clean(b);return (!left)-(!right)||councilCollator.compare(right,left)||a.name.localeCompare(b.name,'uk');}
const completed=(record,key)=>record.statuses[key]==='done'||(key==='payment'&&record.statuses[key]==='notRequired');
const archived=record=>fields.every(([key])=>completed(record,key));
const recordSection=record=>record.trashedAt?"trash":!String(record.councilNumber||'').trim()?'future':archived(record)?'archive':'active';
const sectionLabels={future:'Майбутні',active:'Активні',archive:'Архів',trash:'Кошик'};
function checklist(record){return '<span class="document-checklist" role="list">'+fields.filter(([key])=>key!=='payment'||record.statuses.payment!=='notRequired').map(([key,label])=>{const done=completed(record,key),text=options(key).find(([value])=>value===record.statuses[key])?.[1]||'Не зазначено';return `<span class="checklist-item ${done?'complete':'incomplete'}" role="listitem" title="${esc(label+': '+text)}" aria-label="${esc(label+': '+text)}"><span class="check-mark" aria-hidden="true">${done?'✓':''}</span><span>${esc(label)}</span></span>`;}).join('')+'</span>';}
function render(){$('list-title').textContent=listMode==='trash'?'Кошик':listMode==='future'?'Майбутні здобувачі':listMode==='archive'?'Архів здобувачів':'Здобувачі';for(const button of document.querySelectorAll('[data-list-mode]')){const active=button.dataset.listMode===listMode;button.classList.toggle('selected',active);button.setAttribute('aria-pressed',String(active));}const programs=[...new Set(records.map(r=>r.program).filter(Boolean))].sort((a,b)=>a.localeCompare(b,'uk')),selected=$('program').value;$('program').innerHTML='<option value="">Усі програми</option>'+programs.map(p=>`<option value="${esc(p)}">${esc(p)}</option>`).join('');$('program').value=selected;$('programs').innerHTML=programs.map(p=>`<option value="${esc(p)}">`).join('');const mark=$('filter').value,state=$('filter-state').value;$('filter-state').innerHTML='<option value="">'+(mark?'Усі стани':'Оберіть відмітку')+'</option>'+(mark?options(mark).map(([value,label])=>`<option value="${value}">${esc(label)}</option>`).join(''):'');$('filter-state').disabled=!mark;if(mark&&options(mark).some(([v])=>v===state))$('filter-state').value=state;
 const q=normalize($('query').value).split(/\s+/).filter(Boolean),f=$('filter').value;const shown=records.filter(r=>recordSection(r)===listMode&&q.every(w=>normalize(r.name+' '+r.councilNumber).includes(w))&&(!selected||r.program===selected)&&(!f||!$('filter-state').value||r.statuses[f]===$('filter-state').value)).sort(compareCouncil);$('found').textContent='Знайдено: '+shown.length;$('search-result-status').textContent='Знайдено: '+shown.length+' · '+sectionLabels[listMode];$('search-open').classList.toggle('filtered',!!($('query').value||$('program').value||$('filter-state').value));
 $('cards').innerHTML=shown.length?shown.map(r=>`<button class="card" data-id="${esc(r.id)}"><div class="meta"><span class="badge">${r.councilNumber?'РСВР '+esc(r.councilNumber):'Майбутній здобувач'}</span>${r.id===currentPilotId()&&!r.trashedAt?'<span class="checklist-test-badge">Тест чекліста</span>':'<span aria-hidden="true">↗</span>'}</div><h3>${esc(displayName(r.name))}</h3><div class="program">${esc(r.program||'ОНП ще не зазначено')}</div>${r.trashReason?esc(r.trashReason):checklist(r)}</button>`).join(''):'<div class="empty">'+(listMode==='trash'?'У кошику немає карток за цими умовами.':listMode==='future'?'Поки немає майбутніх здобувачів за цими умовами. Нові записи без шифру ради відображатимуться тут.':listMode==='archive'?'В архіві немає записів за цими умовами. Здобувачі з шифром ради та всіма виконаними відмітками з’являтимуться тут автоматично.':'Записів не знайдено. Змініть пошук або додайте нового здобувача.')+'</div>';
}
let pilotRecordId;
function currentPilotId(){
 if(!pilotRecordId)pilotRecordId=records.filter(record=>recordSection(record)==='active').sort(compareCouncil)[0]?.id;
 return pilotRecordId;
}
function configureChecklistPilot(record){
 const form=$('record-form'),editor=$('editor'),statuses=$('statuses'),save=$('save-record'),trash=$('trash-action');
 const oldMenu=$('pilot-card-actions');
 if(oldMenu){save.before(trash);oldMenu.remove();}
 form.oninput=null;
 save.disabled=false;
 const pilot=Boolean(record&&record.id===currentPilotId()&&!record.trashedAt);
 editor.classList.toggle('checklist-pilot',pilot);
 if(!pilot)return;
 const controls=[...fields.map(([key])=>$('status-'+key)),...['name','councilNumber','record-program','notes'].map($)];
 const initial=controls.map(control=>control.value);
 const update=()=>{
  const remaining=fields.filter(([key])=>$('status-'+key).value==='pending').length;
  summary.textContent='Залишилося виконати: '+remaining+' із '+fields.length;
  save.disabled=controls.every((control,index)=>control.value===initial[index]);
 };
 const summary=document.createElement('p');summary.className='checklist-progress';summary.setAttribute('role','status');
 statuses.querySelector('h3').after(summary);
 for(const [key,title]of fields){
  const select=$('status-'+key),original=select.closest('label');
  original.hidden=true;
  if(key==='payment'){
   const group=document.createElement('fieldset');group.className='checklist-payment';
   const legend=document.createElement('legend');legend.textContent=title;group.append(legend);
   for(const [value,label]of options(key)){
    const option=document.createElement('label'),radio=document.createElement('input');
    radio.type='radio';radio.name='pilot-payment';radio.value=value;radio.checked=select.value===value;
    radio.addEventListener('change',()=>{if(radio.checked){select.value=value;update();}});
    const caption=document.createElement('span');caption.textContent=value==='notRequired'?'Не передбачено':label;
    option.append(radio,caption);group.append(option);
   }
   statuses.append(group);
  }else{
   const row=document.createElement('label');row.className='checklist-line';
   const checkbox=document.createElement('input');checkbox.type='checkbox';checkbox.checked=select.value==='done';
   const caption=document.createElement('span');caption.textContent=title;
   checkbox.addEventListener('change',()=>{select.value=checkbox.checked?'done':'pending';update();});
   row.append(checkbox,caption);original.after(row);
  }
 }
 const menu=document.createElement('details');menu.id='pilot-card-actions';
 const actionTitle=document.createElement('summary');actionTitle.textContent='Дії з карткою';
 menu.append(actionTitle,trash);$('edited').before(menu);
 form.oninput=update;
 update();
}
function openEditor(id=null){editing=id;const r=records.find(r=>r.id===id);$('record-form').reset();configureTrashEditor(r);$('form-error').hidden=true;$('editor-title').textContent=r?'Картка здобувача':'Новий здобувач';$('new-note').hidden=!!r;for(const key of ['name','councilNumber','notes'])$(key).value=key==='name'?displayName(r?.name):r?.[key]||'';$('record-program').value=r?.program||'';$('statuses').innerHTML='<h3>Документи та відмітки</h3>'+fields.map(([key,label])=>`<label>${label}<select id="status-${key}">${options(key).map(([v,text])=>`<option value="${v}">${text}</option>`).join('')}</select></label>`).join('');for(const [key]of fields)$('status-'+key).value=r?.statuses[key]||'pending';configureChecklistPilot(r);$('edited').textContent=r?.updatedAt?'Остання зміна: '+date(r.updatedAt):'';$('close').autofocus=true;$('editor').showModal();$('close').focus({preventScroll:true});$('editor').scrollTop=0;$('editor').scrollLeft=0;}
const phoneToolbar=window.matchMedia('(max-width: 640px)');
const registryNav=document.querySelector('.registry-toolbar .record-sections');
const registryActions=document.querySelector('.registry-toolbar .toolbar-menu');
const trashTab=registryNav.querySelector('[data-list-mode="trash"]');
const addCandidate=$('add'),logoutButton=$('logout');
const more=document.createElement('details');
more.className='registry-more';
const moreToggle=document.createElement('summary');
moreToggle.innerHTML='<span class="mobile-nav-icon" aria-hidden="true">⋯</span>Ще';
const moreMenu=document.createElement('div');
moreMenu.className='registry-more-menu';
more.append(moreToggle,moreMenu);
const placements=[[trashTab,moreMenu],[registryActions,moreMenu],[logoutButton,moreMenu],[addCandidate,document.querySelector('.list-heading')]].map(([node,target])=>{
 const origin=document.createComment('Основна панель');
 node.before(origin);
 return {node,target,origin};
});
for(const [selector,icon] of [['[data-list-mode="future"]','▦'],['[data-list-mode="active"]','▤'],['[data-list-mode="archive"]','▣']]){
 const mark=document.createElement('span');
 mark.className='mobile-nav-icon';mark.setAttribute('aria-hidden','true');mark.textContent=icon;
 registryNav.querySelector(selector).prepend(mark);
}
function arrangeRegistryToolbar(){
 more.open=false;
 registryActions.open=false;
 if(phoneToolbar.matches){
  registryNav.append(more);
  for(const {node,target} of placements)target.append(node);
 }else{
  for(const {node,origin} of placements)origin.after(node);
  more.remove();
 }
}
trashTab.addEventListener('click',()=>{more.open=false;});
phoneToolbar.addEventListener('change',arrangeRegistryToolbar);
arrangeRegistryToolbar();
document.querySelectorAll('[data-list-mode]').forEach(button=>button.onclick=()=>{listMode=button.dataset.listMode;render();});
$('cards').onclick=e=>{const card=e.target.closest('[data-id]');if(card)openEditor(card.dataset.id);};$('add').onclick=()=>openEditor();$('close').onclick=$('cancel').onclick=()=>$('editor').close();
$('record-form').onsubmit=async e=>{e.preventDefault();if(records.some(r=>r.id===editing&&r.trashedAt))return;const name=$('name').value.trim(),councilNumber=$('councilNumber').value.trim();if(!name){$('name').focus();return;}const duplicate=councilNumber&&records.some(r=>r.id!==editing&&normalize(r.councilNumber)===normalize(councilNumber));if(duplicate){$('form-error').hidden=false;$('form-error').textContent='Запис із таким номером РСВР уже існує. Перевірте номер.';return;}const prev=records.find(r=>r.id===editing),now=new Date().toISOString(),record={id:editing||('person-'+(globalThis.crypto?.randomUUID?.()||Date.now()+'-'+Math.random().toString(36).slice(2))),name,program:$('record-program').value.trim(),councilNumber,notes:$('notes').value.trim(),statuses:Object.fromEntries(fields.map(([key])=>[key,$('status-'+key).value])),createdAt:prev?.createdAt||now,updatedAt:now};try{await persist(editing?records.map(r=>r.id===editing?record:r):[...records,record]);$('editor').close();if(!prev){listMode=recordSection(record);render();}message(recordSection(record)==='future'?'Картку збережено в розділі «Майбутні».':recordSection(record)==='archive'?'Усі відмітки виконано. Здобувач відображається в архіві.':prev&&recordSection(prev)!=='active'?'Картку збережено в розділі «Активні».':'Картку збережено.');}catch(err){$('form-error').hidden=false;$('form-error').textContent=err.message;}};
for(const id of ['query','program','filter-state'])$(id).addEventListener(id==='query'?'input':'change',render);$('filter').addEventListener('change',()=>{$('filter-state').value='';render();});
$('export-excel').onclick=async()=>{if(!ready||!ownerUid)return;const button=$('export-excel');button.disabled=true;try{const headers=['РСВР','Здобувач','Освітньо-наукова програма',...fields.map(([,label])=>label),'Нотатки'];const rows=records.filter(r=>!r.trashedAt).sort(compareCouncil).map(r=>[r.councilNumber,displayName(r.name),r.program,...fields.map(([key])=>options(key).find(([v])=>v===r.statuses[key])?.[1]||'Не зазначено'),r.notes]);const blob=buildExcel({headers,rows,updatedAt:lastSaved}),day=new Intl.DateTimeFormat('sv-SE',{timeZone:'Europe/Kyiv'}).format(new Date());await saveExcel(blob,'Документи_здобувачів_'+day+'.xlsx');message('Експорт Excel підготовлено: '+rows.length+' записів.');}catch(e){message(e.name==='AbortError'?'Збереження скасовано.':'Не вдалося зберегти Excel: '+e.message,e.name!=='AbortError');}finally{button.disabled=!ready;}};
$('backup').onclick=()=>{const blob=new Blob([JSON.stringify(payload(records),null,2)],{type:'application/json'}),url=URL.createObjectURL(blob),a=document.createElement('a');a.href=url;a.download='Документи_здобувачів_'+new Date().toISOString().slice(0,10)+'.json';a.click();setTimeout(()=>URL.revokeObjectURL(url),10000);message('Резервну копію підготовлено. Збережіть файл у приватній папці.');};
$('restore').onclick=()=>{$('restore-file').value='';$('restore-file').click();};$('restore-file').onchange=async()=>{const file=$('restore-file').files[0];if(!file)return;try{if(file.size>20000000)throw Error('Файл завеликий.');draftRestore=validate(JSON.parse(await file.text()));$('restore-description').textContent='У файлі '+draftRestore.length+' записів. '+(records.length?'Вони замінять поточні '+records.length+' записів. Перед імпортом збережіть резервну копію.':'Їх буде додано до вашого особистого сховища Firebase.');$('restore-dialog').showModal();}catch(e){draftRestore=null;message('Файл не відновлено: '+e.message,true);}};
$('restore-cancel').onclick=()=>{draftRestore=null;$('restore-dialog').close();};$('restore-confirm').onclick=async()=>{if(!draftRestore)return;try{await persist(draftRestore);draftRestore=null;$('restore-dialog').close();message('Дані імпортовано до особистого сховища.');}catch(e){$('restore-dialog').close();message(e.message,true);}};
$('filter').innerHTML='<option value="">Усі відмітки</option>'+fields.map(([key,label])=>`<option value="${key}">${esc(label)}</option>`).join('');
for(const id of ['add','backup','restore','export-excel'])$(id).disabled=true;
$('login').disabled=false;$('login-state').textContent='Доступ лише для boiarchuk.serhii@gmail.com';
$('login').onclick=async()=>{$('login').disabled=true;$('login-state').textContent='Вхід через Google…';try{await store.login();}catch(e){$('login-state').textContent=store.errorText(e);}finally{$('login').disabled=false;}};
$('logout').onclick=async()=>{try{await store.logout();}catch(e){message(store.errorText(e),true);}};
$('refresh').onclick=()=>{if(!saving&&!$('editor').open&&!$('restore-dialog').open&&!$('search-dialog').open)loadRecords();};
store.observe(user=>{loading++;ready=false;ownerUid=null;records=[];revision=0;lastSaved=null;draftRestore=null;editing=null;$('editor').close();$('restore-dialog').close();$('search-dialog').close();$('message').hidden=true;listMode='active';$('query').value='';$('program').value='';$('filter').value='';$('filter-state').value='';for(const id of ['add','backup','restore','export-excel'])$(id).disabled=true;const allowed=store.isOwner(user);$('workspace').hidden=!allowed;$('login-panel').hidden=allowed;render();if(allowed){ownerUid=user.uid;message('Завантаження особистих даних…');loadRecords();}else{$('login-state').textContent=user?'Цей акаунт не має доступу. Увійдіть як boiarchuk.serhii@gmail.com.':'Доступ лише для boiarchuk.serhii@gmail.com';}});
window.addEventListener('focus',()=>{if(ready&&ownerUid&&!saving&&!$('editor').open&&!$('restore-dialog').open)loadRecords();});

$('search-open').onclick=()=>{$('search-dialog').showModal();$('search-close').focus({preventScroll:true});};$('search-close').onclick=$('search-show').onclick=()=>$('search-dialog').close();$('search-reset').onclick=()=>{for(const id of ['query','program','filter','filter-state'])$(id).value='';render();};
render();









function configureTrashEditor(record){
  const trashed=!!record?.trashedAt;
  for(const id of ['name','councilNumber','record-program','notes']) $(id).readOnly=trashed;
  $('statuses').inert=trashed;
  $('save-record').hidden=trashed;
  $('trash-action').hidden=!record;
  $('trash-action').textContent=trashed?'Відновити картку':'Перемістити в кошик';
  $('trash-reason-row').hidden=!record||trashed;
  $('trash-info').hidden=!trashed;
  $('trash-info').textContent=trashed?'У кошику з '+date(record.trashedAt)+(record.trashReason?' · '+record.trashReason:''):'';
}

$('trash-action').onclick=async()=>{
  const record=records.find(r=>r.id===editing);
  if(!record||saving)return;
  const {trashedAt,trashReason,...restored}=record;
  const next=trashedAt?restored:{...record,trashedAt:new Date().toISOString(),trashReason:$('trash-reason').value};
  try{
    await persist(records.map(r=>r.id===record.id?next:r));
    $('editor').close();
    message(trashedAt?'Картку відновлено в розділі «'+sectionLabels[recordSection(next)]+'».':'Картку переміщено в кошик.');
  }catch(err){
    $('form-error').hidden=false;
    $('form-error').textContent=err.message;
  }
};
