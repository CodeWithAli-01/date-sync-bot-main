'use strict';
const KEY='wa_group_xlsx_v11',JOB='wa_group_xlsx_job_v11';const $=s=>document.getElementById(s);
let groups=[],selected=new Set(),profiles={},photoReview=null,migrated=false,initialized=false;
// The anchor is the last checkbox clicked without Shift; it is never a selection reset.
let rangeAnchorId=null;
const now=new Date();const fmt=d=>`${d.getFullYear()}-${String(d.getMonth()+1).padStart(2,'0')}-${String(d.getDate()).padStart(2,'0')}`;
function status(msg,error=false){$('status').textContent=msg;$('status').classList.toggle('error',error);$('connection').textContent=error?'Needs attention':'WhatsApp connected'}
async function tab(){
 const list=await chrome.tabs.query({url:'https://web.whatsapp.com/*'});
 return list.find(t=>t.active)||list[0]||null;
}
const connections=new Map();
async function connect(tabId){
 const target={tabId,frameIds:[0]};
 const ping=()=>chrome.tabs.sendMessage(tabId,{type:'PING'},{frameId:0});
 try{await ping()}
 catch(error){
  if(!/Receiving end does not exist/i.test(error.message))throw error;
  for(const script of chrome.runtime.getManifest().content_scripts){
   await chrome.scripting.executeScript({target,files:script.js,world:script.world||'ISOLATED'});
  }
  await ping();
 }
}
async function call(message){
 const t=await tab();
 if(!t)throw Error('WhatsApp Web is not open. Open WhatsApp and sign in.');
 if(!connections.has(t.id)){
  connections.set(t.id,connect(t.id).finally(()=>connections.delete(t.id)));
 }
 try{await connections.get(t.id)}
 catch(error){throw Error('Could not connect to WhatsApp Web. Check that the extension has site access, then refresh WhatsApp Web and try again. '+error.message)}
 return chrome.tabs.sendMessage(t.id,message,{frameId:0});
}
async function save(){if(!initialized)return;const data={groups,selectedIds:[...selected],profiles,photoReview,from:$('from').value,to:$('to').value,types:{image:$('image').checked,location:$('location').checked,text:$('text').checked},migrated};
 await chrome.storage.local.set({[KEY]:data})}
function shown(){const q=$('search').value.trim().toLowerCase();return groups.filter(g=>g.name.toLowerCase().includes(q))}
function counter(){$('chosen').textContent=selected.size+' selected';$('counter').textContent=groups.length+' groups';const list=shown();$('all').checked=!!list.length&&list.every(g=>selected.has(g.id))}
function render(){
 const root=$('groups');root.replaceChildren();
 const visible=shown();
 if(!visible.length){
  const empty=document.createElement('div');empty.className='empty';
  empty.textContent=groups.length?'No groups match search.':'No groups loaded. Open WhatsApp Web, then Refresh.';
  root.append(empty);
 }
 for(const g of visible){
  const l=document.createElement('label');l.className='entry';
  const chk=document.createElement('input');chk.type='checkbox';chk.checked=selected.has(g.id);
  chk.setAttribute('aria-label','Select '+g.name);
  // Use click rather than change: MouseEvent.shiftKey is available on click.
  chk.addEventListener('click',async e=>{
   const targetChecked=chk.checked;
   const anchorIndex=visible.findIndex(x=>x.id===rangeAnchorId);
   const currentIndex=visible.findIndex(x=>x.id===g.id);
   if(e.shiftKey && anchorIndex!==-1 && currentIndex!==-1){
    const start=Math.min(anchorIndex,currentIndex),end=Math.max(anchorIndex,currentIndex);
    for(let i=start;i<=end;i++){
     if(targetChecked)selected.add(visible[i].id);
     else selected.delete(visible[i].id);
    }
    // Keep the original anchor so the user can extend/reduce the range.
    render();
   }else{
    if(targetChecked)selected.add(g.id);else selected.delete(g.id);
    rangeAnchorId=g.id;
    counter();
   }
   await save();
  });
  const n=document.createElement('span');n.title=g.name;n.textContent=g.name;
  l.append(chk,n);
  if(g.archived){const a=document.createElement('small');a.className='archive';a.textContent='Archived';l.append(a)}
  root.append(l);
 }
 counter();profileList();
}
function profileList(){const select=$('profile');const old=select.value;select.replaceChildren();for(const g of groups){const el=document.createElement('option');el.value=g.name;el.textContent=g.name;select.append(el)}if(groups.some(g=>g.name===old))select.value=old;showProfile()}
function showProfile(){const p=profiles[$('profile').value]||{};for(const id of ['formatted','display','phone','country'])$(id).value=p[id]||(id==='country'?'Pakistan':'')}
async function load(){const data=await chrome.storage.local.get([KEY,'waGroupExcelV10']);const v=data[KEY]||{},old=data.waGroupExcelV10||{};
 groups=v.groups||[];selected=new Set(v.selectedIds||[]);profiles=v.profiles||{};photoReview=v.photoReview||null;if(photoReview){try{WAReview.validate(photoReview)}catch{photoReview=null}};reviewStatus();migrated=!!v.migrated;
 if(!migrated&&old.names?.length&&groups.length){for(const g of groups)if(old.names.includes(g.name))selected.add(g.id);migrated=true}
 $('from').value=v.from||old.from||fmt(new Date(now.getFullYear(),now.getMonth(),1));
 $('to').value=v.to||old.to||fmt(now);
 for(const id of ['image','location','text'])$(id).checked=(v.types?.[id]??old.types?.[id]??true);
 initialized=true;render();if(groups.length)status(groups.length+' groups saved. Checking WhatsApp connection…');await save();
}
async function sync(){try{const data=await call({type:'SYNC_GROUPS'});if(data.error)throw Error(data.error);
 const state=(await chrome.storage.local.get(KEY))[KEY]||{};
 groups=state.groups||[];
 selected=new Set(state.selectedIds||[]);profiles=state.profiles||{};
 if(!migrated){const old=(await chrome.storage.local.get('waGroupExcelV10')).waGroupExcelV10||{};for(const g of groups)if(old.names?.includes(g.name))selected.add(g.id);migrated=true}
 render();await save();if(!data.live){
     status(`WhatsApp connection OK; ${data.totalChats} chat records loaded but 0 group IDs found. ${groups.length} saved groups. Do not use an empty export.`,true);
   }else status(`${data.live} groups discovered (${data.totalChats} chat records). ${selected.size} selected.`);
 }catch(e){status(e.message,true)}}
$('refresh').onclick=sync;
$('syncdiagnostic').onclick=async()=>{
 const button=$('syncdiagnostic'),feedback=$('syncdiagnosticstatus');button.disabled=true;
 feedback.textContent='Collecting sync diagnostic...';
 try{
   const result=await chrome.runtime.sendMessage({type:'DOWNLOAD_GROUP_DIAGNOSTIC'});
   if(result?.error)throw Error(result.error);
   if(!result?.ok||!Number.isInteger(result.id))throw Error('Diagnostic download did not start. Reload extension and retry.');
   feedback.textContent='Download started: WA-group-sync-diagnostic.json. Check Chrome Downloads (Ctrl+J).';
   status(feedback.textContent);
 }catch(e){feedback.textContent=e.message;status(e.message,true)}finally{button.disabled=false}
};
$('search').oninput=render;
$('all').onchange=async()=>{for(const g of shown())$('all').checked?selected.add(g.id):selected.delete(g.id);render();await save()};
for(const id of ['from','to','image','location','text'])$(id).onchange=save;
$('profile').onchange=showProfile;
$('saveprofile').onclick=async()=>{const g=$('profile').value;if(!g)return;profiles[g]={};for(const id of ['formatted','display','phone','country'])profiles[g][id]=$(id).value.trim();await save();status('Employee details saved for '+g)};
$('export').onclick=async()=>{if(!selected.size)return status('Please select at least one group.',true);
 const from=$('from').value,to=$('to').value;if(!from||!to||from>to)return status('Please choose a valid date range.',true);
 const types={image:$('image').checked,location:$('location').checked,text:$('text').checked};if(!Object.values(types).some(Boolean))return status('Select at least one message type.',true);
 if(photoReview&&(selected.size!==1||!selected.has(photoReview.groupId)||from!==photoReview.selectedDate||to!==photoReview.selectedDate||!types.image))return status('Reviewed download requires its exact group, date and Image messages selected.',true);
 await save();$('export').disabled=true;try{const r=await call({type:'START_JOB',ids:[...selected],groups,from,to,types,review:photoReview,rawArchive:$('rawarchive').checked});if(r?.error)throw Error(r.error);status('Download started. Keep WhatsApp Web open. You can switch to other Chrome tabs.');await job()}catch(e){status(e.message,true)}finally{$('export').disabled=false}
};
$('stop').onclick=async()=>{try{await call({type:'STOP_JOB'});status('Stop requested after the current group.')}catch(e){status(e.message,true)}};
$('wa').onclick=async()=>{const t=await tab();if(t){await chrome.tabs.update(t.id,{active:true});await chrome.windows.update(t.windowId,{focused:true})}else await chrome.tabs.create({url:'https://web.whatsapp.com/'})};
async function job(){const j=(await chrome.storage.local.get(JOB))[JOB];if(!j){$('job').textContent='';return}
 $('job').textContent=`${j.status||''}: ${j.done||0}/${j.total||0}${j.current?' | '+j.current:''}\n${(j.logs||[]).slice(-2).join('\n')}${j.error?'\n'+j.error:''}`;
}
chrome.storage.onChanged.addListener((changes,area)=>{if(area!=='local')return;
 if(changes[JOB])job();if(changes[KEY]?.newValue?.groups){const next=changes[KEY].newValue.groups;if(JSON.stringify(next)!==JSON.stringify(groups)){groups=next;const ids=new Set(next.map(g=>g.id));selected=new Set([...selected].filter(id=>ids.has(id)));profiles=changes[KEY].newValue.profiles||{};render()}}
});
(async()=>{try{await load();await job();await sync()}catch(e){status('Initialization failed: '+e.message,true);console.error(e)}})();

function reviewStatus(){ $('reviewstatus').textContent=photoReview ? 'Reviewed: '+photoReview.observedImages+' photos, '+photoReview.selectedDate+'. Exact group/date required.' : 'Automatic photo export: HD replacement uploads excluded; ordinary images and albums retained.'; }
$('reviewfile').onchange=async event=>{try{
 const file=event.target.files?.[0];if(!file)return;if(file.size>4000000)throw Error('Observation file must be below 4 MB.');
 const next=JSON.parse(await file.text());WAReview.validate(next);
 photoReview=next;selected=new Set([next.groupId]);$('from').value=next.selectedDate;$('to').value=next.selectedDate;$('image').checked=true;
 render();reviewStatus();await save();status('Photo review imported. Download will use '+next.observedImages+' observed photo IDs.');
}catch(e){status(e.message,true)}finally{event.target.value=''}};
$('clearreview').onclick=async()=>{photoReview=null;reviewStatus();await save();status('Review cleared. Automatic photo counting enabled.');};
