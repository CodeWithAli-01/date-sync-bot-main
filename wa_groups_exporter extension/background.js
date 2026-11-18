'use strict';
importScripts('xlsx.js');
importScripts('review.js');
importScripts('verified-photos.js');
// Keep diagnostic collection/download alive when the toolbar popup closes.
chrome.runtime.onMessage.addListener((msg,sender,reply)=>{
 if(msg?.type!=='DOWNLOAD_GROUP_DIAGNOSTIC')return;
 (async()=>{
   const tabs=await chrome.tabs.query({url:'https://web.whatsapp.com/*'});
   const tab=tabs.find(t=>t.active)||tabs[0];
   if(!tab)throw Error('WhatsApp Web is not open. Open WhatsApp and sign in.');
   let result;
   try{result=await chrome.tabs.sendMessage(tab.id,{type:'GROUP_DIAGNOSTIC'})}
   catch(e){throw Error('WhatsApp is not connected. Reload extension and refresh WhatsApp Web. '+e.message)}
   if(result?.error)throw Error(result.error);
   if(!result?.report||!Array.isArray(result.report.records))throw Error('Sync diagnostic unavailable. Reload extension and refresh WhatsApp Web.');
   const bytes=new TextEncoder().encode(JSON.stringify(result.report,null,2));
   let binary='';for(let i=0;i<bytes.length;i+=8192)binary+=String.fromCharCode(...bytes.subarray(i,i+8192));
   const id=await chrome.downloads.download({url:'data:application/json;base64,'+btoa(binary),filename:'WA-group-sync-diagnostic.json',saveAs:false,conflictAction:'uniquify'});
   return {ok:true,id};
 })().then(reply).catch(e=>reply({error:e.message}));return true;
});
const KEY='wa_group_xlsx_v11';
const HEAD=['Country','Phone Number','Formatted Name','Display Name','Message Time','Message Type','Message Body','Message Id'];
const safe=s=>String(s||'Group').trim().replace(/^\[|\]$/g,'').replace(/[\\/:*?"<>|\x00-\x1f]/g,'_').slice(0,100);
function digits(v){return String(v||'').replace(/\D/g,'')}
function convert(row,profile){
 const loc=row.type==='location',img=row.type==='image';
 // Never overwrite all group participants with one employee's name/phone.
 // Apply a saved group profile ONLY if its phone matches a verified sender phone.
 const verifiedMatch=!!(profile.phone&&row.phone&&digits(profile.phone)===digits(row.phone));
 return [verifiedMatch?(profile.country||'Pakistan'):'Pakistan',row.phone||'',
    row.formatted||(verifiedMatch?profile.formatted:'')||'',
    row.display||(verifiedMatch?profile.display:'')||'',
    row.dateTime||'',loc?'location':'chat',loc?'[Unsupported message type: location]':img?'【IMAGE】':row.body||'',row.id||''];
}
chrome.runtime.onMessage.addListener((msg,sender,reply)=>{
 if(msg?.type!=='CREATE_XLSX')return;
 (async()=>{
   const state=(await chrome.storage.local.get(KEY))[KEY]||{};
   const profile=state.profiles?.[msg.name]||{};
   const savedReview=msg.review||state.photoReview;
   const knownReview=(globalThis.WAVerifiedPhotos||[]).find(r=>r.groupId===msg.groupId&&r.selectedDate===msg.from&&r.selectedDate===msg.to);
   const matchingSaved=savedReview&&savedReview.groupId===msg.groupId&&savedReview.selectedDate===msg.from&&savedReview.selectedDate===msg.to?savedReview:null;
   const native=msg.mediaProtocolVersion===1;
   const review=msg.review||matchingSaved||(!native?knownReview:null);
   if(msg.rawArchive!==true&&!review&&!native){
     const available=[...(globalThis.WAVerifiedPhotos||[]),...(savedReview?[savedReview]:[])].filter(r=>r.groupId===msg.groupId).map(r=>r.selectedDate);
     const dates=[...new Set(available)].sort();
     throw Error('Photo counts are not verified for selected range '+String(msg.from||'(missing)')+' to '+String(msg.to||'(missing)')+'. '+(dates.length?'Available verified date(s) for this group: '+dates.join(', ')+'. Set both From and To to one verified date.':'No verified dates found for this group ID.')+' No file created.');
   }
   const reviewed=msg.rawArchive===true||!review?null:WAReview.apply(msg.rows||[],review,{groupId:msg.groupId,from:msg.from,to:msg.to});
   const protocolFiltered=native&&msg.rawArchive!==true&&!reviewed;
   const input=msg.rows||[];
   if(protocolFiltered&&input.some(r=>r.type==='image'&&!['hd-image-child','sd-image-parent','album-image','unknown'].includes(r.mediaIdentity)))throw Error('Image protocol metadata missing or conflicting. Reload extension and refresh WhatsApp Web. No file created.');
   const selected=reviewed?reviewed.rows:protocolFiltered?input.filter(r=>r.type!=='image'||r.mediaIdentity!=='hd-image-child'):input;
   const hdChildrenExcluded=protocolFiltered?input.length-selected.length:undefined;
   const rows=selected.map(r=>convert(r,profile));
   if(!rows.length)throw Error('No rows, file was not created');
   // One workbook per selected group, with exact column names/order and worksheet name from the samples.
   const blob=ExcelWriter.generate([HEAD,...rows]);
   const buf=new Uint8Array(await blob.arrayBuffer());
   let binary=''; for(let i=0;i<buf.length;i+=8192)binary+=String.fromCharCode(...buf.subarray(i,i+8192));
   const url='data:application/vnd.openxmlformats-officedocument.spreadsheetml.sheet;base64,'+btoa(binary);
   const suffix=(msg.complete?'':' [INCOMPLETE]')+(reviewed?' [REVIEWED]':protocolFiltered?' [PHOTOS]':' [RAW-UNVERIFIED]');
   const downloadId=await chrome.downloads.download({url,filename:`WA Download Chat Export_[${safe(msg.name)}]${suffix}.xlsx`,saveAs:false,conflictAction:'uniquify'});
   return {ok:true,rows:rows.length,id:downloadId,reviewedImages:reviewed?.images,excludedImages:reviewed?.excluded,hdChildrenExcluded,photoImages:protocolFiltered?selected.filter(r=>r.type==='image').length:undefined};
 })().then(reply).catch(e=>reply({error:e.message}));return true;
});
