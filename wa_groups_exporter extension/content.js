(()=>{'use strict';
 if(globalThis.__waGroupXlsxV11)return;globalThis.__waGroupXlsxV11=true;
 const CH='WA_GROUP_XLSX_V11',KEY='wa_group_xlsx_v11',JOB='wa_group_xlsx_job_v11';
 const requests=new Map();let seq=0,activeJob=false,stopped=false;
 function page(action,args={},timeout=180000){return new Promise((resolve,reject)=>{
   const id='wa_'+Date.now()+'_'+(++seq);const timer=setTimeout(()=>{requests.delete(id);reject(Error('WhatsApp did not respond in time.'))},timeout);
   requests.set(id,{resolve,reject,timer});window.postMessage({channel:CH,kind:'request',id,action,args},location.origin);
 })}
 window.addEventListener('message',e=>{
   if(e.source!==window||e.origin!==location.origin||e.data?.channel!==CH||e.data?.kind!=='response')return;
   const r=requests.get(e.data.id);if(!r)return;clearTimeout(r.timer);requests.delete(e.data.id);
   e.data.ok?r.resolve(e.data):r.reject(Error(e.data.error||'WhatsApp read error'));
 });
 async function sync(){const data=await page('LIST',{},12000);
   const saved=(await chrome.storage.local.get(KEY))[KEY]||{};
   if(!Array.isArray(data.groups))throw Error('WhatsApp returned an invalid group list. Saved groups kept.');
   if(!data.groups.length)return {groups:saved.groups||[],live:0,totalChats:data.totalChats};
   const previous=new Map((saved.groups||[]).map(g=>[g.id,g]));
   const map=new Map(),profiles={...saved.profiles};
   for(const group of data.groups){
     const old=previous.get(group.id);
     map.set(group.id,old?{...old,name:group.name}:group);
     if(old&&old.name!==group.name&&Object.hasOwn(profiles,old.name)&&!Object.hasOwn(profiles,group.name))profiles[group.name]=profiles[old.name];
   }
   const merged=[...map.values()].sort((a,b)=>a.name.localeCompare(b.name));
   const next={...saved,groups:merged,selectedIds:(saved.selectedIds||[]).filter(id=>map.has(id)),profiles,lastSync:new Date().toISOString(),source:'WhatsApp cached group records',countLive:data.groups.length};
   await chrome.storage.local.set({[KEY]:next});return {groups:merged,live:data.groups.length,totalChats:data.totalChats};
 }
 async function update(fields){const v=(await chrome.storage.local.get(JOB))[JOB]||{};
   await chrome.storage.local.set({[JOB]:{...v,...fields,updatedAt:Date.now()}})}
 async function run(args){if(activeJob)return {error:'A download job is already in progress.'};
   if(!Array.isArray(args.ids)||!args.ids.length)return {error:'Select groups first.'};
   if(args.review&&(args.ids.length!==1||args.ids[0]!==args.review.groupId||args.from!==args.review.selectedDate||args.to!==args.review.selectedDate||!args.types?.image))return {error:'Reviewed download requires its exact group, date and Image messages selected.'};
   activeJob=true;stopped=false;
   await update({status:'running',total:args.ids.length,done:0,current:'',logs:[],startedAt:Date.now()});
   // Fire and forget within the WhatsApp content script; the popup can close.
   (async()=>{let logs=[];try{
      for(let i=0;i<args.ids.length&&!stopped;i++){
        const id=args.ids[i],group=args.groups.find(g=>g.id===id);
        await update({current:group?.name||id,done:i});
        try{
          const result=await page('EXPORT',{id,from:args.from,to:args.to,types:args.types},240000);
          if(!result.rows?.length){logs.push(`${group?.name||id}: 0 matching rows. ${result.reason||''}`)}
          else{
            const d=await chrome.runtime.sendMessage({type:'CREATE_XLSX',name:result.name||group?.name||id,rows:result.rows,complete:result.complete,groupId:id,from:args.from,to:args.to,review:args.review||null,rawArchive:args.rawArchive===true,mediaProtocolVersion:result.mediaProtocolVersion});
            if(d?.error)throw Error(d.error);
            const ia=result.identityAudit||{};
            if(d.hdChildrenExcluded!==undefined)logs.push(`HD replacement uploads excluded: ${d.hdChildrenExcluded}; photo messages: ${d.photoImages}`);
            if(d.reviewedImages!==undefined)logs.push(`Reviewed photos: ${d.reviewedImages}; cache-only image records excluded by exact ID: ${d.excludedImages}`);
            logs.push(`${result.name||id}: ${d.rows} rows -> XLSX queued; exact-ID repeats skipped: ${ia.repeatedMessageIds||0}; missing IDs: ${ia.missingMessageIds||0}${result.complete?'':' (PARTIAL: '+result.reason+')'}`);
          }
        }catch(err){logs.push(`${group?.name||id}: ERROR ${err.message||err}`)}
        await update({done:i+1,logs:logs.slice(-25)});
      }
      await update({status:stopped?'stopped':'finished',current:'',logs});
   }catch(e){await update({status:'error',error:e.message,logs})}finally{activeJob=false}})();
   return {ok:true};
 }
 chrome.runtime.onMessage.addListener((msg,sender,reply)=>{
   (async()=>{
     if(msg?.type==='PING')return {ok:true};
     if(msg?.type==='SYNC_GROUPS')return await sync();
     if(msg?.type==='GROUP_DIAGNOSTIC')return await page('GROUP_DIAGNOSTIC',{},12000);
     if(msg?.type==='START_JOB')return await run(msg);
     if(msg?.type==='STOP_JOB'){stopped=true;return {ok:true}}
     return {error:'Unknown command'};
   })().then(reply).catch(e=>reply({error:e.message}));return true;
 });
 // Silent, read-only auto sync; neither clicks nor scrolls WhatsApp UI.
 let retry=0;
 async function autoSync(){if(activeJob)return;try{await sync()}catch(e){retry++;if(retry<=6)setTimeout(autoSync,5000)}}
 setTimeout(autoSync,3500);
 setInterval(()=>{if(!activeJob)autoSync()},60000);
})();
